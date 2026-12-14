#!/usr/bin/env python3
"""plain-doc deterministic linter for external Chinese docs and frontend UI copy.

Zero mandatory third-party dependencies (Python 3 stdlib only; uses PyYAML when
installed, otherwise falls back to an identical built-in 1-level YAML parser).
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any

# Safe under `python3 -P` / `PYTHONSAFEPATH=1` / symlinks / any CWD.
_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _plain_doc import DocContent, FactSheet, FidelityResult, Finding, snippet  # noqa: E402
from _plain_doc.config import (  # noqa: E402, F401
    BASE_RULES_PATH,
    _pyyaml,
    load_merged_rules,
    load_yaml,
    merge_rules,
    parse_simple_yaml,
)
from _plain_doc.engine import lint_document, parse_fact_sheet  # noqa: E402
from _plain_doc.readers import read_document  # noqa: E402
from _plain_doc.ui_copy import collect_git_diff_lines, extract_ui_copy  # noqa: E402


# ---------------------------------------------------------------------------
# Outputs: Review Packet (<=60 lines), UI-Copy Markdown Report, Terminal Text
# ---------------------------------------------------------------------------

def render_review_packet(
    doc: DocContent,
    profile: str,
    overlays: list[Path],
    findings: list[Finding],
    fidelity: FidelityResult | None,
    ledger: dict[str, tuple[str, int, str]],
) -> str:
    errors = [f for f in findings if f.severity == "ERROR"]
    warnings = [f for f in findings if f.severity == "WARNING"]
    lines: list[str] = [
        f"# Review Packet — {doc.path.name}",
        "",
        f"> 内部审校材料（严禁发给客户）｜Profile: `{profile}`｜词表: {len(overlays)} 层｜ERROR: **{len(errors)}**｜WARNING: **{len(warnings)}**",
        "",
        "## 1. 事实与指标保真核对（Fact & Metric Fidelity Diff）",
        "",
    ]
    if fidelity is not None:
        miss_items = "、".join(fidelity.missing_items) if fidelity.missing_items else "全部覆盖"
        tbl_status = (
            "通过"
            if fidelity.draft_tables >= fidelity.required_tables
            else f"缺少 {fidelity.required_tables - fidelity.draft_tables} 张"
        )
        miss_nums = "缺失: " + "、".join(fidelity.missing_numbers) if fidelity.missing_numbers else "全部保留"
        if fidelity.new_numbers:
            new_str = "、".join(f"L{ln}:{val}" for ln, val in fidelity.new_numbers[:5])
            if len(fidelity.new_numbers) > 5:
                new_str += f" 等 {len(fidelity.new_numbers)} 处"
            num_note = f"{miss_nums}；W5 新增未核验: {new_str}"
        else:
            num_note = f"{miss_nums}；无新增未核验数字"
        lines.extend(
            [
                "| 维度 | 对比结果 | 明细 |",
                "| --- | --- | --- |",
                f"| 必含条目 | {fidelity.required_items_covered}/{fidelity.required_items_total} | {miss_items} |",
                f"| 数据表数量 | 草稿 {fidelity.draft_tables} / 要求 {fidelity.required_tables} | {tbl_status}（正文 {fidelity.draft_cjk} 字 / 基线 {fidelity.fact_cjk} 字） |",
                f"| 关键数字 | {fidelity.must_keep_preserved}/{fidelity.must_keep_total} | {num_note} |",
            ]
        )
    else:
        lines.append("- 未传入 `--fact-sheet`，跳过 Stage 1 保真对比。")

    lines.extend(
        [
            "",
            "## 2. 术语转写台账（工程原词 → 本文写法）",
            "",
            "| 工程/源码原词 | 本文写法 | 次数 | 来源 |",
            "| --- | --- | --- | --- |",
        ]
    )
    if ledger:
        shown = list(ledger.items())[:8]
        for orig, (dst, cnt, src) in shown:
            lines.append(f"| `{orig}` | {dst} | {cnt} | {src} |")
        if len(ledger) > len(shown):
            lines.append(f"| *（其余 {len(ledger) - len(shown)} 项已折叠）* | - | - | - |")
    else:
        lines.append("| *（无命中，Stage 2 若有新增转写请补充）* | - | 0 | Stage 2 新增 → 建议入库？ |")

    lines.extend(
        [
            "",
            "## 3. 校验器汇总（Linter Summary）",
            "",
            f"- 状态：**{'PASS（0 ERROR）' if not errors else f'FAIL（{len(errors)} ERROR，需修复后重跑）'}**｜WARNING: {len(warnings)} 条",
        ]
    )
    # Reserve exact room so total output never exceeds 60 lines (Block 4 needs 8 lines)
    max_finding_lines = max(0, 60 - len(lines) - 9)
    shown_findings = (errors + warnings)[:max_finding_lines]
    for f in shown_findings:
        lines.append(f"- `{f.location}` [{f.rule}] {f.message}：`{f.snippet[:45]}`")
    remaining = len(findings) - len(shown_findings)
    if remaining > 0:
        lines.append(f"- *（其余 {remaining} 条见终端输出）*")

    lines.extend(
        [
            "",
            "## 4. 人工复核焦点（Human Judgement Spots，最多 3 条）",
            "",
            "1. **待业务确认假设**：<填写由代码推断、未经业务确认的规则>",
            "2. **范围取舍说明**：<填写本次有意省略、合并或下沉至内部附录的内容>",
            "3. **需拍板事项**：<填写外发前需要主管或客户确认的决策项>",
        ]
    )
    return "\n".join(lines[:60]) + "\n"


def render_ui_copy_report(
    docs_and_findings: list[tuple[DocContent, list[Finding]]],
    protected_terms: list[str],
    base_dir: Path | None = None,
) -> str:
    lines = [
        "### 界面文案变更表",
        "",
        "| 组件:行号 | 新增/改动界面文案 | 状态 |",
        "| --- | --- | --- |",
    ]
    row_count = 0
    for doc, findings in docs_and_findings:
        try:
            rel = doc.path.resolve().relative_to((base_dir or Path.cwd()).resolve())
        except ValueError:
            rel = Path(doc.path.name)
        by_line: dict[int, list[Finding]] = {}
        for f in findings:
            by_line.setdefault(f.line, []).append(f)
        for seg in doc.segments:
            row_count += 1
            seg_snip = snippet(seg.text)
            line_findings = [
                f for f in by_line.get(seg.line, []) if f.snippet == seg_snip or (f.token and f.token in seg.text)
            ]
            line_errors = [f for f in line_findings if f.severity == "ERROR"]
            line_warns = [f for f in line_findings if f.severity == "WARNING"]
            if line_errors:
                parts = []
                for err in line_errors[:2]:
                    hint = f" → 建议：`{err.suggestion}`" if err.suggestion else ""
                    parts.append(f"**ERROR [{err.rule}]** {err.message}{hint}")
                status = "；".join(parts)
            elif line_warns:
                first = line_warns[0]
                status = f"WARN [{first.rule}] {first.message}"
            elif any(pt in seg.text for pt in protected_terms):
                status = "OK（受保护业务词）"
            else:
                status = "OK"
            safe_txt = seg.text.replace("|", "\\|").replace("`", "'")
            lines.append(f"| `{rel.as_posix()}:{seg.line}` | `{safe_txt}` | {status} |")
    if row_count == 0:
        lines.append("| *（无新增/改动用户可见界面文案）* | - | OK |")
    return "\n".join(lines) + "\n"


def render_text(
    doc: DocContent,
    profile: str,
    overlays: list[Path],
    findings: list[Finding],
) -> str:
    errors = [f for f in findings if f.severity == "ERROR"]
    warnings = [f for f in findings if f.severity == "WARNING"]
    status = "PASS" if not errors else "FAIL"
    out = [
        f"[plain-doc] {status} | {doc.path} | profile={profile} | overlays={len(overlays)} | ERROR={len(errors)} WARNING={len(warnings)}"
    ]
    for f in findings:
        sug = f" => {f.suggestion}" if f.suggestion else ""
        out.append(f"  [{f.severity}][{f.rule}] {f.location}: {f.message}{sug} | {f.snippet}")
    return "\n".join(out)


# ---------------------------------------------------------------------------
# CLI entrypoint
# ---------------------------------------------------------------------------

def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="lint_doc.py",
        description="Deterministic plain-Chinese linter for business/tech-peer docs and frontend UI copy.",
    )
    p.add_argument("targets", nargs="*", help="Document or frontend source file(s) to lint.")
    p.add_argument(
        "--profile",
        choices=("business", "tech-peer"),
        default="business",
        help="Audience profile for document mode (default: business).",
    )
    p.add_argument(
        "--mode",
        choices=("doc", "ui-copy"),
        default="doc",
        help="doc (default) or ui-copy for .vue/.js/.ts/.tsx.",
    )
    p.add_argument(
        "--glossary",
        action="append",
        default=[],
        help="Extra glossary YAML overlay path (repeatable, highest priority).",
    )
    p.add_argument(
        "--no-discover",
        action="store_true",
        help="Disable auto-discovery of ~/.config/plain-doc and project .plain-doc overlays.",
    )
    p.add_argument(
        "--fact-sheet",
        help="Stage 1 fact_sheet.md path for E6 fidelity and W5 new-number checks.",
    )
    p.add_argument(
        "--review-out",
        help="Write <=60-line Review Packet Markdown to this path.",
    )
    p.add_argument(
        "--diff",
        action="store_true",
        help="(ui-copy mode) Scan only git-added/modified lines.",
    )
    p.add_argument(
        "--report",
        action="store_true",
        help="(ui-copy mode) Print Markdown 界面文案变更表.",
    )
    p.add_argument(
        "--json",
        action="store_true",
        help="Emit machine-readable JSON output.",
    )
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    raw_targets = [Path(t) for t in args.targets]
    changed_map: dict[Path, set[int]] = {}

    if args.mode == "ui-copy" and args.diff:
        resolved_targets, changed_map = collect_git_diff_lines(raw_targets)
        targets = resolved_targets
    else:
        targets = raw_targets

    if not targets:
        if args.mode == "ui-copy" and args.diff:
            if args.report:
                print(render_ui_copy_report([], []))
            else:
                print("[plain-doc] PASS | ui-copy --diff: no changed frontend files")
            return 0
        parser.error("at least one target file is required (unless using --mode ui-copy --diff)")

    for t in targets:
        if not t.is_file():
            print(f"[plain-doc] error: file not found: {t}", file=sys.stderr)
            return 2

    extra_glossaries: list[Path] = []
    for g in args.glossary:
        gp = Path(g)
        if not gp.is_file():
            print(f"[plain-doc] error: glossary not found: {gp}", file=sys.stderr)
            return 2
        extra_glossaries.append(gp)

    fact_sheet: FactSheet | None = None
    if args.fact_sheet:
        fp = Path(args.fact_sheet)
        if not fp.is_file():
            print(f"[plain-doc] error: fact-sheet not found: {fp}", file=sys.stderr)
            return 2
        fact_sheet = parse_fact_sheet(fp)

    rules, overlays = load_merged_rules(targets, extra_glossaries, no_discover=args.no_discover)
    active_profile = "ui-copy" if args.mode == "ui-copy" else args.profile

    total_errors = 0
    docs_and_findings: list[tuple[DocContent, list[Finding]]] = []
    json_results: list[dict[str, Any]] = []

    for idx, target in enumerate(targets):
        if args.mode == "ui-copy":
            ch = changed_map.get(target.resolve()) if args.diff else None
            doc = extract_ui_copy(target, changed_lines=ch)
        else:
            doc = read_document(target)
        findings, fidelity, ledger = lint_document(
            doc,
            rules,
            profile=args.profile,
            mode=args.mode,
            fact_sheet=fact_sheet,
        )
        errors = [f for f in findings if f.severity == "ERROR"]
        total_errors += len(errors)
        docs_and_findings.append((doc, findings))

        if args.review_out and idx == 0:
            review_path = Path(args.review_out)
            review_path.parent.mkdir(parents=True, exist_ok=True)
            review_text = render_review_packet(doc, active_profile, overlays, findings, fidelity, ledger)
            review_path.write_text(review_text, encoding="utf-8")

        if args.json:
            json_results.append(
                {
                    "file": str(target),
                    "profile": active_profile,
                    "overlays": [str(p) for p in overlays],
                    "errors": len(errors),
                    "warnings": len(findings) - len(errors),
                    "findings": [f.__dict__ for f in findings],
                }
            )
        elif not (args.mode == "ui-copy" and args.report):
            print(render_text(doc, active_profile, overlays, findings))

    if args.json:
        print(json.dumps(json_results, ensure_ascii=False, indent=2))
    elif args.mode == "ui-copy" and args.report:
        print(render_ui_copy_report(docs_and_findings, rules.get("protected_terms", [])))

    return 1 if total_errors > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
