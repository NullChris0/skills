#!/usr/bin/env python3
"""plain-doc deterministic linter for external Chinese docs and frontend UI copy.

Zero mandatory third-party dependencies (Python 3 stdlib only; uses PyYAML when
installed, otherwise falls back to an identical built-in 1-level YAML parser).
"""

from __future__ import annotations

import argparse
import base64
from dataclasses import dataclass, field
import html
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from typing import Any
from urllib.parse import unquote
import xml.etree.ElementTree as ET
import zipfile
import zlib

try:
    import yaml as _pyyaml  # type: ignore
except ImportError:  # pragma: no cover - fallback tested explicitly
    _pyyaml = None

SKILL_ROOT = Path(__file__).resolve().parent.parent
BASE_RULES_PATH = SKILL_ROOT / "references" / "base_rules.yaml"

DOC_EXTS = {".md", ".markdown", ".txt", ".tex", ".docx", ".xlsx", ".drawio"}
UI_EXTS = {".vue", ".js", ".ts", ".tsx", ".jsx"}

LIST_KEYS = (
    "whitelist_business",
    "whitelist_tech_peer",
    "protected_terms",
    "agent_log_patterns",
)
DICT_KEYS = (
    "forbid_casual_variants",
    "forbidden_common",
    "forbidden_business",
    "forbidden_ui",
)

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
BENIGN_CAMEL = {"iOS", "iPad", "iPhone", "macOS", "eSIM", "eID"}
ROMAN_NUMERALS = {"II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII"}

# E1 raw code/DB/path/KV/pipe-enum patterns
E1_SNAKE_RE = re.compile(r"(?<![A-Za-z0-9_])([A-Za-z][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+)(?![A-Za-z0-9_])")
E1_CAMEL_RE = re.compile(r"(?<![A-Za-z0-9_])([a-z][a-z0-9]*[A-Z][a-zA-Z0-9]*)(?![A-Za-z0-9_])")
E1_UPPER_CAMEL_RE = re.compile(r"(?<![A-Za-z0-9_])([A-Z][a-z0-9]+[A-Z][a-zA-Z0-9]*)(?![A-Za-z0-9_])")
E1_PATH_RE = re.compile(
    r"(?:^|[\s`\"'（(，,：:])(/(?:api|tmp|var|etc|home|usr|opt|srv)/[^\s`\"'）)，,。；;]+|src/[A-Za-z0-9_./-]+)"
)
E1_FILE_EXT_RE = re.compile(
    r"(?<![A-Za-z0-9_./-])([A-Za-z0-9_.-]+\.(?:java|vue|tsx|jsx|ts|js|xml|yml|yaml|sql|py|sh|jsonl))(?![A-Za-z0-9_])"
)
E1_KV_RE = re.compile(r"(?<![A-Za-z0-9_])([A-Za-z][A-Za-z0-9_]+=[A-Za-z0-9_.-]+)(?![A-Za-z0-9_])")
E1_PIPE_ENUM_RE = re.compile(
    r"(?<![A-Za-z0-9_|])([a-z][a-z0-9_-]*\|[a-z][a-z0-9_-]*(?:\|[a-z][a-z0-9_-]*)*)(?![A-Za-z0-9_|])"
)

# E2 unexplained acronym / shorthand
E2_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_])([A-Z]{2,6}(?:-[0-9]+)?|[RP][0-9]+)(?![A-Za-z0-9_])")

# W2-W7 prose warnings
W2_NOMINAL_RE = re.compile(
    r"(?:进行|开展|实施|予以|加以)[\u4e00-\u9fff]{2,6}(?:处理|操作|校验|核验|管理|分析|评估|统计|汇总|归档|固化|流转)"
)
W4_PATTERNS = [
    (re.compile(r"由.{1,12}构成"), "被动/翻译腔结构，建议改为主动表述"),
    (re.compile(r"从而为.{1,16}提供(?:依据|支撑|保障)"), "空泛套话，建议直接写明具体结果"),
    (re.compile(r"通过.{2,15}的方式"), "冗长介词结构，建议直接写动作"),
    (re.compile(r"并非[^，。]{2,15}而是"), "虚构对立句式，如非纠偏建议直述结论"),
    (re.compile(r"承载|固化|流向"), "抽象拟物词，建议改为具体业务动词"),
    (re.compile(r"综上所述"), "空路标过渡语，建议直接陈述重点"),
]
W6_THRESHOLD_RE = re.compile(
    r"(?:[0-9]+(?:\.[0-9]+)?|[一二三四五六七八九十百千万两]+)\s*[\u4e00-\u9fff%℃元天日年月时分秒条笔人个次级档项份张页行位万亿]{0,4}\s*(?:以上|以下)"
)
W7_PATTERNS = [
    (
        re.compile(r"仅(?:供|作为)参考|(?:以上|上述|本文|本方案|本报告|本清单|本说明)(?:内容|数据|信息|建议)?仅?作为参考"),
        "删除防御性免责套话；如为估算或草案请直述口径与边界",
    ),
    (
        re.compile(r"不构成(?:任何)?[\u4e00-\u9fff]{0,6}(?:承诺|保证|依据|建议|意见|要约)"),
        "删除防御性免责声明；如有适用边界请直述具体前提",
    ),
    (
        re.compile(r"(?:具体(?:情况|方案|实施|内容|细节|规则|安排)?|最终|一切)请?以实际(?:情况|结果|执行|落地|操作)?为准"),
        "写明具体裁决依据或边界，避免空泛兜底表述",
    ),
    (
        re.compile(r"视具体情况而定|因(?:具体)?(?:情况|环境|场景)而异"),
        "写明具体判定条件，避免空泛兜底表述",
    ),
    (
        re.compile(r"不代表最终(?:结果|方案|结论|版本|意见)?"),
        "删除防御性兜底；待拍板事项放入审校包第 4 块",
    ),
    (
        re.compile(r"请咨询(?:专业)?(?:律师|医生|医师|法律|医疗|财务)(?:顾问|机构|人士|人员)?"),
        "删除通用聊天机器人免责提示",
    ),
    (
        re.compile(r"(?:需要|应当|必须|值得)(?:指出|说明|注意|强调|提醒|明确)的是"),
        "删除空路标开头，直接陈述后续事实或前提",
    ),
    (
        re.compile(r"请务必注意|请(?:务必)?牢记|请注意[，,：:]"),
        "删去提醒式开头，直接写明规则或前提",
    ),
    (
        re.compile(r"(?:最终|具体)(?:选择|方案|效果|结果)仍?需?(?:取决于|结合)(?:您的|贵方|实际)?[\u4e00-\u9fff]{0,4}(?:需求|场景|情况)"),
        "删除空泛收尾套话，直接给出适用条件或建议选项",
    ),
    (
        re.compile(
            r"\bit(?:'s|’s|\s+is)\s+(?:important|worth|essential|crucial|critical)\s+to\s+(?:note|remember|keep\s+in\s+mind|mention|consider)(?:\s+that)?\b",
            re.IGNORECASE,
        ),
        "删除英文铺垫开头，直接陈述事实",
    ),
    (
        re.compile(
            r"\b(?:(?:please\s+)?(?:note|keep\s+in\s+mind|bear\s+in\s+mind)\s+that|it\s+should\s+be\s+noted\s+that)\b",
            re.IGNORECASE,
        ),
        "删除英文铺垫开头，直接陈述事实",
    ),
    (
        re.compile(
            r"\b(?:for\s+(?:reference|informational\s+purposes)\s+only|(?:results|outcomes|performance)\s+may\s+vary|depends\s+on\s+your\s+specific|ultimately,\s+(?:the\s+best|it\s+depends|your\s+choice)|does\s+not\s+constitute\s+(?:legal|medical|financial|professional)?\s*(?:advice|a\s+guarantee|a\s+commitment|a\s+warranty))\b",
            re.IGNORECASE,
        ),
        "删除英文防御性免责或空泛兜底，直接写明具体适用前提",
    ),
]
NUMBER_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_.])([0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?%?)(?![A-Za-z0-9_])")

FACT_STOPWORDS = frozenset(
    "需要 支持 以及 并且 可以 进行 完成 提供 相关 对应 其中 包括 同时 系统 页面 用户 功能 必须 应该 能够 通过 根据 按照 对于 关于 所有 全部 任何 每条 每个 各项 情况 方式 内容 信息 数据 记录 处理 操作"
    .split()
)


@dataclass
class TextSegment:
    line: int
    location: str
    text: str
    is_heading: bool = False
    is_table_cell: bool = False
    raw_line: str = ""


@dataclass
class DocContent:
    path: Path
    segments: list[TextSegment]
    table_count: int = 0

    @property
    def full_cjk_count(self) -> int:
        return sum(len(CJK_RE.findall(s.text)) for s in self.segments)


@dataclass
class FactItem:
    item_id: str
    text: str
    anchors: list[str] = field(default_factory=list)


@dataclass
class FactSheet:
    path: Path
    required_tables: int = 0
    must_keep_numbers: list[str] = field(default_factory=list)
    min_cjk_ratio: float = 0.5
    explicit_min_cjk_ratio: bool = False
    items: list[FactItem] = field(default_factory=list)
    fact_cjk_count: int = 0
    known_numbers: set[str] = field(default_factory=set)
    term_pairs: list[tuple[str, str]] = field(default_factory=list)


@dataclass
class Finding:
    severity: str  # ERROR | WARNING
    rule: str  # E1..E6, W1..W7
    line: int
    location: str
    token: str
    message: str
    snippet: str
    suggestion: str = ""


@dataclass
class FidelityResult:
    required_items_total: int = 0
    required_items_covered: int = 0
    missing_items: list[str] = field(default_factory=list)
    required_tables: int = 0
    draft_tables: int = 0
    must_keep_total: int = 0
    must_keep_preserved: int = 0
    missing_numbers: list[str] = field(default_factory=list)
    new_numbers: list[tuple[int, str]] = field(default_factory=list)
    fact_cjk: int = 0
    draft_cjk: int = 0


# ---------------------------------------------------------------------------
# Zero-dependency 1-level YAML parser (PyYAML parity for shared schema)
# ---------------------------------------------------------------------------

def _strip_yaml_comment(line: str) -> str:
    in_single = False
    in_double = False
    escaped = False
    for idx, ch in enumerate(line):
        if in_double:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_double = False
        elif in_single:
            if ch == "'":
                if idx + 1 < len(line) and line[idx + 1] == "'":
                    continue
                in_single = False
        else:
            if ch == '"':
                in_double = True
            elif ch == "'":
                in_single = True
            elif ch == "#" and (idx == 0 or line[idx - 1] in (" ", "\t")):
                return line[:idx].rstrip()
    return line.rstrip()


def _unescape_double_quoted(raw: str) -> str:
    out: list[str] = []
    i = 0
    n = len(raw)
    simple = {
        "\\": "\\",
        '"': '"',
        "/": "/",
        "n": "\n",
        "r": "\r",
        "t": "\t",
        "0": "\0",
        "a": "\a",
        "b": "\b",
        "f": "\f",
        "v": "\v",
        " ": " ",
    }
    while i < n:
        ch = raw[i]
        if ch == "\\" and i + 1 < n:
            nxt = raw[i + 1]
            if nxt in simple:
                out.append(simple[nxt])
                i += 2
                continue
            if nxt == "x" and i + 3 < n:
                out.append(chr(int(raw[i + 2 : i + 4], 16)))
                i += 4
                continue
            if nxt == "u" and i + 5 < n:
                out.append(chr(int(raw[i + 2 : i + 6], 16)))
                i += 6
                continue
            if nxt == "U" and i + 9 < n:
                out.append(chr(int(raw[i + 2 : i + 10], 16)))
                i += 10
                continue
        out.append(ch)
        i += 1
    return "".join(out)


def _parse_yaml_scalar(raw: str) -> Any:
    s = raw.strip()
    if not s:
        return None
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return _unescape_double_quoted(s[1:-1])
    if len(s) >= 2 and s[0] == "'" and s[-1] == "'":
        return s[1:-1].replace("''", "'")
    if s == "[]":
        return []
    if s == "{}":
        return {}
    if s.startswith("[") and s.endswith("]"):
        return _parse_flow_list(s[1:-1])
    lower = s.lower()
    if lower == "true":
        return True
    if lower == "false":
        return False
    if lower in ("null", "~"):
        return None
    if re.fullmatch(r"-?[0-9]+", s):
        return int(s)
    if re.fullmatch(r"-?[0-9]+\.[0-9]+", s):
        return float(s)
    return s


def _parse_flow_list(inner: str) -> list[Any]:
    items: list[Any] = []
    buf: list[str] = []
    in_single = False
    in_double = False
    escaped = False
    for idx, ch in enumerate(inner):
        if in_double:
            buf.append(ch)
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_double = False
        elif in_single:
            buf.append(ch)
            if ch == "'":
                if idx + 1 < len(inner) and inner[idx + 1] == "'":
                    continue
                in_single = False
        else:
            if ch == '"':
                in_double = True
                buf.append(ch)
            elif ch == "'":
                in_single = True
                buf.append(ch)
            elif ch == ",":
                part = "".join(buf).strip()
                if part:
                    items.append(_parse_yaml_scalar(part))
                buf = []
            else:
                buf.append(ch)
    tail = "".join(buf).strip()
    if tail:
        items.append(_parse_yaml_scalar(tail))
    return items


def _split_yaml_mapping(line: str) -> tuple[str, str]:
    s = line.strip()
    if not s:
        raise ValueError("empty mapping line")
    if s[0] in ('"', "'"):
        quote = s[0]
        i = 1
        escaped = False
        while i < len(s):
            ch = s[i]
            if quote == '"':
                if escaped:
                    escaped = False
                elif ch == "\\":
                    escaped = True
                elif ch == '"':
                    break
            else:
                if ch == "'":
                    if i + 1 < len(s) and s[i + 1] == "'":
                        i += 2
                        continue
                    break
            i += 1
        if i >= len(s):
            raise ValueError(f"unterminated quoted YAML key: {line!r}")
        key = _parse_yaml_scalar(s[: i + 1])
        rest = s[i + 1 :].lstrip()
        if not rest.startswith(":"):
            raise ValueError(f"missing ':' after quoted YAML key: {line!r}")
        return str(key), rest[1:].strip()
    # Unquoted YAML mapping key ends at the first ':' followed by whitespace or EOL.
    m = re.search(r":(?=\s|$)", s)
    if not m:
        raise ValueError(f"invalid YAML mapping line: {line!r}")
    key = s[: m.start()].strip()
    val = s[m.end() :].strip()
    return key, val


def parse_simple_yaml(text: str) -> dict[str, Any]:
    """Parse 1-level YAML mappings and flat lists identically to yaml.safe_load."""
    cleaned = text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    result: dict[str, Any] = {}
    current_key: str | None = None
    for raw_line in cleaned.split("\n"):
        line = _strip_yaml_comment(raw_line)
        if not line.strip():
            continue
        indent = len(line) - len(line.lstrip(" "))
        stripped = line.strip()
        if indent == 0:
            key, val = _split_yaml_mapping(stripped)
            if val == "":
                result[key] = None
                current_key = key
            else:
                result[key] = _parse_yaml_scalar(val)
                current_key = None
        else:
            if current_key is None:
                raise ValueError(f"unexpected indented YAML line: {raw_line!r}")
            if stripped.startswith("- ") or stripped == "-":
                if result[current_key] is None:
                    result[current_key] = []
                if not isinstance(result[current_key], list):
                    raise ValueError(f"mixed list/mapping under key {current_key!r}")
                item_raw = stripped[1:].strip()
                result[current_key].append(_parse_yaml_scalar(item_raw))
            else:
                if result[current_key] is None:
                    result[current_key] = {}
                if not isinstance(result[current_key], dict):
                    raise ValueError(f"mixed mapping/list under key {current_key!r}")
                sub_key, sub_val = _split_yaml_mapping(stripped)
                result[current_key][sub_key] = _parse_yaml_scalar(sub_val)
    return result


def load_yaml(path: Path, *, force_builtin: bool = False) -> dict[str, Any]:
    text = path.read_text(encoding="utf-8")
    if _pyyaml is not None and not force_builtin:
        data = _pyyaml.safe_load(text)
    else:
        data = parse_simple_yaml(text)
    if data is None:
        return {}
    if not isinstance(data, dict):
        raise ValueError(f"{path}: expected top-level YAML mapping")
    return data


# ---------------------------------------------------------------------------
# Overlay discovery & deep merge
# ---------------------------------------------------------------------------

def _resolve_overlay_root(raw: str) -> Path | None:
    p = Path(raw).expanduser()
    if p.is_file():
        return p
    for rel in (".plain-doc/glossary.yaml", "glossary.yaml"):
        cand = p / rel
        if cand.is_file():
            return cand
    return None


def _locate_companion_glossary(repo_dir: Path) -> Path | None:
    locator = repo_dir / "ops" / "locate-server.sh"
    if not locator.is_file():
        return None
    try:
        proc = subprocess.run(
            ["bash", str(locator)],
            cwd=str(repo_dir),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=5,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if proc.returncode != 0:
        return None
    companion_root = proc.stdout.strip().splitlines()
    if not companion_root:
        return None
    cand = Path(companion_root[-1].strip()) / ".plain-doc" / "glossary.yaml"
    return cand if cand.is_file() else None


def _walk_up_project_glossary(start_dir: Path) -> Path | None:
    cur = start_dir.resolve()
    while True:
        direct = cur / ".plain-doc" / "glossary.yaml"
        if direct.is_file():
            return direct
        located = _locate_companion_glossary(cur)
        if located is not None:
            return located
        parent = cur.parent
        if parent == cur:
            return None
        cur = parent


def discover_overlays(
    targets: list[Path],
    extra_glossaries: list[Path] | None = None,
    *,
    no_discover: bool = False,
) -> list[Path]:
    chain: list[Path] = []
    if BASE_RULES_PATH.is_file():
        chain.append(BASE_RULES_PATH)
    if not no_discover:
        env_user = os.environ.get("PLAIN_DOC_USER_CONFIG")
        user_cfg = Path(env_user).expanduser() if env_user else Path.home() / ".config" / "plain-doc" / "glossary.yaml"
        if user_cfg.is_file():
            chain.append(user_cfg)
        env_overlay_root = os.environ.get("PLAIN_DOC_OVERLAY_ROOT")
        project_cfg: Path | None = _resolve_overlay_root(env_overlay_root) if env_overlay_root else None
        if project_cfg is None:
            for target in targets:
                start = target.resolve().parent if target.exists() else target.parent
                if start.exists():
                    project_cfg = _walk_up_project_glossary(start)
                    if project_cfg is not None:
                        break
        if project_cfg is None:
            project_cfg = _walk_up_project_glossary(Path.cwd())
        if project_cfg is not None:
            chain.append(project_cfg)
    for g in extra_glossaries or []:
        chain.append(g)
    # Deduplicate preserving overlay precedence (later wins)
    deduped: list[Path] = []
    seen: set[Path] = set()
    for p in chain:
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            deduped.append(p)
    return deduped


def merge_rules(overlays: list[dict[str, Any]]) -> dict[str, Any]:
    merged: dict[str, Any] = {k: [] for k in LIST_KEYS}
    for k in DICT_KEYS:
        merged[k] = {}
    merged["forbid_corner_quotes"] = True
    for layer in overlays:
        for k in LIST_KEYS:
            vals = layer.get(k)
            if isinstance(vals, list):
                existing = set(merged[k])
                for item in vals:
                    s = str(item)
                    if s not in existing:
                        merged[k].append(s)
                        existing.add(s)
        for k in DICT_KEYS:
            vals = layer.get(k)
            if isinstance(vals, dict):
                for term, repl in vals.items():
                    if repl is None or repl is False:
                        merged[k].pop(str(term), None)
                    else:
                        merged[k][str(term)] = str(repl)
        if "forbid_corner_quotes" in layer and layer["forbid_corner_quotes"] is not None:
            merged["forbid_corner_quotes"] = bool(layer["forbid_corner_quotes"])
    return merged


def load_merged_rules(
    targets: list[Path],
    extra_glossaries: list[Path] | None = None,
    *,
    no_discover: bool = False,
) -> tuple[dict[str, Any], list[Path]]:
    paths = discover_overlays(targets, extra_glossaries, no_discover=no_discover)
    layers = [load_yaml(p) for p in paths]
    return merge_rules(layers), paths


# ---------------------------------------------------------------------------
# Document readers & scope masking (.md, .txt, .tex, .docx, .xlsx, .drawio)
# ---------------------------------------------------------------------------

MD_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$")
MD_REF_DEF_RE = re.compile(r"^\s*\[[^\]]+\]:\s+\S+")
MD_IMAGE_RE = re.compile(r"!\[([^\]]*)\]\([^)]+\)")
MD_LINK_RE = re.compile(r"\[([^\]]*)\]\([^)]+\)")
URL_RE = re.compile(r"https?://[^\s\)>\]\"'，。；！？、]+")


def _mask_markdown_line(line: str) -> str:
    # Keep inline backtick contents exposed (primary code-leak vector).
    text = MD_IMAGE_RE.sub(r"\1", line)
    text = MD_LINK_RE.sub(r"\1", text)
    text = URL_RE.sub(" ", text)
    return text


def read_markdown_or_text(path: Path) -> DocContent:
    raw = path.read_text(encoding="utf-8").lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = raw.split("\n")
    is_md = path.suffix.lower() in (".md", ".markdown")
    segments: list[TextSegment] = []
    table_count = 0
    in_frontmatter = False
    in_fence = False
    fence_char = ""
    fence_len = 0
    in_html_comment = False
    prev_had_pipe = False

    for idx, raw_line in enumerate(lines, start=1):
        stripped = raw_line.strip()
        if is_md and idx == 1 and stripped == "---":
            in_frontmatter = True
            continue
        if in_frontmatter:
            if stripped in ("---", "..."):
                in_frontmatter = False
            continue
        if is_md:
            fm = re.match(r"^\s*(`{3,}|~{3,})", raw_line)
            if fm:
                marker = fm.group(1)
                if not in_fence:
                    in_fence = True
                    fence_char = marker[0]
                    fence_len = len(marker)
                    prev_had_pipe = False
                    continue
                if marker[0] == fence_char and len(marker) >= fence_len and stripped.strip(fence_char) == "":
                    in_fence = False
                    continue
            if in_fence:
                continue

        # Strip single/multi-line HTML comments while preserving line numbers
        work = raw_line
        if is_md:
            if in_html_comment:
                end_pos = work.find("-->")
                if end_pos == -1:
                    continue
                work = work[end_pos + 3 :]
                in_html_comment = False
            while "<!--" in work:
                start_pos = work.find("<!--")
                end_pos = work.find("-->", start_pos + 4)
                if end_pos == -1:
                    work = work[:start_pos]
                    in_html_comment = True
                    break
                work = work[:start_pos] + work[end_pos + 3 :]

        if is_md and MD_REF_DEF_RE.match(work):
            prev_had_pipe = False
            continue
        if is_md and MD_TABLE_SEP_RE.match(work):
            if prev_had_pipe:
                table_count += 1
            prev_had_pipe = False
            continue

        is_table = is_md and ("|" in work)
        prev_had_pipe = is_table

        masked = _mask_markdown_line(work) if is_md else URL_RE.sub(" ", work)
        is_heading = False
        if is_md:
            hm = re.match(r"^\s*#{1,6}\s+(.*)$", masked)
            if hm:
                is_heading = True
                masked = hm.group(1)
            else:
                masked = re.sub(r"^\s*(?:>\s*)+", "", masked)
            masked = re.sub(r"\*\*([^*]+)\*\*", r"\1", masked)

        if masked.strip():
            segments.append(
                TextSegment(
                    line=idx,
                    location=f"L{idx}",
                    text=masked.strip(),
                    is_heading=is_heading,
                    is_table_cell=is_table,
                    raw_line=raw_line,
                )
            )
    return DocContent(path=path, segments=segments, table_count=table_count)


# LaTeX helpers
TEX_DROP_ARG_CMDS = {
    "url",
    "includegraphics",
    "label",
    "ref",
    "pageref",
    "cite",
    "vspace",
    "hspace",
    "setcounter",
    "thispagestyle",
    "pagestyle",
    "setlength",
    "graphicspath",
    "cline",
    "end",
    "begin",
    "usepackage",
    "documentclass",
    "input",
    "include",
    "color",
    "textcolor",
}
TEX_UNWRAP_CMDS = {
    "section",
    "subsection",
    "subsubsection",
    "paragraph",
    "subparagraph",
    "caption",
    "textbf",
    "textit",
    "emph",
    "texttt",
    "underline",
    "textrm",
    "textsf",
    "mbox",
    "title",
}
TEX_TWO_DROP_CMDS = {"fontsize", "setlength", "setcounter", "renewcommand", "newcommand"}
TEX_HEADING_CMDS = ("\\section", "\\subsection", "\\subsubsection")


def _consume_balanced(text: str, pos: int, open_ch: str, close_ch: str) -> tuple[str, int]:
    if pos >= len(text) or text[pos] != open_ch:
        return "", pos
    depth = 0
    i = pos
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            i += 2
            continue
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return text[pos + 1 : i], i + 1
        i += 1
    return text[pos + 1 :], len(text)


def _strip_latex_line(line: str) -> str:
    # Strip unescaped % comment
    line = re.sub(r"(?<!\\)%.*$", "", line)
    # Restore thousand-separator brace trick like 1{,}250 -> 1,250
    line = re.sub(r"([0-9])\{,\}([0-9])", r"\1,\2", line)
    out: list[str] = []
    i = 0
    n = len(line)
    while i < n:
        ch = line[i]
        if ch == "\\":
            if i + 1 >= n:
                break
            nxt = line[i + 1]
            if nxt in ("{", "}", "%", "&", "_", "#", "$"):
                out.append(nxt)
                i += 2
                continue
            if nxt == "\\":
                out.append(" ")
                i += 2
                continue
            m = re.match(r"([A-Za-z]+)\*?", line[i + 1 :])
            if not m:
                i += 2
                continue
            cmd = m.group(1)
            i += 1 + len(m.group(0))
            # Skip optional [...] argument(s)
            while i < n and line[i] == "[":
                _, i = _consume_balanced(line, i, "[", "]")
            if cmd == "href":
                # \href{URL}{text} -> keep text
                _, i = _consume_balanced(line, i, "{", "}")
                inner, i = _consume_balanced(line, i, "{", "}")
                out.append(_strip_latex_line(inner))
            elif cmd == "multicolumn":
                # \multicolumn{cols}{align}{text} -> keep text
                _, i = _consume_balanced(line, i, "{", "}")
                _, i = _consume_balanced(line, i, "{", "}")
                inner, i = _consume_balanced(line, i, "{", "}")
                out.append(_strip_latex_line(inner))
            elif cmd == "begin":
                env, i = _consume_balanced(line, i, "{", "}")
                while i < n and line[i] == "[":
                    _, i = _consume_balanced(line, i, "[", "]")
                if env in ("tabular", "longtable", "array", "minipage"):
                    _, i = _consume_balanced(line, i, "{", "}")
                out.append(" ")
            elif cmd in TEX_TWO_DROP_CMDS:
                _, i = _consume_balanced(line, i, "{", "}")
                if i < n and line[i] == "{":
                    _, i = _consume_balanced(line, i, "{", "}")
                out.append(" ")
            elif cmd in TEX_DROP_ARG_CMDS:
                if i < n and line[i] == "{":
                    _, i = _consume_balanced(line, i, "{", "}")
                out.append(" ")
            elif cmd in TEX_UNWRAP_CMDS:
                if i < n and line[i] == "{":
                    inner, i = _consume_balanced(line, i, "{", "}")
                    out.append(_strip_latex_line(inner))
            else:
                out.append(" ")
        elif ch == "&":
            out.append(" | ")
            i += 1
        elif ch == "~":
            out.append(" ")
            i += 1
        elif ch in ("{", "}"):
            i += 1
        else:
            out.append(ch)
            i += 1
    cleaned = URL_RE.sub(" ", "".join(out))
    return re.sub(r"\s+", " ", cleaned).strip()


def read_latex(path: Path) -> DocContent:
    raw = path.read_text(encoding="utf-8").lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = raw.split("\n")
    has_begin_doc = any("\\begin{document}" in ln for ln in lines)
    in_body = not has_begin_doc
    segments: list[TextSegment] = []
    table_count = 0
    in_table_env = False

    for idx, raw_line in enumerate(lines, start=1):
        no_comment = re.sub(r"(?<!\\)%.*$", "", raw_line)
        if not in_body:
            if "\\begin{document}" in no_comment:
                in_body = True
            continue
        if "\\end{document}" in no_comment:
            break
        if re.search(r"\\begin\{(?:tabular|longtable)\}", no_comment):
            table_count += 1
            in_table_env = True
        if re.search(r"\\end\{(?:tabular|longtable)\}", no_comment):
            in_table_env = False

        is_heading = any(no_comment.lstrip().startswith(cmd) for cmd in TEX_HEADING_CMDS)
        cleaned = _strip_latex_line(raw_line)
        if cleaned:
            segments.append(
                TextSegment(
                    line=idx,
                    location=f"L{idx}",
                    text=cleaned,
                    is_heading=is_heading,
                    is_table_cell=in_table_env and ("|" in cleaned),
                    raw_line=raw_line,
                )
            )
    return DocContent(path=path, segments=segments, table_count=table_count)


def read_docx(path: Path) -> DocContent:
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    segments: list[TextSegment] = []
    table_count = 0
    with zipfile.ZipFile(path) as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    body = root.find(f"{w_ns}body")
    if body is None:
        return DocContent(path=path, segments=[], table_count=0)

    def _extract_p_text(p_el: ET.Element) -> str:
        parts: list[str] = []
        for el in p_el.iter():
            if el.tag == f"{w_ns}t" and el.text:
                parts.append(el.text)
            elif el.tag == f"{w_ns}tab":
                parts.append(" ")
            elif el.tag == f"{w_ns}br":
                parts.append(" ")
        return URL_RE.sub(" ", "".join(parts)).strip()

    def _is_heading_p(p_el: ET.Element) -> bool:
        p_style = p_el.find(f"{w_ns}pPr/{w_ns}pStyle")
        if p_style is not None:
            val = p_style.attrib.get(f"{w_ns}val", "")
            if val.lower().startswith(("heading", "title", "subtitle")) or val.startswith("标题"):
                return True
        return p_el.find(f"{w_ns}pPr/{w_ns}outlineLvl") is not None

    p_idx = 0
    for child in body:
        if child.tag == f"{w_ns}p":
            p_idx += 1
            txt = _extract_p_text(child)
            if txt:
                segments.append(
                    TextSegment(
                        line=p_idx,
                        location=f"P{p_idx}",
                        text=txt,
                        is_heading=_is_heading_p(child),
                        raw_line=txt,
                    )
                )
        elif child.tag == f"{w_ns}tbl":
            table_count += 1
            for r_idx, tr in enumerate(child.findall(f"{w_ns}tr"), start=1):
                for c_idx, tc in enumerate(tr.findall(f"{w_ns}tc"), start=1):
                    cell_parts = [_extract_p_text(p) for p in tc.findall(f"{w_ns}p")]
                    cell_text = " ".join(t for t in cell_parts if t).strip()
                    if cell_text:
                        segments.append(
                            TextSegment(
                                line=r_idx,
                                location=f"T{table_count}R{r_idx}C{c_idx}",
                                text=cell_text,
                                is_table_cell=True,
                                raw_line=cell_text,
                            )
                        )
    return DocContent(path=path, segments=segments, table_count=table_count)


def read_xlsx(path: Path) -> DocContent:
    segments: list[TextSegment] = []
    table_count = 0
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si") or si.tag == "si":
                    parts = [el.text for el in si.iter() if (el.tag.endswith("}t") or el.tag == "t") and el.text]
                    shared.append("".join(parts))

        sheet_entries: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rid_to_target: dict[str, str] = {}
            for rel in rels_root:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    if not target.startswith("xl/"):
                        target = "xl/" + target.lstrip("/")
                    rid_to_target[rid] = target
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wb_root.iter():
                if sh.tag.endswith("}sheet") or sh.tag == "sheet":
                    sname = sh.attrib.get("name", "Sheet")
                    rid = ""
                    for ak, av in sh.attrib.items():
                        if ak.endswith("}id") or ak == "r:id":
                            rid = av
                            break
                    target = rid_to_target.get(rid, "")
                    if target in names:
                        sheet_entries.append((sname, target))
        if not sheet_entries:
            for nm in sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")):
                sheet_entries.append((Path(nm).stem, nm))

        for sheet_name, sheet_xml in sheet_entries:
            sh_root = ET.fromstring(zf.read(sheet_xml))
            sheet_has_data = False
            for row_el in sh_root.iter():
                if not (row_el.tag.endswith("}row") or row_el.tag == "row"):
                    continue
                row_num = int(row_el.attrib.get("r", "0") or "0")
                for c_el in row_el:
                    if not (c_el.tag.endswith("}c") or c_el.tag == "c"):
                        continue
                    ref = c_el.attrib.get("r", f"R{row_num}")
                    ctype = c_el.attrib.get("t", "")
                    val = ""
                    if ctype == "s":
                        v_el = next((el for el in c_el if el.tag.endswith("}v") or el.tag == "v"), None)
                        if v_el is not None and v_el.text and v_el.text.isdigit():
                            idx = int(v_el.text)
                            if 0 <= idx < len(shared):
                                val = shared[idx]
                    elif ctype == "inlineStr":
                        val = "".join(
                            el.text for el in c_el.iter() if (el.tag.endswith("}t") or el.tag == "t") and el.text
                        )
                    else:
                        v_el = next((el for el in c_el if el.tag.endswith("}v") or el.tag == "v"), None)
                        if v_el is not None and v_el.text:
                            val = v_el.text
                    cleaned = URL_RE.sub(" ", val).strip()
                    if cleaned:
                        sheet_has_data = True
                        segments.append(
                            TextSegment(
                                line=row_num,
                                location=f"{sheet_name}:{ref}",
                                text=cleaned,
                                is_table_cell=True,
                                raw_line=cleaned,
                            )
                        )
            if sheet_has_data:
                table_count += 1
    return DocContent(path=path, segments=segments, table_count=table_count)


def _decode_drawio_diagram(text: str) -> ET.Element | None:
    stripped = text.strip()
    if not stripped:
        return None
    try:
        raw = base64.b64decode(stripped)
        xml_str = unquote(zlib.decompress(raw, -15).decode("utf-8"))
        return ET.fromstring(xml_str)
    except Exception:
        return None


def read_drawio(path: Path) -> DocContent:
    tree = ET.parse(path)
    root = tree.getroot()
    graphs: list[ET.Element] = [root]
    for diag in root.iter("diagram"):
        if diag.text and diag.text.strip():
            decoded = _decode_drawio_diagram(diag.text)
            if decoded is not None:
                graphs.append(decoded)
    segments: list[TextSegment] = []
    seq = 0
    for g in graphs:
        for el in g.iter():
            val = el.attrib.get("value", "") or el.attrib.get("label", "")
            if not val.strip():
                continue
            plain = html.unescape(re.sub(r"<[^>]+>", " ", val))
            plain = URL_RE.sub(" ", re.sub(r"\s+", " ", plain)).strip()
            if plain:
                seq += 1
                cid = el.attrib.get("id", str(seq))
                segments.append(
                    TextSegment(
                        line=seq,
                        location=f"cell:{cid}",
                        text=plain,
                        raw_line=plain,
                    )
                )
    return DocContent(path=path, segments=segments, table_count=0)


def read_document(path: Path) -> DocContent:
    ext = path.suffix.lower()
    if ext in (".md", ".markdown", ".txt"):
        return read_markdown_or_text(path)
    if ext == ".tex":
        return read_latex(path)
    if ext == ".docx":
        return read_docx(path)
    if ext == ".xlsx":
        return read_xlsx(path)
    if ext == ".drawio":
        return read_drawio(path)
    return read_markdown_or_text(path)


# ---------------------------------------------------------------------------
# Frontend --mode ui-copy extractor (.vue / .js / .ts / .tsx / .jsx) + --diff
# ---------------------------------------------------------------------------

UI_TEMPLATE_ATTR_RE = re.compile(
    r"(?<![:\w-])(label|title|placeholder|empty-text|content|tooltip|confirm-button-text|cancel-button-text)\s*=\s*([\"'])(.*?)\2",
    re.DOTALL,
)
UI_BOUND_ATTR_RE = re.compile(
    r"(?:v-bind)?:(label|title|placeholder|empty-text|content|tooltip|confirm-button-text|cancel-button-text)\s*=\s*([\"'])(.*?)\2",
    re.DOTALL,
)
UI_SCRIPT_KEY_RE = re.compile(
    r"(?<![\w$])(?:label|title|placeholder|emptyText|message|tooltip|confirmButtonText|cancelButtonText)\s*:\s*"
)
UI_TOAST_CALL_RE = re.compile(
    r"(?:ElMessage|ElMessageBox|ElNotification|\$message|\$confirm|\$alert|\$notify|\$prompt|Modal\.(?:confirm|info|success|error|warning))(?:\.[A-Za-z]+)?\s*\("
)
UI_JSX_PROP_RE = re.compile(
    r"(?<![\w-])(label|title|placeholder|emptyText|content|tooltip|okText|cancelText|confirmButtonText|cancelButtonText)\s*=\s*(?:\"([^\"]*)\"|'([^']*)'|\{\s*(?:\"([^\"]*)\"|'([^']*)'|`([^`]*)`)\s*\})",
    re.DOTALL,
)
UI_SKIP_LITERAL_WORDS = frozenset(
    {
        "warning",
        "error",
        "info",
        "success",
        "primary",
        "danger",
        "default",
        "confirm",
        "cancel",
        "center",
        "left",
        "right",
        "top",
        "bottom",
        "top-right",
        "top-left",
        "bottom-right",
        "bottom-left",
    }
)


def _line_of_offset(text: str, offset: int, base_line: int = 1) -> int:
    return base_line + text.count("\n", 0, offset)


def _strip_js_comments(code: str) -> str:
    """Replace // and /* */ comments with spaces while preserving line numbers and strings."""
    out: list[str] = []
    i = 0
    n = len(code)
    while i < n:
        ch = code[i]
        if ch in ("'", '"', "`"):
            quote = ch
            out.append(ch)
            i += 1
            while i < n:
                c = code[i]
                out.append(c)
                if c == "\\" and i + 1 < n:
                    out.append(code[i + 1])
                    i += 2
                    continue
                if c == quote:
                    i += 1
                    break
                i += 1
            continue
        if ch == "/" and i + 1 < n and code[i + 1] == "/":
            i += 2
            while i < n and code[i] != "\n":
                out.append(" ")
                i += 1
            continue
        if ch == "/" and i + 1 < n and code[i + 1] == "*":
            out.append("  ")
            i += 2
            while i + 1 < n and not (code[i] == "*" and code[i + 1] == "/"):
                out.append("\n" if code[i] == "\n" else " ")
                i += 1
            if i + 1 < n:
                out.append("  ")
                i += 2
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def _read_js_string_at(code: str, pos: int) -> tuple[str | None, int]:
    """Read a JS single/double/template string literal starting at pos (stripping ${...})."""
    if pos >= len(code) or code[pos] not in ("'", '"', "`"):
        return None, pos
    quote = code[pos]
    i = pos + 1
    n = len(code)
    buf: list[str] = []
    while i < n:
        ch = code[i]
        if ch == "\\" and i + 1 < n:
            nxt = code[i + 1]
            if nxt in ("n", "r", "t"):
                buf.append(" ")
            else:
                buf.append(nxt)
            i += 2
            continue
        if quote == "`" and ch == "$" and i + 1 < n and code[i + 1] == "{":
            # Skip ${...} interpolation
            depth = 1
            i += 2
            while i < n and depth > 0:
                if code[i] == "{":
                    depth += 1
                elif code[i] == "}":
                    depth -= 1
                i += 1
            buf.append(" ")
            continue
        if ch == quote:
            return "".join(buf), i + 1
        buf.append(ch)
        i += 1
    return None, pos


def _clean_ui_text(raw: str) -> str:
    txt = html.unescape(raw)
    txt = re.sub(r"\s+", " ", txt).strip()
    # Skip pure punctuation/numbers/icons/routes
    if not txt or re.fullmatch(r"[\s\-/:|·×+*#.,()（）\[\]{}0-9]+", txt):
        return ""
    if txt.startswith(("el-icon-", "http://", "https://", "#")):
        return ""
    if txt.lower() in UI_SKIP_LITERAL_WORDS:
        return ""
    return txt


def _find_vue_outer_template(content: str) -> tuple[str, int] | None:
    m = re.search(r"<template(?:\s[^>]*)?>", content)
    if not m:
        return None
    start = m.end()
    base_line = _line_of_offset(content, start)
    depth = 1
    for tag in re.finditer(r"<(/?)template(?:\s[^>]*)?>", content[start:]):
        if tag.group(1) == "/":
            depth -= 1
            if depth == 0:
                return content[start : start + tag.start()], base_line
        else:
            depth += 1
    return content[start:], base_line


def _extract_script_ui_strings(code: str, base_line: int) -> list[tuple[int, str]]:
    clean = _strip_js_comments(code)
    results: list[tuple[int, str]] = []
    seen: set[tuple[int, str]] = set()

    def _add(offset: int, text: str) -> None:
        cleaned = _clean_ui_text(text)
        if not cleaned:
            return
        # Skip bare JS/route-like single lowercase tokens unless CJK or contains spaces/symbols
        if not CJK_RE.search(cleaned) and re.fullmatch(r"[a-z][a-z0-9_.-]*", cleaned):
            return
        ln = _line_of_offset(clean, offset, base_line)
        key = (ln, cleaned)
        if key not in seen:
            seen.add(key)
            results.append(key)

    # 1. Toast / confirm / alert calls
    for m in UI_TOAST_CALL_RE.finditer(clean):
        pos = m.end()
        depth = 1
        i = pos
        n = len(clean)
        while i < n and depth > 0:
            ch = clean[i]
            if ch == "(":
                depth += 1
                i += 1
            elif ch == ")":
                depth -= 1
                i += 1
            elif ch in ("'", '"', "`"):
                # Skip non-copy option keys like type: 'warning'
                before = clean[max(pos, i - 30) : i]
                if re.search(r"(?:type|customClass|icon|position|size|align)\s*:\s*$", before):
                    _, i = _read_js_string_at(clean, i)
                    continue
                lit, end_i = _read_js_string_at(clean, i)
                if lit is not None:
                    _add(i, lit)
                    i = end_i
                else:
                    i += 1
            else:
                i += 1

    # 2. UI object property keys (label/title/placeholder/emptyText/message/...)
    for m in UI_SCRIPT_KEY_RE.finditer(clean):
        pos = m.end()
        lit, _ = _read_js_string_at(clean, pos)
        if lit is not None:
            _add(pos, lit)

    return results


def _iter_tags(text: str, *, allow_braces: bool = False) -> list[tuple[int, int]]:
    """Find <...> tag spans without breaking on '>' inside quotes (or JSX braces)."""
    spans: list[tuple[int, int]] = []
    i = 0
    n = len(text)
    while i < n:
        if text[i] == "<" and i + 1 < n and (text[i + 1].isalpha() or text[i + 1] in ("/", "!")):
            # In JSX/TSX, skip TypeScript generics like Array<Item> or fn<T>(...)
            if allow_braces and i > 0 and (text[i - 1].isalnum() or text[i - 1] in ("_", "$")):
                i += 1
                continue
            start = i
            i += 1
            in_quote = ""
            brace_depth = 0
            while i < n:
                ch = text[i]
                if in_quote:
                    if ch == "\\" and i + 1 < n:
                        i += 2
                        continue
                    if ch == in_quote:
                        in_quote = ""
                else:
                    if ch in ('"', "'", "`"):
                        in_quote = ch
                    elif allow_braces and ch == "{":
                        brace_depth += 1
                    elif allow_braces and ch == "}" and brace_depth > 0:
                        brace_depth -= 1
                    elif ch == ">" and brace_depth == 0:
                        spans.append((start, i + 1))
                        i += 1
                        break
                i += 1
        else:
            i += 1
    return spans


def _extract_jsx_ui_strings(code: str, base_line: int) -> list[tuple[int, str]]:
    clean = _strip_js_comments(code)
    results: list[tuple[int, str]] = []
    seen: set[tuple[int, str]] = set()

    def _add(offset: int, text: str) -> None:
        cleaned = _clean_ui_text(text)
        if not cleaned:
            return
        ln = _line_of_offset(clean, offset, base_line)
        key = (ln, cleaned)
        if key not in seen:
            seen.add(key)
            results.append(key)

    tags = _iter_tags(clean, allow_braces=True)
    for idx, (t_start, t_end) in enumerate(tags):
        tag_text = clean[t_start:t_end]
        if not tag_text.startswith(("</", "<!")):
            for m in UI_JSX_PROP_RE.finditer(tag_text):
                raw_val = next((g for g in m.groups()[1:] if g is not None), "")
                if raw_val:
                    stripped = re.sub(r"\$\{[^}]*\}", " ", raw_val)
                    _add(t_start + m.start(), stripped)
            # Extract JSX text between this opening tag and the next tag if not self-closing
            if not tag_text.endswith("/>") and idx + 1 < len(tags):
                next_start = tags[idx + 1][0]
                if next_start > t_end:
                    body = clean[t_end:next_start]
                    no_expr = re.sub(r"\{[^{}]*\}", lambda x: "\n" * x.group(0).count("\n"), body)
                    cur_off = t_end
                    for part in no_expr.split("\n"):
                        cand = _clean_ui_text(part)
                        if (
                            cand
                            and not any(op in cand for op in ("=>", "&&", "||", "===", "!==", ";", "return ", "const ", "let "))
                            and (CJK_RE.search(cand) or re.fullmatch(r"[A-Za-z0-9 _.,!?/:()\-]{2,}", cand))
                        ):
                            _add(cur_off, cand)
                        cur_off += len(part) + 1

    return results


def _extract_vue_template_ui_strings(tpl: str, base_line: int) -> list[tuple[int, str]]:
    # Mask HTML comments preserving newlines
    no_comments = re.sub(
        r"<!--.*?-->",
        lambda m: "\n" * m.group(0).count("\n"),
        tpl,
        flags=re.DOTALL,
    )
    results: list[tuple[int, str]] = []
    seen: set[tuple[int, str]] = set()

    def _add(offset: int, text: str) -> None:
        cleaned = _clean_ui_text(text)
        if not cleaned:
            return
        ln = _line_of_offset(no_comments, offset, base_line)
        key = (ln, cleaned)
        if key not in seen:
            seen.add(key)
            results.append(key)

    # Scan tags (quote-aware so `v-if="a > 0"` never splits a tag!) and text between tags
    pos = 0
    for tag_start, tag_end in _iter_tags(no_comments, allow_braces=False):
        if tag_start > pos:
            text_chunk = no_comments[pos:tag_start]
            no_mustache = re.sub(
                r"\{\{.*?\}\}",
                lambda m: "\n" * m.group(0).count("\n"),
                text_chunk,
                flags=re.DOTALL,
            )
            cur_off = pos
            for line_part in no_mustache.split("\n"):
                _add(cur_off, line_part)
                cur_off += len(line_part) + 1

        tag_text = no_comments[tag_start:tag_end]
        if not tag_text.startswith(("</", "<!")):
            for am in UI_TEMPLATE_ATTR_RE.finditer(tag_text):
                _add(tag_start + am.start(3), am.group(3))
            for bm in UI_BOUND_ATTR_RE.finditer(tag_text):
                expr = bm.group(3)
                idx = 0
                while idx < len(expr):
                    if expr[idx] in ("'", '"', "`"):
                        lit, end_idx = _read_js_string_at(expr, idx)
                        if lit is not None and CJK_RE.search(lit):
                            _add(tag_start + bm.start(3) + idx, lit)
                            idx = end_idx
                            continue
                    idx += 1
        pos = tag_end

    return results


def extract_ui_copy(path: Path, changed_lines: set[int] | None = None) -> DocContent:
    raw = path.read_text(encoding="utf-8").lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    ext = path.suffix.lower()
    items: list[tuple[int, str]] = []
    if ext == ".vue":
        tpl = _find_vue_outer_template(raw)
        if tpl is not None:
            items.extend(_extract_vue_template_ui_strings(tpl[0], tpl[1]))
        for sm in re.finditer(r"<script(?:\s[^>]*)?>(.*?)</script>", raw, re.DOTALL):
            s_base = _line_of_offset(raw, sm.start(1))
            items.extend(_extract_script_ui_strings(sm.group(1), s_base))
    else:
        items.extend(_extract_script_ui_strings(raw, 1))
        if ext in (".tsx", ".jsx"):
            items.extend(_extract_jsx_ui_strings(raw, 1))

    # Deduplicate and filter by changed_lines when --diff is active
    items.sort(key=lambda x: x[0])
    segments: list[TextSegment] = []
    seen: set[tuple[int, str]] = set()
    for ln, txt in items:
        if changed_lines is not None and ln not in changed_lines:
            continue
        if (ln, txt) in seen:
            continue
        seen.add((ln, txt))
        segments.append(TextSegment(line=ln, location=f"L{ln}", text=txt, raw_line=txt))
    return DocContent(path=path, segments=segments, table_count=0)


def _git_root(start: Path) -> Path | None:
    try:
        proc = subprocess.run(
            ["git", "rev-parse", "--show-toplevel"],
            cwd=str(start if start.is_dir() else start.parent),
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            check=False,
        )
    except OSError:
        return None
    if proc.returncode != 0 or not proc.stdout.strip():
        return None
    return Path(proc.stdout.strip()).resolve()


def _parse_unified_diff_lines(diff_text: str, repo_root: Path) -> dict[Path, set[int]]:
    changed: dict[Path, set[int]] = {}
    cur_file: Path | None = None
    for line in diff_text.splitlines():
        if line.startswith("+++ b/"):
            cur_file = (repo_root / line[6:]).resolve()
            changed.setdefault(cur_file, set())
        elif line.startswith("+++ /dev/null"):
            cur_file = None
        elif line.startswith("@@ ") and cur_file is not None:
            m = re.search(r"\+(\d+)(?:,(\d+))?", line)
            if m:
                start = int(m.group(1))
                count = int(m.group(2)) if m.group(2) is not None else 1
                if count > 0:
                    changed[cur_file].update(range(start, start + count))
    return changed


def collect_git_diff_lines(targets: list[Path]) -> tuple[list[Path], dict[Path, set[int]]]:
    anchor = targets[0].resolve() if targets else Path.cwd().resolve()
    root = _git_root(anchor)
    if root is None:
        return targets, {}
    rel_args = [str(t.resolve()) for t in targets]
    # Try diff against HEAD (covers staged + unstaged); fall back to --cached if no HEAD yet.
    cmd = ["git", "-c", "core.quotepath=false", "diff", "-U0", "HEAD", "--"] + rel_args
    proc = subprocess.run(cmd, cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, check=False)
    if proc.returncode != 0:
        cmd = ["git", "-c", "core.quotepath=false", "diff", "--cached", "-U0", "--"] + rel_args
        proc = subprocess.run(
            cmd, cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, check=False
        )
    changed = _parse_unified_diff_lines(proc.stdout, root)

    # Also include untracked frontend files (all lines count as added)
    ut_cmd = ["git", "-c", "core.quotepath=false", "ls-files", "--others", "--exclude-standard", "--"] + rel_args
    ut_proc = subprocess.run(
        ut_cmd, cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, check=False
    )
    if ut_proc.returncode == 0:
        for rel in ut_proc.stdout.splitlines():
            p = (root / rel.strip()).resolve()
            if p.is_file() and p.suffix.lower() in UI_EXTS:
                line_count = len(p.read_text(encoding="utf-8").splitlines())
                changed[p] = set(range(1, line_count + 1))

    if targets:
        resolved_targets = [t.resolve() for t in targets]
        return resolved_targets, changed
    discovered = sorted(p for p, lines in changed.items() if lines and p.suffix.lower() in UI_EXTS and p.is_file())
    return discovered, changed


# ---------------------------------------------------------------------------
# Fact-sheet parser (Stage 1 -> Stage 3 fidelity baseline)
# ---------------------------------------------------------------------------

def _normalize_number(num: str) -> str:
    return num.replace(",", "").replace("{,}", "").strip()


def _extract_item_anchors(text: str) -> list[str]:
    # Support explicit anchors: （锚点：A、B） or [关键词: A, B]
    em = re.search(r"[（(\[]\s*(?:锚点|关键词)\s*[：:]\s*([^）)\]]+)[）)\]]", text)
    if em:
        return [tok.strip() for tok in re.split(r"[、,，;；\s]+", em.group(1)) if tok.strip()]

    anchors: list[str] = []
    # Keep concrete numbers inside the item
    for nm in NUMBER_TOKEN_RE.finditer(text):
        anchors.append(_normalize_number(nm.group(1)))
    # Extract CJK content bigrams from segments after removing stopwords
    cjk_runs = re.findall(r"[\u4e00-\u9fff]{2,}", text)
    for run in cjk_runs:
        cleaned = run
        for sw in FACT_STOPWORDS:
            cleaned = cleaned.replace(sw, " ")
        for piece in cleaned.split():
            if len(piece) < 2:
                continue
            for i in range(len(piece) - 1):
                bg = piece[i : i + 2]
                if bg not in anchors:
                    anchors.append(bg)
    return anchors


def parse_fact_sheet(path: Path) -> FactSheet:
    raw = path.read_text(encoding="utf-8").lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = raw.split("\n")
    fs = FactSheet(path=path)

    in_frontmatter = False
    in_required_section = False
    in_terms_section = False
    in_num_list = False
    body_lines: list[str] = []
    auto_idx = 0

    for idx, line in enumerate(lines, start=1):
        stripped = line.strip()
        if idx == 1 and stripped == "---":
            in_frontmatter = True
            continue
        if in_frontmatter:
            if stripped in ("---", "..."):
                in_frontmatter = False
                in_num_list = False
                continue
        if in_num_list:
            if re.match(r"^\s*-\s+", line):
                val = re.sub(r"^\s*-\s+", "", line).strip().strip("\"'")
                if val:
                    fs.must_keep_numbers.append(val)
                continue
            if stripped and not stripped.startswith("#"):
                in_num_list = False

        # Metadata lines (allowed in frontmatter or body)
        tm = re.match(r"^\s*(?:-\s*)?required_tables\s*:\s*(\d+)\s*$", line)
        if tm:
            fs.required_tables = int(tm.group(1))
            continue
        rm = re.match(r"^\s*(?:-\s*)?min_cjk_ratio\s*:\s*([0-9.]+)\s*$", line)
        if rm:
            fs.min_cjk_ratio = float(rm.group(1))
            fs.explicit_min_cjk_ratio = True
            continue
        nm_inline = re.match(r"^\s*(?:-\s*)?must_keep_numbers\s*:\s*\[([^\]]*)\]\s*$", line)
        if nm_inline:
            for tok in nm_inline.group(1).split(","):
                t = tok.strip().strip("\"'")
                if t:
                    fs.must_keep_numbers.append(t)
            continue
        if re.match(r"^\s*(?:-\s*)?must_keep_numbers\s*:\s*$", line):
            in_num_list = True
            continue

        if in_frontmatter:
            continue

        # Headings
        hm = re.match(r"^\s*#{1,3}\s+(.*)$", line)
        if hm:
            heading = hm.group(1).strip()
            in_required_section = "必含条目" in heading
            in_terms_section = ("术语转写" in heading) or ("术语映射" in heading)
            continue

        body_lines.append(line)

        if in_required_section:
            im = re.match(r"^\s*(?:[-*+]|\d+[.)])\s*(?:\[[ xX]\]\s*)?\[(F\d+)\]\s*(.+)$", line)
            if im:
                item_id, item_text = im.group(1), im.group(2).strip()
                fs.items.append(FactItem(item_id=item_id, text=item_text, anchors=_extract_item_anchors(item_text)))
            else:
                bm = re.match(r"^\s*(?:[-*+]|\d+[.)])\s+(.+)$", line)
                if bm:
                    auto_idx += 1
                    item_text = bm.group(1).strip()
                    fs.items.append(
                        FactItem(item_id=f"F{auto_idx:02d}", text=item_text, anchors=_extract_item_anchors(item_text))
                    )
        elif in_terms_section and "|" in line and not MD_TABLE_SEP_RE.match(line):
            cols = [c.strip().strip("`") for c in line.strip().strip("|").split("|")]
            if len(cols) >= 2 and cols[0] and cols[1] and cols[0] not in ("工程原词", "工程/源码原词", "原词"):
                fs.term_pairs.append((cols[0], cols[1]))

    body_text = "\n".join(body_lines)
    fs.fact_cjk_count = len(CJK_RE.findall(body_text))
    for num in fs.must_keep_numbers:
        norm = _normalize_number(num)
        fs.known_numbers.add(norm)
        if norm.endswith("%"):
            fs.known_numbers.add(norm[:-1])
    for m in NUMBER_TOKEN_RE.finditer(raw):
        norm = _normalize_number(m.group(1))
        fs.known_numbers.add(norm)
        if norm.endswith("%"):
            fs.known_numbers.add(norm[:-1])
    return fs


# ---------------------------------------------------------------------------
# Rule compilation & linting engine (E1-E6, W1-W7)
# ---------------------------------------------------------------------------

def _compile_rule_key(key: str) -> re.Pattern[str]:
    if key.startswith("re:"):
        return re.compile(key[3:])
    if re.fullmatch(r"[A-Za-z0-9_.-]+", key):
        return re.compile(r"(?<![A-Za-z0-9_])" + re.escape(key) + r"(?![A-Za-z0-9_])")
    return re.compile(re.escape(key))


def _protected_spans(text: str, protected_terms: list[str]) -> list[tuple[int, int]]:
    spans: list[tuple[int, int]] = []
    for term in protected_terms:
        if not term:
            continue
        start = 0
        while True:
            idx = text.find(term, start)
            if idx == -1:
                break
            spans.append((idx, idx + len(term)))
            start = idx + len(term)
    return spans


def _overlaps_protected(start: int, end: int, spans: list[tuple[int, int]]) -> bool:
    for ps, pe in spans:
        if start < pe and end > ps:
            return True
    return False


def _is_acronym_defined_here(text: str, token: str, match_start: int, match_end: int, is_table: bool) -> bool:
    esc = re.escape(token)
    # 1. 中文（ACRONYM） or 中文（简称 ACRONYM）
    before = text[:match_end]
    if re.search(rf"[\u4e00-\u9fff]{{2,25}}\s*[（(]\s*(?:简称\s*)?{esc}(?:\s*[，,、][^）)]*)?$", before):
        return True
    # 2. ACRONYM（中文...）
    after = text[match_start:]
    if re.match(rf"{esc}\s*[（(]\s*[\u4e00-\u9fff]{{2,}}", after):
        return True
    # 3. Item definition at line start: ACRONYM：中文...
    if re.match(rf"^\s*(?:[-*+•]\s*)?{esc}\s*[：:]\s*[\u4e00-\u9fff]{{2,}}", text):
        return True
    # 4. Table definition row: | ACRONYM | 中文...
    if is_table or "|" in text:
        if re.match(rf"^\s*\|?\s*{esc}\s*\|\s*[\u4e00-\u9fff]", text):
            return True
    return False


def _snippet(text: str, limit: int = 80) -> str:
    s = re.sub(r"\s+", " ", text).strip()
    return s if len(s) <= limit else s[: limit - 1] + "…"


def _strip_ordinal_prefixes_for_w5(text: str, is_heading: bool) -> str:
    if is_heading:
        return ""
    # Remove leading list ordinals ("1. ", "2、", "(3)") and cross-refs ("表1", "图2", "第3章")
    s = re.sub(r"^\s*(?:[（(]?\d+[)）]?|\d+(?:\.\d+)*)\s*[.、:：)\s]", " ", text)
    s = re.sub(r"(?:表|图|附件|附录|第)\s*\d+(?:\.\d+)*\s*[章节条款步项页行个]?", " ", s)
    return s


def _number_present_in_text(num: str, full_text: str) -> bool:
    norm = _normalize_number(num)
    if not norm:
        return True
    normalized_text = full_text.replace(",", "").replace("{,}", "")
    pattern = r"(?<![0-9.])" + re.escape(norm) + r"(?![0-9])"
    return re.search(pattern, normalized_text) is not None


def lint_document(
    doc: DocContent,
    rules: dict[str, Any],
    *,
    profile: str = "business",
    mode: str = "doc",
    fact_sheet: FactSheet | None = None,
) -> tuple[list[Finding], FidelityResult | None, dict[str, tuple[str, int, str]]]:
    """Run deterministic checks and return (findings, fidelity, translation_ledger)."""
    findings: list[Finding] = []
    is_ui = mode == "ui-copy"
    effective_profile = "ui-copy" if is_ui else profile

    # Active whitelist (tech-peer inherits business whitelist)
    whitelist: set[str] = set(rules.get("whitelist_business", []))
    if effective_profile == "tech-peer":
        whitelist.update(rules.get("whitelist_tech_peer", []))
    protected_terms: list[str] = list(rules.get("protected_terms", []))

    # Active E3 forbidden map
    forbidden_map: dict[str, str] = {}
    forbidden_map.update(rules.get("forbidden_common", {}))
    if effective_profile in ("business", "ui-copy"):
        forbidden_map.update(rules.get("forbidden_business", {}))
    if effective_profile == "ui-copy":
        forbidden_map.update(rules.get("forbidden_ui", {}))
    forbidden_map.update(rules.get("forbid_casual_variants", {}))
    compiled_e3 = [(k, _compile_rule_key(k), v) for k, v in forbidden_map.items()]

    # Active E4 agent-log & placeholder patterns
    compiled_e4 = [(p, _compile_rule_key(p)) for p in rules.get("agent_log_patterns", [])]
    forbid_corner = bool(rules.get("forbid_corner_quotes", True))

    defined_acronyms: set[str] = set()
    e2_reported: dict[str, Finding] = {}
    e2_counts: dict[str, int] = {}
    e3_hits: dict[str, tuple[str, int, str]] = {}
    w5_new_numbers: list[tuple[int, str]] = []

    # Track E3-matched tokens per segment to avoid noisy duplicate E2 on the exact same token
    for seg_idx, seg in enumerate(doc.segments):
        text = seg.text
        prot_spans = _protected_spans(text, protected_terms)
        e3_matched_tokens: set[str] = set()

        # --- E3: Glossary forbidden + casual variants ---
        for raw_key, pat, repl in compiled_e3:
            for m in pat.finditer(text):
                if _overlaps_protected(m.start(), m.end(), prot_spans):
                    continue
                tok = m.group(0)
                e3_matched_tokens.add(tok)
                label = raw_key[3:] if raw_key.startswith("re:") else raw_key
                prev = e3_hits.get(label)
                e3_hits[label] = (repl, (prev[1] + 1) if prev else 1, "glossary.yaml（待替换）")
                findings.append(
                    Finding(
                        severity="ERROR",
                        rule="E3",
                        line=seg.line,
                        location=seg.location,
                        token=tok,
                        message=f"禁用词/黑话“{tok}”",
                        snippet=_snippet(text),
                        suggestion=repl,
                    )
                )

        # --- E1: Raw code / DB / path / KV / pipe enum identifiers ---
        e1_seen_on_line: set[str] = set()

        def _add_e1(tok: str, kind: str) -> None:
            if tok in e1_seen_on_line or tok in whitelist or tok in e3_matched_tokens:
                return
            e1_seen_on_line.add(tok)
            findings.append(
                Finding(
                    severity="ERROR",
                    rule="E1",
                    line=seg.line,
                    location=seg.location,
                    token=tok,
                    message=f"疑似代码/库表/路径标识（{kind}）“{tok}”",
                    snippet=_snippet(text),
                    suggestion="改为中文业务名称",
                )
            )

        for m in E1_PATH_RE.finditer(text):
            _add_e1(m.group(1), "路径")
        for m in E1_FILE_EXT_RE.finditer(text):
            _add_e1(m.group(1), "源码文件")
        for m in E1_KV_RE.finditer(text):
            _add_e1(m.group(1), "键值参数")
        for m in E1_PIPE_ENUM_RE.finditer(text):
            _add_e1(m.group(1), "枚举值")
        for m in E1_SNAKE_RE.finditer(text):
            if not _overlaps_protected(m.start(1), m.end(1), prot_spans):
                _add_e1(m.group(1), "下划线标识")
        for m in E1_CAMEL_RE.finditer(text):
            tok = m.group(1)
            if tok not in BENIGN_CAMEL and not _overlaps_protected(m.start(1), m.end(1), prot_spans):
                _add_e1(tok, "驼峰标识")
        for m in E1_UPPER_CAMEL_RE.finditer(text):
            tok = m.group(1)
            if tok not in BENIGN_CAMEL and not _overlaps_protected(m.start(1), m.end(1), prot_spans):
                _add_e1(tok, "类名标识")

        # --- E2: Unexplained non-whitelist acronyms & R#/P# shorthands ---
        # Also allow definition in two adjacent cells of a docx/xlsx table row (cell0 == token, cell1 starts with CJK)
        next_seg = doc.segments[seg_idx + 1] if seg_idx + 1 < len(doc.segments) else None
        for m in E2_TOKEN_RE.finditer(text):
            tok = m.group(1)
            if tok in whitelist or tok in ROMAN_NUMERALS or tok in e3_matched_tokens:
                continue
            if tok in defined_acronyms:
                continue
            defined_here = _is_acronym_defined_here(text, tok, m.start(1), m.end(1), seg.is_table_cell)
            if (
                not defined_here
                and seg.is_table_cell
                and text.strip() == tok
                and next_seg is not None
                and next_seg.is_table_cell
                and next_seg.line == seg.line
                and bool(re.match(r"^[\u4e00-\u9fff]", next_seg.text))
            ):
                defined_here = True
            if defined_here:
                defined_acronyms.add(tok)
                continue
            e2_counts[tok] = e2_counts.get(tok, 0) + 1
            if tok not in e2_reported:
                f = Finding(
                    severity="ERROR",
                    rule="E2",
                    line=seg.line,
                    location=seg.location,
                    token=tok,
                    message=f"未说明的缩写/代号“{tok}”",
                    snippet=_snippet(text),
                    suggestion=f"首次出现附中文说明，如“中文全称（{tok}）”",
                )
                e2_reported[tok] = f
                findings.append(f)

        # --- E4: Agent self-narration, execution logs & placeholders ---
        for _, pat in compiled_e4:
            for m in pat.finditer(text):
                if _overlaps_protected(m.start(), m.end(), prot_spans):
                    continue
                tok = m.group(0).strip()
                findings.append(
                    Finding(
                        severity="ERROR",
                        rule="E4",
                        line=seg.line,
                        location=seg.location,
                        token=tok,
                        message=f"疑似 AI/Agent 自述、过程日志或未清理占位“{tok}”",
                        snippet=_snippet(text),
                        suggestion="删除 AI/开发过程自述并补齐正式正文",
                    )
                )

        # --- E5: AI corner quotes 「」 ---
        if forbid_corner and ("「" in text or "」" in text):
            findings.append(
                Finding(
                    severity="ERROR",
                    rule="E5",
                    line=seg.line,
                    location=seg.location,
                    token="「」",
                    message="包含直角引号「」",
                    snippet=_snippet(text),
                    suggestion="改用中文双引号“”",
                )
            )

        # --- W1: Overlong sentence (>75 CJK) / clause (>35 CJK) [skipped in ui-copy] ---
        if not is_ui and not seg.is_heading:
            units = [u.strip() for u in text.split("|") if u.strip()] if seg.is_table_cell else [text]
            w1_flagged = False
            for unit in units:
                if w1_flagged:
                    break
                sentences = [s for s in re.split(r"[。！？!?]+", unit) if s.strip()]
                for sent in sentences:
                    sent_cjk = len(CJK_RE.findall(sent))
                    if sent_cjk > 75:
                        findings.append(
                            Finding(
                                severity="WARNING",
                                rule="W1",
                                line=seg.line,
                                location=seg.location,
                                token=f"{sent_cjk}字长句",
                                message=f"单句过长（{sent_cjk} 字 > 75 字）",
                                snippet=_snippet(sent),
                                suggestion="拆分为两句短句",
                            )
                        )
                        w1_flagged = True
                        break
                if not w1_flagged:
                    for clause in re.split(r"[，；、。！？!?]+", unit):
                        cl_cjk = len(CJK_RE.findall(clause))
                        if cl_cjk > 35:
                            findings.append(
                                Finding(
                                    severity="WARNING",
                                    rule="W1",
                                    line=seg.line,
                                    location=seg.location,
                                    token=f"{cl_cjk}字分句",
                                    message=f"单分句过长（{cl_cjk} 字 > 35 字）",
                                    snippet=_snippet(clause),
                                    suggestion="补标点或拆分定语",
                                )
                            )
                            w1_flagged = True
                            break

        # --- W2: Light-verb nominalization ---
        for m in W2_NOMINAL_RE.finditer(text):
            findings.append(
                Finding(
                    severity="WARNING",
                    rule="W2",
                    line=seg.line,
                    location=seg.location,
                    token=m.group(0),
                    message=f"轻动词名词化“{m.group(0)}”",
                    snippet=_snippet(text),
                    suggestion="改为直接动词表述",
                )
            )

        # --- W3: Deep 的 modifier stacks (>=3 的 in one clause) ---
        w3_units = [u.strip() for u in text.split("|") if u.strip()] if seg.is_table_cell else [text]
        w3_flagged = False
        for unit in w3_units:
            if w3_flagged:
                break
            for clause in re.split(r"[，,；;。！？!?]+", unit):
                de_cnt = clause.count("的")
                if de_cnt >= 3:
                    findings.append(
                        Finding(
                            severity="WARNING",
                            rule="W3",
                            line=seg.line,
                            location=seg.location,
                            token=f"{de_cnt}个“的”",
                            message=f"同一分句连用 {de_cnt} 个“的”",
                            snippet=_snippet(clause),
                            suggestion="拆短修饰语或改主动句",
                        )
                    )
                    w3_flagged = True
                    break

        # --- W4: Passive / translation-ese / strawman tics ---
        for pat, hint in W4_PATTERNS:
            m = pat.search(text)
            if m:
                findings.append(
                    Finding(
                        severity="WARNING",
                        rule="W4",
                        line=seg.line,
                        location=seg.location,
                        token=m.group(0),
                        message=f"翻译腔/模型套话“{m.group(0)}”",
                        snippet=_snippet(text),
                        suggestion=hint,
                    )
                )

        # --- W5: Unverified new numbers absent from fact_sheet [doc mode only] ---
        if fact_sheet is not None and not is_ui:
            scan_txt = _strip_ordinal_prefixes_for_w5(text, seg.is_heading)
            for m in NUMBER_TOKEN_RE.finditer(scan_txt):
                raw_num = m.group(1)
                norm = _normalize_number(raw_num)
                base_norm = norm[:-1] if norm.endswith("%") else norm
                if norm not in fact_sheet.known_numbers and base_norm not in fact_sheet.known_numbers:
                    w5_new_numbers.append((seg.line, raw_num))
                    findings.append(
                        Finding(
                            severity="WARNING",
                            rule="W5",
                            line=seg.line,
                            location=seg.location,
                            token=raw_num,
                            message=f"fact_sheet 未记载的新增数字“{raw_num}”",
                            snippet=_snippet(text),
                            suggestion="核验数据来源或补充到 fact_sheet.md",
                        )
                    )

        # --- W6: Ambiguous 以上/以下 without 含/不含 [skipped in ui-copy] ---
        if not is_ui:
            for m in W6_THRESHOLD_RE.finditer(text):
                win_start = max(0, m.start() - 8)
                win_end = min(len(text), m.end() + 8)
                window = text[win_start:win_end]
                if "含" not in window:
                    findings.append(
                        Finding(
                            severity="WARNING",
                            rule="W6",
                            line=seg.line,
                            location=seg.location,
                            token=m.group(0),
                            message=f"边界词“{m.group(0)}”未写明“含”或“不含”",
                            snippet=_snippet(text),
                            suggestion="补写“（含）”或“（不含）”",
                        )
                    )

        # --- W7: Defensive disclaimers, CYA caveats & throat-clearing ---
        w7_spans: list[tuple[int, int]] = []
        for pat, hint in W7_PATTERNS:
            for m in pat.finditer(text):
                if _overlaps_protected(m.start(), m.end(), prot_spans) or _overlaps_protected(m.start(), m.end(), w7_spans):
                    continue
                w7_spans.append((m.start(), m.end()))
                findings.append(
                    Finding(
                        severity="WARNING",
                        rule="W7",
                        line=seg.line,
                        location=seg.location,
                        token=m.group(0),
                        message=f"防御性免责/铺垫套话“{m.group(0)}”",
                        snippet=_snippet(text),
                        suggestion=hint,
                    )
                )

    # Annotate repeated E2 counts on first occurrence
    for tok, cnt in e2_counts.items():
        if cnt > 1:
            e2_reported[tok].message += f"（全文出现 {cnt} 处）"

    # --- E6: Fact-sheet fidelity checks ---
    fidelity: FidelityResult | None = None
    full_text = "\n".join(s.text for s in doc.segments)
    if fact_sheet is not None and not is_ui:
        fidelity = FidelityResult(
            required_items_total=len(fact_sheet.items),
            required_tables=fact_sheet.required_tables,
            draft_tables=doc.table_count,
            must_keep_total=len(fact_sheet.must_keep_numbers),
            new_numbers=w5_new_numbers,
            fact_cjk=fact_sheet.fact_cjk_count,
            draft_cjk=doc.full_cjk_count,
        )
        # (i) Table count invariant
        if fact_sheet.required_tables > 0 and doc.table_count < fact_sheet.required_tables:
            findings.append(
                Finding(
                    severity="ERROR",
                    rule="E6",
                    line=0,
                    location="DOC",
                    token=f"tables={doc.table_count}/{fact_sheet.required_tables}",
                    message=f"数据表数量不足：草稿仅 {doc.table_count} 张，要求至少 {fact_sheet.required_tables} 张",
                    snippet=f"fact_sheet: required_tables={fact_sheet.required_tables}",
                    suggestion="补齐被省略或合并的业务数据表",
                )
            )
        # (ii) Required items coverage
        covered = 0
        for item in fact_sheet.items:
            if not item.anchors:
                covered += 1
                continue
            matched = sum(
                1
                for anc in item.anchors
                if (_number_present_in_text(anc, full_text) if re.fullmatch(r"[0-9.%]+", anc) else anc in full_text)
            )
            ratio = matched / len(item.anchors)
            min_hits = 1 if len(item.anchors) <= 3 else 2
            if ratio >= 0.35 and matched >= min_hits:
                covered += 1
            else:
                fidelity.missing_items.append(item.item_id)
                findings.append(
                    Finding(
                        severity="ERROR",
                        rule="E6",
                        line=0,
                        location="DOC",
                        token=item.item_id,
                        message=f"必含条目 [{item.item_id}] 疑似缺失或过度压缩（锚点命中 {matched}/{len(item.anchors)}）",
                        snippet=_snippet(item.text),
                        suggestion="补写该条目的完整业务规则与结果",
                    )
                )
        fidelity.required_items_covered = covered

        # (iii) must_keep_numbers preservation
        preserved = 0
        for num in fact_sheet.must_keep_numbers:
            if _number_present_in_text(num, full_text):
                preserved += 1
            else:
                fidelity.missing_numbers.append(num)
                findings.append(
                    Finding(
                        severity="ERROR",
                        rule="E6",
                        line=0,
                        location="DOC",
                        token=num,
                        message=f"关键数字“{num}”在草稿中缺失",
                        snippet=f"must_keep_numbers: {num}",
                        suggestion="核对并恢复该关键数值",
                    )
                )
        fidelity.must_keep_preserved = preserved

        # (iv) CJK length floor
        if fact_sheet.fact_cjk_count >= 40 or fact_sheet.explicit_min_cjk_ratio:
            floor = int(fact_sheet.fact_cjk_count * fact_sheet.min_cjk_ratio)
            if floor > 0 and doc.full_cjk_count < floor:
                findings.append(
                    Finding(
                        severity="ERROR",
                        rule="E6",
                        line=0,
                        location="DOC",
                        token=f"cjk={doc.full_cjk_count}/{floor}",
                        message=f"篇幅缩水：草稿正文仅 {doc.full_cjk_count} 汉字，低于保真下限 {floor} 字（fact_sheet {fact_sheet.fact_cjk_count} × {fact_sheet.min_cjk_ratio:.0%}）",
                        snippet=f"draft_cjk={doc.full_cjk_count}, fact_cjk={fact_sheet.fact_cjk_count}",
                        suggestion="恢复被折叠的规则细节与说明",
                    )
                )

    # Populate deterministic terminology ledger (glossary replacements present in draft + E3 hits + fact_sheet pairs)
    ledger: dict[str, tuple[str, int, str]] = dict(e3_hits)
    if fact_sheet is not None:
        for src, dst in fact_sheet.term_pairs:
            cnt = full_text.count(dst) if dst else 0
            if cnt > 0 and src not in ledger:
                ledger[src] = (dst, cnt, "fact_sheet/glossary")
    for raw_key, repl in forbidden_map.items():
        if raw_key.startswith("re:") or raw_key in ledger:
            continue
        # Only match short concrete replacement terms (skip instructional guidance sentences)
        cand_repl = re.split(r"[（(/／]", repl)[0].strip()
        if 2 <= len(cand_repl) <= 12 and not cand_repl.startswith(("请", "写明", "改为", "删除", "去掉", "列出")):
            cnt = full_text.count(cand_repl)
            if cnt > 0:
                ledger[raw_key] = (cand_repl, cnt, "glossary.yaml")

    findings.sort(key=lambda f: (0 if f.severity == "ERROR" else 1, f.line, f.rule))
    return findings, fidelity, ledger


# ---------------------------------------------------------------------------
# Outputs: Review Packet (<=60 lines), UI-Copy Markdown Report, Terminal Summary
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
            seg_snip = _snippet(seg.text)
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


def format_terminal_report(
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
            print(format_terminal_report(doc, active_profile, overlays, findings))

    if args.json:
        print(json.dumps(json_results, ensure_ascii=False, indent=2))
    elif args.mode == "ui-copy" and args.report:
        print(render_ui_copy_report(docs_and_findings, rules.get("protected_terms", [])))

    return 1 if total_errors > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
