"""Fact-sheet parser and deterministic rule engine (E1-E6, W1-W7)."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Any

from _plain_doc import (
    CJK_RE,
    DocContent,
    FactItem,
    FactSheet,
    FidelityResult,
    Finding,
    MD_TABLE_SEP_RE,
    TextSegment,
    read_normalized_text,
    snippet,
)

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
_E1_SPECS = (
    (E1_PATH_RE, "路径", False, False),
    (E1_FILE_EXT_RE, "源码文件", False, False),
    (E1_KV_RE, "键值参数", False, False),
    (E1_PIPE_ENUM_RE, "枚举值", False, False),
    (E1_SNAKE_RE, "下划线标识", True, False),
    (E1_CAMEL_RE, "驼峰标识", True, True),
    (E1_UPPER_CAMEL_RE, "类名标识", True, True),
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
    for run in re.findall(r"[\u4e00-\u9fff]{2,}", text):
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
    raw = read_normalized_text(path)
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
        if in_frontmatter and stripped in ("---", "..."):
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

    fs.fact_cjk_count = len(CJK_RE.findall("\n".join(body_lines)))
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
    return any(start < pe and end > ps for ps, pe in spans)


def _is_acronym_defined_here(text: str, token: str, match_start: int, match_end: int, is_table: bool) -> bool:
    esc = re.escape(token)
    # 1. 中文（ACRONYM） or 中文（简称 ACRONYM）
    if re.search(rf"[\u4e00-\u9fff]{{2,25}}\s*[（(]\s*(?:简称\s*)?{esc}(?:\s*[，,、][^）)]*)?$", text[:match_end]):
        return True
    # 2. ACRONYM（中文...）
    if re.match(rf"{esc}\s*[（(]\s*[\u4e00-\u9fff]{{2,}}", text[match_start:]):
        return True
    # 3. Item definition at line start: ACRONYM：中文...
    if re.match(rf"^\s*(?:[-*+•]\s*)?{esc}\s*[：:]\s*[\u4e00-\u9fff]{{2,}}", text):
        return True
    # 4. Table definition row: | ACRONYM | 中文...
    if (is_table or "|" in text) and re.match(rf"^\s*\|?\s*{esc}\s*\|\s*[\u4e00-\u9fff]", text):
        return True
    return False


def _strip_ordinal_prefixes_for_w5(text: str, is_heading: bool) -> str:
    if is_heading:
        return ""
    # Remove leading list ordinals ("1. ", "2、", "(3)") and cross-refs ("表1", "图2", "第3章")
    s = re.sub(r"^\s*(?:[（(]?\d+[)）]?|\d+(?:\.\d+)*)\s*[.、:：)\s]", " ", text)
    return re.sub(r"(?:表|图|附件|附录|第)\s*\d+(?:\.\d+)*\s*[章节条款步项页行个]?", " ", s)


def _number_present_in_text(num: str, full_text: str) -> bool:
    norm = _normalize_number(num)
    if not norm:
        return True
    normalized_text = full_text.replace(",", "").replace("{,}", "")
    return re.search(r"(?<![0-9.])" + re.escape(norm) + r"(?![0-9])", normalized_text) is not None


def _emit(
    findings: list[Finding],
    severity: str,
    rule: str,
    line: int,
    location: str,
    token: str,
    message: str,
    snip: str,
    suggestion: str = "",
) -> Finding:
    f = Finding(
        severity=severity,
        rule=rule,
        line=line,
        location=location,
        token=token,
        message=message,
        snippet=snip,
        suggestion=suggestion,
    )
    findings.append(f)
    return f


@dataclass
class _LintState:
    is_ui: bool
    whitelist: set[str]
    protected_terms: list[str]
    compiled_e3: list[tuple[str, re.Pattern[str], str]]
    compiled_e4: list[tuple[str, re.Pattern[str]]]
    forbid_corner: bool
    fact_sheet: FactSheet | None
    defined_acronyms: set[str] = field(default_factory=set)
    e2_reported: dict[str, Finding] = field(default_factory=dict)
    e2_counts: dict[str, int] = field(default_factory=dict)
    e3_hits: dict[str, tuple[str, int, str]] = field(default_factory=dict)
    w5_new_numbers: list[tuple[int, str]] = field(default_factory=list)


def _check_segment(
    seg: TextSegment,
    next_seg: TextSegment | None,
    state: _LintState,
    findings: list[Finding],
) -> None:
    text = seg.text
    seg_snip = snippet(text)
    prot_spans = _protected_spans(text, state.protected_terms)
    e3_matched_tokens: set[str] = set()

    def emit(
        severity: str,
        rule: str,
        token: str,
        message: str,
        suggestion: str = "",
        snip: str | None = None,
    ) -> Finding:
        return _emit(
            findings,
            severity,
            rule,
            seg.line,
            seg.location,
            token,
            message,
            seg_snip if snip is None else snip,
            suggestion,
        )

    # --- E3: Glossary forbidden + casual variants ---
    for raw_key, pat, repl in state.compiled_e3:
        for m in pat.finditer(text):
            if _overlaps_protected(m.start(), m.end(), prot_spans):
                continue
            tok = m.group(0)
            e3_matched_tokens.add(tok)
            label = raw_key[3:] if raw_key.startswith("re:") else raw_key
            prev = state.e3_hits.get(label)
            state.e3_hits[label] = (repl, (prev[1] + 1) if prev else 1, "glossary.yaml（待替换）")
            emit("ERROR", "E3", tok, f"禁用词/黑话“{tok}”", repl)

    # --- E1: Raw code / DB / path / KV / pipe enum identifiers ---
    e1_seen_on_line: set[str] = set()
    for pat, kind, check_prot, check_benign in _E1_SPECS:
        for m in pat.finditer(text):
            tok = m.group(1)
            if check_benign and tok in BENIGN_CAMEL:
                continue
            if check_prot and _overlaps_protected(m.start(1), m.end(1), prot_spans):
                continue
            if tok in e1_seen_on_line or tok in state.whitelist or tok in e3_matched_tokens:
                continue
            e1_seen_on_line.add(tok)
            emit("ERROR", "E1", tok, f"疑似代码/库表/路径标识（{kind}）“{tok}”", "改为中文业务名称")

    # --- E2: Unexplained non-whitelist acronyms & R#/P# shorthands ---
    # Also allow definition in two adjacent cells of a docx/xlsx table row (cell0 == token, cell1 starts with CJK)
    for m in E2_TOKEN_RE.finditer(text):
        tok = m.group(1)
        if tok in state.whitelist or tok in ROMAN_NUMERALS or tok in e3_matched_tokens or tok in state.defined_acronyms:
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
            state.defined_acronyms.add(tok)
            continue
        state.e2_counts[tok] = state.e2_counts.get(tok, 0) + 1
        if tok not in state.e2_reported:
            state.e2_reported[tok] = emit(
                "ERROR",
                "E2",
                tok,
                f"未说明的缩写/代号“{tok}”",
                f"首次出现附中文说明，如“中文全称（{tok}）”",
            )

    # --- E4: Agent self-narration, execution logs & placeholders ---
    for _, pat in state.compiled_e4:
        for m in pat.finditer(text):
            if _overlaps_protected(m.start(), m.end(), prot_spans):
                continue
            tok = m.group(0).strip()
            emit("ERROR", "E4", tok, f"疑似 AI/Agent 自述、过程日志或未清理占位“{tok}”", "删除 AI/开发过程自述并补齐正式正文")

    # --- E5: AI corner quotes 「」 ---
    if state.forbid_corner and ("「" in text or "」" in text):
        emit("ERROR", "E5", "「」", "包含直角引号「」", "改用中文双引号“”")

    units = [u.strip() for u in text.split("|") if u.strip()] if seg.is_table_cell else [text]

    # --- W1: Overlong sentence (>75 CJK) / clause (>35 CJK) [skipped in ui-copy] ---
    if not state.is_ui and not seg.is_heading:
        w1_flagged = False
        for unit in units:
            if w1_flagged:
                break
            for sent in (s for s in re.split(r"[。！？!?]+", unit) if s.strip()):
                sent_cjk = len(CJK_RE.findall(sent))
                if sent_cjk > 75:
                    emit("WARNING", "W1", f"{sent_cjk}字长句", f"单句过长（{sent_cjk} 字 > 75 字）", "拆分为两句短句", snippet(sent))
                    w1_flagged = True
                    break
            if not w1_flagged:
                for clause in re.split(r"[，；、。！？!?]+", unit):
                    cl_cjk = len(CJK_RE.findall(clause))
                    if cl_cjk > 35:
                        emit("WARNING", "W1", f"{cl_cjk}字分句", f"单分句过长（{cl_cjk} 字 > 35 字）", "补标点或拆分定语", snippet(clause))
                        w1_flagged = True
                        break

    # --- W2: Light-verb nominalization ---
    for m in W2_NOMINAL_RE.finditer(text):
        emit("WARNING", "W2", m.group(0), f"轻动词名词化“{m.group(0)}”", "改为直接动词表述")

    # --- W3: Deep 的 modifier stacks (>=3 的 in one clause) ---
    w3_flagged = False
    for unit in units:
        if w3_flagged:
            break
        for clause in re.split(r"[，,；;。！？!?]+", unit):
            de_cnt = clause.count("的")
            if de_cnt >= 3:
                emit("WARNING", "W3", f"{de_cnt}个“的”", f"同一分句连用 {de_cnt} 个“的”", "拆短修饰语或改主动句", snippet(clause))
                w3_flagged = True
                break

    # --- W4: Passive / translation-ese / strawman tics ---
    for pat, hint in W4_PATTERNS:
        m = pat.search(text)
        if m:
            emit("WARNING", "W4", m.group(0), f"翻译腔/模型套话“{m.group(0)}”", hint)

    # --- W5: Unverified new numbers absent from fact_sheet [doc mode only] ---
    if state.fact_sheet is not None and not state.is_ui:
        scan_txt = _strip_ordinal_prefixes_for_w5(text, seg.is_heading)
        for m in NUMBER_TOKEN_RE.finditer(scan_txt):
            raw_num = m.group(1)
            norm = _normalize_number(raw_num)
            base_norm = norm[:-1] if norm.endswith("%") else norm
            if norm not in state.fact_sheet.known_numbers and base_norm not in state.fact_sheet.known_numbers:
                state.w5_new_numbers.append((seg.line, raw_num))
                emit("WARNING", "W5", raw_num, f"fact_sheet 未记载的新增数字“{raw_num}”", "核验数据来源或补充到 fact_sheet.md")

    # --- W6: Ambiguous 以上/以下 without 含/不含 [skipped in ui-copy] ---
    if not state.is_ui:
        for m in W6_THRESHOLD_RE.finditer(text):
            window = text[max(0, m.start() - 8) : min(len(text), m.end() + 8)]
            if "含" not in window:
                emit("WARNING", "W6", m.group(0), f"边界词“{m.group(0)}”未写明“含”或“不含”", "补写“（含）”或“（不含）”")

    # --- W7: Defensive disclaimers, CYA caveats & throat-clearing ---
    w7_spans: list[tuple[int, int]] = []
    for pat, hint in W7_PATTERNS:
        for m in pat.finditer(text):
            if _overlaps_protected(m.start(), m.end(), prot_spans) or _overlaps_protected(m.start(), m.end(), w7_spans):
                continue
            w7_spans.append((m.start(), m.end()))
            emit("WARNING", "W7", m.group(0), f"防御性免责/铺垫套话“{m.group(0)}”", hint)


def _check_fidelity(
    doc: DocContent,
    fact_sheet: FactSheet,
    w5_new_numbers: list[tuple[int, str]],
    full_text: str,
    findings: list[Finding],
) -> FidelityResult:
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
        _emit(
            findings,
            "ERROR",
            "E6",
            0,
            "DOC",
            f"tables={doc.table_count}/{fact_sheet.required_tables}",
            f"数据表数量不足：草稿仅 {doc.table_count} 张，要求至少 {fact_sheet.required_tables} 张",
            f"fact_sheet: required_tables={fact_sheet.required_tables}",
            "补齐被省略或合并的业务数据表",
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
            _emit(
                findings,
                "ERROR",
                "E6",
                0,
                "DOC",
                item.item_id,
                f"必含条目 [{item.item_id}] 疑似缺失或过度压缩（锚点命中 {matched}/{len(item.anchors)}）",
                snippet(item.text),
                "补写该条目的完整业务规则与结果",
            )
    fidelity.required_items_covered = covered

    # (iii) must_keep_numbers preservation
    preserved = 0
    for num in fact_sheet.must_keep_numbers:
        if _number_present_in_text(num, full_text):
            preserved += 1
        else:
            fidelity.missing_numbers.append(num)
            _emit(
                findings,
                "ERROR",
                "E6",
                0,
                "DOC",
                num,
                f"关键数字“{num}”在草稿中缺失",
                f"must_keep_numbers: {num}",
                "核对并恢复该关键数值",
            )
    fidelity.must_keep_preserved = preserved

    # (iv) CJK length floor
    if fact_sheet.fact_cjk_count >= 40 or fact_sheet.explicit_min_cjk_ratio:
        floor = int(fact_sheet.fact_cjk_count * fact_sheet.min_cjk_ratio)
        if floor > 0 and doc.full_cjk_count < floor:
            _emit(
                findings,
                "ERROR",
                "E6",
                0,
                "DOC",
                f"cjk={doc.full_cjk_count}/{floor}",
                f"篇幅缩水：草稿正文仅 {doc.full_cjk_count} 汉字，低于保真下限 {floor} 字（fact_sheet {fact_sheet.fact_cjk_count} × {fact_sheet.min_cjk_ratio:.0%}）",
                f"draft_cjk={doc.full_cjk_count}, fact_cjk={fact_sheet.fact_cjk_count}",
                "恢复被折叠的规则细节与说明",
            )
    return fidelity


def _build_ledger(
    e3_hits: dict[str, tuple[str, int, str]],
    fact_sheet: FactSheet | None,
    forbidden_map: dict[str, str],
    full_text: str,
) -> dict[str, tuple[str, int, str]]:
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
    return ledger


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

    # Active E3 forbidden map
    forbidden_map: dict[str, str] = {}
    forbidden_map.update(rules.get("forbidden_common", {}))
    if effective_profile in ("business", "ui-copy"):
        forbidden_map.update(rules.get("forbidden_business", {}))
    if effective_profile == "ui-copy":
        forbidden_map.update(rules.get("forbidden_ui", {}))
    forbidden_map.update(rules.get("forbid_casual_variants", {}))

    state = _LintState(
        is_ui=is_ui,
        whitelist=whitelist,
        protected_terms=list(rules.get("protected_terms", [])),
        compiled_e3=[(k, _compile_rule_key(k), v) for k, v in forbidden_map.items()],
        compiled_e4=[(p, _compile_rule_key(p)) for p in rules.get("agent_log_patterns", [])],
        forbid_corner=bool(rules.get("forbid_corner_quotes", True)),
        fact_sheet=fact_sheet,
    )

    for seg_idx, seg in enumerate(doc.segments):
        next_seg = doc.segments[seg_idx + 1] if seg_idx + 1 < len(doc.segments) else None
        _check_segment(seg, next_seg, state, findings)

    # Annotate repeated E2 counts on first occurrence
    for tok, cnt in state.e2_counts.items():
        if cnt > 1:
            state.e2_reported[tok].message += f"（全文出现 {cnt} 处）"

    full_text = "\n".join(s.text for s in doc.segments)
    fidelity = (
        _check_fidelity(doc, fact_sheet, state.w5_new_numbers, full_text, findings)
        if fact_sheet is not None and not is_ui
        else None
    )
    ledger = _build_ledger(state.e3_hits, fact_sheet, forbidden_map, full_text)

    findings.sort(key=lambda f: (0 if f.severity == "ERROR" else 1, f.line, f.rule))
    return findings, fidelity, ledger
