"""Document readers & scope masking (.md, .txt, .tex, .docx, .xlsx, .drawio)."""

from __future__ import annotations

import base64
import html
from pathlib import Path
import re
from urllib.parse import unquote
import xml.etree.ElementTree as ET
import zipfile
import zlib

from _plain_doc import DocContent, MD_TABLE_SEP_RE, TextSegment, read_normalized_text

MD_REF_DEF_RE = re.compile(r"^\s*\[[^\]]+\]:\s+\S+")
MD_IMAGE_RE = re.compile(r"!\[([^\]]*)\]\([^)]+\)")
MD_LINK_RE = re.compile(r"\[([^\]]*)\]\([^)]+\)")
URL_RE = re.compile(r"https?://[^\s\)>\]\"'，。；！？、]+")

TEX_DROP_ARG_CMDS = {
    "url",
    "includegraphics",
    "label",
    "ref",
    "pageref",
    "cite",
    "vspace",
    "hspace",
    "thispagestyle",
    "pagestyle",
    "graphicspath",
    "cline",
    "end",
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


def _mask_markdown_line(line: str) -> str:
    # Keep inline backtick contents exposed (primary code-leak vector).
    text = MD_IMAGE_RE.sub(r"\1", line)
    text = MD_LINK_RE.sub(r"\1", text)
    text = URL_RE.sub(" ", text)
    return text


def read_markdown_or_text(path: Path) -> DocContent:
    lines = read_normalized_text(path).split("\n")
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
                )
            )
    return DocContent(path=path, segments=segments, table_count=table_count)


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
    lines = read_normalized_text(path).split("\n")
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
            elif el.tag in (f"{w_ns}tab", f"{w_ns}br"):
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
                segments.append(TextSegment(line=p_idx, location=f"P{p_idx}", text=txt, is_heading=_is_heading_p(child)))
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
                            )
                        )
    return DocContent(path=path, segments=segments, table_count=table_count)


def _local_tag(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def read_xlsx(path: Path) -> DocContent:
    segments: list[TextSegment] = []
    table_count = 0
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if _local_tag(si.tag) == "si":
                    parts = [el.text for el in si.iter() if _local_tag(el.tag) == "t" and el.text]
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
                if _local_tag(sh.tag) == "sheet":
                    sname = sh.attrib.get("name", "Sheet")
                    rid = next(
                        (av for ak, av in sh.attrib.items() if _local_tag(ak) == "id" or ak == "r:id"),
                        "",
                    )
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
                if _local_tag(row_el.tag) != "row":
                    continue
                row_num = int(row_el.attrib.get("r", "0") or "0")
                for c_el in row_el:
                    if _local_tag(c_el.tag) != "c":
                        continue
                    ref = c_el.attrib.get("r", f"R{row_num}")
                    ctype = c_el.attrib.get("t", "")
                    val = ""
                    if ctype == "inlineStr":
                        val = "".join(el.text for el in c_el.iter() if _local_tag(el.tag) == "t" and el.text)
                    else:
                        v_el = next((el for el in c_el if _local_tag(el.tag) == "v"), None)
                        if v_el is not None and v_el.text:
                            if ctype == "s":
                                if v_el.text.isdigit():
                                    idx = int(v_el.text)
                                    if 0 <= idx < len(shared):
                                        val = shared[idx]
                            else:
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
    except (ValueError, zlib.error, ET.ParseError):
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
                segments.append(TextSegment(line=seq, location=f"cell:{cid}", text=plain))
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
