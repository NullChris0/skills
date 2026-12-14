"""Frontend --mode ui-copy extractor (.vue / .js / .ts / .tsx / .jsx) + --diff."""

from __future__ import annotations

import html
from pathlib import Path
import re
import subprocess

from _plain_doc import CJK_RE, DocContent, TextSegment, read_normalized_text

UI_EXTS = {".vue", ".js", ".ts", ".tsx", ".jsx"}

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
            buf.append(" " if nxt in ("n", "r", "t") else nxt)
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


def _append_ui_item(
    results: list[tuple[int, str]],
    src: str,
    offset: int,
    base_line: int,
    text: str,
    *,
    skip_bare_ident: bool = False,
) -> None:
    cleaned = _clean_ui_text(text)
    if not cleaned:
        return
    if skip_bare_ident and not CJK_RE.search(cleaned) and re.fullmatch(r"[a-z][a-z0-9_.-]*", cleaned):
        return
    results.append((_line_of_offset(src, offset, base_line), cleaned))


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
                    _append_ui_item(results, clean, i, base_line, lit, skip_bare_ident=True)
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
            _append_ui_item(results, clean, pos, base_line, lit, skip_bare_ident=True)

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
    tags = _iter_tags(clean, allow_braces=True)

    for idx, (t_start, t_end) in enumerate(tags):
        tag_text = clean[t_start:t_end]
        if not tag_text.startswith(("</", "<!")):
            for m in UI_JSX_PROP_RE.finditer(tag_text):
                raw_val = next((g for g in m.groups()[1:] if g is not None), "")
                if raw_val:
                    stripped = re.sub(r"\$\{[^}]*\}", " ", raw_val)
                    _append_ui_item(results, clean, t_start + m.start(), base_line, stripped)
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
                            _append_ui_item(results, clean, cur_off, base_line, cand)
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
                _append_ui_item(results, no_comments, cur_off, base_line, line_part)
                cur_off += len(line_part) + 1

        tag_text = no_comments[tag_start:tag_end]
        if not tag_text.startswith(("</", "<!")):
            for am in UI_TEMPLATE_ATTR_RE.finditer(tag_text):
                _append_ui_item(results, no_comments, tag_start + am.start(3), base_line, am.group(3))
            for bm in UI_BOUND_ATTR_RE.finditer(tag_text):
                expr = bm.group(3)
                idx = 0
                while idx < len(expr):
                    if expr[idx] in ("'", '"', "`"):
                        lit, end_idx = _read_js_string_at(expr, idx)
                        if lit is not None and CJK_RE.search(lit):
                            _append_ui_item(results, no_comments, tag_start + bm.start(3) + idx, base_line, lit)
                            idx = end_idx
                            continue
                    idx += 1
        pos = tag_end

    return results


def extract_ui_copy(path: Path, changed_lines: set[int] | None = None) -> DocContent:
    raw = read_normalized_text(path)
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
        segments.append(TextSegment(line=ln, location=f"L{ln}", text=txt))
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
