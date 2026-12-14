"""Zero-dependency 1-level YAML parser and 4-layer glossary overlay discovery."""

from __future__ import annotations

import os
from pathlib import Path
import re
import subprocess
from typing import Any

from _plain_doc import normalize_text

try:
    import yaml as _pyyaml  # type: ignore
except ImportError:  # pragma: no cover - fallback tested explicitly
    _pyyaml = None

SKILL_ROOT = Path(__file__).resolve().parents[2]
BASE_RULES_PATH = SKILL_ROOT / "references" / "base_rules.yaml"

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

_YAML_SIMPLE_ESCAPES = {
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
_YAML_ESCAPE_RE = re.compile(r'\\([\\"/nrt0abfv ]|x[0-9A-Fa-f]{2}|u[0-9A-Fa-f]{4}|U[0-9A-Fa-f]{8})')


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
    def _repl(m: re.Match[str]) -> str:
        seq = m.group(1)
        return _YAML_SIMPLE_ESCAPES[seq] if seq in _YAML_SIMPLE_ESCAPES else chr(int(seq[1:], 16))

    return _YAML_ESCAPE_RE.sub(_repl, raw)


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
    cleaned = normalize_text(text)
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
