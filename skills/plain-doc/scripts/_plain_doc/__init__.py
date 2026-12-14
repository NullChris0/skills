"""Shared dataclasses and text primitives for the plain-doc linter."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
MD_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$")


def normalize_text(text: str) -> str:
    return text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")


def read_normalized_text(path: Path) -> str:
    return normalize_text(path.read_text(encoding="utf-8"))


def snippet(text: str, limit: int = 80) -> str:
    s = re.sub(r"\s+", " ", text).strip()
    return s if len(s) <= limit else s[: limit - 1] + "…"


@dataclass
class TextSegment:
    line: int
    location: str
    text: str
    is_heading: bool = False
    is_table_cell: bool = False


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
