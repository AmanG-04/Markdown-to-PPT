from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class BulletItem:
    text: str
    level: int = 0


@dataclass
class Block:
    kind: str
    text: str = ""
    items: list[BulletItem] = field(default_factory=list)
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    ordered: bool = False


@dataclass
class Section:
    heading: str
    level: int
    content_lines: list[str] = field(default_factory=list)
    content_tokens: list[Any] = field(default_factory=list, repr=False)
    blocks: list[Block] = field(default_factory=list)
    children: list[Section] = field(default_factory=list)


@dataclass
class MarkdownDocument:
    title: str
    subtitle: str = ""
    source_text: str = ""
    source_path: str = ""
    prompt_text: str = ""
    preamble_blocks: list[Block] = field(default_factory=list)
    sections: list[Section] = field(default_factory=list)


@dataclass
class SlideSpec:
    title: str
    kind: str = "content"
    subtitle: str = ""
    blocks: list[Block] = field(default_factory=list)
