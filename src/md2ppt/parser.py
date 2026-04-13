from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from markdown_it import MarkdownIt
from markdown_it.token import Token

from .errors import ParseError
from .models import Block, BulletItem, MarkdownDocument, Section


LINK_RE = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")
MARKUP_RE = re.compile(r"[*_`]{1,3}([^*_`]+?)[*_`]{1,3}")
HTML_IMAGE_RE = re.compile(r"<img\b[^>]*src=[\"']data:image/[^\"']+[\"'][^>]*>", re.IGNORECASE | re.DOTALL)
MARKDOWN_IMAGE_RE = re.compile(r"!\[[^\]]*\]\(\s*data:image/[^)]*\)", re.IGNORECASE | re.DOTALL)
DATA_IMAGE_RE = re.compile(r"data:image/[^\s\)\"'>]+", re.IGNORECASE)


def build_markdown_parser() -> MarkdownIt:
    parser = MarkdownIt("commonmark", {"linkify": True, "html": False})
    parser.enable("table")
    parser.enable("strikethrough")
    return parser


def parse_markdown_file(path: Path) -> MarkdownDocument:
    if not path.exists():
        raise ParseError(f"Markdown file not found: {path}")
    if path.is_dir():
        raise ParseError(f"Expected a markdown file, got a directory: {path}")

    try:
        text = path.read_text(encoding="utf-8")
    except UnicodeDecodeError as exc:
        raise ParseError(f"Markdown file is not valid UTF-8: {path}") from exc
    except OSError as exc:
        raise ParseError(f"Could not read markdown file: {path}") from exc

    if not text.strip():
        raise ParseError(f"Markdown file is empty: {path}")

    return parse_markdown(text, source_path=str(path))


def parse_markdown(text: str, source_path: str = "") -> MarkdownDocument:
    tokens = build_markdown_parser().parse(text)
    document = MarkdownDocument(
        title="",
        subtitle="",
        source_text=text,
        source_path=source_path,
        prompt_text=sanitize_markdown_for_llm(text),
    )

    root_sections: list[Section] = []
    section_stack: list[Section] = []
    preamble_tokens: list[Token] = []

    title_from_heading = False

    index = 0
    while index < len(tokens):
        token = tokens[index]

        if token.type == "heading_open":
            level = int(token.tag[1]) if token.tag and token.tag[1:].isdigit() else 1
            heading_text = ""
            if index + 1 < len(tokens) and tokens[index + 1].type == "inline":
                heading_text = clean_inline_text(extract_inline_text(tokens[index + 1]))

            section = Section(heading=heading_text, level=level)
            while section_stack and section_stack[-1].level >= level:
                section_stack.pop()
            if section_stack:
                section_stack[-1].children.append(section)
            else:
                root_sections.append(section)
            section_stack.append(section)

            if not title_from_heading and level == 1 and heading_text:
                document.title = heading_text
                title_from_heading = True

            index += 1
            while index < len(tokens) and tokens[index].type != "heading_close":
                index += 1
            index += 1
            continue

        if section_stack:
            section_stack[-1].content_tokens.append(token)
        elif token.type not in {"heading_close"}:
            preamble_tokens.append(token)

        index += 1

    document.sections = root_sections
    document.preamble_blocks = tokens_to_blocks(preamble_tokens)
    assign_blocks(document.sections)
    infer_document_metadata(document, title_from_heading)
    return document


def sanitize_markdown_for_llm(text: str) -> str:
    sanitized = HTML_IMAGE_RE.sub("[embedded image removed]", text)
    sanitized = MARKDOWN_IMAGE_RE.sub("[embedded image removed]", sanitized)
    sanitized = DATA_IMAGE_RE.sub("[embedded image removed]", sanitized)
    return sanitized


def assign_blocks(sections: list[Section]) -> None:
    for section in sections:
        section.blocks = tokens_to_blocks(section.content_tokens)
        assign_blocks(section.children)


def infer_document_metadata(document: MarkdownDocument, title_from_heading: bool) -> None:
    if not document.title:
        document.title = first_paragraph_text(document.preamble_blocks) or first_section_heading(document.sections) or "Untitled"

    if not document.subtitle:
        subtitle_candidates = document.preamble_blocks[1:2] if document.preamble_blocks else []
        document.subtitle = first_paragraph_text(subtitle_candidates)

    if title_from_heading and not document.subtitle:
        document.subtitle = first_paragraph_text(document.sections[0].blocks) if document.sections else ""


def first_section_heading(sections: list[Section]) -> str:
    for section in sections:
        if section.heading:
            return section.heading
        nested = first_section_heading(section.children)
        if nested:
            return nested
    return ""


def first_paragraph_text(blocks: list[Block]) -> str:
    for block in blocks:
        if block.kind == "paragraph" and block.text:
            return block.text
    return ""


def tokens_to_blocks(tokens: list[Token]) -> list[Block]:
    blocks: list[Block] = []
    index = 0

    while index < len(tokens):
        token = tokens[index]

        if token.type == "paragraph_open":
            inline = next_inline_token(tokens, index)
            text = clean_inline_text(extract_inline_text(inline)) if inline else ""
            if text:
                blocks.append(Block(kind="paragraph", text=text))
            index = skip_container(tokens, index, "paragraph_open", "paragraph_close")
            continue

        if token.type in {"bullet_list_open", "ordered_list_open"}:
            block, index = parse_list(tokens, index)
            if block.items:
                blocks.append(block)
            continue

        if token.type == "table_open":
            block, index = parse_table(tokens, index)
            if block:
                blocks.append(block)
            continue

        if token.type == "fence" and token.content.strip():
            blocks.append(Block(kind="paragraph", text=clean_inline_text(token.content.strip())))
            index += 1
            continue

        if token.type == "blockquote_open":
            inner_tokens, index = extract_container(tokens, index, "blockquote_open", "blockquote_close")
            blocks.extend(tokens_to_blocks(inner_tokens))
            continue

        index += 1

    return blocks


def parse_list(tokens: list[Token], start_index: int, base_level: int = 0) -> tuple[Block, int]:
    open_token = tokens[start_index]
    close_type = "ordered_list_close" if open_token.type == "ordered_list_open" else "bullet_list_close"
    inner_tokens, next_index = extract_container(tokens, start_index, open_token.type, close_type)

    items: list[BulletItem] = []
    index = 0
    while index < len(inner_tokens):
        token = inner_tokens[index]
        if token.type != "list_item_open":
            index += 1
            continue

        item_tokens, index = extract_container(inner_tokens, index, "list_item_open", "list_item_close")
        item_text_parts: list[str] = []
        nested_items: list[BulletItem] = []
        item_index = 0

        while item_index < len(item_tokens):
            item_token = item_tokens[item_index]
            if item_token.type == "paragraph_open":
                inline = next_inline_token(item_tokens, item_index)
                text = clean_inline_text(extract_inline_text(inline)) if inline else ""
                if text:
                    item_text_parts.append(text)
                item_index = skip_container(item_tokens, item_index, "paragraph_open", "paragraph_close")
                continue

            if item_token.type in {"bullet_list_open", "ordered_list_open"}:
                nested_block, item_index = parse_list(item_tokens, item_index, base_level + 1)
                nested_items.extend(nested_block.items)
                continue

            if item_token.type == "inline":
                text = clean_inline_text(extract_inline_text(item_token))
                if text:
                    item_text_parts.append(text)

            item_index += 1

        item_text = clean_inline_text(" ".join(part for part in item_text_parts if part))
        if item_text:
            items.append(BulletItem(text=item_text, level=base_level))
        items.extend(nested_items)

    ordered = open_token.type == "ordered_list_open"
    return Block(kind="ordered_list" if ordered else "bullet_list", items=items, ordered=ordered), next_index


def parse_table(tokens: list[Token], start_index: int) -> tuple[Block | None, int]:
    inner_tokens, next_index = extract_container(tokens, start_index, "table_open", "table_close")

    headers: list[str] = []
    rows: list[list[str]] = []
    current_row: list[str] = []
    current_cell_parts: list[str] = []
    in_header = False

    index = 0
    while index < len(inner_tokens):
        token = inner_tokens[index]

        if token.type == "thead_open":
            in_header = True
            index += 1
            continue

        if token.type == "thead_close":
            in_header = False
            index += 1
            continue

        if token.type == "tr_open":
            current_row = []
            current_cell_parts = []
            index += 1
            continue

        if token.type in {"th_open", "td_open"}:
            current_cell_parts = []
            index += 1
            continue

        if token.type == "inline":
            text = clean_inline_text(extract_inline_text(token))
            if text:
                current_cell_parts.append(text)
            index += 1
            continue

        if token.type in {"th_close", "td_close"}:
            cell_text = clean_inline_text(" ".join(current_cell_parts))
            current_row.append(cell_text)
            current_cell_parts = []
            index += 1
            continue

        if token.type == "tr_close":
            if current_row:
                if in_header and not headers:
                    headers = current_row[:]
                else:
                    rows.append(current_row[:])
            current_row = []
            current_cell_parts = []
            index += 1
            continue

        index += 1

    if not headers and rows:
        headers = rows.pop(0)

    if not headers and not rows:
        return None, next_index

    return Block(kind="table", headers=headers, rows=rows), next_index


def extract_container(tokens: list[Token], start_index: int, open_type: str, close_type: str) -> tuple[list[Token], int]:
    depth = 0
    index = start_index
    inner_start = start_index + 1

    while index < len(tokens):
        token = tokens[index]
        if token.type == open_type:
            depth += 1
        elif token.type == close_type:
            depth -= 1
            if depth == 0:
                return tokens[inner_start:index], index + 1
        index += 1

    return tokens[inner_start:], len(tokens)


def skip_container(tokens: list[Token], start_index: int, open_type: str, close_type: str) -> int:
    _, next_index = extract_container(tokens, start_index, open_type, close_type)
    return next_index


def next_inline_token(tokens: list[Token], open_index: int) -> Token | None:
    if open_index + 1 < len(tokens) and tokens[open_index + 1].type == "inline":
        return tokens[open_index + 1]
    return None


def extract_inline_text(token: Token | None) -> str:
    if token is None:
        return ""

    if token.children:
        parts: list[str] = []
        for child in token.children:
            if child.type in {"text", "code_inline", "html_inline"}:
                parts.append(child.content)
            elif child.type in {"softbreak", "hardbreak"}:
                parts.append(" ")
            elif child.type == "image":
                attributes = dict(child.attrs) if child.attrs else {}
                alt_text = attributes.get("alt", "")
                if alt_text:
                    parts.append(str(alt_text))
        return " ".join(part for part in parts if part).strip()

    return token.content.strip()


def clean_inline_text(text: str) -> str:
    text = LINK_RE.sub(r"\1", text)
    text = MARKUP_RE.sub(r"\1", text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def find_section(sections: list[Section], predicate) -> Section | None:
    for section in sections:
        if predicate(section):
            return section
        nested = find_section(section.children, predicate)
        if nested:
            return nested
    return None