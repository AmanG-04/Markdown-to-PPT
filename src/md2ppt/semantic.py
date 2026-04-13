from __future__ import annotations

import re
from collections import Counter

from .models import Block, BulletItem, Section


SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+")
WORD_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-']+")
TRAILING_CLAUSE_RE = re.compile(r"\s+(?:which|that|because|while|when|where|who|whose|however|therefore|but|and)\b.*$", re.IGNORECASE)
INTRO_PREFIX_RE = re.compile(r"^(?:The|This)\s+(?:report|section|framework|analysis|paper|chapter)\s+(?:focuses on|explores|evaluates|frames|translates|describes|provides|presents|uses|highlights|tracks|considers|is|was|seeks to)\s+", re.IGNORECASE)
LABEL_PREFIX_RE = re.compile(r"^(?:Title|Source|Figure|Table)\s*:\s*", re.IGNORECASE)

KEY_TERMS = {
    "benefit",
    "challenge",
    "cost",
    "data",
    "design",
    "impact",
    "increase",
    "investment",
    "key",
    "launch",
    "opportunity",
    "performance",
    "risk",
    "solution",
    "target",
    "timeline",
    "value",
}


def summarize_section(section: Section, context_terms: set[str], depth: int = 0) -> list[Block]:
    blocks: list[Block] = []
    summary_points = extract_key_points(section.blocks, section.heading, context_terms, depth)

    if summary_points:
        blocks.append(
            Block(
                kind="bullet_list",
                items=[BulletItem(text=point, level=0) for point in summary_points],
            )
        )

    if section.blocks and any(block.kind == "table" for block in section.blocks):
        for block in section.blocks:
            if block.kind == "table":
                blocks.append(block)
                break

    return blocks


def summarize_child_section(section: Section, context_terms: set[str], depth: int = 0) -> list[Block]:
    blocks: list[Block] = [Block(kind="subheading", text=section.heading)]
    blocks.extend(summarize_section(section, context_terms, depth))
    return blocks


def extract_key_points(blocks: list[Block], heading: str, context_terms: set[str], depth: int) -> list[str]:
    candidates: list[tuple[int, str]] = []

    for block_index, block in enumerate(blocks):
        if block.kind == "paragraph" and block.text:
            for sentence_index, sentence in enumerate(split_sentences(block.text)):
                candidates.append((block_index * 10 + sentence_index, sentence))
        elif block.kind in {"bullet_list", "ordered_list"}:
            for item_index, item in enumerate(block.items):
                text = clean_summary_text(item.text)
                if text:
                    candidates.append((block_index * 10 + item_index, text))

    if not candidates:
        return []

    heading_terms = set(tokenize(heading))
    counts = Counter()
    scores: list[tuple[float, int, str]] = []
    for order, sentence in candidates:
        normalized = clean_summary_text(sentence)
        if not normalized:
            continue
        key = normalized.lower()
        counts[key] += 1
        if counts[key] > 1:
            continue

        score = score_sentence(normalized, heading_terms, context_terms, order, depth)
        if score <= 0:
            continue
        scores.append((score, order, normalized))

    scores.sort(key=lambda item: (-item[0], item[1]))

    limit = 3 if depth == 0 else 2
    return [shorten_text(sentence) for _, _, sentence in scores[:limit]]


def score_sentence(sentence: str, heading_terms: set[str], context_terms: set[str], order: int, depth: int) -> float:
    words = tokenize(sentence)
    if not words:
        return 0.0

    word_set = set(words)
    score = 0.5

    overlap = len(word_set & heading_terms)
    context_overlap = len(word_set & context_terms)
    score += overlap * 2.5
    score += context_overlap * 1.3

    if any(term in word_set for term in KEY_TERMS):
        score += 1.5

    if any(char.isdigit() for char in sentence):
        score += 1.4

    if "%" in sentence or "$" in sentence or "€" in sentence or "£" in sentence:
        score += 1.0

    length = len(words)
    if length <= 22:
        score += 1.2
    elif length <= 32:
        score += 0.6
    else:
        score -= 0.8

    if sentence[0].isupper():
        score += 0.2

    if depth == 0:
        score += max(0.0, 0.6 - order * 0.05)
    else:
        score += max(0.0, 0.4 - order * 0.03)

    return score


def split_sentences(text: str) -> list[str]:
    parts = SENTENCE_SPLIT_RE.split(text.strip())
    if len(parts) == 1:
        return [clean_summary_text(parts[0])]
    return [clean_summary_text(part) for part in parts if clean_summary_text(part)]


def clean_summary_text(text: str) -> str:
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    text = LABEL_PREFIX_RE.sub("", text)
    text = INTRO_PREFIX_RE.sub("", text)
    text = TRAILING_CLAUSE_RE.sub("", text).strip()
    text = re.sub(r"^(?:the|this|these|those)\s+section\s+", "", text, flags=re.IGNORECASE)
    return text


def tokenize(text: str) -> list[str]:
    return [token.lower() for token in WORD_RE.findall(text)]


def shorten_text(text: str, max_words: int = 16) -> str:
    words = text.split()
    if len(words) <= max_words:
        return text
    return " ".join(words[:max_words - 1]).rstrip(",;:") + "..."


def collect_context_terms(title: str, subtitle: str = "") -> set[str]:
    return set(tokenize(title)) | set(tokenize(subtitle))


def compact_blocks(blocks: list[Block], depth: int) -> list[Block]:
    compacted: list[Block] = []
    paragraph_limit = 2 if depth == 0 else 1
    bullet_limit = 6 if depth == 0 else 4
    table_limit = 1
    max_blocks = 4 if depth == 0 else 2
    paragraph_count = 0
    table_count = 0

    for block in blocks:
        if len(compacted) >= max_blocks:
            break

        if block.kind == "paragraph":
            if paragraph_count < paragraph_limit and block.text:
                compacted.append(block)
                paragraph_count += 1
            continue

        if block.kind in {"bullet_list", "ordered_list"}:
            if not block.items:
                continue
            items = block.items[:bullet_limit]
            compacted.append(Block(kind=block.kind, items=items, ordered=block.ordered))
            continue

        if block.kind == "table":
            if table_count < table_limit:
                compacted.append(block)
                table_count += 1
            continue

        if block.kind == "subheading" and block.text:
            compacted.append(block)

    return compacted