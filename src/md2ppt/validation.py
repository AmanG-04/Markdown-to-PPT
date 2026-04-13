from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re

from markitdown import MarkItDown

from .models import Block, MarkdownDocument, Section


WORD_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-']+")


@dataclass(frozen=True)
class ValidationResult:
    coverage: float
    source_terms: int
    extracted_terms: int
    covered_terms: int
    missing_terms: list[str]

    @property
    def is_passing(self) -> bool:
        return self.coverage >= 0.7


def validate_presentation_coverage(markdown_path: Path, pptx_path: Path) -> ValidationResult:
    document = _load_document(markdown_path)
    source_text = document_to_plain_text(document)
    extracted_text = extract_text_from_pptx(pptx_path)

    source_terms = sorted(set(tokenize(source_text)))
    extracted_terms = set(tokenize(extracted_text))
    covered_terms = [term for term in source_terms if term in extracted_terms]
    missing_terms = [term for term in source_terms if term not in extracted_terms]
    coverage = len(covered_terms) / max(1, len(source_terms))

    return ValidationResult(
        coverage=coverage,
        source_terms=len(source_terms),
        extracted_terms=len(extracted_terms),
        covered_terms=len(covered_terms),
        missing_terms=missing_terms[:20],
    )


def extract_text_from_pptx(pptx_path: Path) -> str:
    converter = MarkItDown(enable_builtins=True)
    result = converter.convert(pptx_path)
    return result.text_content or ""


def document_to_plain_text(document: MarkdownDocument) -> str:
    parts: list[str] = [document.title, document.subtitle]
    for section in document.sections:
        parts.extend(section_to_text(section))
    for block in document.preamble_blocks:
        parts.extend(block_to_text(block))
    return "\n".join(part for part in parts if part)


def section_to_text(section: Section) -> list[str]:
    parts: list[str] = [section.heading]
    for block in section.blocks:
        parts.extend(block_to_text(block))
    for child in section.children:
        parts.extend(section_to_text(child))
    return parts


def block_to_text(block: Block) -> list[str]:
    parts: list[str] = []
    if block.text:
        parts.append(block.text)
    for item in block.items:
        parts.append(item.text)
    for header in block.headers:
        parts.append(header)
    for row in block.rows:
        parts.extend(row)
    return parts


def tokenize(text: str) -> list[str]:
    return [token.lower() for token in WORD_RE.findall(text)]


def _load_document(markdown_path: Path) -> MarkdownDocument:
    from .parser import parse_markdown_file

    return parse_markdown_file(markdown_path)
