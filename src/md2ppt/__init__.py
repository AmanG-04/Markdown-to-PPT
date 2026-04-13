"""Markdown to PowerPoint converter."""

from .cli import convert_path
from .models import MarkdownDocument, Section, SlideSpec

__all__ = ["convert_path", "MarkdownDocument", "Section", "SlideSpec"]
