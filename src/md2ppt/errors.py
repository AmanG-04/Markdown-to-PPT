from __future__ import annotations


class Md2PptError(Exception):
    """Base error for user-facing conversion failures."""


class InputError(Md2PptError):
    """Raised when the input path or conversion target is invalid."""


class ParseError(Md2PptError):
    """Raised when markdown cannot be read or parsed."""


class RenderError(Md2PptError):
    """Raised when the PowerPoint file cannot be rendered or saved."""
