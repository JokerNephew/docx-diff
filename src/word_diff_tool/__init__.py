"""DOCX semantic comparison with rendered page coordinates."""

from .engine import CompareOptions, WordDiffEngine, compare_word_documents
from .tool import create_compare_word_documents_tool

__all__ = [
    "CompareOptions",
    "WordDiffEngine",
    "compare_word_documents",
    "create_compare_word_documents_tool",
]

__version__ = "0.2.0"
