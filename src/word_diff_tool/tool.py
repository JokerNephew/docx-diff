from __future__ import annotations

from pathlib import Path
from typing import Any

from .engine import CompareOptions, WordDiffEngine
from .llm_review import LangChainSemanticReviewer


def create_compare_word_documents_tool(
    model: Any = None,
    *,
    default_output_dir: str | Path | None = None,
    renderer: str = "auto",
    render_dpi: int = 160,
) -> Any:
    """Create a LangChain/DeepAgents StructuredTool using the agent's chat model."""
    try:
        from langchain_core.tools import StructuredTool
        from pydantic import BaseModel, Field
    except ImportError as exc:
        raise ImportError(
            "LangChain integration requires: pip install 'word-diff-tool[agent]'"
        ) from exc

    reviewer = LangChainSemanticReviewer(model) if model is not None else None
    engine = WordDiffEngine(reviewer=reviewer)

    class CompareWordDocumentsInput(BaseModel):
        left_path: str = Field(description="Absolute or working-directory-relative path to the left DOCX")
        right_path: str = Field(description="Absolute or working-directory-relative path to the right DOCX")
        output_dir: str | None = Field(
            default=None,
            description="Optional output directory for JSON, PDF and page PNG files",
        )
        use_llm: bool = Field(
            default=model is not None,
            description="Use the configured chat model only for ambiguous logical alignments",
        )
        include_same: bool = Field(
            default=False,
            description="Include unchanged blocks; normally false because the output is a diff list",
        )
        use_ocr: bool = Field(
            default=False,
            description="OCR image-only text with Tesseract and include it in the comparison",
        )
        ocr_languages: str = Field(
            default="eng",
            description="Tesseract language expression, for example chi_sim+eng",
        )

    def invoke_compare(
        left_path: str,
        right_path: str,
        output_dir: str | None = None,
        use_llm: bool = model is not None,
        include_same: bool = False,
        use_ocr: bool = False,
        ocr_languages: str = "eng",
    ) -> dict[str, Any]:
        chosen_output = output_dir or (str(default_output_dir) if default_output_dir else None)
        options = CompareOptions(
            output_dir=chosen_output,
            renderer=renderer,
            render_dpi=render_dpi,
            include_same=include_same,
            use_llm=use_llm and reviewer is not None,
            ocr_enabled=use_ocr,
            ocr_languages=ocr_languages,
        )
        return engine.compare(left_path, right_path, options=options)

    return StructuredTool.from_function(
        name="compare_word_documents",
        description=(
            "Compare two DOCX files with potentially different layouts. Returns JSON differences "
            "with add/modify/delete types, independent left/right page polygons, page metadata, "
            "preview image paths, confidence values, and stable ids. Relative and absolute paths "
            "are accepted. Pure reflow or pagination changes are not treated as content changes."
        ),
        func=invoke_compare,
        args_schema=CompareWordDocumentsInput,
    )
