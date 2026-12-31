"""Arthera Document Studio: Tier-2 high-fidelity Office generation and visual QA."""

from .office_ops import (
    FORMULA_ERROR_TOKENS,
    PPTX_THEMES,
    audit_xlsx_formulas,
    build_docx_report,
    build_pptx_deck,
    build_xlsx_workbook,
    edit_docx_report,
    edit_pptx_deck,
    edit_xlsx_workbook,
    inspect_office_file,
    render_visual_qa,
    resolve_workspace_path,
    studio_capabilities,
)

__all__ = [
    "FORMULA_ERROR_TOKENS",
    "PPTX_THEMES",
    "audit_xlsx_formulas",
    "build_docx_report",
    "build_pptx_deck",
    "build_xlsx_workbook",
    "edit_docx_report",
    "edit_pptx_deck",
    "edit_xlsx_workbook",
    "inspect_office_file",
    "render_visual_qa",
    "resolve_workspace_path",
    "studio_capabilities",
]
