---
name: document-studio
description: Claude-style high-fidelity Office generation and visual self-inspection workflow using arthera-doc-studio MCP tools.
---

# Document Studio Workflow (Generate → Render → Inspect → Fix)

Use `arthera-doc-studio` whenever the user needs **client-ready / board-ready** `.xlsx`, `.pptx`, or `.docx` deliverables with rich layout, preset themes, formula auditing, or visual QA. For fast lightweight exports without visual QA, prefer `aria-code`'s built-in Tier-1 Go OOXML tools (`export_xlsx`, `export_docx`, `export_pptx`).

## Mandatory Loop

1. **Check capabilities first**: Call `doc_studio_capabilities` to confirm whether `soffice` (LibreOffice) and `pdftoppm` (Poppler) are available in the runtime or container.
2. **Generate with structure & live formulas**:
   - **XLSX (`doc_build_xlsx`)**: Use live Excel formulas (`=SUM(...)`, `=AVERAGE(...)`, cross-sheet references) rather than hardcoded derived numbers. Keep `run_formula_audit=True` so LibreOffice Calc checks for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, and `#NUM!`.
   - **PPTX (`doc_build_pptx`)**: Pick an appropriate theme (`executive-slate`, `midnight-finance`, `clean-light`), start with a `cover` slide, mix `kpis`, `table`, `two_column`, and `chart` layouts, and avoid walls of text.
   - **DOCX (`doc_build_docx`)**: Include cover metadata, structured headings, callouts, tables, and chart images—or fill an existing `{{placeholder}}` template. Keep placeholders in body paragraphs or table cells, and verify `placeholders_replaced` before visual QA.
3. **Render Visual QA (`doc_render_visual_qa`)**:
   - Convert the generated `.pptx` / `.docx` / `.xlsx` to PDF + page PNGs (`dpi=150`).
   - Inspect the rendered PNG pages using your vision/file-reading capability.
4. **Fix & Re-export**:
   - Check for text clipping, overlapping shapes, overflowing tables, or formula errors (`doc_audit_xlsx`).
   - Adjust slide density, column widths, or chart sizing, regenerate, and re-verify before delivering the final file.
