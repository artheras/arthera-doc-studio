# Arthera Document Studio (`arthera-doc-studio`)

Standalone **Tier-2** Document Studio MCP server implementing a high-fidelity Office generation and visual self-inspection pipeline (Generate → LibreOffice PDF → Poppler PNG → Vision QA → Fix).

Designed to run either locally over `stdio`, remotely over `streamable-http` with Bearer token authentication, or as an independently deployable Docker container carrying LibreOffice + Poppler + CJK/Latin fonts—while keeping **Tier-1** zero-dependency Go OOXML exports in `aria-code` lightweight.

## Capabilities

- `doc_studio_capabilities`: Reports installed Python OOXML libraries (`openpyxl`, `python-docx`, `python-pptx`), `soffice` (LibreOffice), and `pdftoppm` (Poppler) availability and active workspace confinement root.
- `doc_build_xlsx`: Builds multi-sheet institutional Excel workbooks with Wall Street styling, live formulas, number formats, frozen panes, auto column widths, `Audit_Provenance` sheet, and optional LibreOffice Calc formula-error audit (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`).
- `doc_build_pptx`: Builds 16:9 widescreen decks with preset themes (`executive-slate`, `midnight-finance`, `clean-light`), cover slides, KPI card grids, styled native tables, two-column split slides, and embedded PNG charts.
- `doc_build_docx`: Builds executive Word reports with cover metadata, headers/footers, callout boxes, styled tables, embedded PNG charts, or `{{placeholder}}` template filling.
- `doc_render_visual_qa`: Converts `.pptx`, `.docx`, or `.xlsx` to PDF via `soffice --headless --convert-to pdf` and renders page PNGs via `pdftoppm -png -r 150` for Vision-in-the-loop layout inspection.

## Quick Start

### Local `stdio` MCP

```bash
pip install -e .
DOC_STUDIO_WORKSPACE=/path/to/workspace arthera-doc-studio --transport stdio
```

### Remote `streamable-http` MCP

Non-loopback binds (`0.0.0.0`, etc.) require `--auth-token` or `DOC_STUDIO_BEARER_TOKEN`:

```bash
DOC_STUDIO_BEARER_TOKEN="change-me" \
DOC_STUDIO_WORKSPACE=/workspace \
arthera-doc-studio --transport streamable-http --host 0.0.0.0 --port 8080
```

### Docker (with LibreOffice + Poppler + CJK Fonts)

```bash
docker build -t arthera-doc-studio:latest .
docker run --rm -i -v "$PWD:/workspace" arthera-doc-studio:latest
```
