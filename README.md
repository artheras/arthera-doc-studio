# Arthera Document Studio (`arthera-doc-studio`)

High-fidelity Office MCP Server (`.xlsx` / `.pptx` / `.docx`) with **LibreOffice Calc formula auditing** and **Poppler visual self-inspection**.

Implements the **Tier-2** Claude-style document generation pipeline while keeping `aria-code`'s built-in Go OOXML tools (`export_xlsx`, `export_docx`, `export_pptx`) lightweight and zero-dependency:

```mermaid
flowchart LR
    A[Generate OOXML<br/>XLSX / PPTX / DOCX] --> B[LibreOffice Headless<br/>Calc Recalc & PDF]
    B --> C[Poppler pdftoppm<br/>Page PNGs @ 150 DPI]
    C --> D[Vision Self-Inspection<br/>Detect Clipping / Overlap / Errors]
    D -->|Fix & Re-export| A
```

---

## MCP Tools Reference

Formula audits distinguish actual spreadsheet error cells from text that quotes
an error code. Visual QA counts and returns only pages from the current render,
even when reusing an output directory.


| Tool | Purpose | Key Inputs | Degradation without `soffice` / `pdftoppm` |
| :--- | :--- | :--- | :--- |
| `doc_studio_capabilities` | Inspect runtime libraries, binaries, and active workspace root | — | Reports `visual_qa_ready: false` |
| `doc_build_xlsx` | Build styled multi-sheet Excel workbooks with live formulas & `Audit_Provenance` | `output_path`, `sheets`, `title`, `provenance`, `run_formula_audit` | Builds `.xlsx` normally; `formula_audit.status = "skipped_no_soffice"` |
| `doc_audit_xlsx` | Recalculate an existing `.xlsx` via LibreOffice Calc and scan for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!` | `xlsx_path` | Returns `skipped_no_soffice` |
| `doc_build_pptx` | Build 16:9 widescreen decks (`executive-slate`, `midnight-finance`, `clean-light`) with `cover`, `kpis`, `table`, `two_column`, `chart`, `bullets` slides | `output_path`, `slides`, `theme`, `title`, `subtitle` | Full `.pptx` generation (pure Python) |
| `doc_build_docx` | Build executive Word reports (cover, callouts, tables, charts) or fill `{{placeholder}}` templates | `output_path`, `sections`, `template_path`, `replacements` | Full `.docx` generation (pure Python) |
| `doc_inspect` | Inspect sheets/headers, slides/notes/layouts, headings, and `{{placeholders}}` of existing Office files | `input_path` | Full inspection (pure Python) |
| `doc_edit_xlsx` | Incrementally edit cells/formulas or append rows in an existing `.xlsx` while preserving formatting | `input_path`, `output_path`, `cell_edits`, `append_rows`, `run_formula_audit` | Edits `.xlsx` normally; `formula_audit.status = "skipped_no_soffice"` |
| `doc_edit_pptx` | Incrementally edit an existing `.pptx` (replace text, update slides/notes, append slides using existing layouts) | `input_path`, `output_path`, `text_replacements`, `slide_updates`, `append_slides` | Full `.pptx` editing (pure Python) |
| `doc_edit_docx` | Incrementally edit an existing `.docx` (replace placeholders or append sections) while preserving styles | `input_path`, `output_path`, `replacements`, `append_sections` | Full `.docx` editing (pure Python) |
| `doc_render_visual_qa` | Convert `.pptx` / `.docx` / `.xlsx` → PDF → bounded page PNGs for Vision inspection | `input_path`, `output_dir`, `dpi`, `max_pages` | Returns `ok: false`, `error: "missing_dependency"` |

---

## Fill an existing report template

In Word, put plain-text tokens such as `{{company}}` and `{{gross_margin}}`
in the document body or in a table cell. Request `doc_build_docx` with these
arguments (all file paths are relative to your workspace):

```json
{
  "template_path": "templates/review.docx",
  "output_path": "output/review.docx",
  "replacements": {"company": "Example Lab", "gross_margin": "74.99%"}
}
```

The values in this example are synthetic. Tokens can span normal Word text
runs: replacement text uses the formatting of the token's first character.
Surrounding emphasis and links stay in place. Replacements are literal (not
recursively expanded); the response reports `placeholders_replaced`. Treat
tokens split across paragraphs, drawings, or fields as unsupported. For this
tool, use body text rather than header/footer tokens. Preview the resulting
document with `doc_render_visual_qa` before sharing it.

## Client Setup

### 1. Claude Desktop / Claude Code (Docker `stdio`, Recommended for Visual QA)

Docker bundles Python 3.12, LibreOffice, Poppler (`pdftoppm`), and Noto CJK / DejaVu fonts out of the box:

```bash
docker build -t arthera-doc-studio:latest .
```

Add to `claude_desktop_config.json` or `.mcp.json`:

```json
{
  "mcpServers": {
    "arthera-doc-studio": {
      "command": "docker",
      "args": [
        "run", "--rm", "-i",
        "-v", "/path/to/your/workspace:/workspace",
        "arthera-doc-studio:latest"
      ]
    }
  }
}
```

### 2. Local Python `stdio` (`aria-code`, Claude Code, Codex CLI)

```bash
pip install -e .
```

```json
{
  "mcpServers": {
    "arthera-doc-studio": {
      "command": "arthera-doc-studio",
      "args": ["--transport", "stdio"],
      "env": {
        "DOC_STUDIO_WORKSPACE": "/path/to/your/workspace"
      }
    }
  }
}
```

> **Note for `aria-code` users**: Cloning this repository alongside `aria-code` as `../arthera-doc-studio` (with a `.venv`) enables automatic MCP discovery by `aria-native` with zero manual configuration.

### 3. Remote `streamable-http` (ChatGPT Connectors / Cloud Run)

Non-loopback binds (`0.0.0.0`, etc.) **refuse to start** unless `--auth-token` or `DOC_STUDIO_BEARER_TOKEN` is set:

```bash
DOC_STUDIO_BEARER_TOKEN="replace-with-strong-secret" \
DOC_STUDIO_WORKSPACE="/workspace" \
arthera-doc-studio --transport streamable-http --host 0.0.0.0 --port 8080
```

For multi-user public ChatGPT Connectors or Claude Web Connectors, front the service with HTTPS and an OAuth 2.1 (PKCE) proxy/gateway.

---

## Environment & Security Model

| Variable | Default | Behavior |
| :--- | :--- | :--- |
| `DOC_STUDIO_WORKSPACE` | Current working directory | All input, output, template, chart, and QA directory paths are resolved and strictly confined inside this root (`PermissionError` on traversal). |
| `DOC_STUDIO_BEARER_TOKEN` | Unset | Required when binding `streamable-http` on non-loopback hosts; validated with constant-time `hmac.compare_digest`. |

---

## Agent Skill & Development

- **Workflow Skill**: [`skills/document-studio/SKILL.md`](./skills/document-studio/SKILL.md) instructs agents to follow `doc_studio_capabilities` → Generate → `doc_render_visual_qa` → Vision Inspect → Fix.
- **Run tests locally**:

```bash
pip install -e ".[dev]"
pytest -q
```
