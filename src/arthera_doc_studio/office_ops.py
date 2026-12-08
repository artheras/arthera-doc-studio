from __future__ import annotations

import hashlib
import importlib.util
import os
import re
import shutil
import subprocess
import tempfile
from bisect import bisect_right
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

# Preserved as a public list of common tokens; audits use the cell type.
FORMULA_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")

PPTX_THEMES: dict[str, dict[str, tuple[int, int, int]]] = {
    "executive-slate": {
        "bg": (248, 250, 252),
        "header_bg": (15, 23, 42),
        "accent": (37, 99, 235),
        "text": (15, 23, 42),
        "muted": (71, 85, 105),
        "card_bg": (255, 255, 255),
        "card_border": (203, 213, 225),
        "header_text": (255, 255, 255),
        "row_alt": (241, 245, 249),
    },
    "midnight-finance": {
        "bg": (15, 23, 42),
        "header_bg": (30, 41, 59),
        "accent": (56, 189, 248),
        "text": (241, 245, 249),
        "muted": (148, 163, 184),
        "card_bg": (30, 41, 59),
        "card_border": (51, 65, 85),
        "header_text": (255, 255, 255),
        "row_alt": (22, 33, 52),
    },
    "clean-light": {
        "bg": (255, 255, 255),
        "header_bg": (27, 54, 93),
        "accent": (14, 116, 144),
        "text": (17, 24, 39),
        "muted": (107, 114, 128),
        "card_bg": (249, 250, 251),
        "card_border": (229, 231, 235),
        "header_text": (255, 255, 255),
        "row_alt": (243, 244, 246),
    },
}


def get_workspace_root(workspace_root: str | Path | None = None) -> Path:
    """Return the resolved workspace root used for path confinement."""
    raw = workspace_root or os.environ.get("DOC_STUDIO_WORKSPACE") or os.getcwd()
    return Path(raw).expanduser().resolve()


def _file_digest_info(path: Path) -> tuple[str, int]:
    data = path.read_bytes()
    return hashlib.sha256(data).hexdigest(), len(data)


def resolve_workspace_path(
    raw_path: str | Path,
    *,
    workspace_root: str | Path | None = None,
    must_exist: bool = False,
) -> Path:
    """Resolve a path and enforce confinement within the configured workspace root."""
    if not str(raw_path).strip():
        raise ValueError("Path must not be empty.")
    root = get_workspace_root(workspace_root)
    candidate = Path(raw_path).expanduser()
    if not candidate.is_absolute():
        candidate = root / candidate
    resolved = candidate.resolve()
    if not resolved.is_relative_to(root):
        raise PermissionError(
            f"Path '{resolved}' escapes workspace root '{root}'."
        )
    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"Path does not exist: {resolved}")
    return resolved


def studio_capabilities(workspace_root: str | Path | None = None) -> dict[str, Any]:
    """Inspect installed Python OOXML libraries and LibreOffice/Poppler binaries."""
    libs = {
        "openpyxl": importlib.util.find_spec("openpyxl") is not None,
        "python_docx": importlib.util.find_spec("docx") is not None,
        "python_pptx": importlib.util.find_spec("pptx") is not None,
        "pillow": importlib.util.find_spec("PIL") is not None,
    }
    soffice = shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")
    return {
        "workspace_root": str(get_workspace_root(workspace_root)),
        "libraries": libs,
        "binaries": {
            "soffice": soffice,
            "pdftoppm": pdftoppm,
        },
        "visual_qa_ready": bool(soffice and pdftoppm),
        "formula_audit_ready": bool(soffice and libs["openpyxl"]),
    }


def _scan_workbook_for_errors(xlsx_path: Path) -> list[dict[str, Any]]:
    """Scan evaluated workbook cells for Excel/Calc formula error tokens."""
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    errors: list[dict[str, Any]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if cell.data_type == "e":
                        errors.append(
                            {
                                "sheet": sheet_name,
                                "cell": cell.coordinate,
                                "value": cell.value,
                            }
                        )
    finally:
        wb.close()
    return errors


def audit_xlsx_formulas(
    xlsx_path: str | Path,
    *,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Recalculate workbook with LibreOffice Calc (when installed) and check for formula errors."""
    target = resolve_workspace_path(xlsx_path, workspace_root=workspace_root, must_exist=True)
    soffice = shutil.which("soffice")
    if not soffice:
        return {
            "status": "skipped_no_soffice",
            "errors": [],
            "message": "LibreOffice (soffice) is not installed; formula recalculation skipped.",
        }

    with tempfile.TemporaryDirectory(prefix="doc_studio_audit_") as tmpdir:
        proc = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={(Path(tmpdir) / 'profile').as_uri()}",
                "--headless", "--convert-to", "xlsx", "--outdir", tmpdir, str(target),
            ],
            capture_output=True,
            text=True,
            timeout=60,
            check=False,
        )
        recalc_path = Path(tmpdir) / target.name
        if proc.returncode != 0 or not recalc_path.exists():
            return {
                "status": "audit_failed",
                "errors": [],
                "message": (proc.stderr or proc.stdout or "LibreOffice conversion failed").strip(),
            }
        errors = _scan_workbook_for_errors(recalc_path)
        return {
            "status": "errors_found" if errors else "passed",
            "errors": errors,
            "error_count": len(errors),
        }


def build_xlsx_workbook(
    output_path: str | Path,
    sheets: list[dict[str, Any]],
    *,
    title: str | None = None,
    provenance: dict[str, Any] | None = None,
    run_formula_audit: bool = True,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Build a styled institutional multi-sheet XLSX workbook with live formulas and audit sheet."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    if not sheets:
        raise ValueError("At least one sheet definition is required.")

    target = resolve_workspace_path(output_path, workspace_root=workspace_root)
    target.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    input_font = Font(name="Calibri", size=11, color="0000FF")
    formula_font = Font(name="Calibri", size=11, color="000000")
    link_font = Font(name="Calibri", size=11, color="008000")
    text_font = Font(name="Calibri", size=11, color="111827")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    total_formulas = 0
    sheet_summaries: list[dict[str, Any]] = []

    for spec in sheets:
        name = str(spec.get("name") or "Sheet").strip()[:31]
        ws = wb.create_sheet(title=name)
        headers: list[Any] = list(spec.get("headers") or [])
        rows: list[list[Any]] = list(spec.get("rows") or [])
        number_formats: dict[str, str] = dict(spec.get("number_formats") or {})
        col_widths: dict[str, float] = dict(spec.get("column_widths") or {})
        freeze_panes = spec.get("freeze_panes", "A2" if headers else None)

        start_row = 1
        if headers:
            for col_idx, header in enumerate(headers, start=1):
                cell = ws.cell(row=1, column=col_idx, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = cell_border
            ws.row_dimensions[1].height = 24
            start_row = 2

        formula_count = 0
        for row_offset, row_values in enumerate(rows):
            r_idx = start_row + row_offset
            is_alt = row_offset % 2 == 1
            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=r_idx, column=col_idx, value=val)
                cell.border = cell_border
                if is_alt:
                    cell.fill = zebra_fill

                col_letter = get_column_letter(col_idx)
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    total_formulas += 1
                    cell.font = link_font if "!" in val else formula_font
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell.font = input_font
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.font = text_font
                    cell.alignment = Alignment(horizontal="left", vertical="center")

                fmt = number_formats.get(col_letter) or number_formats.get(str(col_idx))
                if fmt:
                    cell.number_format = fmt

        if freeze_panes:
            ws.freeze_panes = str(freeze_panes)

        max_cols = max([len(headers)] + [len(r) for r in rows] + [1])
        for col_idx in range(1, max_cols + 1):
            col_letter = get_column_letter(col_idx)
            if col_letter in col_widths:
                ws.column_dimensions[col_letter].width = float(col_widths[col_letter])
                continue
            max_len = 10
            for r_idx in range(1, ws.max_row + 1):
                raw_val = ws.cell(row=r_idx, column=col_idx).value
                if raw_val is not None:
                    text = str(raw_val)
                    if text.startswith("="):
                        max_len = max(max_len, 14)
                    else:
                        max_len = max(max_len, min(len(text) + 4, 42))
            ws.column_dimensions[col_letter].width = max_len

        sheet_summaries.append(
            {
                "name": name,
                "rows": len(rows),
                "columns": max_cols,
                "formulas": formula_count,
            }
        )

    audit_ws = wb.create_sheet(title="Audit_Provenance")
    audit_rows = [
        ["Field", "Value"],
        ["Document Title", title or target.stem],
        ["Generated At (UTC)", datetime.now(timezone.utc).isoformat()],
        ["Total Sheets", len(sheets)],
        ["Total Formulas", total_formulas],
    ]
    if provenance:
        for k, v in provenance.items():
            audit_rows.append([str(k), str(v)])

    for r_idx, row_vals in enumerate(audit_rows, start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            cell = audit_ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = cell_border
            if r_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
            else:
                cell.font = text_font
    audit_ws.column_dimensions["A"].width = 26
    audit_ws.column_dimensions["B"].width = 56

    wb.save(target)
    wb.close()

    audit_result = (
        audit_xlsx_formulas(target, workspace_root=workspace_root)
        if run_formula_audit
        else {"status": "skipped_by_request", "errors": []}
    )
    digest, size_bytes = _file_digest_info(target)
    return {
        "ok": True,
        "output_path": str(target),
        "output_sha256": digest,
        "output_bytes": size_bytes,
        "sheets": sheet_summaries,
        "total_formulas": total_formulas,
        "formula_audit": audit_result,
    }


def _apply_slide_bg(slide: Any, rgb: tuple[int, int, int]) -> None:
    from pptx.dml.color import RGBColor

    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*rgb)


def _add_slide_header(
    slide: Any,
    title_text: str,
    palette: dict[str, tuple[int, int, int]],
    slide_width: Any,
) -> None:
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), slide_width, Inches(0.95)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(*palette["header_bg"])
    bar.line.fill.background()

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.95), slide_width, Inches(0.05)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(*palette["accent"])
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.18), Inches(12.1), Inches(0.65))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.name = "Calibri"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*palette["header_text"])


def build_pptx_deck(
    output_path: str | Path,
    slides: list[dict[str, Any]],
    *,
    title: str | None = None,
    subtitle: str | None = None,
    theme: str = "executive-slate",
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Build a 16:9 high-design PPTX deck with preset themes, KPI cards, tables, and charts."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    if theme not in PPTX_THEMES:
        raise ValueError(
            f"Unknown theme '{theme}'. Expected one of: {', '.join(PPTX_THEMES)}."
        )
    if not slides:
        raise ValueError("At least one slide definition is required.")

    palette = PPTX_THEMES[theme]
    target = resolve_workspace_path(output_path, workspace_root=workspace_root)
    target.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for idx, spec in enumerate(slides, start=1):
        slide = prs.slides.add_slide(blank_layout)
        _apply_slide_bg(slide, palette["bg"])
        layout = str(spec.get("layout") or ("cover" if idx == 1 and spec.get("subtitle") else "bullets"))
        slide_title = str(spec.get("title") or title or f"Slide {idx}")

        if layout == "cover":
            band = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.45), prs.slide_height
            )
            band.fill.solid()
            band.fill.fore_color.rgb = RGBColor(*palette["accent"])
            band.line.fill.background()

            tb = slide.shapes.add_textbox(Inches(1.1), Inches(2.1), Inches(11.2), Inches(1.6))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = slide_title
            p.font.name = "Calibri"
            p.font.size = Pt(40)
            p.font.bold = True
            p.font.color.rgb = RGBColor(*palette["text"])

            sub_text = str(spec.get("subtitle") or subtitle or "")
            if sub_text:
                sub_box = slide.shapes.add_textbox(
                    Inches(1.1), Inches(3.85), Inches(10.8), Inches(1.2)
                )
                stf = sub_box.text_frame
                stf.word_wrap = True
                sp = stf.paragraphs[0]
                sp.text = sub_text
                sp.font.name = "Calibri"
                sp.font.size = Pt(20)
                sp.font.color.rgb = RGBColor(*palette["muted"])
            continue

        _add_slide_header(slide, slide_title, palette, prs.slide_width)

        if layout == "kpis":
            cards: list[dict[str, Any]] = list(spec.get("kpis") or [])[:4]
            if cards:
                gap = 0.35
                total_w = 12.1
                card_w = (total_w - gap * (len(cards) - 1)) / len(cards)
                for c_idx, card in enumerate(cards):
                    left = 0.6 + c_idx * (card_w + gap)
                    shape = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE,
                        Inches(left),
                        Inches(1.45),
                        Inches(card_w),
                        Inches(2.5),
                    )
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGBColor(*palette["card_bg"])
                    shape.line.color.rgb = RGBColor(*palette["card_border"])

                    tf = shape.text_frame
                    tf.word_wrap = True
                    p0 = tf.paragraphs[0]
                    p0.text = str(card.get("label") or "")
                    p0.alignment = PP_ALIGN.CENTER
                    p0.font.name = "Calibri"
                    p0.font.size = Pt(14)
                    p0.font.color.rgb = RGBColor(*palette["muted"])

                    p1 = tf.add_paragraph()
                    p1.text = str(card.get("value") or "")
                    p1.alignment = PP_ALIGN.CENTER
                    p1.font.name = "Calibri"
                    p1.font.size = Pt(30)
                    p1.font.bold = True
                    p1.font.color.rgb = RGBColor(*palette["accent"])

                    if card.get("delta"):
                        p2 = tf.add_paragraph()
                        p2.text = str(card["delta"])
                        p2.alignment = PP_ALIGN.CENTER
                        p2.font.name = "Calibri"
                        p2.font.size = Pt(13)
                        p2.font.color.rgb = RGBColor(*palette["text"])

            takeaway = spec.get("takeaway")
            if takeaway:
                tb = slide.shapes.add_textbox(Inches(0.6), Inches(4.4), Inches(12.1), Inches(2.2))
                tf = tb.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = str(takeaway)
                p.font.name = "Calibri"
                p.font.size = Pt(16)
                p.font.color.rgb = RGBColor(*palette["text"])

        elif layout == "table":
            headers = list(spec.get("headers") or [])
            rows = list(spec.get("rows") or [])
            n_rows = len(rows) + (1 if headers else 0)
            n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
            if n_rows > 0:
                table_shape = slide.shapes.add_table(
                    n_rows, n_cols, Inches(0.6), Inches(1.35), Inches(12.1), Inches(min(5.2, 0.55 * n_rows + 0.3))
                )
                table = table_shape.table
                r_cursor = 0
                if headers:
                    for c_idx, h in enumerate(headers):
                        cell = table.cell(0, c_idx)
                        cell.text = str(h)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(*palette["header_bg"])
                        for p in cell.text_frame.paragraphs:
                            p.font.name = "Calibri"
                            p.font.size = Pt(13)
                            p.font.bold = True
                            p.font.color.rgb = RGBColor(*palette["header_text"])
                    r_cursor = 1

                for r_off, row_vals in enumerate(rows):
                    for c_idx in range(n_cols):
                        val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                        cell = table.cell(r_cursor + r_off, c_idx)
                        cell.text = str(val)
                        cell.fill.solid()
                        bg = palette["row_alt"] if r_off % 2 == 1 else palette["card_bg"]
                        cell.fill.fore_color.rgb = RGBColor(*bg)
                        for p in cell.text_frame.paragraphs:
                            p.font.name = "Calibri"
                            p.font.size = Pt(12)
                            p.font.color.rgb = RGBColor(*palette["text"])

        elif layout == "two_column":
            cols = [
                ("left", spec.get("left_title", ""), spec.get("left_bullets") or [], 0.6),
                ("right", spec.get("right_title", ""), spec.get("right_bullets") or [], 6.85),
            ]
            for _, col_title, col_bullets, left_in in cols:
                card = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(left_in),
                    Inches(1.35),
                    Inches(5.85),
                    Inches(5.45),
                )
                card.fill.solid()
                card.fill.fore_color.rgb = RGBColor(*palette["card_bg"])
                card.line.color.rgb = RGBColor(*palette["card_border"])
                tf = card.text_frame
                tf.word_wrap = True
                p0 = tf.paragraphs[0]
                p0.text = str(col_title)
                p0.font.name = "Calibri"
                p0.font.size = Pt(18)
                p0.font.bold = True
                p0.font.color.rgb = RGBColor(*palette["accent"])
                for item in col_bullets:
                    bp = tf.add_paragraph()
                    bp.text = f"• {item}"
                    bp.font.name = "Calibri"
                    bp.font.size = Pt(14)
                    bp.font.color.rgb = RGBColor(*palette["text"])

        elif layout == "chart":
            img_raw = spec.get("image_path")
            if img_raw:
                img_path = resolve_workspace_path(
                    str(img_raw), workspace_root=workspace_root, must_exist=True
                )
                slide.shapes.add_picture(
                    str(img_path), Inches(0.6), Inches(1.35), width=Inches(8.2)
                )
            notes_bullets = list(spec.get("bullets") or [])
            if notes_bullets:
                tb = slide.shapes.add_textbox(Inches(9.1), Inches(1.45), Inches(3.6), Inches(5.3))
                tf = tb.text_frame
                tf.word_wrap = True
                for b_idx, item in enumerate(notes_bullets):
                    p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
                    p.text = f"• {item}"
                    p.font.name = "Calibri"
                    p.font.size = Pt(14)
                    p.font.color.rgb = RGBColor(*palette["text"])

        else:
            bullets = list(spec.get("bullets") or [])
            tb = slide.shapes.add_textbox(Inches(0.7), Inches(1.4), Inches(11.9), Inches(5.4))
            tf = tb.text_frame
            tf.word_wrap = True
            for b_idx, item in enumerate(bullets):
                p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
                p.text = f"• {item}"
                p.font.name = "Calibri"
                p.font.size = Pt(18)
                p.font.color.rgb = RGBColor(*palette["text"])

    prs.save(target)
    digest, size_bytes = _file_digest_info(target)
    return {
        "ok": True,
        "output_path": str(target),
        "output_sha256": digest,
        "output_bytes": size_bytes,
        "slide_count": len(slides),
        "theme": theme,
    }


def _replace_placeholders_in_doc(doc: Any, replacements: dict[str, str]) -> int:
    """Fill body text without rewriting the other formatting runs."""
    from docx.oxml.ns import qn
    from docx.text.hyperlink import Hyperlink
    from docx.text.run import Run

    tokens = {"{{" + key + "}}": str(value) for key, value in replacements.items()}
    if not tokens:
        return 0
    pattern = re.compile("|".join(re.escape(token) for token in tokens))
    plain_tags = {qn(tag) for tag in ("w:rPr", "w:t", "w:tab", "w:cr")}
    break_tag = qn("w:br")

    def is_text_run(item: Any) -> bool:
        return isinstance(item, Run) and all(
            child.tag in plain_tags or (child.tag == break_tag and not child.attrib)
            for child in item._r
        )

    def replace_group(runs: list[Run]) -> int:
        if not runs:
            return 0
        starts = []
        text = []
        offset = 0
        for run in runs:
            starts.append(offset)
            text.append(run.text)
            offset += len(text[-1])
        matches = list(pattern.finditer("".join(text)))
        # Replacing backwards leaves all earlier original offsets unchanged.
        for match in reversed(matches):
            start, end = match.span()
            first = bisect_right(starts, start) - 1
            last = bisect_right(starts, end - 1) - 1
            prefix = runs[first].text[: start - starts[first]]
            suffix = runs[last].text[end - starts[last] :]
            value = tokens[match.group()]
            if first == last:
                runs[first].text = prefix + value + suffix
            else:
                runs[first].text = prefix + value
                for run in runs[first + 1 : last]:
                    run.text = ""
                runs[last].text = suffix
        return len(matches)

    def replace_runs(items: Any) -> int:
        group: list[Run] = []
        count = 0
        for item in items:
            if is_text_run(item):
                if item.text:
                    group.append(item)
            else:
                # Treat hyperlinks and non-text runs (fields, images, page breaks)
                # as boundaries; they must not be flattened into surrounding text.
                count += replace_group(group)
                group.clear()
                if isinstance(item, Hyperlink):
                    count += replace_runs(item.runs)
        return count + replace_group(group)

    seen_cells = set()

    def replace_container(container: Any) -> int:
        count = sum(replace_runs(p.iter_inner_content()) for p in container.paragraphs)
        for table in container.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc not in seen_cells:
                        seen_cells.add(cell._tc)
                        count += replace_container(cell)
        return count

    return replace_container(doc)


def build_docx_report(
    output_path: str | Path,
    *,
    sections: list[dict[str, Any]] | None = None,
    title: str | None = None,
    subtitle: str | None = None,
    author: str | None = None,
    template_path: str | Path | None = None,
    replacements: dict[str, str] | None = None,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Build an executive DOCX report or fill an existing DOCX template."""
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor

    target = resolve_workspace_path(output_path, workspace_root=workspace_root)
    target.parent.mkdir(parents=True, exist_ok=True)

    replaced_count = 0
    if template_path:
        tpl = resolve_workspace_path(
            template_path, workspace_root=workspace_root, must_exist=True
        )
        doc = Document(str(tpl))
        if replacements:
            replaced_count = _replace_placeholders_in_doc(doc, replacements)
    else:
        doc = Document()
        if title:
            h = doc.add_heading(title, level=0)
            for run in h.runs:
                run.font.color.rgb = RGBColor(27, 54, 93)
        if subtitle:
            sp = doc.add_paragraph(subtitle)
            for run in sp.runs:
                run.font.size = Pt(13)
                run.font.color.rgb = RGBColor(71, 85, 105)
        if author:
            ap = doc.add_paragraph(
                f"Prepared by {author} • {datetime.now(timezone.utc).strftime('%Y-%m-%d')}"
            )
            for run in ap.runs:
                run.font.size = Pt(10)
                run.font.color.rgb = RGBColor(100, 116, 139)

        header = doc.sections[0].header
        if header.paragraphs:
            header.paragraphs[0].text = title or "Executive Report"
        footer = doc.sections[0].footer
        if footer.paragraphs:
            footer.paragraphs[0].text = "Generated by Arthera Document Studio"

    for sec in sections or []:
        heading = sec.get("heading")
        if heading:
            doc.add_heading(str(heading), level=int(sec.get("level", 1)))

        for para in sec.get("paragraphs") or []:
            doc.add_paragraph(str(para))

        for bullet in sec.get("bullets") or []:
            doc.add_paragraph(str(bullet), style="List Bullet")

        callout = sec.get("callout")
        if callout:
            table = doc.add_table(rows=1, cols=1)
            table.style = "Table Grid"
            cell = table.cell(0, 0)
            cell.text = str(callout)

        table_spec = sec.get("table")
        if table_spec:
            headers = list(table_spec.get("headers") or [])
            rows = list(table_spec.get("rows") or [])
            n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
            n_rows = len(rows) + (1 if headers else 0)
            if n_rows > 0:
                t = doc.add_table(rows=n_rows, cols=n_cols)
                t.style = "Table Grid"
                r_cursor = 0
                if headers:
                    for c_idx, h_val in enumerate(headers):
                        cell = t.cell(0, c_idx)
                        cell.text = str(h_val)
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.bold = True
                    r_cursor = 1
                for r_off, row_vals in enumerate(rows):
                    for c_idx in range(n_cols):
                        val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                        t.cell(r_cursor + r_off, c_idx).text = str(val)

        chart_img = sec.get("chart_image")
        if chart_img:
            img_path = resolve_workspace_path(
                str(chart_img), workspace_root=workspace_root, must_exist=True
            )
            doc.add_picture(str(img_path), width=Inches(6.0))

    doc.save(target)
    digest, size_bytes = _file_digest_info(target)
    return {
        "ok": True,
        "output_path": str(target),
        "output_sha256": digest,
        "output_bytes": size_bytes,
        "sections_added": len(sections or []),
        "placeholders_replaced": replaced_count,
    }


def render_visual_qa(
    input_path: str | Path,
    *,
    output_dir: str | Path | None = None,
    dpi: int = 150,
    max_pages: int = 12,
    workspace_root: str | Path | None = None,
) -> dict[str, Any]:
    """Convert DOCX/PPTX/XLSX to PDF via LibreOffice and render page PNGs via pdftoppm."""
    source = resolve_workspace_path(
        input_path, workspace_root=workspace_root, must_exist=True
    )
    if output_dir is None:
        out_dir = source.parent / f"{source.stem}_qa_pages"
    else:
        out_dir = resolve_workspace_path(output_dir, workspace_root=workspace_root)
    out_dir.mkdir(parents=True, exist_ok=True)

    soffice = shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")
    missing = [name for name, path in (("soffice", soffice), ("pdftoppm", pdftoppm)) if not path]
    if missing:
        return {
            "ok": False,
            "error": "missing_dependency",
            "missing": missing,
            "message": (
                f"Visual QA requires {', '.join(missing)}. "
                "Install LibreOffice and poppler-utils or run via the arthera-doc-studio Docker image."
            ),
        }

    assert soffice is not None and pdftoppm is not None
    with tempfile.TemporaryDirectory(prefix=".doc-studio-", dir=out_dir) as tmpdir:
        pdf_proc = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={(Path(tmpdir) / 'profile').as_uri()}",
                "--headless", "--convert-to", "pdf", "--outdir", tmpdir, str(source),
            ],
            capture_output=True,
            text=True,
            timeout=90,
            check=False,
        )
        pdf_path = Path(tmpdir) / f"{source.stem}.pdf"
        if pdf_proc.returncode != 0 or not pdf_path.exists():
            return {
                "ok": False,
                "error": "soffice_failed",
                "message": (pdf_proc.stderr or pdf_proc.stdout or "PDF conversion failed").strip(),
            }

        prefix = Path(tmpdir) / "page"
        png_proc = subprocess.run(
            [pdftoppm, "-png", "-r", str(int(dpi)), str(pdf_path), str(prefix)],
            capture_output=True,
            text=True,
            timeout=90,
            check=False,
        )
        if png_proc.returncode != 0:
            return {
                "ok": False,
                "error": "pdftoppm_failed",
                "message": (png_proc.stderr or png_proc.stdout or "PNG rendering failed").strip(),
            }

        # Only the current conversion counts. A reused output directory may
        # hold extra PNGs from an earlier, longer version of the document.
        all_pages = sorted(
            Path(tmpdir).glob("page-*.png"),
            key=lambda page: int(page.stem.removeprefix("page-")),
        )
        if not all_pages:
            return {
                "ok": False,
                "error": "pdftoppm_failed",
                "message": "PNG rendering produced no pages.",
            }
        bounded_pages = []
        for page in all_pages[: max(1, int(max_pages))]:
            path = out_dir / f"{source.stem}_{page.name}"
            page.replace(path)
            bounded_pages.append(path)

    pil_image = None
    if importlib.util.find_spec("PIL") is not None:
        from PIL import Image as pil_image  # type: ignore[no-redef]

    page_records: list[dict[str, Any]] = []
    for idx, page_path in enumerate(bounded_pages, start=1):
        rec: dict[str, Any] = {"page": idx, "path": str(page_path)}
        if pil_image is not None:
            with pil_image.open(page_path) as im:
                rec["width"], rec["height"] = im.size
        page_records.append(rec)

    return {
        "ok": True,
        "input_path": str(source),
        "output_dir": str(out_dir),
        "dpi": int(dpi),
        "total_pages": len(all_pages),
        "returned_pages": len(page_records),
        "pages": page_records,
    }
