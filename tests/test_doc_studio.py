from __future__ import annotations

import asyncio
import json
import sys
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from docx import Document
from PIL import Image
from pptx import Presentation

SRC_DIR = Path(__file__).resolve().parents[1] / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from arthera_doc_studio.office_ops import (  # noqa: E402
    _scan_workbook_for_errors,
    audit_xlsx_formulas,
    build_docx_report,
    build_pptx_deck,
    build_xlsx_workbook,
    render_visual_qa,
    resolve_workspace_path,
    studio_capabilities,
)
from arthera_doc_studio.server import (  # noqa: E402
    _wrap_bearer_auth,
    handle_jsonrpc_message,
    main as server_main,
)


def _make_sample_png(path: Path) -> Path:
    img = Image.new("RGB", (320, 180), color=(37, 99, 235))
    img.save(path)
    return path


def test_workspace_path_confinement(tmp_path: Path) -> None:
    inside = resolve_workspace_path("reports/q4.xlsx", workspace_root=tmp_path)
    assert inside == (tmp_path / "reports" / "q4.xlsx").resolve()

    with pytest.raises(PermissionError):
        resolve_workspace_path("../escape.xlsx", workspace_root=tmp_path)

    with pytest.raises(PermissionError):
        resolve_workspace_path("/etc/passwd", workspace_root=tmp_path)


def test_studio_capabilities_reports_libraries(tmp_path: Path) -> None:
    caps = studio_capabilities(workspace_root=tmp_path)
    assert caps["workspace_root"] == str(tmp_path.resolve())
    assert caps["libraries"]["openpyxl"] is True
    assert caps["libraries"]["python_docx"] is True
    assert caps["libraries"]["python_pptx"] is True
    assert "soffice" in caps["binaries"]
    assert "pdftoppm" in caps["binaries"]


def test_build_xlsx_workbook_with_formulas_and_provenance(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr("arthera_doc_studio.office_ops.shutil.which", lambda _: None)
    out = tmp_path / "model.xlsx"
    res = build_xlsx_workbook(
        output_path="model.xlsx",
        title="Q4 Operating Model",
        provenance={"Source": "Internal Ledger", "Owner": "FP&A"},
        sheets=[
            {
                "name": "P&L",
                "headers": ["Line Item", "FY25", "FY26", "YoY"],
                "rows": [
                    ["Revenue", 1000, 1250, "=(C2-B2)/B2"],
                    ["COGS", 400, 475, "=(C3-B3)/B3"],
                    ["Gross Profit", "=B2-B3", "=C2-C3", "=(C4-B4)/B4"],
                ],
                "number_formats": {"B": "$#,##0", "C": "$#,##0", "D": "0.0%"},
            }
        ],
        workspace_root=tmp_path,
    )
    assert res["ok"] is True
    assert len(res["output_sha256"]) == 64
    assert res["output_bytes"] > 0
    assert res["total_formulas"] == 5
    assert res["formula_audit"]["status"] == "skipped_no_soffice"

    wb = openpyxl.load_workbook(out, data_only=False)
    try:
        assert "P&L" in wb.sheetnames
        assert "Audit_Provenance" in wb.sheetnames
        assert wb["P&L"]["D2"].value == "=(C2-B2)/B2"
        assert wb["P&L"]["B4"].value == "=B2-B3"
    finally:
        wb.close()


def test_scan_workbook_for_formula_errors(tmp_path: Path) -> None:
    bad_path = tmp_path / "broken.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Calc"
    ws["A1"] = 10
    ws["B1"] = "#DIV/0!"
    ws["C2"] = "#REF!"
    wb.save(bad_path)
    wb.close()

    errors = _scan_workbook_for_errors(bad_path)
    assert len(errors) == 2
    assert {e["cell"] for e in errors} == {"B1", "C2"}


def test_build_pptx_deck_all_layouts(tmp_path: Path) -> None:
    chart_png = _make_sample_png(tmp_path / "chart.png")
    res = build_pptx_deck(
        output_path="deck.pptx",
        title="FY26 Board Update",
        subtitle="Executive Summary",
        theme="midnight-finance",
        slides=[
            {"layout": "cover", "title": "FY26 Board Update", "subtitle": "Q4 Review"},
            {
                "layout": "kpis",
                "title": "Headline Metrics",
                "kpis": [
                    {"label": "ARR", "value": "$48.2M", "delta": "+32% YoY"},
                    {"label": "NDR", "value": "118%", "delta": "+4 pts"},
                ],
                "takeaway": "Enterprise expansion drove NRR outperformance.",
            },
            {
                "layout": "table",
                "title": "Segment Breakdown",
                "headers": ["Segment", "Revenue", "Margin"],
                "rows": [["Enterprise", "$32M", "78%"], ["Mid-Market", "$16M", "71%"]],
            },
            {
                "layout": "two_column",
                "title": "Priorities & Risks",
                "left_title": "Priorities",
                "left_bullets": ["Expand EMEA", "Launch v2"],
                "right_title": "Risks",
                "right_bullets": ["FX headwinds", "Longer cycles"],
            },
            {
                "layout": "chart",
                "title": "ARR Trajectory",
                "image_path": str(chart_png),
                "bullets": ["Consistent quarterly acceleration"],
            },
            {
                "layout": "bullets",
                "title": "Next Steps",
                "bullets": ["Approve FY26 hiring plan"],
            },
        ],
        workspace_root=tmp_path,
    )
    assert res["ok"] is True
    assert res["slide_count"] == 6

    prs = Presentation(str(tmp_path / "deck.pptx"))
    assert len(prs.slides) == 6
    assert round(prs.slide_width.inches, 2) == 13.33

    with pytest.raises(ValueError):
        build_pptx_deck("bad.pptx", [{"title": "x"}], theme="unknown", workspace_root=tmp_path)


def test_build_docx_report_and_template_fill(tmp_path: Path) -> None:
    chart_png = _make_sample_png(tmp_path / "rev.png")
    res = build_docx_report(
        output_path="memo.docx",
        title="Q4 Investment Memo",
        subtitle="Confidential",
        author="Research Team",
        sections=[
            {
                "heading": "Executive Summary",
                "paragraphs": ["Revenue grew 32% YoY."],
                "bullets": ["Strong cash conversion"],
                "callout": "Recommendation: Approve Phase 2 allocation.",
                "table": {
                    "headers": ["Metric", "Value"],
                    "rows": [["IRR", "24.5%"]],
                },
                "chart_image": str(chart_png),
            }
        ],
        workspace_root=tmp_path,
    )
    assert res["ok"] is True
    assert res["sections_added"] == 1

    # Template filling mode
    tpl_path = tmp_path / "template.docx"
    tpl_doc = Document()
    tpl_doc.add_paragraph("Prepared for {{client_name}} on {{date}}.")
    t = tpl_doc.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "Target"
    t.cell(0, 1).text = "{{target_price}}"
    tpl_doc.save(tpl_path)

    filled_res = build_docx_report(
        output_path="filled.docx",
        template_path="template.docx",
        replacements={
            "client_name": "Acme Corp",
            "date": "2026-11-28",
            "target_price": "$142.00",
        },
        workspace_root=tmp_path,
    )
    assert filled_res["placeholders_replaced"] == 3
    filled_doc = Document(str(tmp_path / "filled.docx"))
    assert filled_doc.paragraphs[0].text == "Prepared for Acme Corp on 2026-11-28."
    assert filled_doc.tables[0].cell(0, 1).text == "$142.00"


def test_render_visual_qa_missing_and_mocked(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src = tmp_path / "sample.pptx"
    src.write_bytes(b"placeholder")

    monkeypatch.setattr("arthera_doc_studio.office_ops.shutil.which", lambda _: None)
    missing_res = render_visual_qa("sample.pptx", workspace_root=tmp_path)
    assert missing_res["ok"] is False
    assert missing_res["error"] == "missing_dependency"
    assert set(missing_res["missing"]) == {"soffice", "pdftoppm"}

    # Mock soffice and pdftoppm execution
    monkeypatch.setattr(
        "arthera_doc_studio.office_ops.shutil.which",
        lambda name: f"/usr/bin/{name}",
    )

    class _Proc:
        returncode = 0
        stdout = ""
        stderr = ""

    def fake_run(cmd: list[str], **_kwargs: Any) -> _Proc:
        if cmd[0].endswith("soffice"):
            outdir = Path(cmd[cmd.index("--outdir") + 1])
            (outdir / "sample.pdf").write_bytes(b"%PDF-1.4")
        elif cmd[0].endswith("pdftoppm"):
            prefix = Path(cmd[-1])
            _make_sample_png(Path(f"{prefix}-1.png"))
            _make_sample_png(Path(f"{prefix}-2.png"))
        return _Proc()

    monkeypatch.setattr("arthera_doc_studio.office_ops.subprocess.run", fake_run)
    qa_res = render_visual_qa("sample.pptx", workspace_root=tmp_path)
    assert qa_res["ok"] is True
    assert qa_res["total_pages"] == 2
    assert qa_res["pages"][0]["width"] == 320
    assert qa_res["pages"][0]["height"] == 180


def test_bearer_auth_and_non_loopback_guard() -> None:
    with pytest.raises(SystemExit):
        server_main(["--transport", "streamable-http", "--host", "0.0.0.0"])

    async def dummy_app(_scope: Any, _receive: Any, send: Any) -> None:
        await send({"type": "http.response.start", "status": 200, "headers": []})
        await send({"type": "http.response.body", "body": b"ok"})

    wrapped = _wrap_bearer_auth(dummy_app, "secret-token")

    async def _call(auth_header: str | None) -> int:
        status_holder: list[int] = []

        async def receive() -> dict[str, Any]:
            return {"type": "http.request", "body": b""}

        async def send(msg: dict[str, Any]) -> None:
            if msg["type"] == "http.response.start":
                status_holder.append(msg["status"])

        headers = [(b"authorization", auth_header.encode())] if auth_header else []
        await wrapped({"type": "http", "headers": headers}, receive, send)
        return status_holder[0]

    assert asyncio.run(_call(None)) == 401
    assert asyncio.run(_call("Bearer wrong")) == 401
    assert asyncio.run(_call("Bearer secret-token")) == 200


def test_jsonrpc_fallback_dispatch(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("DOC_STUDIO_WORKSPACE", str(tmp_path))
    init_resp = handle_jsonrpc_message({"jsonrpc": "2.0", "id": 1, "method": "initialize"})
    assert init_resp is not None
    assert init_resp["result"]["serverInfo"]["name"] == "arthera-doc-studio"

    list_resp = handle_jsonrpc_message({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    assert list_resp is not None
    tool_names = {t["name"] for t in list_resp["result"]["tools"]}
    assert "doc_build_xlsx" in tool_names
    assert "doc_render_visual_qa" in tool_names

    call_resp = handle_jsonrpc_message(
        {
            "jsonrpc": "2.0",
            "id": 3,
            "method": "tools/call",
            "params": {"name": "doc_studio_capabilities", "arguments": {}},
        }
    )
    assert call_resp is not None
    payload = json.loads(call_resp["result"]["content"][0]["text"])
    assert payload["workspace_root"] == str(tmp_path.resolve())


def test_formula_scan_distinguishes_text_from_real_error_cells(tmp_path: Path) -> None:
    path = tmp_path / "research.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Historical #N/A in supplied data"
    ws["A2"] = "#N/A"
    ws["A2"].data_type = "s"  # Excel's literal text cell, not an evaluated error.
    ws["A3"] = "#NULL!"
    ws["A4"] = "#DIV/0!"
    wb.save(path)
    wb.close()

    errors = _scan_workbook_for_errors(path)
    assert [(error["cell"], error["value"]) for error in errors] == [
        ("A3", "#NULL!"),
        ("A4", "#DIV/0!"),
    ]


def test_visual_qa_excludes_stale_pages_from_previous_render(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import subprocess

    (tmp_path / "report.pptx").write_bytes(b"document")
    output_dir = tmp_path / "report_qa_pages"
    output_dir.mkdir()
    _make_sample_png(output_dir / "report_page-2.png")

    def fake_run(cmd: list[str], **_kwargs: Any) -> subprocess.CompletedProcess[str]:
        if cmd[0].endswith("soffice"):
            outdir = Path(cmd[cmd.index("--outdir") + 1])
            (outdir / "report.pdf").write_bytes(b"%PDF-1.4")
        else:
            _make_sample_png(Path(f"{cmd[-1]}-1.png"))
        return subprocess.CompletedProcess(cmd, 0, "", "")

    monkeypatch.setattr("arthera_doc_studio.office_ops.shutil.which", lambda name: name)
    monkeypatch.setattr("arthera_doc_studio.office_ops.subprocess.run", fake_run)
    result = render_visual_qa("report.pptx", workspace_root=tmp_path)
    assert result["ok"]
    assert result["total_pages"] == result["returned_pages"] == 1
    assert result["pages"][0]["path"] == str(output_dir / "report_page-1.png")


def test_sdk_can_build_streamable_http_app() -> None:
    from arthera_doc_studio.server import create_fastmcp_server

    assert callable(create_fastmcp_server().streamable_http_app())


def test_docx_template_preserves_split_run_formatting(tmp_path: Path) -> None:
    from docx.shared import RGBColor

    template = Document()
    para = template.add_paragraph()
    para.add_run("Risk memo: ").bold = True
    para.add_run("{{mar").font.color.rgb = RGBColor.from_string("007F71")
    end = para.add_run("gin}} of annual sales")
    end.italic = True
    para.add_run(" — approved").underline = True
    template.save(tmp_path / "template.docx")

    result = build_docx_report(
        "final.docx", template_path="template.docx",
        replacements={"margin": "74.99%"}, workspace_root=tmp_path,
    )
    assert result["placeholders_replaced"] == 1
    runs = Document(tmp_path / "final.docx").paragraphs[0].runs
    assert [(r.text, r.bold, r.italic, r.underline) for r in runs] == [
        ("Risk memo: ", True, None, None),
        ("74.99%", None, None, None),
        (" of annual sales", None, True, None),
        (" — approved", None, None, True),
    ]
    assert str(runs[1].font.color.rgb) == "007F71"


def test_docx_template_nested_merged_cells_and_literal_replacement(tmp_path: Path) -> None:
    template = Document()
    table = template.add_table(rows=1, cols=2)
    outer_cell = table.cell(0, 0).merge(table.cell(0, 1))
    nested_cell = outer_cell.add_table(rows=1, cols=1).cell(0, 0)
    nested_cell.text = "{{summary}} / {{ticker}} / {{ticker}}"
    template.save(tmp_path / "template.docx")

    result = build_docx_report(
        "final.docx", template_path="template.docx",
        replacements={"summary": "Literal {{ticker}}", "ticker": "SYNTH"},
        workspace_root=tmp_path,
    )
    output = Document(tmp_path / "final.docx")
    assert result["placeholders_replaced"] == 3
    assert output.tables[0].cell(0, 0).tables[0].cell(0, 0).text == (
        "Literal {{ticker}} / SYNTH / SYNTH"
    )


def test_docx_template_preserves_hyperlink_and_line_break(tmp_path: Path) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.opc.constants import RELATIONSHIP_TYPE

    template = Document()
    para = template.add_paragraph()
    para.add_run("Issuer {{issuer}}\nSource: ")
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), para.part.relate_to(
        "https://example.com/research", RELATIONSHIP_TYPE.HYPERLINK, is_external=True,
    ))
    inner_run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "{{label}}"
    inner_run.append(text)
    link.append(inner_run)
    para._p.append(link)
    template.save(tmp_path / "template.docx")

    result = build_docx_report(
        "final.docx", template_path="template.docx",
        replacements={"issuer": "Example Lab", "label": "Research"},
        workspace_root=tmp_path,
    )
    assert result["placeholders_replaced"] == 2
    output = Document(tmp_path / "final.docx").paragraphs[0]
    assert output.text == "Issuer Example Lab\nSource: Research"
    assert output.hyperlinks[0].url == "https://example.com/research"
