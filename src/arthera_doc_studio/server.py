from __future__ import annotations

import argparse
import hmac
import json
import os
import sys
from typing import Any

from .office_ops import (
    audit_xlsx_formulas,
    build_docx_report,
    build_pptx_deck,
    build_xlsx_workbook,
    edit_docx_report,
    edit_pptx_deck,
    edit_xlsx_workbook,
    inspect_office_file,
    render_visual_qa,
    studio_capabilities,
)


def _is_loopback_host(host: str) -> bool:
    return host.strip().lower() in {"127.0.0.1", "localhost", "::1"}


def _wrap_bearer_auth(app: Any, token: str) -> Any:
    """ASGI middleware requiring constant-time Authorization: Bearer <token>."""

    async def middleware(scope: dict[str, Any], receive: Any, send: Any) -> None:
        if scope.get("type") == "http":
            headers = {
                k.decode("latin-1").lower(): v.decode("latin-1")
                for k, v in scope.get("headers") or []
            }
            auth = headers.get("authorization", "")
            prefix = "Bearer "
            provided = auth[len(prefix) :] if auth.startswith(prefix) else ""
            if not provided or not hmac.compare_digest(provided, token):
                body = json.dumps({"error": "unauthorized"}).encode("utf-8")
                await send(
                    {
                        "type": "http.response.start",
                        "status": 401,
                        "headers": [
                            (b"content-type", b"application/json"),
                            (b"www-authenticate", b"Bearer"),
                            (b"content-length", str(len(body)).encode("ascii")),
                        ],
                    }
                )
                await send({"type": "http.response.body", "body": body})
                return
        await app(scope, receive, send)

    return middleware


TOOL_DISPATCHERS: dict[str, Any] = {
    "doc_studio_capabilities": lambda args: studio_capabilities(
        workspace_root=args.get("workspace_root")
    ),
    "doc_build_xlsx": lambda args: build_xlsx_workbook(
        output_path=args["output_path"],
        sheets=args["sheets"],
        title=args.get("title"),
        provenance=args.get("provenance"),
        run_formula_audit=bool(args.get("run_formula_audit", True)),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_audit_xlsx": lambda args: audit_xlsx_formulas(
        xlsx_path=args["xlsx_path"],
        workspace_root=args.get("workspace_root"),
    ),
    "doc_build_pptx": lambda args: build_pptx_deck(
        output_path=args["output_path"],
        slides=args["slides"],
        title=args.get("title"),
        subtitle=args.get("subtitle"),
        theme=str(args.get("theme") or "executive-slate"),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_build_docx": lambda args: build_docx_report(
        output_path=args["output_path"],
        sections=args.get("sections"),
        title=args.get("title"),
        subtitle=args.get("subtitle"),
        author=args.get("author"),
        template_path=args.get("template_path"),
        replacements=args.get("replacements"),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_render_visual_qa": lambda args: render_visual_qa(
        input_path=args["input_path"],
        output_dir=args.get("output_dir"),
        dpi=int(args.get("dpi", 150)),
        max_pages=int(args.get("max_pages", 12)),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_edit_xlsx": lambda args: edit_xlsx_workbook(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        cell_edits=args.get("cell_edits"),
        append_rows=args.get("append_rows"),
        run_formula_audit=bool(args.get("run_formula_audit", True)),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_edit_pptx": lambda args: edit_pptx_deck(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        text_replacements=args.get("text_replacements"),
        slide_updates=args.get("slide_updates"),
        append_slides=args.get("append_slides"),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_edit_docx": lambda args: edit_docx_report(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        replacements=args.get("replacements"),
        append_sections=args.get("append_sections"),
        workspace_root=args.get("workspace_root"),
    ),
    "doc_inspect": lambda args: inspect_office_file(
        input_path=args["input_path"],
        workspace_root=args.get("workspace_root"),
    ),
}


def create_fastmcp_server() -> Any:
    """Create and configure the FastMCP server instance."""
    from mcp.server.fastmcp import FastMCP
    from mcp.types import ToolAnnotations

    mcp = FastMCP("arthera-doc-studio")

    @mcp.tool(
        name="doc_studio_capabilities",
        description="Inspect available OOXML libraries, LibreOffice (soffice), Poppler (pdftoppm), and workspace root.",
        annotations=ToolAnnotations(readOnlyHint=True, idempotentHint=True),
    )
    def doc_studio_capabilities_tool() -> dict[str, Any]:
        return studio_capabilities()

    @mcp.tool(
        name="doc_build_xlsx",
        description="Build a styled multi-sheet XLSX workbook with live formulas, Audit_Provenance sheet, and optional LibreOffice formula error audit.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_build_xlsx_tool(
        output_path: str,
        sheets: list[dict[str, Any]],
        title: str | None = None,
        provenance: dict[str, Any] | None = None,
        run_formula_audit: bool = True,
    ) -> dict[str, Any]:
        return build_xlsx_workbook(
            output_path=output_path,
            sheets=sheets,
            title=title,
            provenance=provenance,
            run_formula_audit=run_formula_audit,
        )

    @mcp.tool(
        name="doc_audit_xlsx",
        description="Recalculate an existing XLSX workbook via LibreOffice Calc and scan for formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!).",
        annotations=ToolAnnotations(readOnlyHint=True, idempotentHint=True),
    )
    def doc_audit_xlsx_tool(xlsx_path: str) -> dict[str, Any]:
        return audit_xlsx_formulas(xlsx_path=xlsx_path)

    @mcp.tool(
        name="doc_build_pptx",
        description="Build a 16:9 widescreen PPTX presentation using preset themes (executive-slate, midnight-finance, clean-light) with cover, KPI cards, tables, two-column, and chart slides.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_build_pptx_tool(
        output_path: str,
        slides: list[dict[str, Any]],
        title: str | None = None,
        subtitle: str | None = None,
        theme: str = "executive-slate",
    ) -> dict[str, Any]:
        return build_pptx_deck(
            output_path=output_path,
            slides=slides,
            title=title,
            subtitle=subtitle,
            theme=theme,
        )

    @mcp.tool(
        name="doc_build_docx",
        description="Build an executive DOCX report with cover metadata, callouts, tables, and charts, or fill {{placeholder}} tokens in an existing DOCX template.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_build_docx_tool(
        output_path: str,
        sections: list[dict[str, Any]] | None = None,
        title: str | None = None,
        subtitle: str | None = None,
        author: str | None = None,
        template_path: str | None = None,
        replacements: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        return build_docx_report(
            output_path=output_path,
            sections=sections,
            title=title,
            subtitle=subtitle,
            author=author,
            template_path=template_path,
            replacements=replacements,
        )

    @mcp.tool(
        name="doc_render_visual_qa",
        description="Convert a DOCX/PPTX/XLSX file to PDF via LibreOffice and render PNG page images via pdftoppm for Vision-in-the-loop layout inspection.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_render_visual_qa_tool(
        input_path: str,
        output_dir: str | None = None,
        dpi: int = 150,
        max_pages: int = 12,
    ) -> dict[str, Any]:
        return render_visual_qa(
            input_path=input_path,
            output_dir=output_dir,
            dpi=dpi,
            max_pages=max_pages,
        )

    @mcp.tool(
        name="doc_edit_xlsx",
        description="Incrementally edit cells, formulas, or append rows in an existing XLSX workbook while preserving existing sheets and formatting.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_edit_xlsx_tool(
        input_path: str,
        output_path: str | None = None,
        cell_edits: list[dict[str, Any]] | None = None,
        append_rows: list[dict[str, Any]] | None = None,
        run_formula_audit: bool = True,
    ) -> dict[str, Any]:
        return edit_xlsx_workbook(
            input_path=input_path,
            output_path=output_path,
            cell_edits=cell_edits,
            append_rows=append_rows,
            run_formula_audit=run_formula_audit,
        )

    @mcp.tool(
        name="doc_edit_pptx",
        description="Incrementally edit an existing PPTX deck (replace text, update slide titles/notes, or append slides using existing layouts) while preserving masters.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_edit_pptx_tool(
        input_path: str,
        output_path: str | None = None,
        text_replacements: dict[str, str] | None = None,
        slide_updates: list[dict[str, Any]] | None = None,
        append_slides: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        return edit_pptx_deck(
            input_path=input_path,
            output_path=output_path,
            text_replacements=text_replacements,
            slide_updates=slide_updates,
            append_slides=append_slides,
        )

    @mcp.tool(
        name="doc_edit_docx",
        description="Incrementally edit an existing DOCX document (replace placeholders or append sections/tables) while preserving styles, headers, and footers.",
        annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False),
    )
    def doc_edit_docx_tool(
        input_path: str,
        output_path: str | None = None,
        replacements: dict[str, str] | None = None,
        append_sections: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        return edit_docx_report(
            input_path=input_path,
            output_path=output_path,
            replacements=replacements,
            append_sections=append_sections,
        )

    @mcp.tool(
        name="doc_inspect",
        description="Inspect an existing XLSX/PPTX/DOCX file (sheets, headers, slides, speaker notes, layouts, headings, and {{placeholders}}) before incremental editing.",
        annotations=ToolAnnotations(readOnlyHint=True, destructiveHint=False),
    )
    def doc_inspect_tool(input_path: str) -> dict[str, Any]:
        return inspect_office_file(input_path=input_path)

    return mcp


def handle_jsonrpc_message(payload: dict[str, Any]) -> dict[str, Any] | None:
    """Minimal JSON-RPC 2.0 handler for stdio fallback or unit testing."""
    req_id = payload.get("id")
    method = payload.get("method")
    params = payload.get("params") or {}

    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": "2024-11-05",
                "serverInfo": {"name": "arthera-doc-studio", "version": "0.1.0"},
                "capabilities": {"tools": {}},
            },
        }
    if method == "notifications/initialized":
        return None
    if method == "tools/list":
        tools = [
            {"name": name, "description": name, "inputSchema": {"type": "object"}}
            for name in TOOL_DISPATCHERS
        ]
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": tools}}
    if method == "tools/call":
        name = params.get("name")
        args = params.get("arguments") or {}
        fn = TOOL_DISPATCHERS.get(str(name))
        if fn is None:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Unknown tool: {name}"},
            }
        try:
            result = fn(args)
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps(result)}],
                    "isError": False,
                },
            }
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": str(exc)}],
                    "isError": True,
                },
            }
    return {
        "jsonrpc": "2.0",
        "id": req_id,
        "error": {"code": -32601, "message": f"Method not found: {method}"},
    }


def _run_stdio_fallback() -> None:
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        resp = handle_jsonrpc_message(json.loads(raw))
        if resp is not None:
            sys.stdout.write(json.dumps(resp) + "\n")
            sys.stdout.flush()


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Arthera Document Studio MCP Server")
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http"],
        default="stdio",
        help="MCP transport mode.",
    )
    parser.add_argument("--host", default="127.0.0.1", help="HTTP bind host.")
    parser.add_argument("--port", type=int, default=8080, help="HTTP bind port.")
    parser.add_argument(
        "--auth-token",
        default=None,
        help="Bearer token for streamable-http (or set DOC_STUDIO_BEARER_TOKEN).",
    )
    return parser


def main(argv: list[str] | None = None) -> None:
    args = build_arg_parser().parse_args(argv)
    if args.transport == "stdio":
        try:
            mcp = create_fastmcp_server()
            mcp.run(transport="stdio")
        except ImportError:
            _run_stdio_fallback()
        return

    token = args.auth_token or os.environ.get("DOC_STUDIO_BEARER_TOKEN", "")
    if not _is_loopback_host(args.host) and not token:
        raise SystemExit(
            "Refusing to bind streamable-http on non-loopback host without --auth-token or DOC_STUDIO_BEARER_TOKEN."
        )

    import uvicorn

    mcp = create_fastmcp_server()
    app = mcp.streamable_http_app()
    if token:
        app = _wrap_bearer_auth(app, token)
    uvicorn.run(app, host=args.host, port=args.port)


if __name__ == "__main__":
    main()
