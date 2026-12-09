"""An MCP server over the built-in Word tools, for MCP clients such as Claude
Code, Claude Desktop or Cursor that bring their own model and loop.

    docx-harness-mcp --root ~/Documents/contracts

It speaks MCP over stdio and edits one document at a time: the client calls
``open_document`` or ``new_document``, then the usual tools (``get_outline``,
``insert_paragraphs``, ``replace_text``...), then ``save_document``. Every
file it reads or writes must be inside ``--root`` (the working folder by
default). Block ids last until the next open; they are not saved in the file.

Needs the ``mcp`` extra: ``pip install "docx-harness-quickstart[mcp]"``.
"""

from __future__ import annotations

import argparse
import asyncio
import os
from pathlib import Path
from typing import Any

from . import render
from .document import WordDocument
from .tools import Tool, ToolRegistry, default_tools, tool
from .tools.builtin.common import confined_path

NO_DOCUMENT = "Error: no document is open. Call open_document or new_document first."


class Session:
    """The one open document, where it saves, and the tools bound to it."""

    def __init__(self, root: str | os.PathLike, include_raw: bool = False):
        self.root = Path(root).expanduser().resolve()
        self.include_raw = include_raw
        self.doc: WordDocument | None = None
        self.path: Path | None = None
        self.registry: ToolRegistry | None = None

    def _path(self, path: str) -> Path:
        if not str(path).strip():
            raise ValueError("Give a file name, e.g. 'report.docx'.")
        target = confined_path(path, self.root, "Documents can only be opened and saved in")
        if target.suffix.lower() != ".docx":
            target = target.with_name(target.name + ".docx")
        return target

    def _bind(self, doc: WordDocument, path: Path) -> None:
        self.doc, self.path = doc, path
        self.registry = ToolRegistry(default_tools(
            doc, include_raw=self.include_raw, image_root=self.root, export_root=self.root,
        ))

    def lifecycle_tools(self) -> list[Tool]:
        session = self

        @tool
        def open_document(path: str, track_changes: bool = False, author: str | None = None) -> str:
            """Open an existing .docx file to read or edit it. Replaces the document open now: save that first, or its unsaved edits are lost. Block ids (b1, b2...) from an earlier document no longer apply.

            Args:
                path: The .docx file, relative to the server's root folder.
                track_changes: Record every edit as a tracked change (a redline the reader can accept or reject in Word).
                author: Author name on tracked changes.
            """
            target = session._path(path)
            if not target.is_file():
                raise ValueError(f"{target} does not exist. Use new_document to start a new file.")
            session._bind(WordDocument.open(target, track_changes=track_changes, author=author), target)
            return f"Opened {target}. Call get_outline to see its blocks."

        @tool
        def new_document(path: str, track_changes: bool = False, author: str | None = None) -> str:
            """Start a new, empty document from the built-in template; save_document writes it to path. Replaces the document open now: save that first, or its unsaved edits are lost.

            Args:
                path: Where save_document will write the file, relative to the server's root folder.
                track_changes: Record every edit as a tracked change.
                author: Author name on tracked changes.
            """
            target = session._path(path)
            session._bind(WordDocument.open(track_changes=track_changes, author=author), target)
            return f"Started a new document; save_document writes it to {target}."

        @tool
        def save_document(path: str | None = None) -> str:
            """Save the open document. Nothing is written to disk until this is called.

            Args:
                path: Save to this file instead (save as), relative to the server's root folder. Later saves go there too. Omit to save where the document was opened or created.
            """
            if session.doc is None:
                return NO_DOCUMENT
            target = session._path(path) if path else session.path
            target.parent.mkdir(parents=True, exist_ok=True)
            session.doc.save(target)
            session.path = target
            return f"Saved {target}."

        @tool
        def close_document() -> str:
            """Close the open document without saving it."""
            if session.doc is None:
                return "No document was open."
            closed = session.path
            session.doc = session.path = session.registry = None
            return f"Closed {closed}."

        return [open_document, new_document, save_document, close_document]


def build_server(root: str | os.PathLike = ".", include_raw: bool = False):
    """The MCP server, not yet running. Separate from :func:`main` so tests can
    connect to it in process."""
    import anyio
    from mcp import types
    from mcp.server.lowlevel import Server

    session = Session(root, include_raw)
    lifecycle = ToolRegistry(session.lifecycle_tools())
    # Schemas do not depend on the document, so list them once from a blank one.
    # The list stays fixed (``available`` checks are not applied, since clients
    # handle tools/list_changed unevenly); export_pdf only when LibreOffice is here.
    document_tools = [
        t for t in default_tools(WordDocument.open(), include_raw=include_raw)
        if t.name != "export_pdf" or render.find_soffice() is not None
    ]
    listed = list(lifecycle) + document_tools
    document_names = {t.name for t in document_tools}

    tools = [
        types.Tool(
            name=t.name,
            description=t.description,
            input_schema=t.parameters,
            annotations=types.ToolAnnotations(title=t.name, read_only_hint=t.read_only),
        )
        for t in listed
    ]
    # One document, so one call at a time: no edit runs while another reads.
    lock = anyio.Lock()

    async def list_tools(ctx, params) -> types.ListToolsResult:
        return types.ListToolsResult(tools=tools)

    async def call_tool(ctx, params: types.CallToolRequestParams) -> types.CallToolResult:
        name, arguments = params.name, params.arguments
        async with lock:
            if name in lifecycle:
                text = await lifecycle.aexecute(name, arguments)
            elif name in document_names:
                text = NO_DOCUMENT if session.registry is None else await session.registry.aexecute(name, arguments)
            else:
                text = f"Error: unknown tool {name!r}. Available tools: {', '.join(t.name for t in listed)}."
        return types.CallToolResult(
            content=[types.TextContent(type="text", text=text)],
            is_error=text.startswith("Error:"),
        )

    server = Server(
        "docx-harness",
        instructions=" ".join(__doc__.split("\n\n")[2].replace("``", "").split()),
        on_list_tools=list_tools,
        on_call_tool=call_tool,
    )
    server.docx_session = session  # for tests and embedding
    return server


async def serve(root: str | os.PathLike = ".", include_raw: bool = False) -> None:
    from mcp.server.stdio import stdio_server

    server = build_server(root, include_raw)
    async with stdio_server() as (read, write):
        await server.run(read, write, server.create_initialization_options())


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="docx-harness-mcp",
        description="Serve the docx-harness Word tools over MCP (stdio) for Claude Code, Claude Desktop, Cursor and other clients.",
    )
    parser.add_argument("--root", default=".", help="Folder the server may read and write documents, images and PDFs in (default: the working folder).")
    parser.add_argument("--raw", action="store_true", help="Also offer write_part_xml, which replaces raw XML parts.")
    args = parser.parse_args(argv)
    try:
        import mcp  # noqa: F401
    except ImportError:
        parser.exit(1, 'docx-harness-mcp needs the "mcp" extra: pip install "docx-harness-quickstart[mcp]"\n')
    asyncio.run(serve(args.root, args.raw))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
