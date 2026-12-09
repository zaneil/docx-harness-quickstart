"""The MCP server, driven in process by an MCP client session."""

from __future__ import annotations

import pytest

pytest.importorskip("mcp")

from mcp import Client  # noqa: E402

from docx_harness import WordDocument, mcp_server, render  # noqa: E402

from conftest import reopen_with_python_docx  # noqa: E402


def text_of(result) -> str:
    return "".join(part.text for part in result.content)


@pytest.fixture
def server(tmp_path):
    return mcp_server.build_server(tmp_path)


async def test_lists_lifecycle_and_document_tools_with_read_only_hints(server):
    async with Client(server) as client:
        tools = {t.name: t for t in (await client.list_tools()).tools}
    for name in ("open_document", "new_document", "save_document", "close_document", "get_outline", "set_table_cell"):
        assert name in tools
    assert "write_part_xml" not in tools
    assert tools["get_outline"].annotations.read_only_hint is True
    assert tools["insert_paragraphs"].annotations.read_only_hint is False
    assert tools["open_document"].annotations.read_only_hint is False
    assert tools["insert_paragraphs"].input_schema["required"] == ["paragraphs"]


async def test_document_tool_before_open_is_an_error(server):
    async with Client(server) as client:
        result = await client.call_tool("get_outline", {})
    assert result.is_error
    assert "open_document" in text_of(result)


async def test_open_edit_save_round_trip(server, tmp_path):
    source = tmp_path / "in.docx"
    original = WordDocument.open()
    original.insert_paragraph("Old title", "Heading 1", after="end")
    original.save(source)

    async with Client(server) as client:
        opened = await client.call_tool("open_document", {"path": "in.docx"})
        assert not opened.is_error, text_of(opened)
        assert "Old title" in text_of(await client.call_tool("get_outline", {}))
        edited = await client.call_tool("replace_text", {"find": "Old", "replace": "New"})
        assert not edited.is_error, text_of(edited)
        saved = await client.call_tool("save_document", {"path": "out"})
        assert not saved.is_error, text_of(saved)

    result = WordDocument.open(tmp_path / "out.docx")
    assert result.text() == "New title"
    assert [p.text for p in reopen_with_python_docx(result, tmp_path).paragraphs if p.text] == ["New title"]


async def test_new_document_then_save(server, tmp_path):
    async with Client(server) as client:
        await client.call_tool("new_document", {"path": "notes/memo.docx"})
        inserted = await client.call_tool("insert_paragraphs", {"paragraphs": [{"text": "Hello"}]})
        assert not inserted.is_error, text_of(inserted)
        assert not (await client.call_tool("save_document", {})).is_error
        closed = await client.call_tool("close_document", {})
        assert "memo.docx" in text_of(closed)
        assert (await client.call_tool("get_outline", {})).is_error
    assert WordDocument.open(tmp_path / "notes" / "memo.docx").text() == "Hello"


@pytest.mark.parametrize("path", ["../escape.docx", "/etc/passwd.docx"])
async def test_paths_outside_root_are_refused(server, tmp_path, path):
    async with Client(server) as client:
        opened = await client.call_tool("new_document", {"path": path})
        assert opened.is_error
        assert "can only be opened and saved in" in text_of(opened)
        await client.call_tool("new_document", {"path": "ok.docx"})
        saved = await client.call_tool("save_document", {"path": path})
    assert saved.is_error
    assert not (tmp_path.parent / "escape.docx").exists()


async def test_open_missing_file_and_unknown_tool(server):
    async with Client(server) as client:
        missing = await client.call_tool("open_document", {"path": "nope.docx"})
        unknown = await client.call_tool("frobnicate", {})
    assert missing.is_error and "new_document" in text_of(missing)
    assert unknown.is_error and "unknown tool" in text_of(unknown)


async def test_export_pdf_listed_only_with_libreoffice(tmp_path, monkeypatch):
    monkeypatch.setattr(render, "find_soffice", lambda: None)
    async with Client(mcp_server.build_server(tmp_path)) as client:
        names = {t.name for t in (await client.list_tools()).tools}
    assert "export_pdf" not in names

    monkeypatch.setattr(render, "find_soffice", lambda: "/usr/bin/soffice")
    async with Client(mcp_server.build_server(tmp_path, include_raw=True)) as client:
        names = {t.name for t in (await client.list_tools()).tools}
    assert {"export_pdf", "write_part_xml"} <= names
