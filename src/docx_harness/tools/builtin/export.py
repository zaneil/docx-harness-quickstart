"""The "export" group: save the document in another format.

``export_pdf`` lays the document out with LibreOffice (``docx_harness.render``)
and is offered only while LibreOffice can be found.
"""

from __future__ import annotations

import os

from ... import render
from ...document import WordDocument
from ..base import Tool, tool
from .common import confined_path


def export_tools(doc: WordDocument, export_root: str | os.PathLike | None = None) -> list[Tool]:
    @tool(available=lambda: render.find_soffice() is not None)
    def export_pdf(path: str) -> str:
        """Save a PDF copy of the document, laid out by LibreOffice (page breaks can differ slightly from Word). Only export when the user asks for a PDF. The .docx is still saved as usual.

        Args:
            path: Where to write the PDF, e.g. 'report.pdf'. '.pdf' is added if missing.
        """
        if not str(path).strip():
            raise ValueError("Give a file name for the PDF, e.g. 'report.pdf'.")
        target = confined_path(path, export_root, "PDFs can only be saved in")
        if target.suffix.lower() != ".pdf":
            target = target.with_name(target.name + ".pdf")
        pdf = render.to_pdf(doc)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(pdf)
        return f"Saved {target} ({max(1, round(len(pdf) / 1024))} KB)."

    return [export_pdf]
