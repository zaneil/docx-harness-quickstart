"""Creating and deleting footnotes and endnotes.

Mixed into ``WordDocument`` (``document.py``). Reading note text and editing
it by part name is in ``stories.py``; this adds the notes themselves: the
note in ``word/footnotes.xml`` (or ``endnotes.xml``) and the reference mark
in the body. Every content change goes through ``self.edits``."""

from __future__ import annotations

import re

from lxml import etree

from .common import DocumentError, _lines
from .ooxml import (
    HYPERLINK,
    NOTE_PR_ORDER,
    SECTPR_ORDER,
    SETTINGS_BEFORE_FOOTNOTE_PR,
    W_NS,
    el,
    ensure_child,
    insert_after_any,
    isolate_range,
    iter_runs,
    make_run,
    paragraph_text,
    qn,
)

NOTE_KINDS = ("footnote", "endnote")
_NOTES_TYPES = {
    "footnote": "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
    "endnote": "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
}
_SEPARATORS = (("-1", "separator"), ("0", "continuationSeparator"))
# Number formats: our names -> w:numFmt values (Word's "chicago" is *, †, ‡, §).
_FORMATS = {"decimal": "decimal", "lower_roman": "lowerRoman", "upper_roman": "upperRoman",
            "lower_letter": "lowerLetter", "upper_letter": "upperLetter", "symbols": "chicago"}
_FORMAT_NAMES = {v: k for k, v in _FORMATS.items()}
_DEFAULT_FORMATS = {"footnote": "decimal", "endnote": "lowerRoman"}  # Word's
_RESTARTS = {"continuous": "continuous", "each_section": "eachSect", "each_page": "eachPage"}
_RESTART_NAMES = {v: k for k, v in _RESTARTS.items()}


def _kind(kind: str) -> str:
    kind = str(kind).strip().lower().rstrip("s")
    if kind not in NOTE_KINDS:
        raise DocumentError(f"Invalid kind {kind!r}. Use 'footnote' or 'endnote'.")
    return kind


class NotesMixin:
    # ---------------------------------------------------------------- reading

    def _notes_root(self, kind: str) -> etree._Element | None:
        parts = self.package.related_parts(f"{kind}s")
        return self.package.xml(parts[0]) if parts else None

    @staticmethod
    def _note_elements(root: etree._Element, kind: str) -> list[etree._Element]:
        """The notes of a notes part, without the separators."""
        return [n for n in root.iter(qn(f"w:{kind}")) if n.get(qn("w:type")) in (None, "normal")]

    @staticmethod
    def _note_text(note: etree._Element) -> str:
        return "\n".join(paragraph_text(p) for p in note.iter(qn("w:p"))).strip()

    def _notes_in(self, root: etree._Element, story_kind: str) -> list[dict]:
        """``[{"id", "text"}]`` for each note of a footnotes or endnotes part."""
        kind = story_kind.rstrip("s")
        return [{"id": n.get(qn("w:id")), "text": self._note_text(n)} for n in self._note_elements(root, kind)]

    def _note_references(self, p: etree._Element) -> list[dict]:
        """The footnote and endnote marks in a paragraph, with their text."""
        found = []
        for run in iter_runs(p):
            for kind in NOTE_KINDS:
                for reference in run.iter(qn(f"w:{kind}Reference")):
                    note_id = reference.get(qn("w:id"))
                    note = self._find_note(kind, note_id)
                    found.append({"kind": kind, "id": note_id, "text": self._note_text(note) if note is not None else ""})
        return found

    def _find_note(self, kind: str, note_id: str) -> etree._Element | None:
        root = self._notes_root(kind)
        if root is None:
            return None
        return next((n for n in self._note_elements(root, kind) if n.get(qn("w:id")) == str(note_id)), None)

    # --------------------------------------------------------------- creating

    def _ensure_notes_root(self, kind: str) -> etree._Element:
        """The footnotes or endnotes part, created with Word's separators."""
        root = self._notes_root(kind)
        if root is not None:
            return root
        separators = "".join(
            f'<w:{kind} w:type="{name}" w:id="{note_id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
            f'w:lineRule="auto"/></w:pPr><w:r><w:{name}/></w:r></w:p></w:{kind}>'
            for note_id, name in _SEPARATORS
        )
        name = self.package.add_part(
            self._part_beside_main(f"{kind}s.xml"),
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:{kind}s xmlns:w="{W_NS}">{separators}</w:{kind}s>',
            _NOTES_TYPES[kind],
        )
        self.package.relate(self.package.main_document_part, f"{kind}s", name)
        properties = self._settings_note_properties(kind)
        if properties.find(qn(f"w:{kind}")) is None:  # the separators Word expects listed
            for note_id, _ in _SEPARATORS:
                properties.append(el(f"w:{kind}", {"w:id": note_id}))
        self._bind()
        return self.package.xml(name)

    def _settings_note_properties(self, kind: str) -> etree._Element:
        """``w:footnotePr`` / ``w:endnotePr`` in the settings part, created when missing."""
        settings = self._settings_root()
        properties = settings.find(qn(f"w:{kind}Pr"))
        if properties is None:
            properties = el(f"w:{kind}Pr")
            earlier = SETTINGS_BEFORE_FOOTNOTE_PR + (["w:footnotePr"] if kind == "endnote" else [])
            insert_after_any(settings, properties, earlier)
        return properties

    def note_format(self, kind: str = "footnote") -> dict:
        """How footnotes (or endnotes) are numbered: ``format`` (decimal,
        lower_roman, upper_roman, lower_letter, upper_letter, symbols),
        ``start_at`` and ``restart`` (continuous, each_section, each_page),
        as the first section shows them (changes nothing)."""
        kind = _kind(kind)
        found = {"w:numFmt": _DEFAULT_FORMATS[kind], "w:numStart": "1", "w:numRestart": "continuous"}
        settings = self.package.xml(self.package.settings_part) if self.package.settings_part else None
        layers = [settings.find(qn(f"w:{kind}Pr")) if settings is not None else None,
                  self._sections()[0].find(qn(f"w:{kind}Pr"))]  # a section's own settings win
        for properties in layers:
            for tag in found:
                child = properties.find(qn(tag)) if properties is not None else None
                if child is not None and child.get(qn("w:val")):
                    found[tag] = child.get(qn("w:val"))
        start = found["w:numStart"]
        return {
            "format": _FORMAT_NAMES.get(found["w:numFmt"], found["w:numFmt"]),
            "start_at": int(start) if start.isdigit() else 1,
            "restart": _RESTART_NAMES.get(found["w:numRestart"], found["w:numRestart"]),
        }

    def set_note_format(self, kind: str = "footnote", number_format: str | None = None,
                        start_at: int | None = None, restart: str | None = None) -> dict:
        """Set how footnotes (or endnotes) are numbered, for the whole
        document. ``number_format`` is decimal (1, 2, 3), lower_roman (i, ii),
        upper_roman (I, II), lower_letter (a, b), upper_letter (A, B) or
        symbols (*, †, ‡); ``start_at`` the first number; ``restart`` is
        continuous, each_section or (footnotes only) each_page. ``None``
        leaves a setting as it is. Returns :meth:`note_format`.

        Written to the settings part and to every section that sets its own,
        which Word reads first. Not recorded as a tracked change."""
        kind = _kind(kind)
        values = {}
        if number_format is not None:
            key = str(number_format).strip().lower().replace(" ", "_").replace("-", "_")
            if key not in _FORMATS:
                raise DocumentError(f"Unknown number_format {number_format!r}. Use one of {', '.join(_FORMATS)}.")
            values["w:numFmt"] = _FORMATS[key]
        if start_at is not None:
            if int(start_at) != start_at or not 1 <= start_at <= 32767:
                raise DocumentError("start_at must be a whole number from 1 to 32767.")
            values["w:numStart"] = str(int(start_at))
        if restart is not None:
            key = str(restart).strip().lower().replace(" ", "_").replace("-", "_")
            allowed = list(_RESTARTS) if kind == "footnote" else ["continuous", "each_section"]
            if key not in allowed:
                raise DocumentError(f"Invalid restart {restart!r} for {kind}s. Use one of {', '.join(allowed)}.")
            values["w:numRestart"] = _RESTARTS[key]
        if not values:
            raise DocumentError("Give number_format, start_at or restart.")
        targets = [self._settings_note_properties(kind)]
        for sect in self._sections():
            own = sect.find(qn(f"w:{kind}Pr"))
            # Word reads a section's numbering before the document's; LibreOffice
            # reads only the section's, so the setting goes on every section.
            targets.append(own if own is not None else ensure_child(sect, f"w:{kind}Pr", SECTPR_ORDER))
        for properties in targets:
            for tag, value in values.items():
                ensure_child(properties, tag, NOTE_PR_ORDER).set(qn("w:val"), value)
        return self.note_format(kind)

    def _next_note_id(self, root: etree._Element, kind: str) -> str:
        ids = [int(n.get(qn("w:id"))) for n in root.iter(qn(f"w:{kind}"))
               if re.fullmatch(r"-?\d+", n.get(qn("w:id"), ""))]
        return str(max([0, *ids]) + 1)

    def add_note(self, ref: str, text: str, match: str | None = None, kind: str = "footnote") -> str:
        """Add a footnote (or endnote, with ``kind="endnote"``) whose text is
        ``text`` (each line a paragraph). Its number goes right after the
        first occurrence of ``match`` in block ``ref``, or at the end of the
        block's (last) paragraph. Returns the note id, which
        :meth:`delete_note` takes; the note's text can be changed like any
        other through the notes part name (see :meth:`stories`).

        The mark and the note text are tracked insertions when tracking is on."""
        kind = _kind(kind)
        if not str(text).strip():
            raise DocumentError("A note needs text.")
        paragraphs = [p for p in self._paragraphs_for(ref) if self._attached(p)]
        if not paragraphs:
            raise DocumentError(f"{ref} is not a block of the body. Notes can only be added to body text.")
        if match:
            p = next((p for p in paragraphs if match in paragraph_text(p)), None)
            if p is None:
                raise DocumentError(f"Text {match!r} was not found in {ref}. Search for the exact text first.")
            start = paragraph_text(p).index(match)
            anchor = isolate_range(p, start, start + len(match))[-1]
            if anchor.getparent().tag == HYPERLINK:
                anchor = anchor.getparent()  # the mark goes after the link, not inside it
            parent, index = anchor.getparent(), anchor.getparent().index(anchor) + 1
        else:
            parent = paragraphs[-1]
            index = len(parent)

        root = self._ensure_notes_root(kind)
        note_id = self._next_note_id(root, kind)
        text_style = self._style_id(f"{kind} text")
        mark_style = self._style_id(f"{kind} reference", "character")

        note = el(f"w:{kind}", {"w:id": note_id})
        with self.edits.untracked():  # a new note is not a revision of anything
            root.append(note)
        for offset, line in enumerate(_lines(str(text).strip())):
            p = el("w:p", None, el("w:pPr", None, el("w:pStyle", {"w:val": text_style})))
            if offset == 0:
                p.append(el("w:r", None, el("w:rPr", None, el("w:rStyle", {"w:val": mark_style})), el(f"w:{kind}Ref")))
                line = " " + line
            if line:
                p.append(make_run(line))
            self.edits.insert_block(note, offset, p)

        mark = el("w:r", None, el("w:rPr", None, el("w:rStyle", {"w:val": mark_style})),
                  el(f"w:{kind}Reference", {"w:id": note_id}))
        self.edits.insert_run(parent, index, mark)
        return note_id

    def delete_note(self, note_id: str, kind: str = "footnote") -> None:
        """Delete a footnote or endnote: its mark in the body and, unless the
        deletion is tracked (then rejecting it brings the mark back), the note."""
        kind = _kind(kind)
        note_id = str(note_id).strip()
        tag = qn(f"w:{kind}Reference")
        live = [r for p in self._body.iter(qn("w:p")) for r in iter_runs(p)
                if any(ref.get(qn("w:id")) == note_id for ref in r.iter(tag))]
        if not live:
            raise DocumentError(f"No {kind} with id {note_id!r}. read_headers_footnotes lists the notes and their ids.")
        for run in live:
            self.edits.delete_run(run)
        still_referenced = any(ref.get(qn("w:id")) == note_id for ref in self._body.iter(tag))
        note = self._find_note(kind, note_id)
        if note is not None and not still_referenced:
            note.getparent().remove(note)  # the note's container, like a part: nothing refers to it now
