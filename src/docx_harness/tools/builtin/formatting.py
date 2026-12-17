"""The "format" group: styles, lists, character and paragraph formatting."""

from __future__ import annotations

from typing import Literal, Optional

from ...document import WordDocument
from ..base import Tool, tool
from .common import as_list, describe_page


def format_tools(doc: WordDocument) -> list[Tool]:
    @tool
    def set_paragraph_style(blocks: list[str], style: str) -> str:
        """Change which named style blocks use (e.g. body text to 'Heading 2' or 'List Bullet'). For color, size or font use format_text.

        Args:
            blocks: Block ids, or table refs: cell 'b3[0,1]', row 'b3[0,*]', column 'b3[*,1]'.
            style: Style name; list_styles shows what is available.
        """
        count = sum(doc.set_paragraph_style(ref, style) for ref in as_list(blocks))
        if count == 0:
            return (
                f"Nothing changed: these blocks already use style {style!r}. "
                "To change color, size, font or bold, call format_text instead."
            )
        return f"Applied style {style!r} to {count} paragraph(s)."

    @tool
    def create_style(
        name: str,
        based_on: str = "Normal",
        style_type: Literal["paragraph", "character"] = "paragraph",
        font: Optional[str] = None,
        size_pt: Optional[float] = None,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        color: Optional[str] = None,
        alignment: Optional[Literal["left", "center", "right", "justify"]] = None,
        space_before_pt: Optional[float] = None,
        space_after_pt: Optional[float] = None,
        line_spacing: Optional[float] = None,
        indent_left_in: Optional[float] = None,
    ) -> str:
        """Define a new named style for a look used in several places (e.g. 'Callout'). Standard styles such as 'Heading 4' or 'Caption' need no definition. Apply it with set_paragraph_style or insert_paragraphs. Alignment, spacing and indent apply to paragraph styles only.

        Args:
            name: Name of the new style.
            based_on: Existing style it inherits from.
            style_type: 'character' styles are defined only; apply character formatting with format_text.
            font: Font family.
            size_pt: Font size.
            bold: Bold.
            italic: Italic.
            color: 6-digit hex or a color name.
            alignment: Paragraph alignment.
            space_before_pt: Space above.
            space_after_pt: Space below.
            line_spacing: Line spacing multiple.
            indent_left_in: Left indent.
        """
        created = doc.create_style(
            name, based_on, style_type, font=font, size_pt=size_pt, bold=bold, italic=italic, color=color,
            alignment=alignment, space_before_pt=space_before_pt, space_after_pt=space_after_pt,
            line_spacing=line_spacing, indent_left_in=indent_left_in,
        )
        return f"Created {style_type} style {created!r}."

    @tool
    def modify_style(
        name: str,
        style_type: Literal["paragraph", "character"] = "paragraph",
        font: Optional[str] = None,
        size_pt: Optional[float] = None,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        underline: Optional[bool] = None,
        color: Optional[str] = None,
        alignment: Optional[Literal["left", "center", "right", "justify"]] = None,
        space_before_pt: Optional[float] = None,
        space_after_pt: Optional[float] = None,
        line_spacing: Optional[float] = None,
        indent_left_in: Optional[float] = None,
        keep_with_next: Optional[bool] = None,
    ) -> str:
        """Change how an existing style looks, so every paragraph using it changes at once (e.g. make all 'Heading 2' dark blue, or set the body font through 'Normal'). Prefer this to formatting many blocks one by one. Only the properties given change.

        Args:
            name: Style name; list_styles shows what is available.
            style_type: Whether it is a paragraph or a character style.
            font: Font family.
            size_pt: Font size.
            bold: true for bold, false for not bold.
            italic: true for italic, false for upright.
            underline: Underline.
            color: 6-digit hex or a color name.
            alignment: Paragraph alignment.
            space_before_pt: Space above.
            space_after_pt: Space below.
            line_spacing: Line spacing multiple.
            indent_left_in: Left indent.
            keep_with_next: Keep on the same page as the next paragraph (useful for headings).
        """
        changed = doc.modify_style(
            name, style_type, font=font, size_pt=size_pt, bold=bold, italic=italic, underline=underline,
            color=color, alignment=alignment, space_before_pt=space_before_pt, space_after_pt=space_after_pt,
            line_spacing=line_spacing, indent_left_in=indent_left_in, keep_with_next=keep_with_next,
        )
        return f"Updated {style_type} style {changed!r}; every paragraph using it follows, unless it overrides the change with its own formatting."

    @tool
    def set_page_setup(
        section: Optional[int] = None,
        paper: Optional[Literal["letter", "legal", "tabloid", "executive", "a3", "a4", "a5"]] = None,
        orientation: Optional[Literal["portrait", "landscape"]] = None,
        width_in: Optional[float] = None,
        height_in: Optional[float] = None,
        margin_top_in: Optional[float] = None,
        margin_bottom_in: Optional[float] = None,
        margin_left_in: Optional[float] = None,
        margin_right_in: Optional[float] = None,
        columns: Optional[int] = None,
        column_spacing_in: Optional[float] = None,
    ) -> str:
        """Set paper size, orientation, margins or text columns. Applies to the whole document, or to one section (e.g. a landscape page for a wide table: insert_section_break before and after it, then set that section). Only the settings given change.

        Args:
            section: Section number (from 1, see list_sections). Omit for every section.
            paper: Paper size; keeps the current orientation unless orientation is given.
            orientation: Portrait or landscape.
            width_in: Custom page width, instead of paper.
            height_in: Custom page height, instead of paper.
            margin_top_in: Top margin.
            margin_bottom_in: Bottom margin.
            margin_left_in: Left margin.
            margin_right_in: Right margin.
            columns: Number of text columns (1 for none).
            column_spacing_in: Gap between columns.
        """
        numbers = doc.set_page_setup(
            section, paper=paper, orientation=orientation, width_in=width_in, height_in=height_in,
            margin_top_in=margin_top_in, margin_bottom_in=margin_bottom_in, margin_left_in=margin_left_in,
            margin_right_in=margin_right_in, columns=columns, column_spacing_in=column_spacing_in,
        )
        pages = {s["section"]: s["page"] for s in doc.sections()}
        lines = [f"{'Section ' + str(n) + ': ' if len(pages) > 1 else 'Page: '}{describe_page(pages[n])}" for n in numbers]
        return "Updated the page setup.\n" + "\n".join(lines)

    @tool
    def set_footnote_format(
        kind: Literal["footnote", "endnote"] = "footnote",
        number_format: Optional[Literal["decimal", "lower_roman", "upper_roman", "lower_letter", "upper_letter", "symbols"]] = None,
        start_at: Optional[int] = None,
        restart: Optional[Literal["continuous", "each_section", "each_page"]] = None,
    ) -> str:
        """Set how footnotes or endnotes are numbered across the document: the style of number, the first number, and when numbering starts again.

        Args:
            kind: Footnotes or endnotes.
            number_format: decimal 1, 2, 3; lower_roman i, ii; upper_roman I, II; lower_letter a, b; upper_letter A, B; symbols *, †, ‡.
            start_at: Number of the first note.
            restart: Number straight through, start again in each section, or (footnotes only) on each page.
        """
        result = doc.set_note_format(kind, number_format, start_at, restart)
        return (f"{kind.capitalize()}s are now numbered {result['format'].replace('_', ' ')}, "
                f"starting at {result['start_at']}, restart {result['restart'].replace('_', ' ')}.")

    @tool
    def set_list_format(blocks: list[str], level: Optional[int] = None, start_at: Optional[int] = None) -> str:
        """Change list items: nest them under the item above, or restart the numbering. The blocks must already be list items. Give level, start_at or both.

        Args:
            blocks: Ids of the list items.
            level: Nesting level: 0 outer list, 1 sub-items, up to 8.
            start_at: Restart numbering at the first block with this number (usually 1); later items follow on.
        """
        blocks = as_list(blocks)
        if level is None and start_at is None:
            raise ValueError("Give level, start_at or both. Nothing was changed.")
        done = []
        if level is not None:
            count = sum(doc.set_list_level(ref, level) for ref in blocks)
            done.append(f"set {count} item(s) to level {level}")
        if start_at is not None:
            count = doc.restart_numbering(blocks[0], start_at)
            done.append(f"restarted numbering at {start_at} from {blocks[0]} ({count} item(s) renumbered)")
        return (", ".join(done)).capitalize() + "."

    @tool
    def format_text(
        blocks: list[str],
        match: Optional[str] = None,
        bold: Optional[bool] = None,
        italic: Optional[bool] = None,
        underline: Optional[bool] = None,
        strike: Optional[bool] = None,
        color: Optional[str] = None,
        size_pt: Optional[float] = None,
        font: Optional[str] = None,
        highlight: Optional[str] = None,
    ) -> str:
        """Apply character formatting to whole blocks, or only to some text inside them. true turns an effect on, false off.

        Args:
            blocks: Block ids, or table refs: cell 'b3[0,1]', row 'b3[0,*]', column 'b3[*,1]', or a table id for the whole table.
            match: Only format this exact text. Omit to format all text.
            bold: Bold.
            italic: Italic.
            underline: Underline.
            strike: Strikethrough.
            color: 6-digit hex (e.g. '1F4E79') or a color name.
            size_pt: Font size.
            font: Font family.
            highlight: Color name such as 'yellow', or 'none' to remove.
        """
        count = sum(
            doc.format_text(
                ref, match, bold=bold, italic=italic, underline=underline, strike=strike,
                color=color, size_pt=size_pt, font=font, highlight=highlight,
            )
            for ref in as_list(blocks)
        )
        return f"Formatted {count} run(s) in {len(as_list(blocks))} block(s)."

    @tool
    def set_paragraph_format(
        blocks: list[str],
        alignment: Optional[Literal["left", "center", "right", "justify"]] = None,
        space_before_pt: Optional[float] = None,
        space_after_pt: Optional[float] = None,
        line_spacing: Optional[float] = None,
        indent_left_in: Optional[float] = None,
        indent_right_in: Optional[float] = None,
        first_line_indent_in: Optional[float] = None,
        page_break_before: Optional[bool] = None,
        keep_with_next: Optional[bool] = None,
    ) -> str:
        """Set paragraph layout: alignment, spacing, indentation and page breaks.

        Args:
            blocks: Block ids, or table refs: cell 'b3[0,1]', row 'b3[0,*]', column 'b3[*,1]'.
            alignment: Horizontal alignment.
            space_before_pt: Space above.
            space_after_pt: Space below.
            line_spacing: Line spacing multiple, e.g. 1.0, 1.5 or 2.0.
            indent_left_in: Left indent.
            indent_right_in: Right indent.
            first_line_indent_in: Negative for a hanging indent.
            page_break_before: Start the paragraph on a new page.
            keep_with_next: Keep on the same page as the next paragraph.
        """
        count = sum(
            doc.set_paragraph_format(
                ref, alignment=alignment, space_before_pt=space_before_pt, space_after_pt=space_after_pt,
                line_spacing=line_spacing, indent_left_in=indent_left_in, indent_right_in=indent_right_in,
                first_line_indent_in=first_line_indent_in, page_break_before=page_break_before,
                keep_with_next=keep_with_next,
            )
            for ref in as_list(blocks)
        )
        return f"Formatted {count} paragraph(s)."

    return [set_paragraph_style, create_style, modify_style, set_list_format, format_text, set_paragraph_format,
            set_page_setup, set_footnote_format]
