from __future__ import annotations

from mcp_instance import mcp
from win32com.client import constants
from word_client import open_word_document


@mcp.tool
def add_footnote(
    filename: str,
    paragraph_index: int,
    footnote_text: str,
) -> str:
    """
    Add a footnote to a specific paragraph.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph (1-based)
        footnote_text: Text for the footnote
    """
    with open_word_document(filename) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        para = doc.Paragraphs.Item(paragraph_index)
        rng = para.Range
        rng.Collapse(constants.wdCollapseEnd)

        # Add footnote
        footnote = doc.Footnotes.Add(rng)
        footnote.Range.Text = footnote_text

    return f'Footnote added to paragraph {paragraph_index}'


@mcp.tool
def add_footnote_after_text(
    filename: str,
    search_text: str,
    footnote_text: str,
) -> str:
    """
    Add a footnote after specific text.

    Args:
        filename: Path to Word document
        search_text: Text to search for
        footnote_text: Text for the footnote
    """
    with open_word_document(filename) as (word, doc):
        find = doc.Content.Find
        find.Text = search_text

        if not find.Execute():
            return f"Text '{search_text}' not found in document"

        rng = find.Parent
        rng.Collapse(constants.wdCollapseEnd)

        footnote = doc.Footnotes.Add(rng)
        footnote.Range.Text = footnote_text

    return f"Footnote added after '{search_text}'"


@mcp.tool
def add_endnote(
    filename: str,
    paragraph_index: int,
    endnote_text: str,
) -> str:
    """
    Add an endnote to a specific paragraph.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph (1-based)
        endnote_text: Text for the endnote
    """
    with open_word_document(filename) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        para = doc.Paragraphs.Item(paragraph_index)
        rng = para.Range
        rng.Collapse(constants.wdCollapseEnd)

        # Add endnote
        endnote = doc.Endnotes.Add(rng)
        endnote.Range.Text = endnote_text

    return f'Endnote added to paragraph {paragraph_index}'


@mcp.tool
def convert_footnotes_to_endnotes(filename: str) -> str:
    """
    Convert all footnotes to endnotes in a document.

    Args:
        filename: Path to Word document
    """
    with open_word_document(filename) as (word, doc):
        count = 0
        # Convert in reverse order to avoid index shifting
        for i in range(doc.Footnotes.Count, 0, -1):
            footnote = doc.Footnotes.Item(i)
            footnote.Convert(constants.wdConvertToEndnote)
            count += 1

    return f'Converted {count} footnotes to endnotes in {filename}'


@mcp.tool
def customize_footnote_style(
    filename: str,
    numbering_format: str = '1, 2, 3',
    start_number: int = 1,
    font_name: str | None = None,
    font_size: int | None = None,
) -> str:
    """
    Customize footnote numbering and formatting.

    Args:
        filename: Path to Word document
        numbering_format: '1, 2, 3', 'a, b, c', 'A, B, C',
                          'i, ii, iii', or 'I, II, III'
        start_number: Starting number
        font_name: Font for footnote text
        font_size: Font size for footnote text
    """
    with open_word_document(filename) as (word, doc):
        # Set numbering format
        format_map = {
            '1, 2, 3': constants.wdNoteNumberStyleArabic,
            'a, b, c': constants.wdNoteNumberStyleLowercaseLetter,
            'A, B, C': constants.wdNoteNumberStyleUppercaseLetter,
            'i, ii, iii': constants.wdNoteNumberStyleLowercaseRoman,
            'I, II, III': constants.wdNoteNumberStyleUppercaseRoman,
        }

        if numbering_format in format_map:
            doc.Footnotes.NumberStyle = format_map[numbering_format]

        doc.Footnotes.StartingNumber = start_number

        # Apply formatting to all footnotes
        if font_name or font_size:
            for i in range(1, doc.Footnotes.Count + 1):
                footnote = doc.Footnotes.Item(i)
                if font_name:
                    footnote.Range.Font.Name = font_name
                    footnote.Range.Font.NameAscii = font_name
                    footnote.Range.Font.NameFarEast = font_name
                if font_size:
                    footnote.Range.Font.Size = font_size

    return f'Footnote style customized in {filename}'


@mcp.tool
def delete_footnote(
    filename: str,
    footnote_index: int | None = None,
    search_text: str | None = None,
) -> str:
    """
    Delete a footnote by index or by searching for text in footnote.

    Args:
        filename: Path to Word document
        footnote_index: Index of footnote to delete (1-based, optional)
        search_text: Text to search for in footnote (optional)
    """
    with open_word_document(filename) as (word, doc):
        if footnote_index:
            if footnote_index < 1 or footnote_index > doc.Footnotes.Count:
                return (
                    f'Invalid footnote index. '
                    f'Document has {doc.Footnotes.Count} footnotes.'
                )

            doc.Footnotes.Item(footnote_index).Delete()
            return f'Footnote {footnote_index} deleted'

        elif search_text:
            found = False
            for i in range(doc.Footnotes.Count, 0, -1):
                footnote = doc.Footnotes.Item(i)
                if search_text in footnote.Range.Text:
                    footnote.Delete()
                    found = True
                    break

            if found:
                return f"Footnote containing '{search_text}' deleted"
            else:
                return f"No footnote found containing '{search_text}'"

        else:
            return 'Must provide either footnote_index or search_text'
