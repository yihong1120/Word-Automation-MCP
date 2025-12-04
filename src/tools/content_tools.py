from __future__ import annotations

from pathlib import Path

from config import CONFIG
from mcp_instance import mcp
from win32com.client import constants
from word_client import open_word_document


@mcp.tool
def add_paragraph(
    filename: str,
    text: str,
    style: str | None = None,
    font_name: str | None = None,
    font_size: int | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
) -> str:
    """
    Add a paragraph to a Word document with optional formatting.

    Args:
        filename: Path to Word document
        text: Paragraph text content
        style: Optional paragraph style name
        font_name: Font family (e.g., 'Arial', 'Times New Roman')
        font_size: Font size in points
        bold: Make text bold
        italic: Make text italic
        color: Text color as RGB hex (e.g., 'FF0000' for red)
    """
    with open_word_document(filename) as (word, doc):
        # Add paragraph at the end
        rng = doc.Range()
        rng.Collapse(constants.wdCollapseEnd)
        para = doc.Paragraphs.Add(rng)
        para.Range.Text = text

        # Apply style if specified
        if style:
            try:
                para.Style = style
            except Exception:
                pass

        # Apply direct formatting
        if font_name:
            para.Range.Font.Name = font_name
            para.Range.Font.NameAscii = font_name
            para.Range.Font.NameFarEast = font_name
        else:
            # 默认：中?�使?��?楷�?，英?�使??Times New Roman
            para.Range.Font.NameFarEast = 'DFKai-SB'
            para.Range.Font.NameAscii = 'Times New Roman'
        if font_size:
            para.Range.Font.Size = font_size
        if bold is not None:
            para.Range.Font.Bold = bold
        if italic is not None:
            para.Range.Font.Italic = italic
        if color:
            # Convert hex color to RGB
            rgb = int(color, 16) if isinstance(color, str) else color
            b = (rgb >> 16) & 0xFF
            g = (rgb >> 8) & 0xFF
            r = rgb & 0xFF
            para.Range.Font.Color = r + (g << 8) + (b << 16)

        para.Range.InsertParagraphAfter()

    return f'Paragraph added to {filename}'


@mcp.tool
def add_heading(
    filename: str,
    text: str,
    level: int = 1,
    font_name: str | None = None,
    font_size: int | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    border_bottom: bool = False,
) -> str:
    """
    Add a heading to a Word document with optional formatting.

    Args:
        filename: Path to Word document
        text: Heading text
        level: Heading level (1-9)
        font_name: Font family
        font_size: Font size in points
        bold: Make heading bold
        italic: Make heading italic
        border_bottom: Add bottom border for section headers
    """
    with open_word_document(filename) as (word, doc):
        rng = doc.Range()
        rng.Collapse(constants.wdCollapseEnd)
        para = doc.Paragraphs.Add(rng)
        para.Range.Text = text

        # Apply heading style
        style_name = f'Heading {level}'
        try:
            para.Style = style_name
        except Exception:
            pass

        # Apply direct formatting
        if font_name:
            para.Range.Font.Name = font_name
            para.Range.Font.NameAscii = font_name
            para.Range.Font.NameFarEast = font_name
        else:
            # 默认：中?�使?��?楷�?，英?�使??Times New Roman
            para.Range.Font.NameFarEast = 'DFKai-SB'
            para.Range.Font.NameAscii = 'Times New Roman'
        if font_size:
            para.Range.Font.Size = font_size
        if bold is not None:
            para.Range.Font.Bold = bold
        if italic is not None:
            para.Range.Font.Italic = italic

        # Add border if requested
        if border_bottom:
            para.Borders(
                constants.wdBorderBottom,
            ).LineStyle = constants.wdLineStyleSingle
            para.Borders(
                constants.wdBorderBottom,
            ).LineWidth = constants.wdLineWidth150pt

        para.Range.InsertParagraphAfter()

    return f'Heading level {level} added to {filename}'


@mcp.tool
def add_table(
    filename: str,
    rows: int,
    cols: int,
    data: list[list[str]] | None = None,
) -> str:
    """
    Add a table to a Word document.

    Args:
        filename: Path to Word document
        rows: Number of rows
        cols: Number of columns
        data: 2D list of cell data (optional)
    """
    with open_word_document(filename) as (word, doc):
        rng = doc.Range()
        rng.Collapse(constants.wdCollapseEnd)
        table = doc.Tables.Add(rng, rows, cols)
        table.Borders.Enable = True

        # Fill with data if provided
        if data:
            for i, row_data in enumerate(data):
                if i >= rows:
                    break
                for j, cell_data in enumerate(row_data):
                    if j >= cols:
                        break
                    table.Cell(i + 1, j + 1).Range.Text = str(cell_data)

        rng.InsertParagraphAfter()

    return f'Table with {rows}x{cols} added to {filename}'


@mcp.tool
def add_picture(
    filename: str,
    image_path: str,
    width: float | None = None,
) -> str:
    """
    Add an image to a Word document.

    Args:
        filename: Path to Word document
        image_path: Path to image file
        width: Optional width in inches
    """
    img_file = Path(image_path)
    if not img_file.is_absolute():
        img_file = (CONFIG.base_dir / img_file).resolve()

    if not img_file.exists():
        return f'Image file not found: {image_path}'

    with open_word_document(filename) as (word, doc):
        rng = doc.Range()
        rng.Collapse(constants.wdCollapseEnd)
        shape = doc.InlineShapes.AddPicture(
            FileName=str(img_file),
            LinkToFile=False,
            SaveWithDocument=True,
            Range=rng,
        )

        if width:
            # Convert inches to points (1 inch = 72 points)
            shape.Width = width * 72
            shape.LockAspectRatio = True

        rng.InsertParagraphAfter()

    return f'Image added to {filename}'


@mcp.tool
def add_page_break(filename: str) -> str:
    """Add a page break to the document."""
    with open_word_document(filename) as (word, doc):
        rng = doc.Range()
        rng.Collapse(constants.wdCollapseEnd)
        rng.InsertBreak(constants.wdPageBreak)

    return f'Page break added to {filename}'


@mcp.tool
def delete_paragraph(filename: str, paragraph_index: int) -> str:
    """
    Delete a paragraph from a document.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph to delete (1-based)
    """
    with open_word_document(filename) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        doc.Paragraphs.Item(paragraph_index).Range.Delete()

    return f'Paragraph {paragraph_index} deleted from {filename}'


@mcp.tool
def search_and_replace(
    filename: str,
    find_text: str,
    replace_text: str,
) -> str:
    """
    Search for text and replace all occurrences.

    Args:
        filename: Path to Word document
        find_text: Text to find
        replace_text: Text to replace with
    """
    with open_word_document(filename) as (word, doc):
        find = doc.Content.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()

        find.Text = find_text
        find.Replacement.Text = replace_text
        find.Forward = True
        find.Wrap = constants.wdFindContinue
        find.Format = False
        find.MatchCase = False
        find.MatchWholeWord = False

        count = 0
        while find.Execute(Replace=constants.wdReplaceOne):
            count += 1

    return (
        f"Replaced {count} occurrences of '{find_text}' "
        f"with '{replace_text}' in {filename}"
    )


@mcp.tool
def insert_numbered_list(
    filename: str,
    items: list[str],
    target_text: str | None = None,
    target_paragraph_index: int | None = None,
    position: str = 'after',
) -> str:
    """
    Insert a numbered list into the document.

    Args:
        filename: Path to Word document
        items: List of items to add
        target_text: Text to search for (optional)
        target_paragraph_index: Paragraph index to insert at
                                (optional, 1-based)
        position: 'before' or 'after'
    """
    with open_word_document(filename) as (word, doc):
        # Find insertion point
        if target_paragraph_index:
            if (
                target_paragraph_index < 1
                or target_paragraph_index > doc.Paragraphs.Count
            ):
                return (
                    f'Invalid paragraph index. '
                    f'Document has {doc.Paragraphs.Count} paragraphs.'
                )
            para = doc.Paragraphs.Item(target_paragraph_index)
            rng = para.Range
        elif target_text:
            find = doc.Content.Find
            find.Text = target_text
            if not find.Execute():
                return f"Text '{target_text}' not found in document"
            rng = doc.Content.Find.Parent
        else:
            # Insert at end
            rng = doc.Range()
            rng.Collapse(constants.wdCollapseEnd)

        # Set insert position
        if position == 'before':
            rng.Collapse(constants.wdCollapseStart)
        else:
            rng.Collapse(constants.wdCollapseEnd)

        # Insert numbered list items
        for item in items:
            para = doc.Paragraphs.Add(rng)
            para.Range.Text = item
            para.Range.ListFormat.ApplyNumberDefault()
            para.Range.InsertParagraphAfter()
            rng.Collapse(constants.wdCollapseEnd)

    return (
        f'Numbered list with {len(items)} items '
        f'added to {filename}'
    )


@mcp.tool
def insert_bulleted_list(
    filename: str,
    items: list[str],
    target_text: str | None = None,
    target_paragraph_index: int | None = None,
    position: str = 'after',
) -> str:
    """
    Insert a bulleted list into the document.

    Args:
        filename: Path to Word document
        items: List of items to add
        target_text: Text to search for (optional)
        target_paragraph_index: Paragraph index to insert at
                                (optional, 1-based)
        position: 'before' or 'after'
    """
    with open_word_document(filename) as (word, doc):
        # Find insertion point
        if target_paragraph_index:
            if (
                target_paragraph_index < 1
                or target_paragraph_index > doc.Paragraphs.Count
            ):
                return (
                    f'Invalid paragraph index. '
                    f'Document has {doc.Paragraphs.Count} paragraphs.'
                )
            para = doc.Paragraphs.Item(target_paragraph_index)
            rng = para.Range
        elif target_text:
            find = doc.Content.Find
            find.Text = target_text
            if not find.Execute():
                return f"Text '{target_text}' not found in document"
            rng = doc.Content.Find.Parent
        else:
            # Insert at end
            rng = doc.Range()
            rng.Collapse(constants.wdCollapseEnd)

        # Set insert position
        if position == 'before':
            rng.Collapse(constants.wdCollapseStart)
        else:
            rng.Collapse(constants.wdCollapseEnd)

        # Insert bulleted list items
        for item in items:
            para = doc.Paragraphs.Add(rng)
            para.Range.Text = item
            para.Range.ListFormat.ApplyBulletDefault()
            para.Range.InsertParagraphAfter()
            rng.Collapse(constants.wdCollapseEnd)

    return (
        f'Bulleted list with {len(items)} items '
        f'added to {filename}'
    )


@mcp.tool
def get_paragraph_text(filename: str, paragraph_index: int) -> str:
    """
    Get text from a specific paragraph.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph (1-based)
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        text = doc.Paragraphs.Item(paragraph_index).Range.Text.strip()

    return str(text)


@mcp.tool
def find_text_in_document(
    filename: str,
    text_to_find: str,
    match_case: bool = True,
    whole_word: bool = False,
) -> list[dict]:
    """
    Find occurrences of specific text in a Word document.

    Returns list of dictionaries with paragraph_index and text context.
    """
    results = []

    with open_word_document(filename, read_only=True) as (word, doc):
        find = doc.Content.Find
        find.ClearFormatting()
        find.Text = text_to_find
        find.Forward = True
        find.Wrap = constants.wdFindStop
        find.MatchCase = match_case
        find.MatchWholeWord = whole_word

        occurrence = 0
        while find.Execute():
            occurrence += 1
            # Find which paragraph this is in
            rng = find.Parent
            for i in range(1, doc.Paragraphs.Count + 1):
                para = doc.Paragraphs.Item(i)
                if para.Range.InRange(rng):
                    results.append(
                        {
                            'occurrence': occurrence,
                            'paragraph_index': i,
                            # First 200 chars
                            'paragraph_text': para.Range.Text.strip()[:200],
                        },
                    )
                    break

            # Move to next
            rng.Collapse(constants.wdCollapseEnd)
            find.Execute()

    return results
