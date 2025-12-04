from __future__ import annotations

from typing import Literal

from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def set_page_margins(
    file_path: str,
    top_cm: float,
    bottom_cm: float,
    left_cm: float,
    right_cm: float,
) -> None:
    """
    Set page margins (in centimeters) for the first section.

    The same margins will be applied to the whole document.
    """
    with open_word_document(file_path) as (_, doc):
        section = doc.Sections(1)
        # Word ä»?point ?ºå®ä½ï?1cm ??28.35 point
        factor = 28.35
        section.PageSetup.TopMargin = top_cm * factor
        section.PageSetup.BottomMargin = bottom_cm * factor
        section.PageSetup.LeftMargin = left_cm * factor
        section.PageSetup.RightMargin = right_cm * factor


@mcp.tool
def set_orientation(
    file_path: str,
    orientation: Literal['portrait', 'landscape'] = 'portrait',
) -> None:
    """
    Set page orientation for the first section.

    orientation: 'portrait' or 'landscape'.
    """
    with open_word_document(file_path) as (_, doc):
        section = doc.Sections(1)
        if orientation == 'portrait':
            section.PageSetup.Orientation = 0  # wdOrientPortrait
        else:
            section.PageSetup.Orientation = 1  # wdOrientLandscape


@mcp.tool
def set_page_header(
    file_path: str,
    text: str,
    alignment: Literal['left', 'center', 'right'] = 'center',
    font_name: str | None = None,
    font_size: int | None = None,
) -> str:
    """
    Set page header for the document.

    Args:
        file_path: Path to Word document
        text: Header text content
        alignment: Text alignment (left, center, right)
        font_name: Optional font name
        font_size: Optional font size in points

    Returns:
        Success message
    """
    with open_word_document(file_path) as (word, doc):
        section = doc.Sections(1)
        header = section.Headers(1)  # wdHeaderFooterPrimary
        header_range = header.Range
        header_range.Text = text

        # Set alignment
        if alignment == 'left':
            header_range.ParagraphFormat.Alignment = 0  # wdAlignParagraphLeft
        elif alignment == 'center':
            header_range.ParagraphFormat.Alignment = (
                1  # wdAlignParagraphCenter
            )
        elif alignment == 'right':
            header_range.ParagraphFormat.Alignment = 2  # wdAlignParagraphRight

        # Set formatting if provided
        if font_name:
            header_range.Font.Name = font_name
        if font_size:
            header_range.Font.Size = font_size

        return f"Header set successfully: '{text}'"


@mcp.tool
def set_page_footer(
    file_path: str,
    text: str,
    alignment: Literal['left', 'center', 'right'] = 'center',
    font_name: str | None = None,
    font_size: int | None = None,
) -> str:
    """
    Set page footer for the document.

    Args:
        file_path: Path to Word document
        text: Footer text content
        alignment: Text alignment (left, center, right)
        font_name: Optional font name
        font_size: Optional font size in points

    Returns:
        Success message
    """
    with open_word_document(file_path) as (word, doc):
        section = doc.Sections(1)
        footer = section.Footers(1)  # wdHeaderFooterPrimary
        footer_range = footer.Range
        footer_range.Text = text

        # Set alignment
        if alignment == 'left':
            footer_range.ParagraphFormat.Alignment = 0  # wdAlignParagraphLeft
        elif alignment == 'center':
            footer_range.ParagraphFormat.Alignment = (
                1  # wdAlignParagraphCenter
            )
        elif alignment == 'right':
            footer_range.ParagraphFormat.Alignment = 2  # wdAlignParagraphRight

        # Set formatting if provided
        if font_name:
            footer_range.Font.Name = font_name
        if font_size:
            footer_range.Font.Size = font_size

        return f"Footer set successfully: '{text}'"


@mcp.tool
def add_page_numbers(
    file_path: str,
    position: Literal['top', 'bottom'] = 'bottom',
    alignment: Literal['left', 'center', 'right'] = 'center',
    format_style: Literal[
        'arabic',
        'roman_upper',
        'roman_lower',
        'alpha_upper',
        'alpha_lower',
    ] = 'arabic',
    start_number: int = 1,
) -> str:
    """
    Add page numbers to the document.

    Args:
        file_path: Path to Word document
        position: Position of page numbers (top/bottom)
        alignment: Alignment (left/center/right)
        format_style: Number format style
        start_number: Starting page number

    Returns:
        Success message
    """
    with open_word_document(file_path) as (word, doc):
        section = doc.Sections(1)

        # Choose header or footer based on position
        if position == 'top':
            container = section.Headers(1)
        else:
            container = section.Footers(1)

        container_range = container.Range

        # Set alignment
        align_map = {'left': 0, 'center': 1, 'right': 2}
        container_range.ParagraphFormat.Alignment = align_map.get(alignment, 1)

        # Set page number format
        format_map = {
            'arabic': 0,  # wdPageNumberStyleArabic
            'roman_upper': 1,  # wdPageNumberStyleUppercaseRoman
            'roman_lower': 2,  # wdPageNumberStyleLowercaseRoman
            'alpha_upper': 3,  # wdPageNumberStyleUppercaseLetter
            'alpha_lower': 4,  # wdPageNumberStyleLowercaseLetter
        }

        section.PageSetup.PageNumbering.Format = format_map.get(
            format_style,
            0,
        )
        section.PageSetup.PageNumbering.StartingNumber = start_number

        # Insert page number field
        container_range.Fields.Add(
            Range=container_range,
            Type=33,  # wdFieldPage
        )

        return (
            f'Page numbers added at {position} '
            f'({alignment} aligned, format: {format_style})'
        )


@mcp.tool
def set_page_size(
    file_path: str,
    width_cm: float = 21.0,
    height_cm: float = 29.7,
) -> str:
    """
    Set custom page size (default is A4: 21cm x 29.7cm).

    Args:
        file_path: Path to Word document
        width_cm: Page width in centimeters
        height_cm: Page height in centimeters

    Returns:
        Success message
    """
    with open_word_document(file_path) as (word, doc):
        section = doc.Sections(1)
        # 1cm = 28.35 points
        factor = 28.35
        section.PageSetup.PageWidth = width_cm * factor
        section.PageSetup.PageHeight = height_cm * factor

        return f'Page size set to {width_cm}cm x {height_cm}cm'
