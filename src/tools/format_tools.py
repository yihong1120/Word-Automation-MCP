from __future__ import annotations

from mcp_instance import mcp
from win32com.client import constants
from word_client import open_word_document


@mcp.tool
def format_text(
    filename: str,
    paragraph_index: int,
    start_pos: int,
    end_pos: int,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    color: str | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
) -> str:
    """
    Format a specific range of text within a paragraph.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph (1-based)
        start_pos: Start position in paragraph (0-based)
        end_pos: End position in paragraph (0-based)
        bold: Make text bold
        italic: Make text italic
        underline: Underline text
        color: Text color as RGB hex
        font_size: Font size in points
        font_name: Font family name
    """
    with open_word_document(filename) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        para = doc.Paragraphs.Item(paragraph_index)
        rng = para.Range

        # Adjust range to selected text
        rng.Start = rng.Start + start_pos
        rng.End = rng.Start + (end_pos - start_pos)

        # Apply formatting
        if bold is not None:
            rng.Font.Bold = bold
        if italic is not None:
            rng.Font.Italic = italic
        if underline is not None:
            rng.Font.Underline = (
                constants.wdUnderlineSingle
                if underline
                else constants.wdUnderlineNone
            )
        if font_size:
            rng.Font.Size = font_size
        if font_name:
            rng.Font.Name = font_name
            rng.Font.NameAscii = font_name
            rng.Font.NameFarEast = font_name
        if color:
            rgb = int(color, 16) if isinstance(color, str) else color
            b = (rgb >> 16) & 0xFF
            g = (rgb >> 8) & 0xFF
            r = rgb & 0xFF
            rng.Font.Color = r + (g << 8) + (b << 16)

    return f'Text formatted in paragraph {paragraph_index}'


@mcp.tool
def format_table(
    filename: str,
    table_index: int,
    has_header_row: bool | None = None,
    border_style: str | None = None,
) -> str:
    """
    Format a table with borders and structure.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        has_header_row: Format first row as header
        border_style: 'single', 'double', 'thick', or 'none'
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        # Apply borders
        if border_style:
            if border_style == 'none':
                table.Borders.Enable = False
            else:
                table.Borders.Enable = True
                if border_style == 'single':
                    table.Borders.OutsideLineStyle = (
                        constants.wdLineStyleSingle
                    )
                elif border_style == 'double':
                    table.Borders.OutsideLineStyle = (
                        constants.wdLineStyleDouble
                    )
                elif border_style == 'thick':
                    table.Borders.OutsideLineStyle = (
                        constants.wdLineStyleSingle
                    )
                    table.Borders.OutsideLineWidth = constants.wdLineWidth300pt

        # Format header row
        if has_header_row and table.Rows.Count > 0:
            header_row = table.Rows.Item(1)
            for cell in header_row.Cells:
                cell.Range.Font.Bold = True
                # Light blue background
                # RGB(0x00, 0x72, 0xC4)
                cell.Shading.BackgroundPatternColor = 0xC4724400

    return f'Table {table_index} formatted in {filename}'


@mcp.tool
def set_table_cell_shading(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    fill_color: str,
    pattern: str = 'clear',
) -> str:
    """
    Apply shading to a specific table cell.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        row_index: Row index (1-based)
        col_index: Column index (1-based)
        fill_color: Color as RGB hex (e.g., 'FF0000')
        pattern: Shading pattern (default: 'clear')
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if row_index < 1 or row_index > table.Rows.Count:
            return (
                f'Invalid row index. '
                f'Table has {table.Rows.Count} rows.'
            )
        if col_index < 1 or col_index > table.Columns.Count:
            return (
                f'Invalid column index. '
                f'Table has {table.Columns.Count} columns.'
            )

        cell = table.Cell(row_index, col_index)

        # Convert hex color to RGB
        rgb = (
            int(fill_color, 16)
            if isinstance(
                fill_color,
                str,
            )
            else fill_color
        )
        b = (rgb >> 16) & 0xFF
        g = (rgb >> 8) & 0xFF
        r = rgb & 0xFF
        color_value = r + (g << 8) + (b << 16)

        cell.Shading.BackgroundPatternColor = color_value

    return (
        f'Cell shading applied at '
        f'({row_index}, {col_index}) in table {table_index}'
    )


@mcp.tool
def apply_table_alternating_rows(
    filename: str,
    table_index: int,
    color1: str = 'FFFFFF',
    color2: str = 'F2F2F2',
) -> str:
    """
    Apply alternating row colors to a table.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        color1: First color as RGB hex
        color2: Alternate color as RGB hex
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        for i in range(1, table.Rows.Count + 1):
            color = color1 if i % 2 == 1 else color2
            rgb = int(color, 16)
            b = (rgb >> 16) & 0xFF
            g = (rgb >> 8) & 0xFF
            r = rgb & 0xFF
            color_value = r + (g << 8) + (b << 16)

            row = table.Rows.Item(i)
            for cell in row.Cells:
                cell.Shading.BackgroundPatternColor = color_value

    return f'Alternating row colors applied to table {table_index}'


@mcp.tool
def highlight_table_header(
    filename: str,
    table_index: int,
    header_color: str = '4472C4',
    text_color: str = 'FFFFFF',
) -> str:
    """
    Apply special highlighting to table header row.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        header_color: Header background color as RGB hex
        text_color: Header text color as RGB hex
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if table.Rows.Count < 1:
            return 'Table has no rows'

        # Header background
        rgb = int(header_color, 16)
        b = (rgb >> 16) & 0xFF
        g = (rgb >> 8) & 0xFF
        r = rgb & 0xFF
        bg_color = r + (g << 8) + (b << 16)

        # Text color
        rgb = int(text_color, 16)
        b = (rgb >> 16) & 0xFF
        g = (rgb >> 8) & 0xFF
        r = rgb & 0xFF
        fg_color = r + (g << 8) + (b << 16)

        header_row = table.Rows.Item(1)
        for cell in header_row.Cells:
            cell.Shading.BackgroundPatternColor = bg_color
            cell.Range.Font.Color = fg_color
            cell.Range.Font.Bold = True

    return f'Header row highlighted in table {table_index}'


@mcp.tool
def merge_table_cells(
    filename: str,
    table_index: int,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
) -> str:
    """
    Merge cells in a rectangular area of a table.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        start_row: Starting row (1-based)
        start_col: Starting column (1-based)
        end_row: Ending row (1-based)
        end_col: Ending column (1-based)
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        # Validate indices
        if start_row < 1 or end_row > table.Rows.Count:
            return (
                f'Invalid row range. '
                f'Table has {table.Rows.Count} rows.'
            )
        if start_col < 1 or end_col > table.Columns.Count:
            return (
                f'Invalid column range. '
                f'Table has {table.Columns.Count} columns.'
            )

        # Get the cells
        start_cell = table.Cell(start_row, start_col)
        end_cell = table.Cell(end_row, end_col)

        # Merge
        start_cell.Merge(end_cell)

    return (
        f'Cells merged in table {table_index} '
        f'from ({start_row},{start_col}) to ({end_row},{end_col})'
    )


@mcp.tool
def set_table_cell_alignment(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    horizontal: str = 'left',
    vertical: str = 'top',
) -> str:
    """
    Set text alignment for a specific table cell.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        row_index: Row index (1-based)
        col_index: Column index (1-based)
        horizontal: 'left', 'center', 'right', or 'justify'
        vertical: 'top', 'center', or 'bottom'
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)
        cell = table.Cell(row_index, col_index)

        # Horizontal alignment
        h_align = {
            'left': constants.wdAlignParagraphLeft,
            'center': constants.wdAlignParagraphCenter,
            'right': constants.wdAlignParagraphRight,
            'justify': constants.wdAlignParagraphJustify,
        }.get(horizontal.lower(), constants.wdAlignParagraphLeft)

        cell.Range.ParagraphFormat.Alignment = h_align

        # Vertical alignment
        v_align = {
            'top': constants.wdCellAlignVerticalTop,
            'center': constants.wdCellAlignVerticalCenter,
            'bottom': constants.wdCellAlignVerticalBottom,
        }.get(vertical.lower(), constants.wdCellAlignVerticalTop)

        cell.VerticalAlignment = v_align

    return (
        f'Cell alignment set at '
        f'({row_index}, {col_index}) in table {table_index}'
    )


@mcp.tool
def format_table_cell_text(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    text_content: str | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    color: str | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
) -> str:
    """
    Format text within a specific table cell.

    Args:
        filename: Path to Word document
        table_index: Index of table (1-based)
        row_index: Row index (1-based)
        col_index: Column index (1-based)
        text_content: New text content (optional)
        bold: Make text bold
        italic: Make text italic
        underline: Underline text
        color: Text color as RGB hex
        font_size: Font size in points
        font_name: Font family name
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)
        cell = table.Cell(row_index, col_index)

        # Set text if provided
        if text_content is not None:
            cell.Range.Text = text_content

        # Apply formatting
        if bold is not None:
            cell.Range.Font.Bold = bold
        if italic is not None:
            cell.Range.Font.Italic = italic
        if underline is not None:
            cell.Range.Font.Underline = (
                constants.wdUnderlineSingle
                if underline
                else constants.wdUnderlineNone
            )
        if font_size:
            cell.Range.Font.Size = font_size
        if font_name:
            cell.Range.Font.Name = font_name
            cell.Range.Font.NameAscii = font_name
            cell.Range.Font.NameFarEast = font_name
        if color:
            rgb = int(color, 16) if isinstance(color, str) else color
            b = (rgb >> 16) & 0xFF
            g = (rgb >> 8) & 0xFF
            r = rgb & 0xFF
            cell.Range.Font.Color = r + (g << 8) + (b << 16)

    return (
        f'Cell text formatted at '
        f'({row_index}, {col_index}) in table {table_index}'
    )


@mcp.tool
def create_custom_style(
    filename: str,
    style_name: str,
    bold: bool | None = None,
    italic: bool | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
    color: str | None = None,
    base_style: str | None = None,
) -> str:
    """
    Create a custom style in the document.

    Args:
        filename: Path to Word document
        style_name: Name for the new style
        bold: Make text bold
        italic: Make text italic
        font_size: Font size in points
        font_name: Font family name
        color: Text color as RGB hex
        base_style: Base style to inherit from
    """
    with open_word_document(filename) as (word, doc):
        try:
            # Check if style already exists
            style = doc.Styles(style_name)
            return f"Style '{style_name}' already exists"
        except Exception:
            # Create new style
            style = doc.Styles.Add(
                style_name,
                constants.wdStyleTypeParagraph,
            )

            if base_style:
                try:
                    style.BaseStyle = base_style
                except Exception:
                    pass

            # Apply formatting
            if bold is not None:
                style.Font.Bold = bold
            if italic is not None:
                style.Font.Italic = italic
            if font_size:
                style.Font.Size = font_size
            if font_name:
                style.Font.Name = font_name
                style.Font.NameAscii = font_name
                style.Font.NameFarEast = font_name
            if color:
                rgb = int(color, 16)
                b = (rgb >> 16) & 0xFF
                g = (rgb >> 8) & 0xFF
                r = rgb & 0xFF
                style.Font.Color = r + (g << 8) + (b << 16)

    return f"Custom style '{style_name}' created in {filename}"


@mcp.tool
def set_table_column_width(
    filename: str,
    table_index: int,
    column_index: int,
    width_cm: float,
) -> str:
    """
    Set width for a specific table column.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        column_index: Column index (1-based)
        width_cm: Column width in centimeters

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if column_index < 1 or column_index > table.Columns.Count:
            return (
                f'Invalid column index. '
                f'Table has {table.Columns.Count} columns.'
            )

        # 1cm = 28.35 points
        column = table.Columns.Item(column_index)
        column.SetWidth(width_cm * 28.35, 0)  # wdAdjustNone

        return (
            f'Column {column_index} width set to '
            f'{width_cm}cm in table {table_index}'
        )


@mcp.tool
def set_table_column_widths(
    filename: str,
    table_index: int,
    widths_cm: list[float],
) -> str:
    """
    Set widths for multiple table columns at once.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        widths_cm: List of column widths in centimeters

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if len(widths_cm) > table.Columns.Count:
            return (
                f'Too many widths specified. '
                f'Table has {table.Columns.Count} columns.'
            )

        # Set widths for each column
        for i, width in enumerate(widths_cm, start=1):
            column = table.Columns.Item(i)
            column.SetWidth(width * 28.35, 0)  # wdAdjustNone

        return (
            f'Set widths for {len(widths_cm)} columns in table {table_index}'
        )


@mcp.tool
def auto_fit_table_columns(
    filename: str,
    table_index: int,
) -> str:
    """
    Auto-fit table columns to content.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)
        table.AutoFitBehavior(1)  # wdAutoFitContent

        return f'Table {table_index} columns auto-fitted to content'


@mcp.tool
def set_table_width(
    filename: str,
    table_index: int,
    width_cm: float,
) -> str:
    """
    Set total table width.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        width_cm: Total table width in centimeters

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)
        table.PreferredWidth = width_cm * 28.35

        return f'Table {table_index} width set to {width_cm}cm'


@mcp.tool
def set_table_cell_padding(
    filename: str,
    table_index: int,
    row_index: int,
    column_index: int,
    top_pt: float = 0,
    bottom_pt: float = 0,
    left_pt: float = 0,
    right_pt: float = 0,
) -> str:
    """
    Set padding for a specific table cell.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        row_index: Row index (1-based)
        column_index: Column index (1-based)
        top_pt: Top padding in points
        bottom_pt: Bottom padding in points
        left_pt: Left padding in points
        right_pt: Right padding in points

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if row_index < 1 or row_index > table.Rows.Count:
            return (
                f'Invalid row index. '
                f'Table has {table.Rows.Count} rows.'
            )
        if column_index < 1 or column_index > table.Columns.Count:
            return (
                f'Invalid column index. '
                f'Table has {table.Columns.Count} columns.'
            )

        cell = table.Cell(row_index, column_index)

        # Set cell margins
        cell.TopPadding = top_pt
        cell.BottomPadding = bottom_pt
        cell.LeftPadding = left_pt
        cell.RightPadding = right_pt

        return (
            f'Cell ({row_index},{column_index}) padding set '
            f'in table {table_index}'
        )


@mcp.tool
def merge_table_cells_horizontal(
    filename: str,
    table_index: int,
    row_index: int,
    start_column: int,
    end_column: int,
) -> str:
    """
    Merge cells horizontally in a single row.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        row_index: Row index (1-based)
        start_column: Starting column index (1-based)
        end_column: Ending column index (1-based)

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if row_index < 1 or row_index > table.Rows.Count:
            return f'Invalid row index. Table has {table.Rows.Count} rows.'

        # Get range of cells to merge
        start_cell = table.Cell(row_index, start_column)
        end_cell = table.Cell(row_index, end_column)

        # Merge cells
        start_cell.Merge(end_cell)

        return (
            f'Merged cells from column {start_column} to '
            f'{end_column} in row {row_index}'
        )


@mcp.tool
def merge_table_cells_vertical(
    filename: str,
    table_index: int,
    column_index: int,
    start_row: int,
    end_row: int,
) -> str:
    """
    Merge cells vertically in a single column.

    Args:
        filename: Path to Word document
        table_index: Table index (1-based)
        column_index: Column index (1-based)
        start_row: Starting row index (1-based)
        end_row: Ending row index (1-based)

    Returns:
        Success message
    """
    with open_word_document(filename) as (word, doc):
        if table_index < 1 or table_index > doc.Tables.Count:
            return (
                f'Invalid table index. Document has {doc.Tables.Count} tables.'
            )

        table = doc.Tables.Item(table_index)

        if column_index < 1 or column_index > table.Columns.Count:
            return (
                f'Invalid column index. '
                f'Table has {table.Columns.Count} columns.'
            )

        # Get range of cells to merge
        start_cell = table.Cell(start_row, column_index)
        end_cell = table.Cell(end_row, column_index)

        # Merge cells
        start_cell.Merge(end_cell)

        return (
            f'Merged cells from row {start_row} to '
            f'{end_row} in column {column_index}'
        )
