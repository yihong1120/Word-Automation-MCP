from __future__ import annotations

import win32com.client
from mcp_instance import mcp
from word_client import open_word_document

constants = win32com.client.constants


@mcp.tool
def create_table_robust(
    file_path: str,
    num_rows: int,
    num_cols: int,
    position: str = 'end',
    paragraph_index: int | None = None,
    validate_ranges: bool = True,
) -> str:
    """
    Robust table creation with validation and error handling.

    Args:
        file_path: Path to Word document
        num_rows: Number of rows (must be 1-100)
        num_cols: Number of columns (must be 1-50)
        position: "start", "end", or "paragraph"
        paragraph_index: Paragraph index if position is "paragraph" (1-based)
        validate_ranges: Enable range validation

    Returns:
        Success message with table details
    """
    # Input validation
    if validate_ranges:
        if num_rows < 1 or num_rows > 100:
            return (
                f'Error: num_rows must be between 1 and 100 (got {num_rows})'
            )
        if num_cols < 1 or num_cols > 50:
            return (
                f'Error: num_cols must be between 1 and 50 '
                f'(got {num_cols})'
            )
        if position not in ['start', 'end', 'paragraph']:
            return (
                f"Error: position must be 'start', 'end', or "
                f"'paragraph' (got '{position}')"
            )
        if position == 'paragraph' and paragraph_index is None:
            return (
                'Error: paragraph_index is required when '
                "position is 'paragraph'"
            )

    with open_word_document(file_path) as (word, doc):
        try:
            # Determine insertion point
            if position == 'start':
                rng = doc.Range(0, 0)
            elif position == 'end':
                rng = doc.Content
                rng.Collapse(0)  # wdCollapseEnd
            else:  # paragraph
                if (
                    paragraph_index is None
                    or paragraph_index < 1
                    or paragraph_index > doc.Paragraphs.Count
                ):
                    return (
                        f'Error: Invalid paragraph_index. '
                        f'Document has {doc.Paragraphs.Count} paragraphs'
                    )
                rng = doc.Paragraphs.Item(paragraph_index).Range

            # Create table with error handling
            table = doc.Tables.Add(rng, num_rows, num_cols)
            table.Borders.Enable = True

            return (
                f'Successfully created {num_rows}x{num_cols} '
                f'table at {position}'
            )

        except Exception as e:
            return f'Error creating table: {str(e)}'


@mcp.tool
def format_text_robust(
    file_path: str,
    paragraph_index: int,
    bold: bool | None = None,
    italic: bool | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
    color: str | None = None,
    validate_inputs: bool = True,
) -> str:
    """
    Robust text formatting with comprehensive validation.

    Args:
        file_path: Path to Word document
        paragraph_index: Paragraph to format (1-based)
        bold: Set bold formatting
        italic: Set italic formatting
        font_size: Font size in points (8-72)
        font_name: Font name
        color: Color name or RGB hex
        validate_inputs: Enable input validation

    Returns:
        Success message or detailed error
    """
    # Input validation
    if validate_inputs:
        if font_size is not None and (font_size < 8 or font_size > 72):
            return (
                f'Error: font_size must be between 8 and 72 (got {font_size})'
            )

        valid_colors = ['black', 'red', 'blue', 'green', 'yellow', 'white']
        if color is not None and color.lower() not in valid_colors:
            if not (color.startswith('#') and len(color) == 7):
                return (
                    f'Error: Invalid color. Use {valid_colors} or '
                    f'hex format #RRGGBB'
                )

    with open_word_document(file_path) as (word, doc):
        try:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return (
                    f'Error: Invalid paragraph_index. '
                    f'Document has {doc.Paragraphs.Count} paragraphs'
                )

            para = doc.Paragraphs.Item(paragraph_index)
            font = para.Range.Font

            changes = []

            if bold is not None:
                font.Bold = bold
                changes.append(f'bold={bold}')

            if italic is not None:
                font.Italic = italic
                changes.append(f'italic={italic}')

            if font_size is not None:
                font.Size = font_size
                changes.append(f'size={font_size}')

            if font_name is not None:
                font.Name = font_name
                changes.append(f'font={font_name}')

            if color is not None:
                color_map = {
                    'black': 0x000000,
                    'red': 0x0000FF,
                    'blue': 0xFF0000,
                    'green': 0x008000,
                    'yellow': 0x00FFFF,
                    'white': 0xFFFFFF,
                }
                if color.lower() in color_map:
                    font.Color = color_map[color.lower()]
                    changes.append(f'color={color}')
                elif color.startswith('#'):
                    # Convert hex to RGB
                    rgb = int(color[1:], 16)
                    font.Color = rgb
                    changes.append(f'color={color}')

            return (
                f"Formatted paragraph {paragraph_index}: {', '.join(changes)}"
            )

        except Exception as e:
            return f'Error formatting text: {str(e)}'


@mcp.tool
def insert_paragraph_robust(
    file_path: str,
    text: str,
    position: str = 'end',
    paragraph_index: int | None = None,
    style: str | None = None,
    max_length: int = 10000,
) -> str:
    """
    Robust paragraph insertion with length validation.

    Args:
        file_path: Path to Word document
        text: Text content to insert
        position: "start", "end", or "after"
        paragraph_index: Reference paragraph (1-based) for "after" position
        style: Paragraph style name
        max_length: Maximum text length allowed

    Returns:
        Success message or error
    """
    # Input validation
    if len(text) > max_length:
        return (
            f'Error: Text length ({len(text)}) exceeds maximum ({max_length})'
        )

    if position not in ['start', 'end', 'after']:
        return (
            f"Error: position must be 'start', 'end', or 'after' "
            f"(got '{position}')"
        )

    if position == 'after' and paragraph_index is None:
        return (
            "Error: paragraph_index is required when position is 'after'"
        )

    with open_word_document(file_path) as (word, doc):
        try:
            if position == 'start':
                rng = doc.Range(0, 0)
            elif position == 'end':
                rng = doc.Content
                rng.Collapse(0)  # wdCollapseEnd
            else:  # after
                if (
                    paragraph_index is None
                    or paragraph_index < 1
                    or paragraph_index > doc.Paragraphs.Count
                ):
                    return (
                        f'Error: Invalid paragraph_index. '
                        f'Document has {doc.Paragraphs.Count} paragraphs'
                    )
                para = doc.Paragraphs.Item(paragraph_index)
                rng = para.Range
                rng.Collapse(0)  # wdCollapseEnd

            rng.InsertAfter(text + '\n')

            if style:
                try:
                    rng.Style = style
                except Exception:
                    return (
                        f"Warning: Style '{style}' not found. "
                        'Paragraph inserted with default style.'
                    )

            return (
                f'Inserted paragraph at {position} '
                f'(length: {len(text)} chars)'
            )

        except Exception as e:
            return f'Error inserting paragraph: {str(e)}'


@mcp.tool
def merge_cells_robust(
    file_path: str,
    table_index: int,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    validate_merge: bool = True,
) -> str:
    """
    Robust cell merging with validation to prevent errors.

    Args:
        file_path: Path to Word document
        table_index: Table index (1-based)
        start_row: Starting row (1-based)
        start_col: Starting column (1-based)
        end_row: Ending row (1-based)
        end_col: Ending column (1-based)
        validate_merge: Enable merge validation

    Returns:
        Success message or detailed error
    """
    with open_word_document(file_path) as (word, doc):
        try:
            if table_index < 1 or table_index > doc.Tables.Count:
                return (
                    f'Error: Invalid table_index. '
                    f'Document has {doc.Tables.Count} tables'
                )

            table = doc.Tables.Item(table_index)

            # Validate indices
            if start_row < 1 or start_row > table.Rows.Count:
                return (
                    f'Error: start_row out of range. '
                    f'Table has {table.Rows.Count} rows'
                )
            if end_row < 1 or end_row > table.Rows.Count:
                return (
                    f'Error: end_row out of range. '
                    f'Table has {table.Rows.Count} rows'
                )
            if start_col < 1 or start_col > table.Columns.Count:
                return (
                    f'Error: start_col out of range. '
                    f'Table has {table.Columns.Count} columns'
                )
            if end_col < 1 or end_col > table.Columns.Count:
                return (
                    f'Error: end_col out of range. '
                    f'Table has {table.Columns.Count} columns'
                )

            if validate_merge:
                if start_row > end_row:
                    return (
                        f'Error: start_row ({start_row}) must be '
                        f'<= end_row ({end_row})'
                    )
                if start_col > end_col:
                    return (
                        f'Error: start_col ({start_col}) must be '
                        f'<= end_col ({end_col})'
                    )
                if start_row == end_row and start_col == end_col:
                    return 'Error: Cannot merge a single cell with itself'

            # Perform merge
            start_cell = table.Cell(start_row, start_col)
            end_cell = table.Cell(end_row, end_col)
            start_cell.Merge(end_cell)

            cells_merged = (end_row - start_row + 1) * (
                end_col - start_col + 1
            )
            return (
                f'Successfully merged {cells_merged} cells '
                f'({start_row},{start_col}) to ({end_row},{end_col})'
            )

        except Exception as e:
            return f'Error merging cells: {str(e)}'


@mcp.tool
def set_margins_robust(
    file_path: str,
    top: float | None = None,
    bottom: float | None = None,
    left: float | None = None,
    right: float | None = None,
    min_margin: float = 0.5,
    max_margin: float = 10.0,
) -> str:
    """
    Robust margin setting with range validation.

    Args:
        file_path: Path to Word document
        top: Top margin in cm
        bottom: Bottom margin in cm
        left: Left margin in cm
        right: Right margin in cm
        min_margin: Minimum allowed margin in cm
        max_margin: Maximum allowed margin in cm

    Returns:
        Success message or validation error
    """
    margins = {'top': top, 'bottom': bottom, 'left': left, 'right': right}

    # Validate margins
    for name, value in margins.items():
        if value is not None:
            if value < min_margin:
                return (
                    f'Error: {name} margin ({value}cm) is below '
                    f'minimum ({min_margin}cm)'
                )
            if value > max_margin:
                return (
                    f'Error: {name} margin ({value}cm) exceeds '
                    f'maximum ({max_margin}cm)'
                )

    with open_word_document(file_path) as (word, doc):
        try:
            page_setup = doc.PageSetup
            changes = []

            if top is not None:
                page_setup.TopMargin = top * 28.35
                changes.append(f'top={top}cm')
            if bottom is not None:
                page_setup.BottomMargin = bottom * 28.35
                changes.append(f'bottom={bottom}cm')
            if left is not None:
                page_setup.LeftMargin = left * 28.35
                changes.append(f'left={left}cm')
            if right is not None:
                page_setup.RightMargin = right * 28.35
                changes.append(f'right={right}cm')

            return f"Set margins: {', '.join(changes)}"

        except Exception as e:
            return f'Error setting margins: {str(e)}'
