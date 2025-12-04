from __future__ import annotations

from typing import Any
from typing import cast

import win32com.client
from mcp_instance import mcp
from word_client import CONFIG
from word_client import open_word_document

constants = win32com.client.constants


@mcp.tool
def batch_format_paragraphs(
    file_path: str,
    paragraph_indices: list[int],
    bold: bool | None = None,
    italic: bool | None = None,
    font_size: int | None = None,
    font_name: str | None = None,
) -> str:
    """
    Apply formatting to multiple paragraphs at once.

    Args:
        file_path: Path to Word document
        paragraph_indices: List of paragraph indices (1-based)
        bold: Set bold formatting
        italic: Set italic formatting
        font_size: Font size in points
        font_name: Font name

    Returns:
        Summary of formatting applied
    """
    if not paragraph_indices:
        return 'Error: paragraph_indices list is empty'

    with open_word_document(file_path) as (word, doc):
        success_count = 0
        failed_indices = []

        for idx in paragraph_indices:
            try:
                if idx < 1 or idx > doc.Paragraphs.Count:
                    failed_indices.append(idx)
                    continue

                para = doc.Paragraphs.Item(idx)
                font = para.Range.Font

                if bold is not None:
                    font.Bold = bold
                if italic is not None:
                    font.Italic = italic
                if font_size is not None:
                    font.Size = font_size
                if font_name is not None:
                    font.Name = font_name

                success_count += 1
            except Exception:
                failed_indices.append(idx)

        result = (
            f'Formatted {success_count}/'
            f'{len(paragraph_indices)} paragraphs'
        )
        if failed_indices:
            result += f' (failed: {failed_indices})'

        return result


@mcp.tool
def batch_replace_text(
    file_path: str,
    replacements: list[dict[str, str]],
    match_case: bool = False,
) -> str:
    """
    Perform multiple find-and-replace operations.

    Args:
        file_path: Path to Word document
        replacements: List of dicts with 'find' and 'replace' keys
        match_case: Case-sensitive matching

    Returns:
        Summary of replacements made
    """
    if not replacements:
        return 'Error: replacements list is empty'

    with open_word_document(file_path) as (word, doc):
        total_replacements = 0
        results = []

        for item in replacements:
            if 'find' not in item or 'replace' not in item:
                continue

            find = doc.Content.Find
            find.ClearFormatting()
            find.Text = item['find']
            find.Replacement.Text = item['replace']
            find.Forward = True
            find.Wrap = constants.wdFindContinue
            find.MatchCase = match_case

            count = 0
            while find.Execute(Replace=constants.wdReplaceOne):
                count += 1

            if count > 0:
                results.append(
                    f"'{item['find']}' → '{item['replace']}' ({count}x)",
                )
                total_replacements += count

        return f'Made {total_replacements} replacements: ' + '; '.join(results)


@mcp.tool
def apply_style_to_all_headings(
    file_path: str,
    heading_level: int,
    font_name: str | None = None,
    font_size: int | None = None,
    bold: bool | None = None,
    color: str | None = None,
) -> str:
    """
    Apply consistent formatting to all headings of a specific level.

    Args:
        file_path: Path to Word document
        heading_level: Heading level (1-9)
        font_name: Font name to apply
        font_size: Font size in points
        bold: Bold formatting
        color: Color name

    Returns:
        Number of headings formatted
    """
    if heading_level < 1 or heading_level > 9:
        return 'Error: heading_level must be between 1 and 9'

    with open_word_document(file_path) as (word, doc):
        count = 0
        style_name = f'Heading {heading_level}'

        for para in doc.Paragraphs:
            try:
                if (
                    para.Style.NameLocal == style_name
                    or para.Style.NameLocal == f'標題 {heading_level}'
                ):
                    font = para.Range.Font

                    if font_name:
                        font.Name = font_name
                    if font_size:
                        font.Size = font_size
                    if bold is not None:
                        font.Bold = bold
                    if color:
                        color_map = {
                            'black': 0x000000,
                            'red': 0x0000FF,
                            'blue': 0xFF0000,
                            'green': 0x008000,
                        }
                        if color.lower() in color_map:
                            font.Color = color_map[color.lower()]

                    count += 1
            except Exception:
                continue

        return f'Formatted {count} heading(s) at level {heading_level}'


@mcp.tool
def batch_insert_images(
    file_path: str,
    image_paths: list[str],
    position: str = 'end',
    width_cm: float | None = None,
) -> str:
    """
    Insert multiple images into document.

    Args:
        file_path: Path to Word document
        image_paths: List of image file paths
        position: "start" or "end"
        width_cm: Width in cm (maintains aspect ratio)

    Returns:
        Summary of images inserted
    """
    if not image_paths:
        return 'Error: image_paths list is empty'

    with open_word_document(file_path) as (word, doc):
        success_count = 0
        failed_images = []

        for img_path in image_paths:
            try:
                full_path = (CONFIG.base_dir / img_path).resolve()
                if not full_path.exists():
                    failed_images.append(f'{img_path} (not found)')
                    continue

                if position == 'start':
                    rng = doc.Range(0, 0)
                else:
                    rng = doc.Content
                    rng.Collapse(0)

                shape = doc.InlineShapes.AddPicture(
                    FileName=str(full_path),
                    LinkToFile=False,
                    SaveWithDocument=True,
                    Range=rng,
                )

                if width_cm:
                    shape.LockAspectRatio = True
                    shape.Width = width_cm * 28.35

                # Add paragraph break after image
                rng.InsertParagraphAfter()

                success_count += 1
            except Exception as e:
                failed_images.append(f'{img_path} ({str(e)})')

        result = f'Inserted {success_count}/{len(image_paths)} images'
        if failed_images:
            result += f"\nFailed: {', '.join(failed_images)}"

        return result


@mcp.tool
def create_table_of_contents(
    file_path: str,
    position: str = 'start',
    show_page_numbers: bool = True,
    right_align_page_numbers: bool = True,
    heading_levels: int = 3,
) -> str:
    """
    Generate table of contents from document headings.

    Args:
        file_path: Path to Word document
        position: "start" or "end"
        show_page_numbers: Show page numbers in TOC
        right_align_page_numbers: Right-align page numbers
        heading_levels: Number of heading levels to include (1-9)

    Returns:
        Success message
    """
    if heading_levels < 1 or heading_levels > 9:
        return 'Error: heading_levels must be between 1 and 9'

    with open_word_document(file_path) as (word, doc):
        try:
            if position == 'start':
                rng = doc.Range(0, 0)
            else:
                rng = doc.Content
                rng.Collapse(0)

            # Insert TOC
            doc.TablesOfContents.Add(
                Range=rng,
                UseHeadingStyles=True,
                UpperHeadingLevel=1,
                LowerHeadingLevel=heading_levels,
                UseFields=True,
                UseHyperlinks=True,
                HidePageNumbersInWeb=not show_page_numbers,
                RightAlignPageNumbers=right_align_page_numbers,
            )

            return (
                f'Created table of contents at {position} '
                f'(levels 1-{heading_levels})'
            )

        except Exception as e:
            return f'Error creating TOC: {str(e)}'


@mcp.tool
def apply_template_formatting(
    file_path: str,
    template_name: str,
) -> str:
    """
    Apply predefined template formatting to document.

    Args:
        file_path: Path to Word document
        template_name: Template name ("professional", "academic", "report")

    Returns:
        Success message
    """
    templates = {
        'professional': {
            'font': 'Calibri',
            'heading_font': 'Arial',
            'body_size': 11,
            'heading_sizes': [16, 14, 12],
            'margins': {'top': 2.5, 'bottom': 2.5, 'left': 2.5, 'right': 2.5},
        },
        'academic': {
            'font': 'Times New Roman',
            'heading_font': 'Times New Roman',
            'body_size': 12,
            'heading_sizes': [16, 14, 13],
            'margins': {
                'top': 2.54,
                'bottom': 2.54,
                'left': 2.54,
                'right': 2.54,
            },
        },
        'report': {
            'font': 'Arial',
            'heading_font': 'Arial',
            'body_size': 11,
            'heading_sizes': [18, 15, 13],
            'margins': {'top': 3.0, 'bottom': 3.0, 'left': 3.0, 'right': 2.5},
        },
    }

    if template_name not in templates:
        return (
            f"Error: Unknown template '{template_name}'. "
            f'Available: {list(templates.keys())}'
        )

    template = templates[template_name]

    with open_word_document(file_path) as (word, doc):
        try:
            # Set margins
            page_setup = doc.PageSetup
            margins = cast(dict[str, float], template['margins'])
            page_setup.TopMargin = margins['top'] * 28.35
            page_setup.BottomMargin = margins['bottom'] * 28.35
            page_setup.LeftMargin = margins['left'] * 28.35
            page_setup.RightMargin = margins['right'] * 28.35

            # Format body text
            for para in doc.Paragraphs:
                if para.Style.NameLocal in ['Normal', '內文']:
                    para.Range.Font.Name = cast(str, template['font'])
                    para.Range.Font.Size = cast(int, template['body_size'])

            # Format headings
            heading_sizes = cast(list, template['heading_sizes'])
            for level, size in enumerate(heading_sizes, 1):
                style_names = [f'Heading {level}', f'標題 {level}']
                for para in doc.Paragraphs:
                    if para.Style.NameLocal in style_names:
                        para.Range.Font.Name = str(template['heading_font'])
                        para.Range.Font.Size = size
                        para.Range.Font.Bold = True

            return f"Applied '{template_name}' template formatting"

        except Exception as e:
            return f'Error applying template: {str(e)}'


@mcp.tool
def extract_all_tables_data(file_path: str) -> list[dict[str, Any]]:
    """
    Extract data from all tables in the document.

    Args:
        file_path: Path to Word document

    Returns:
        List of table data dictionaries
    """
    with open_word_document(file_path, read_only=True) as (word, doc):
        tables_data = []

        for i in range(1, doc.Tables.Count + 1):
            table = doc.Tables.Item(i)

            table_data = {
                'table_index': i,
                'rows': table.Rows.Count,
                'columns': table.Columns.Count,
                'data': [],
            }

            for row_idx in range(
                1, min(table.Rows.Count + 1, 101),
            ):  # Max 100 rows
                row_data = []
                for col_idx in range(
                    1,
                    min(table.Columns.Count + 1, 51),
                ):  # Max 50 cols
                    try:
                        cell = table.Cell(row_idx, col_idx)
                        text = cell.Range.Text.strip().replace('\r\x07', '')
                        row_data.append(text)
                    except Exception:
                        row_data.append('')

                table_data['data'].append(row_data)

            tables_data.append(table_data)

        return tables_data


@mcp.tool
def auto_number_headings(
    file_path: str,
    start_level: int = 1,
    end_level: int = 3,
    number_format: str = '1.1.1',
) -> str:
    """
    Automatically number all headings in the document.

    Args:
        file_path: Path to Word document
        start_level: Starting heading level (1-9)
        end_level: Ending heading level (1-9)
        number_format: Format style ("1.1.1", "I.A.1", "1)")

    Returns:
        Success message with count
    """
    if start_level < 1 or start_level > 9 or end_level < 1 or end_level > 9:
        return 'Error: Heading levels must be between 1 and 9'

    if start_level > end_level:
        return 'Error: start_level must be <= end_level'

    with open_word_document(file_path) as (word, doc):
        counters = [0] * 10  # Track counters for each level
        formatted_count = 0

        for para in doc.Paragraphs:
            try:
                style = para.Style.NameLocal

                # Check if it's a heading in our range
                for level in range(start_level, end_level + 1):
                    if style in [f'Heading {level}', f'標題 {level}']:
                        # Increment counter for this level
                        counters[level] += 1
                        # Reset all lower level counters
                        for i in range(level + 1, 10):
                            counters[i] = 0

                        # Generate number
                        if number_format == '1.1.1':
                            number = '.'.join(
                                str(counters[i])
                                for i in range(start_level, level + 1)
                            )
                        elif number_format == 'I.A.1':
                            # Simplified version
                            number = '.'.join(
                                str(counters[i])
                                for i in range(start_level, level + 1)
                            )
                        else:  # "1)"
                            number = f'{counters[level]}'

                        # Get existing text
                        text = para.Range.Text.strip()
                        # Remove existing numbering if present
                        import re

                        text = re.sub(r'^[\d\.\s]+', '', text)

                        # Apply new numbering
                        para.Range.Text = f'{number} {text}\n'

                        formatted_count += 1
                        break
            except Exception:
                continue

        return (
            f'Numbered {formatted_count} headings '
            f'(levels {start_level}-{end_level})'
        )


@mcp.tool
def compare_documents(
    file_path1: str,
    file_path2: str,
    output_path: str,
) -> str:
    """
    Compare two documents and create a comparison report.

    Args:
        file_path1: First document path
        file_path2: Second document path
        output_path: Output path for comparison document

    Returns:
        Success message
    """

    path1 = (CONFIG.base_dir / file_path1).resolve()
    path2 = (CONFIG.base_dir / file_path2).resolve()
    output = (CONFIG.base_dir / output_path).resolve()

    if not path1.exists():
        return f'Error: File not found: {file_path1}'
    if not path2.exists():
        return f'Error: File not found: {file_path2}'

    import win32com.client

    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False

    try:
        # Compare documents
        doc = word.CompareDocuments(
            OriginalDocument=str(path1),
            RevisedDocument=str(path2),
            Destination=constants.wdCompareDestinationNew,
        )

        doc.SaveAs2(str(output))
        doc.Close()

        return f'Comparison saved to: {output_path}'

    except Exception as e:
        return f'Error comparing documents: {str(e)}'

    finally:
        word.Quit()


@mcp.tool
def protect_document_with_password(
    file_path: str,
    password: str,
    allow_reading: bool = True,
    allow_comments: bool = False,
) -> str:
    """
    Protect document with password and permissions.

    Args:
        file_path: Path to Word document
        password: Password to protect document
        allow_reading: Allow reading document
        allow_comments: Allow adding comments

    Returns:
        Success message
    """
    if not password or len(password) < 4:
        return 'Error: Password must be at least 4 characters'

    with open_word_document(file_path) as (word, doc):
        try:
            if allow_reading and not allow_comments:
                protection_type = constants.wdAllowOnlyReading
            elif allow_comments:
                protection_type = constants.wdAllowOnlyComments
            else:
                protection_type = constants.wdNoProtection

            doc.Protect(
                Type=protection_type,
                Password=password,
            )

            return (
                f'Document protected with password '
                f'(allow_reading={allow_reading}, '
                f'allow_comments={allow_comments})'
            )

        except Exception as e:
            return f'Error protecting document: {str(e)}'
