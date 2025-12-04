from __future__ import annotations

from pathlib import Path

from config import CONFIG
from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def create_document(
    file_path: str,
    title: str | None = None,
    author: str | None = None,
) -> str:
    """
    Create a new Word document at the given path with optional metadata.

    The path can be relative to the server's base document directory.
    Returns the absolute path of the created document.
    """
    with open_word_document(file_path) as (word, doc):
        # Set document properties
        if title:
            doc.BuiltInDocumentProperties('Title').Value = title
        if author:
            doc.BuiltInDocumentProperties('Author').Value = author

    full_path = (CONFIG.base_dir / file_path).resolve()
    return str(full_path)


@mcp.tool
def duplicate_document(source_path: str, target_path: str) -> str:
    """
    Duplicate an existing document to a new file.

    Useful when the LLM wants to experiment on a copy.
    """
    src = (CONFIG.base_dir / source_path).resolve()
    dst = (CONFIG.base_dir / target_path).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)
    data = src.read_bytes()
    dst.write_bytes(data)
    return str(dst)


@mcp.tool
def list_paragraph_texts(file_path: str, limit: int = 50) -> list[str]:
    """
    Return the first N paragraphs' text from the document.

    This helps the LLM inspect structure before making changes.
    """
    texts: list[str] = []
    with open_word_document(file_path, read_only=True) as (_, doc):
        paragraphs = doc.Paragraphs
        count = min(limit, paragraphs.Count)
        for i in range(1, count + 1):
            texts.append(paragraphs.Item(i).Range.Text.strip())
    return texts


@mcp.tool
def get_document_info(filename: str) -> dict:
    """
    Get information about a Word document.

    Returns metadata, statistics, and properties.
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        info = {
            'filename': filename,
            'title': '',
            'author': '',
            'subject': '',
            'keywords': '',
            'pages': 0,
            'words': 0,
            'characters': 0,
            'paragraphs': doc.Paragraphs.Count,
            'tables': doc.Tables.Count,
        }

        try:
            info['title'] = doc.BuiltInDocumentProperties('Title').Value or ''
            info['author'] = (
                doc.BuiltInDocumentProperties(
                    'Author',
                ).Value
                or ''
            )
            info['subject'] = (
                doc.BuiltInDocumentProperties(
                    'Subject',
                ).Value
                or ''
            )
            info['keywords'] = (
                doc.BuiltInDocumentProperties(
                    'Keywords',
                ).Value
                or ''
            )
            info['pages'] = doc.ComputeStatistics(2)  # wdStatisticPages
            info['words'] = doc.ComputeStatistics(0)  # wdStatisticWords
            info['characters'] = doc.ComputeStatistics(
                3,
            )  # wdStatisticCharacters
        except Exception:
            pass

        return info


@mcp.tool
def get_document_text(filename: str) -> str:
    """
    Extract all text from a Word document.
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        return str(doc.Content.Text)


@mcp.tool
def get_document_outline(filename: str) -> list[dict]:
    """
    Get the structure of a Word document (headings outline).

    Returns list of headings with their levels and text.
    """
    outline = []

    with open_word_document(filename, read_only=True) as (word, doc):
        for i in range(1, doc.Paragraphs.Count + 1):
            para = doc.Paragraphs.Item(i)
            style_name = str(para.Style)

            # Check if it's a heading
            if 'Heading' in style_name:
                try:
                    level = int(style_name.split()[-1])
                    outline.append(
                        {
                            'paragraph_index': i,
                            'level': level,
                            'text': para.Range.Text.strip(),
                        },
                    )
                except Exception:
                    pass

    return outline


@mcp.tool
def list_available_documents(directory: str = '.') -> list[str]:
    """
    List all .docx files in the specified directory.
    """
    dir_path = Path(directory)
    if not dir_path.is_absolute():
        dir_path = CONFIG.base_dir / dir_path

    if not dir_path.exists():
        return []

    docx_files = []
    for file in dir_path.glob('*.docx'):
        if not file.name.startswith('~$'):  # Skip temp files
            docx_files.append(str(file.relative_to(CONFIG.base_dir)))

    return sorted(docx_files)


@mcp.tool
def convert_to_pdf(filename: str, output_filename: str | None = None) -> str:
    """
    Convert a Word document to PDF format.

    Args:
        filename: Path to Word document
        output_filename: Optional output PDF path
                         (defaults to same name with .pdf)
    """
    file_path = Path(filename)
    if not file_path.is_absolute():
        file_path = CONFIG.base_dir / file_path

    if not output_filename:
        output_filename = str(file_path.with_suffix('.pdf'))
    else:
        output_path = Path(output_filename)
        if not output_path.is_absolute():
            output_path = CONFIG.base_dir / output_path
        output_filename = str(output_path)

    with open_word_document(filename, read_only=True) as (word, doc):
        doc.ExportAsFixedFormat(
            OutputFileName=output_filename,
            ExportFormat=17,
            OpenAfterExport=False,
        )

    return f'PDF created: {output_filename}'


@mcp.tool
def merge_documents(
    target_path: str,
    source_paths: list[str],
    add_page_breaks: bool = True,
) -> str:
    """
    Merge multiple Word documents into a target document.

    Args:
        target_path: Path to the target document
                     (will be created if doesn't exist)
        source_paths: List of source document paths to merge
        add_page_breaks: Add page breaks between documents

    Returns:
        Success message
    """

    # Create target document if it doesn't exist
    target_full = (CONFIG.base_dir / target_path).resolve()

    if not target_full.exists():
        with open_word_document(target_path) as (word, doc):
            pass  # Create empty document

    # Open target document and append source documents
    with open_word_document(target_path) as (word, target_doc):
        for source_path in source_paths:
            source_full = (CONFIG.base_dir / source_path).resolve()

            if not source_full.exists():
                return f'Source document not found: {source_path}'

            # Get the end of target document
            end_range = target_doc.Content
            end_range.Collapse(0)

            # Add page break if needed
            if add_page_breaks and target_doc.Content.Text.strip():
                end_range.InsertBreak(7)  # wdPageBreak
                end_range.Collapse(0)

            # Insert file content
            end_range.InsertFile(str(source_full))

    return f'Merged {len(source_paths)} documents into {target_path}'


@mcp.tool
def get_document_statistics(filename: str) -> dict:
    """
    Get detailed document statistics.

    Args:
        filename: Path to Word document

    Returns:
        Dictionary with document statistics
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        stats = {
            'pages': doc.ComputeStatistics(2),  # wdStatisticPages
            'words': doc.ComputeStatistics(0),  # wdStatisticWords
            'characters': doc.ComputeStatistics(3),  # wdStatisticCharacters
            # wdStatisticCharactersWithSpaces
            'characters_with_spaces': doc.ComputeStatistics(5),
            'paragraphs': doc.ComputeStatistics(4),  # wdStatisticParagraphs
            'lines': doc.ComputeStatistics(1),  # wdStatisticLines
            'sections': doc.Sections.Count,
            'tables': doc.Tables.Count,
            'images': doc.InlineShapes.Count,
        }

    return stats


@mcp.tool
def insert_document_at_bookmark(
    target_path: str,
    source_path: str,
    bookmark_name: str,
) -> str:
    """
    Insert a document at a specific bookmark location.

    Args:
        target_path: Path to the target document
        source_path: Path to the source document to insert
        bookmark_name: Name of the bookmark where to insert

    Returns:
        Success message
    """
    source_full = (CONFIG.base_dir / source_path).resolve()

    if not source_full.exists():
        return f'Source document not found: {source_path}'

    with open_word_document(target_path) as (word, doc):
        try:
            bookmark = doc.Bookmarks(bookmark_name)
            rng = bookmark.Range
            rng.InsertFile(str(source_full))
            return f'Inserted {source_path} at ' f"bookmark '{bookmark_name}'"
        except Exception:
            return f"Bookmark '{bookmark_name}' not found in document"


@mcp.tool
def add_bookmark(
    file_path: str,
    bookmark_name: str,
    paragraph_index: int,
) -> str:
    """
    Add a bookmark at a specific paragraph.

    Args:
        file_path: Path to Word document
        bookmark_name: Name for the bookmark
        paragraph_index: Paragraph index (1-based) where to add bookmark

    Returns:
        Success message
    """
    with open_word_document(file_path) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return (
                f'Invalid paragraph index. '
                f'Document has {doc.Paragraphs.Count} paragraphs.'
            )

        para = doc.Paragraphs.Item(paragraph_index)
        rng = para.Range

        # Delete existing bookmark with same name if exists
        try:
            doc.Bookmarks(bookmark_name).Delete()
        except Exception:
            pass

        doc.Bookmarks.Add(bookmark_name, rng)

        return (
            f"Bookmark '{bookmark_name}' added at "
            f'paragraph {paragraph_index}'
        )


@mcp.tool
def list_bookmarks(filename: str) -> list[str]:
    """
    List all bookmarks in the document.

    Args:
        filename: Path to Word document

    Returns:
        List of bookmark names
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        bookmarks = [
            doc.Bookmarks.Item(
                i + 1,
            ).Name
            for i in range(doc.Bookmarks.Count)
        ]

    return bookmarks
