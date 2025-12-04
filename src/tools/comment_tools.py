from __future__ import annotations

from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def get_all_comments(filename: str) -> list[dict]:
    """
    Extract all comments from a Word document.

    Args:
        filename: Path to Word document

    Returns:
        List of comment dictionaries with author, date, and text
    """
    comments = []

    with open_word_document(filename, read_only=True) as (word, doc):
        for i in range(1, doc.Comments.Count + 1):
            comment = doc.Comments.Item(i)
            comments.append(
                {
                    'index': i,
                    'author': comment.Author,
                    'date': (
                        str(comment.Date) if hasattr(comment, 'Date') else None
                    ),
                    'text': comment.Range.Text.strip(),
                    # First 100 chars of commented text
                    'scope': comment.Scope.Text.strip()[:100],
                },
            )

    return comments


@mcp.tool
def get_comments_by_author(filename: str, author: str) -> list[dict]:
    """
    Extract comments from a specific author.

    Args:
        filename: Path to Word document
        author: Author name to filter by

    Returns:
        List of comment dictionaries from specified author
    """
    comments = []

    with open_word_document(filename, read_only=True) as (word, doc):
        for i in range(1, doc.Comments.Count + 1):
            comment = doc.Comments.Item(i)
            if comment.Author.lower() == author.lower():
                comments.append(
                    {
                        'index': i,
                        'author': comment.Author,
                        'date': (
                            str(comment.Date)
                            if hasattr(comment, 'Date')
                            else None
                        ),
                        'text': comment.Range.Text.strip(),
                        'scope': comment.Scope.Text.strip()[:100],
                    },
                )

    return comments


@mcp.tool
def get_comments_for_paragraph(
    filename: str, paragraph_index: int,
) -> list[dict]:
    """
    Extract comments for a specific paragraph.

    Args:
        filename: Path to Word document
        paragraph_index: Index of paragraph (1-based)

    Returns:
        List of comment dictionaries for the paragraph
    """
    comments = []

    with open_word_document(filename, read_only=True) as (word, doc):
        if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
            return []

        para = doc.Paragraphs.Item(paragraph_index)
        para_range = para.Range

        for i in range(1, doc.Comments.Count + 1):
            comment = doc.Comments.Item(i)
            # Check if comment is within this paragraph
            if comment.Scope.InRange(para_range):
                comments.append(
                    {
                        'index': i,
                        'author': comment.Author,
                        'date': (
                            str(comment.Date)
                            if hasattr(comment, 'Date')
                            else None
                        ),
                        'text': comment.Range.Text.strip(),
                        'scope': comment.Scope.Text.strip()[:100],
                    },
                )

    return comments


@mcp.tool
def add_comment(
    filename: str,
    text: str,
    paragraph_index: int | None = None,
    search_text: str | None = None,
) -> str:
    """
    Add a comment to the document.

    Args:
        filename: Path to Word document
        text: Comment text
        paragraph_index: Paragraph to comment on (1-based, optional)
        search_text: Text to search for and comment on (optional)
    """
    with open_word_document(filename) as (word, doc):
        if paragraph_index:
            if paragraph_index < 1 or paragraph_index > doc.Paragraphs.Count:
                return (
                    f'Invalid paragraph index. '
                    f'Document has {doc.Paragraphs.Count} paragraphs.'
                )

            rng = doc.Paragraphs.Item(paragraph_index).Range
        elif search_text:
            find = doc.Content.Find
            find.Text = search_text
            if not find.Execute():
                return f"Text '{search_text}' not found in document"
            rng = find.Parent
        else:
            return 'Must provide either paragraph_index or search_text'

        # Add comment
        doc.Comments.Add(rng, text)

    return f'Comment added to {filename}'


@mcp.tool
def delete_comment(filename: str, comment_index: int) -> str:
    """
    Delete a specific comment from the document.

    Args:
        filename: Path to Word document
        comment_index: Index of comment to delete (1-based)
    """
    with open_word_document(filename) as (word, doc):
        if comment_index < 1 or comment_index > doc.Comments.Count:
            return (
                f'Invalid comment index. '
                f'Document has {doc.Comments.Count} comments.'
            )

        doc.Comments.Item(comment_index).Delete()

    return f'Comment {comment_index} deleted from {filename}'


@mcp.tool
def delete_all_comments(filename: str) -> str:
    """
    Delete all comments from a document.

    Args:
        filename: Path to Word document
    """
    with open_word_document(filename) as (word, doc):
        count = doc.Comments.Count
        doc.DeleteAllComments()

    return f'Deleted {count} comments from {filename}'
