from __future__ import annotations

from pathlib import Path
from typing import Literal

from config import CONFIG
from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def insert_figure_with_caption(
    file_path: str,
    image_path: str,
    caption_text: str,
    caption_label: str = 'Figure',
    caption_position: Literal['below', 'above'] = 'below',
    style: str | None = 'Caption',
) -> None:
    """
    Insert an image with a caption.

    The caption is plain text with an optional style. Word's automatic
    numbering for captions is not handled here; instead, the LLM can
    control the text content itself (e.g., 'Figure 1: ...').
    """
    image_file = Path(image_path)
    if not image_file.is_absolute():
        image_file = (CONFIG.base_dir / image_file).resolve()

    with open_word_document(file_path) as (_, doc):
        para = doc.Paragraphs.Add()
        rng = para.Range
        rng.InlineShapes.AddPicture(str(image_file))

        # Insert caption paragraph
        if caption_position == 'below':
            cap_para = doc.Paragraphs.Add()
        else:
            # above: insert a new paragraph before
            cap_para = doc.Paragraphs.Add(rng)
            # Move the new paragraph to the image position

        cap_para.Range.Text = f'{caption_label}: {caption_text}'
        if style:
            cap_para.Style = style
