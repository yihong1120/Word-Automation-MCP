from __future__ import annotations

from typing import Literal

from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def insert_table_of_contents(
    file_path: str,
    use_heading_styles: bool = True,
    upper_heading_level: int = 1,
    lower_heading_level: int = 3,
    use_hyperlinks: bool = True,
) -> None:
    """Insert a Table of Contents at the beginning of the document."""
    with open_word_document(file_path) as (_, doc):
        rng = doc.Range(0, 0)
        toc = doc.TablesOfContents.Add(
            Range=rng,
            RightAlignPageNumbers=True,
            UseHeadingStyles=use_heading_styles,
            UpperHeadingLevel=upper_heading_level,
            LowerHeadingLevel=lower_heading_level,
            UseHyperlinks=use_hyperlinks,
            HidePageNumbersInWeb=False,
        )
        toc.Update()


@mcp.tool
def insert_table_of_figures(
    file_path: str,
    caption_label: str = "Figure",
    include_label: bool = True,
    use_hyperlinks: bool = True,
    position: Literal["end", "start"] = "end",
) -> None:
    """Insert a Table of Figures based on captions."""
    with open_word_document(file_path) as (_, doc):
        if position == "start":
            rng = doc.Range(0, 0)
        else:
            rng = doc.Content
            rng.Collapse(0)
        tof = doc.TablesOfFigures.Add(
            Range=rng,
            Caption=caption_label,
            IncludeLabel=include_label,
            UseHyperlinks=use_hyperlinks,
        )
        tof.Update()


@mcp.tool
def insert_table_of_tables(
    file_path: str,
    caption_label: str = "Table",
    include_label: bool = True,
    use_hyperlinks: bool = True,
    position: Literal["end", "start"] = "end",
) -> None:
    """Insert a Table of Tables based on table captions."""
    with open_word_document(file_path) as (_, doc):
        if position == "start":
            rng = doc.Range(0, 0)
        else:
            rng = doc.Content
            rng.Collapse(0)
        tot = doc.TablesOfFigures.Add(
            Range=rng,
            Caption=caption_label,
            IncludeLabel=include_label,
            UseHyperlinks=use_hyperlinks,
        )
        tot.Update()


@mcp.tool
def add_caption_to_figure(
    file_path: str,
    figure_index: int,
    caption_text: str,
    label: str = "Figure",
    position: Literal["above", "below"] = "below",
) -> None:
    """Add a caption to a specific figure in the document."""
    with open_word_document(file_path) as (word, doc):
        if doc.InlineShapes.Count >= figure_index:
            shape = doc.InlineShapes(figure_index)
            rng = shape.Range
        elif doc.Shapes.Count >= figure_index - doc.InlineShapes.Count:
            shape_idx = figure_index - doc.InlineShapes.Count
            shape = doc.Shapes(shape_idx)
            rng = shape.Anchor
        else:
            raise ValueError(f"Figure index {figure_index} out of range")
        if position == "above":
            rng.Collapse(1)
        else:
            rng.Collapse(0)
        pos = 1 if position == "below" else 0
        rng.InsertCaption(Label=label, Title=f" {caption_text}", Position=pos)


@mcp.tool
def add_caption_to_table(
    file_path: str,
    table_index: int,
    caption_text: str,
    label: str = "Table",
    position: Literal["above", "below"] = "above",
) -> None:
    """Add a caption to a specific table in the document."""
    with open_word_document(file_path) as (word, doc):
        if table_index > doc.Tables.Count:
            raise ValueError(
                f"Table index {table_index} out of range, "
                f"only {doc.Tables.Count} tables"
            )
        table = doc.Tables(table_index)
        rng = table.Range
        if position == "above":
            rng.Collapse(1)
        else:
            rng.Collapse(0)
        pos = 1 if position == "below" else 0
        rng.InsertCaption(Label=label, Title=f" {caption_text}", Position=pos)


@mcp.tool
def update_all_fields(file_path: str) -> int:
    """Update all fields in the document."""
    with open_word_document(file_path) as (_, doc):
        fields = doc.Fields
        count = fields.Count
        fields.Update()
        return count
