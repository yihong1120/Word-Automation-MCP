from __future__ import annotations

from config import CONFIG
from mcp_instance import mcp
from word_client import open_word_document


@mcp.tool
def save_as(
    file_path: str,
    target_path: str,
) -> str:
    """
    Save the document to a new path (e.g., as a template or variant).

    Returns the absolute path of the new file.
    """
    target = (CONFIG.base_dir / target_path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)

    with open_word_document(file_path) as (_, doc):
        doc.SaveAs(str(target))

    return str(target)


@mcp.tool
def export_pdf(
    file_path: str,
    pdf_path: str,
) -> str:
    """
    Export the document as a PDF.

    Returns the absolute path of the generated PDF.
    """
    pdf_file = (CONFIG.base_dir / pdf_path).resolve()
    pdf_file.parent.mkdir(parents=True, exist_ok=True)

    with open_word_document(file_path, read_only=False) as (_, doc):
        # 17 = wdExportFormatPDF
        doc.ExportAsFixedFormat(
            OutputFileName=str(pdf_file),
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0,  # wdExportOptimizeForPrint
            Item=0,  # wdExportDocumentContent
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=1,  # wdExportCreateHeadingBookmarks
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )

    return str(pdf_file)
