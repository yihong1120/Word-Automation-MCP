from __future__ import annotations

from mcp_instance import mcp
from win32com.client import constants
from word_client import open_word_document


@mcp.tool
def protect_document(filename: str, password: str) -> str:
    """
    Add password protection to a Word document.

    Args:
        filename: Path to Word document
        password: Password for protection
    """
    with open_word_document(filename) as (word, doc):
        doc.Protect(
            Type=constants.wdAllowOnlyReading,
            Password=password,
        )

    return f'Document {filename} is now password protected'


@mcp.tool
def unprotect_document(filename: str, password: str) -> str:
    """
    Remove password protection from a Word document.

    Args:
        filename: Path to Word document
        password: Password to remove protection
    """
    with open_word_document(filename) as (word, doc):
        try:
            doc.Unprotect(Password=password)
            return f'Document {filename} protection removed'
        except Exception:
            return 'Failed to unprotect document. ' 'Incorrect password?'


@mcp.tool
def add_restricted_editing(
    filename: str,
    password: str | None = None,
    allow_comments: bool = False,
    allow_revisions: bool = False,
) -> str:
    """
    Implement restricted editing with optional editable sections.

    Args:
        filename: Path to Word document
        password: Optional password for protection
        allow_comments: Allow adding comments
        allow_revisions: Allow tracking changes
    """
    with open_word_document(filename) as (word, doc):
        # Determine protection type
        if allow_comments:
            protection_type = constants.wdAllowOnlyComments
        elif allow_revisions:
            protection_type = constants.wdAllowOnlyRevisions
        else:
            protection_type = constants.wdAllowOnlyReading

        if password:
            doc.Protect(Type=protection_type, Password=password)
        else:
            doc.Protect(Type=protection_type)

    return f'Restricted editing applied to {filename}'


@mcp.tool
def check_protection_status(filename: str) -> dict:
    """
    Check if a document is protected and get protection details.

    Args:
        filename: Path to Word document

    Returns:
        Dictionary with protection status information
    """
    with open_word_document(filename, read_only=True) as (word, doc):
        is_protected = doc.ProtectionType != constants.wdNoProtection

        protection_type = 'None'
        if doc.ProtectionType == constants.wdAllowOnlyReading:
            protection_type = 'Read Only'
        elif doc.ProtectionType == constants.wdAllowOnlyComments:
            protection_type = 'Comments Only'
        elif doc.ProtectionType == constants.wdAllowOnlyRevisions:
            protection_type = 'Revisions Only'
        elif doc.ProtectionType == constants.wdAllowOnlyFormFields:
            protection_type = 'Form Fields Only'

        return {
            'is_protected': is_protected,
            'protection_type': protection_type,
            'has_password': doc.HasPassword,
        }
