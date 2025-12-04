from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

import win32com.client  # type: ignore
from config import CONFIG
from win32com.client import gencache  # type: ignore


@contextmanager
def open_word_document(
    path: str | Path,
    *,
    visible: bool | None = None,
    read_only: bool | None = None,
) -> Iterator[tuple[object, object]]:
    """
    Context manager that opens a Word document and guarantees cleanup.

    Yields: (word_app, document)
    """
    from win32com.client import constants  # noqa: F401

    file_path = Path(path)
    if not file_path.is_absolute():
        file_path = CONFIG.base_dir / file_path

    file_path.parent.mkdir(parents=True, exist_ok=True)

    visible = CONFIG.visible if visible is None else visible
    read_only = CONFIG.read_only if read_only is None else read_only

    # 使用 gencache 来获得早期绑定，确保正确的类型
    try:
        word = gencache.EnsureDispatch('Word.Application')
    except Exception:
        # 如果 gencache 失败，回退到晚期绑定
        word = win32com.client.Dispatch('Word.Application')

    word.Visible = bool(visible)

    doc = None
    try:
        # If file exists, open; otherwise create new
        if file_path.exists():
            doc = word.Documents.Open(str(file_path), ReadOnly=read_only)
        else:
            doc = word.Documents.Add()
            doc.SaveAs(str(file_path))

        yield word, doc

    finally:
        # 清理资源
        try:
            if doc is not None:
                # 儲存修改
                if not read_only:
                    doc.Save()
                doc.Close(SaveChanges=False)
        except Exception:
            pass

        # 避免殘留 WINWORD.EXE
        try:
            word.Quit()
        except Exception:
            pass
