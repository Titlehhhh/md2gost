"""Отдельный процесс: обновить поля в docx и сохранить PDF через Word COM.

Запускается из md2gost.build отдельным процессом с таймаутом, чтобы зависший
Word не вешал сборку.
"""
from __future__ import annotations

import sys


def main() -> int:
    docx_path, pdf_path = sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else ""
    from win32com.client import dynamic

    word = dynamic.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(docx_path, ReadOnly=False, AddToRecentFiles=False)
        try:
            doc.Fields.Update()
        except Exception:
            pass
        try:
            for toc in doc.TablesOfContents:
                toc.Update()
        except Exception:
            pass
        try:
            doc.Repaginate()
        except Exception:
            pass
        doc.Save()
        if pdf_path:
            doc.ExportAsFixedFormat(pdf_path, 17)
        return 0
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    sys.exit(main())
