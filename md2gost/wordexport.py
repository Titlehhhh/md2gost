"""Отдельный процесс: обновить поля в docx, разрезать длинные таблицы
с «Продолжение таблицы N» и сохранить PDF через Word COM.

Запускается из md2gost.build отдельным процессом с таймаутом, чтобы зависший
Word не вешал сборку.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

WD_PAGE = 3  # wdActiveEndPageNumber


def _caption_number(text: str) -> str:
    nums = re.findall(r"Таблица\s+(\d+)", text)
    return nums[-1] if nums else ""


def _split_tables_on_page_breaks(doc) -> int:
    """Режет таблицы в местах перехода на новую страницу. Возвращает число разрезов."""
    total = 0
    i = doc.Tables.Count
    while i >= 1:
        guard = 0
        while guard < 20:
            doc.Repaginate()
            table = doc.Tables.Item(i)
            if table.NestingLevel > 1:
                break
            split_row = None
            prev_page = None
            for r in range(1, table.Rows.Count + 1):
                try:
                    page = table.Rows.Item(r).Range.Information(WD_PAGE)
                except Exception:
                    continue
                if prev_page is not None and page != prev_page:
                    split_row = r
                    break
                prev_page = page
            if split_row is None:
                break
            try:
                table.Rows.Item(split_row).Select()
                doc.Application.Selection.SplitTable()
            except Exception:
                break
            total += 1
            guard += 1
            i += 1  # продолжение — следующая таблица, проверяем и её
        i -= 1
    return total


def add_continuation_paragraphs(path: Path) -> int:
    """Вставляет «Продолжение таблицы N» между частями разрезанной таблицы.

    Word после SplitTable оставляет пустой абзац между частями — используем его,
    а если части стоят вплотную, добавляем абзац.
    """
    import copy as _copy

    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    body = doc.element.body
    children = list(body)
    last_number = ""
    added = 0
    header_tr = None
    need_header = False

    def fill(p_el, text):
        p = Paragraph(p_el, doc)
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)

    def add_header(tbl_el):
        if header_tr is None:
            return
        trs = tbl_el.findall(qn("w:tr"))
        if not trs:
            return
        new_tr = _copy.deepcopy(header_tr)
        trs[0].addprevious(new_tr)
        trPr = new_tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = _el_trpr()
            new_tr.insert(0, trPr)
        if trPr.find(qn("w:tblHeader")) is None:
            from docx.oxml import OxmlElement
            trPr.append(OxmlElement("w:tblHeader"))

    def _el_trpr():
        from docx.oxml import OxmlElement
        return OxmlElement("w:trPr")

    for idx, child in enumerate(children):
        if child.tag == qn("w:p"):
            text = "".join(t.text or "" for t in child.findall(".//" + qn("w:t")))
            if re.match(r"^Таблица\s+\d+", text.strip()):
                last_number = _caption_number(text)
                header_tr = None
                need_header = True
            if not text.strip() and last_number:
                prev_tbl = idx > 0 and children[idx - 1].tag == qn("w:tbl")
                nxt = children[idx + 1] if idx + 1 < len(children) else None
                if prev_tbl and nxt is not None and nxt.tag == qn("w:tbl"):
                    fill(child, f"Продолжение таблицы {last_number}")
                    add_header(nxt)
                    added += 1
                    for extra in children[idx + 1:]:
                        if extra.tag == qn("w:p"):
                            txt = "".join(t.text or "" for t in extra.findall(".//" + qn("w:t")))
                            if not txt.strip():
                                body.remove(extra)
                                continue
                        break
        elif child.tag == qn("w:tbl"):
            if need_header:
                trs = child.findall(qn("w:tr"))
                if trs:
                    header_tr = trs[0]
                need_header = False
            prev = children[idx - 1] if idx > 0 else None
            if prev is not None and prev.tag == qn("w:tbl") and last_number:
                p = doc.add_paragraph()
                fill(p._p, f"Продолжение таблицы {last_number}")
                child.addprevious(p._p)
                add_header(child)
                added += 1
    if added:
        doc.save(str(path))
    return added


def _open(word, path: str):
    return word.Documents.Open(path, ReadOnly=False, AddToRecentFiles=False)


def main() -> int:
    docx_path = Path(sys.argv[1]).resolve()
    pdf_path = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 and sys.argv[2] else None
    continuation = (sys.argv[3] != "0") if len(sys.argv) > 3 else True

    from win32com.client import dynamic

    word = dynamic.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        if continuation:
            for _ in range(5):
                doc = _open(word, str(docx_path))
                try:
                    doc.Repaginate()
                    splits = _split_tables_on_page_breaks(doc)
                    doc.Save()
                finally:
                    doc.Close(False)
                if splits == 0:
                    break
                if add_continuation_paragraphs(docx_path) == 0:
                    break
        doc = _open(word, str(docx_path))
        try:
            try:
                doc.Fields.Update()
            except Exception:
                pass
            try:
                for toc in doc.TablesOfContents:
                    toc.Update()
                    # Word пишет в TOC runs тему minorHAnsi (Cambria) —
                    # принудительно TNR, как тело документа
                    try:
                        toc.Range.Font.Name = "Times New Roman"
                    except Exception:
                        pass
            except Exception:
                pass
            doc.Repaginate()
            doc.Save()
            if pdf_path:
                doc.ExportAsFixedFormat(str(pdf_path), 17)
        finally:
            doc.Close(False)
        return 0
    finally:
        try:
            word.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    sys.exit(main())
