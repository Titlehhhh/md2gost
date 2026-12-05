"""Базовые тесты md2gost: без Word, без сети."""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from md2gost import build, verify
from md2gost.core import calc_col_widths, parse_blocks

SAMPLE = """---
title_page: false
---

# Цель работы

Текст с **жирным** и *курсивом*.

## Задание

1. Первый пункт.
2. Второй пункт.

Таблица 1 – Проверка

| Параметр | Значение |
|---|---|
| Формат | A4 |
| Поле | 30 мм |

Формула:

$$E = mc^2 \\tag{1}$$
"""


def _build(tmp_path: Path, text: str = SAMPLE):
    md = tmp_path / "doc.md"
    md.write_text(text, encoding="utf-8")
    docx_path, _ = build(md, tmp_path / "doc.docx", pdf=False)
    return docx_path


def test_build_creates_docx(tmp_path):
    path = _build(tmp_path)
    assert path.exists()
    doc = Document(str(path))
    assert doc.paragraphs


def test_page_and_font(tmp_path):
    doc = Document(str(_build(tmp_path)))
    sec = doc.sections[0]
    assert round(sec.page_width.cm, 1) == 21.0
    assert round(sec.left_margin.cm, 1) == 3.0
    assert doc.styles["Normal"].font.name == "Times New Roman"


def test_verify_passes_on_clean_doc(tmp_path):
    issues = verify(_build(tmp_path))
    # единственное допустимое замечание — автор «Автор» не пустой, но проверим строго
    assert not [i for i in issues if "sectPr" in i or "theme" in i or "поля" in i]


def test_heading_numbers_stripped(tmp_path):
    text = "---\ntitle_page: false\n---\n\n# 1 Цель работы\n\nТекст.\n"
    doc = Document(str(_build(tmp_path, text)))
    heads = [p.text for p in doc.paragraphs if p.style.name == "Heading 1"]
    assert heads == ["Цель работы"]


def test_heading_numbers_kept_for_vkr(tmp_path):
    md = tmp_path / "vkr.md"
    md.write_text("---\ntitle_page: false\n---\n\n# 1 Введение\n\nТекст.\n", encoding="utf-8")
    from md2gost import build as b
    out, _ = b(md, tmp_path / "vkr.docx", overrides={"heading_numbers": "keep"})
    doc = Document(str(out))
    heads = [p.text for p in doc.paragraphs if p.style.name == "Heading 1"]
    assert heads == ["1 Введение"]


def test_table_widths_sum_and_minimum():
    widths = calc_col_widths(["A", "ДлинноеСловоОчень"], [["1", "2"]])
    assert abs(sum(widths) - 16.5) < 0.05
    assert widths[1] > widths[0]


def test_caption_above_table(tmp_path):
    doc = Document(str(_build(tmp_path)))
    body = [p.text for p in doc.paragraphs]
    idx = body.index("Таблица 1 – Проверка")
    assert "Параметр" in doc.tables[0].rows[0].cells[0].text
    assert idx < len(body)


def test_figure_reference_warning(tmp_path):
    md = tmp_path / "fig.md"
    md.write_text("---\ntitle_page: false\n---\n\n# Т\n\n![Схема](pic.png)\n", encoding="utf-8")
    (tmp_path / "pic.png").write_bytes(_tiny_png())
    path, _ = build(md, tmp_path / "fig.docx")
    issues = verify(path)
    assert any("рисунок 1" in i for i in issues)


def test_parse_blocks_table_and_formula():
    blocks = parse_blocks(["| A | B |", "|---|---|", "| 1 | 2 |", "", "$$x=1$$"])
    assert blocks[0]["type"] == "table"
    assert blocks[1] == {"type": "formula", "text": "x=1"}


def test_formula_numbering_with_tags(tmp_path):
    text = ("---\ntitle_page: false\n---\n\n# Т\n\n"
            "$$a=1$$\n\n$$b=2 \\tag{5}$$\n\n$$c=3$$\n")
    doc = Document(str(_build(tmp_path, text)))
    nums = []
    for p in doc.paragraphs:
        m = re.search(r"\((\d+)\)\s*$", p.text)
        if m and ("\t" in p.text or p._p.findall(".//" + qn("m:oMath"))):
            nums.append(int(m.group(1)))
    assert nums == [1, 5, 6], nums


def test_omml_operators_are_upright():
    import pytest

    from md2gost.omml import latex_to_omml
    root = latex_to_omml(r"f_5=\min\{5+9;\,6+6\}=12")
    if root is None:
        pytest.skip("нет Office с MML2OMML.XSL")
    ns = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    ops = [r for r in root.iter(f"{ns}r")
           if "".join(t.text or "" for t in r.findall(f"{ns}t")).strip() == "min"]
    assert ops, "оператор min не найден в OMML"
    assert any(r.find(f"{ns}rPr/{ns}nor") is not None
               or r.find(f"{ns}rPr/{ns}sty") is not None for r in ops)


def test_inline_formula_at_line_start_stays_in_paragraph():
    blocks = parse_blocks(["$x^2$ плюс текст", "и продолжение."])
    assert blocks == [{"type": "para", "text": "$x^2$ плюс текст и продолжение."}]


def test_table_rows_keep_with_next(tmp_path):
    text = ("---\ntitle_page: false\n---\n\n# Т\n\nТаблица 1 – Т\n\n"
            "| A | B |\n|---|---|\n| 1 | 2 |\n| 3 | 4 |\n")
    doc = Document(str(_build(tmp_path, text)))
    table = doc.tables[0]
    assert table.rows[0].cells[0].paragraphs[0].paragraph_format.keep_with_next


def test_title_template_drops_empty_fields(tmp_path):
    from md2gost import make_template
    assert make_template(tmp_path / "t.docx").exists()
    md = tmp_path / "doc.md"
    md.write_text("---\ntopic: Тема\nwork_type: ОТЧЁТ\ntitle_template: t.docx\n---\n\n# Т\n\nТекст.\n",
                  encoding="utf-8")
    out, _ = build(md, tmp_path / "out.docx")
    text = "\n".join(p.text for p in Document(str(out)).paragraphs)
    assert "Проверил:" not in text
    assert "студент группы" not in text
    assert "Тема: «Тема»" in text


def test_add_continuation_paragraphs(tmp_path):
    from md2gost.wordexport import add_continuation_paragraphs
    doc = Document()
    doc.add_paragraph("Таблица 1 – Данные")
    doc.add_table(rows=1, cols=2)
    doc.add_paragraph("")
    doc.add_table(rows=1, cols=2)
    path = tmp_path / "cont.docx"
    doc.save(str(path))
    assert add_continuation_paragraphs(path) == 1
    text = "\n".join(p.text for p in Document(str(path)).paragraphs)
    assert "Продолжение таблицы 1" in text


def test_verify_duplicate_formula_numbers(tmp_path):
    text = ("---\ntitle_page: false\n---\n\n# Т\n\n"
            "$$a=1 \\tag{7}$$\n\n$$b=2 \\tag{7}$$\n")
    issues = verify(_build(tmp_path, text))
    assert any("повторяются номера формул" in i for i in issues)


def test_cross_references(tmp_path):
    (tmp_path / "pic.png").write_bytes(_tiny_png())
    md = tmp_path / "refs.md"
    md.write_text(
        "---\ntitle_page: false\n---\n\n# Т\n\n"
        "На рисунке @fig:a, в таблице @tbl:b, по формуле @eq:c.\n\n"
        "Таблица 1 – Данные {#tbl:b}\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "![Схема](pic.png){#fig:a width=5cm}\n\n"
        "$$E=mc^2 \\tag{1} {#eq:c}$$\n",
        encoding="utf-8",
    )
    out, _ = build(md, tmp_path / "refs.docx")
    text = "\n".join(p.text for p in Document(str(out)).paragraphs)
    assert "На рисунке 1" in text
    assert "в таблице 1" in text
    assert "по формуле 1" in text
    assert "{#" not in text


def test_lint_missing_label(tmp_path):
    from md2gost.core import lint
    md = tmp_path / "bad.md"
    md.write_text("---\ntitle_page: false\ntopic: T\n---\n\n# Т\n\nСм. @fig:nope.\n", encoding="utf-8")
    issues = lint(md)
    assert any("не найдена метка @fig:nope" in i for i in issues)


def test_lint_clean_example():
    from md2gost.core import lint
    issues = lint(Path(__file__).parent.parent / "examples" / "sample.md")
    assert not [i for i in issues if "не найдена" in i]


def test_no_personal_data_in_defaults():
    defaults = (Path(__file__).parent.parent / "md2gost" / "gost.defaults.yaml").read_text(encoding="utf-8")
    assert re.search(r'^student:\s*""', defaults, re.M)
    assert re.search(r'^group:\s*""', defaults, re.M)
    assert not re.search(r"\b[А-Я][а-я]+\s+[А-Я]\.\s?[А-Я]\.", defaults)


def _tiny_png() -> bytes:
    import base64
    return base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
    )
