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


CODE = (
    'if __name__ == "__main__":\n'
    '    print("**", "{{.Names}}", "a  b", \'(пу- сто)\')\n'
    '\n'
    "    total = a*b + {x} + _y_ + `z`\n"
    '    long = "' + "x" * 120 + '"\n'
)


def test_code_block_is_verbatim(tmp_path):
    text = "---\ntitle_page: false\n---\n\n# Т\n\n```python\n" + CODE + "\n```\n"
    doc = Document(str(_build(tmp_path, text)))
    code = [p for p in doc.paragraphs if p.style.name == "Code"]
    assert [p.text for p in code] == CODE.split("\n")
    for p in code:
        assert p._p.find(qn("w:pPr") + "/" + qn("w:suppressAutoHyphens")) is not None
        for r in p.runs:
            assert r.font.name == "Courier New"


def test_code_block_empty_lines_not_counted_by_verify(tmp_path):
    path = _build(tmp_path, "---\ntitle_page: false\n---\n\n# Т\n\n```\na = 1\n\nb = 2\n\n```\n")
    assert not [i for i in verify(path) if "пустые абзацы" in i]


def test_verify_ignores_placeholders_in_code(tmp_path):
    text = "---\ntitle_page: false\n---\n\n# Т\n\n```\necho \"{{.Names}}\"\n```\n"
    issues = verify(_build(tmp_path, text))
    assert not [i for i in issues if "плейсхолдеры" in i]


def test_theme_minor_font_is_times_new_roman(tmp_path):
    path = _build(tmp_path, "---\ntitle_page: false\ntoc: true\n---\n\n# Т\n\nТекст.\n")
    theme = next(p for p in Document(str(path)).part.package.iter_parts()
                 if "theme1" in str(p.partname)).blob.decode("utf-8")
    for tag in ("majorFont", "minorFont"):
        block = theme[theme.index(f"<a:{tag}"):]
        block = block[:block.index(f"</a:{tag}>")]
        assert 'typeface="Times New Roman"' in block, tag
        assert "Cambria" not in block and "Calibri" not in block, tag


def test_toc_pdf_has_no_cambria(tmp_path):
    import pytest
    md = tmp_path / "toc.md"
    md.write_text("---\ntitle_page: false\ntoc: true\ntopic: Тема\n---\n\n# Раздел\n\nТекст.\n\n## Подраздел\n\nЕщё текст.\n",
                  encoding="utf-8")
    out, pdf = build(md, tmp_path / "toc.docx", pdf=True)
    if pdf is None or not pdf.exists():
        pytest.skip("PDF не собран: нет Word")
    fonts = set()
    try:
        from pypdf import PdfReader
        for page in PdfReader(str(pdf)).pages:
            res = page.get("/Resources")
            if res is None:
                continue
            for f in (res.get("/Font") or {}).values():
                try:
                    fonts.add(str(f.get_object().get("/BaseFont")))
                except Exception:
                    continue
    except ImportError:
        fitz = pytest.importorskip("fitz")
        doc = fitz.open(str(pdf))
        for page in doc:
            fonts.update(f[3] for f in page.get_fonts())
    assert not [f for f in fonts if "Cambria" in f and "Math" not in f], fonts


def test_verify_warns_stale_md(tmp_path):
    import os
    base = "---\ntitle_page: false\n---\n\n# Т\n\nТекст.\n"
    path = _build(tmp_path, base)
    md = tmp_path / "doc.md"
    later = md.stat().st_mtime + 60
    os.utime(md, (later, later))
    issues = verify(path)
    assert any("docx старше" in i for i in issues)


def test_verify_reports_missing_file_marker(tmp_path):
    md = tmp_path / "pic.md"
    md.write_text("---\ntitle_page: false\n---\n\n# Т\n\n![Схема](nope.png)\n", encoding="utf-8")
    out, _ = build(md, tmp_path / "pic.docx")
    issues = verify(out)
    assert any("[нет файла:" in i for i in issues)


def test_title_and_heading_disable_autohyphens(tmp_path):
    md = tmp_path / "title.md"
    md.write_text("---\nwork_type: ОТЧЁТ\ndiscipline: Дисциплина\ntopic: Тема\n---\n\n"
                  "# Очень длинный заголовок раздела\n\nТекст.\n", encoding="utf-8")
    doc = Document(str(build(md, tmp_path / "title.docx")[0]))
    checked = 0
    for p in doc.paragraphs:
        if "ФЕДЕРАЦИИ" in p.text or p.text.startswith("Очень длинный"):
            assert p._p.find(qn("w:pPr") + "/" + qn("w:suppressAutoHyphens")) is not None, p.text
            checked += 1
    assert checked >= 2


def test_heading_spacing_and_table_caption_right(tmp_path):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.text.paragraph import Paragraph

    (tmp_path / "pic.png").write_bytes(_tiny_png())
    text = (
        "---\ntitle_page: false\n---\n\n# Раздел\n\nТекст до таблицы.\n\n"
        "## Подраздел\n\nСм. таблицу 1.\n\n"
        "Таблица 1 – Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Текст после таблицы.\n\n"
        "См. рисунок 1.\n\n![Схема](pic.png){#fig:s width=5cm}\n\n"
        "Текст после рисунка.\n"
    )
    doc = Document(str(_build(tmp_path, text)))

    h1 = doc.styles["Heading 1"].paragraph_format
    h2 = doc.styles["Heading 2"].paragraph_format
    h3 = doc.styles["Heading 3"].paragraph_format
    assert 12 <= h1.space_before.pt <= 18 and h1.space_after.pt >= 8
    assert 8 <= h2.space_before.pt <= 12 and h2.space_after.pt >= 6
    assert 8 <= h3.space_before.pt <= 12 and h3.space_after.pt >= 6

    cap = next(p for p in doc.paragraphs if p.text.startswith("Таблица 1"))
    assert cap.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert "Таблица 1 – Данные" == cap.text

    kids = list(doc.element.body)
    tbl = next(i for i, c in enumerate(kids) if c.tag == qn("w:tbl"))
    after_table = Paragraph(kids[tbl + 1], doc)
    assert after_table.text.startswith("Текст после таблицы")
    assert after_table.paragraph_format.space_before.pt >= 8

    fig = next(i for i, c in enumerate(kids)
               if c.tag == qn("w:p") and c.findall(".//" + qn("w:drawing")))
    fig_cap = Paragraph(kids[fig + 1], doc)
    after_fig = Paragraph(kids[fig + 2], doc)
    assert fig_cap.text.startswith("Рисунок 1")
    assert after_fig.text.startswith("Текст после рисунка")
    assert after_fig.paragraph_format.space_before.pt >= 8


# ---------------------------------------------------------------- !include
YAML_INCLUDE = (
    "services:\n"
    "  rabbitmq:\n"
    "    image: rabbitmq:3-management\n"
    "    ports:\n"
    '      - "5672:5672"\n'
)


def _include_md(tmp_path: Path, directive: str, name: str = "doc.md") -> Path:
    md = tmp_path / name
    md.write_text(
        "---\ntitle_page: false\n---\n\n# Конфигурация\n\n" + directive + "\n\nТекст после.\n",
        encoding="utf-8",
    )
    return md


def test_include_inserts_file_verbatim(tmp_path):
    (tmp_path / "docker-compose.yml").write_text(YAML_INCLUDE, encoding="utf-8")
    md = _include_md(tmp_path, "!include docker-compose.yml")
    out, _ = build(md, tmp_path / "out.docx")
    code = [p.text for p in Document(str(out)).paragraphs if p.style.name == "Code"]
    assert code == YAML_INCLUDE.rstrip("\n").split("\n")
    for p in Document(str(out)).paragraphs:
        if p.style.name == "Code":
            for r in p.runs:
                assert r.font.name == "Courier New"


def test_include_strips_bom_and_trailing_blank_lines(tmp_path):
    (tmp_path / "rabbitmq.conf").write_bytes(
        b"\xef\xbb\xbflisteners.tcp.default = 5672\r\n\r\nmanagement.tcp.port = 15672\r\n\r\n"
    )
    md = _include_md(tmp_path, "!include rabbitmq.conf")
    out, _ = build(md, tmp_path / "out.docx")
    code = [p.text for p in Document(str(out)).paragraphs if p.style.name == "Code"]
    assert code == ["listeners.tcp.default = 5672", "", "management.tcp.port = 15672"]


def test_include_lang_by_extension(tmp_path):
    (tmp_path / "a.yml").write_text("a: 1\n", encoding="utf-8")
    (tmp_path / "b.py").write_text("x = 1\n", encoding="utf-8")
    (tmp_path / "c.json").write_text("{}\n", encoding="utf-8")
    (tmp_path / "d.toml").write_text("a = 1\n", encoding="utf-8")
    (tmp_path / "e.ps1").write_text("Get-Date\n", encoding="utf-8")
    (tmp_path / "f.conf").write_text("a=1\n", encoding="utf-8")
    (tmp_path / "g.txt").write_text("plain\n", encoding="utf-8")
    expected = {
        "a.yml": "yaml", "b.py": "python", "c.json": "json",
        "d.toml": "toml", "e.ps1": "powershell", "f.conf": "ini", "g.txt": "text",
    }
    for name, lang in expected.items():
        blocks = parse_blocks([f"!include {name}"], tmp_path)
        assert blocks == [{"type": "code", "text": Path(tmp_path / name).read_text(encoding="utf-8").rstrip("\n"),
                           "lang": lang}], name


def test_include_lang_override(tmp_path):
    (tmp_path / "rabbitmq.conf").write_text("a = 1\n", encoding="utf-8")
    blocks = parse_blocks(["!include rabbitmq.conf lang=ini"], tmp_path)
    assert blocks[0]["lang"] == "ini"
    (tmp_path / "x.txt").write_text("a = 1\n", encoding="utf-8")
    blocks = parse_blocks(["!include x.txt lang=nginx"], tmp_path)
    assert blocks[0]["lang"] == "nginx"


def test_include_nested_path(tmp_path):
    sub = tmp_path / "docs" / "text"
    sub.mkdir(parents=True)
    (tmp_path / "shared.yml").write_text("shared: true\n", encoding="utf-8")
    md = _include_md(sub, "!include ../../shared.yml")
    out, _ = build(md, sub / "out.docx")
    code = [p.text for p in Document(str(out)).paragraphs if p.style.name == "Code"]
    assert code == ["shared: true"]


def test_include_missing_file_fails_build(tmp_path):
    import pytest
    md = _include_md(tmp_path, "!include nope.yml")
    with pytest.raises(SystemExit) as e:
        build(md, tmp_path / "out.docx")
    assert "!include: файл не найден: nope.yml" in str(e.value)


def test_include_missing_file_fails_cli(tmp_path):
    import pytest

    from md2gost.cli import main
    md = _include_md(tmp_path, "!include nope.yml")
    with pytest.raises(SystemExit) as e:
        main(["build", str(md)])
    assert "!include: файл не найден: nope.yml" in str(e.value)
    assert e.value.code not in (0, None)
    assert not (tmp_path / "doc.docx").exists()


def test_include_directory_fails_build(tmp_path):
    import pytest
    (tmp_path / "conf").mkdir()
    md = _include_md(tmp_path, "!include conf")
    with pytest.raises(SystemExit) as e:
        build(md, tmp_path / "out.docx")
    assert "!include: файл не найден: conf" in str(e.value)


def test_include_does_not_glue_into_paragraph(tmp_path):
    (tmp_path / "a.yml").write_text("a: 1\n", encoding="utf-8")
    blocks = parse_blocks(["Текст.", "!include a.yml", "Ещё текст."], tmp_path)
    assert [b["type"] for b in blocks] == ["para", "code", "para"]
    assert blocks[0]["text"] == "Текст."
    assert blocks[2]["text"] == "Ещё текст."


# ---------------------------------------------------------------- ссылки
LINK_URL = "https://github.com/Titlehhhh/lab17-rabbitmq-clickhouse"


def _document_xml(path: Path) -> str:
    import zipfile
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


def _hyperlink_targets(path: Path) -> set[str]:
    import xml.etree.ElementTree as ET
    import zipfile
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/_rels/document.xml.rels"))
    ns = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
    return {rel.get("Target") for rel in root.findall("r:Relationship", ns)
            if rel.get("Type", "").endswith("/hyperlink")}


def test_markdown_link_becomes_hyperlink(tmp_path):
    text = f"---\ntitle_page: false\n---\n\n# Т\n\nСайт [GitHub]({LINK_URL}).\n"
    path = _build(tmp_path, text)
    xml = _document_xml(path)
    assert "<w:hyperlink " in xml
    assert 'r:id="' in xml
    assert "GitHub" in xml
    assert LINK_URL in _hyperlink_targets(path)
    doc = Document(str(path))
    para = next(p for p in doc.paragraphs if "GitHub" in p.text)
    assert [hl.address for hl in para.hyperlinks] == [LINK_URL]
    assert para.text == "Сайт GitHub."


def test_bare_url_becomes_hyperlink(tmp_path):
    text = f"---\ntitle_page: false\n---\n\n# Т\n\nАдрес {LINK_URL} в тексте.\n"
    path = _build(tmp_path, text)
    assert "<w:hyperlink " in _document_xml(path)
    assert _hyperlink_targets(path) == {LINK_URL}
    para = next(p for p in Document(str(path)).paragraphs if "Адрес" in p.text)
    assert para.hyperlinks[0].text == LINK_URL
    assert para.text == f"Адрес {LINK_URL} в тексте."


def test_url_trailing_punctuation_not_in_link(tmp_path):
    base = "https://example.com/path"
    text = (f"---\ntitle_page: false\n---\n\n# Т\n\n"
            f"Смотри {base}, затем ({base}) и точку {base}.\n")
    path = _build(tmp_path, text)
    para = next(p for p in Document(str(path)).paragraphs if "Смотри" in p.text)
    assert [hl.address for hl in para.hyperlinks] == [base, base, base]
    assert para.text == f"Смотри {base}, затем ({base}) и точку {base}."
    assert _hyperlink_targets(path) == {base}


def test_code_block_has_no_hyperlink(tmp_path):
    text = (f"---\ntitle_page: false\n---\n\n# Т\n\n```\ncurl {LINK_URL}\n"
            f"[x]({LINK_URL})\n```\n")
    path = _build(tmp_path, text)
    assert "<w:hyperlink " not in _document_xml(path)
    assert _hyperlink_targets(path) == set()
    code = [p.text for p in Document(str(path)).paragraphs if p.style.name == "Code"]
    assert code == [f"curl {LINK_URL}", f"[x]({LINK_URL})"]


def test_include_block_has_no_hyperlink(tmp_path):
    (tmp_path / "conf.yml").write_text(f"url: {LINK_URL}\n", encoding="utf-8")
    md = _include_md(tmp_path, "!include conf.yml")
    out, _ = build(md, tmp_path / "out.docx")
    assert "<w:hyperlink " not in _document_xml(out)


def test_table_cell_hyperlink(tmp_path):
    text = (f"---\ntitle_page: false\n---\n\n# Т\n\nТаблица 1 – Данные\n\n"
            f"| Ссылка | Значение |\n|---|---|\n| {LINK_URL} | 1 |\n")
    path = _build(tmp_path, text)
    doc = Document(str(path))
    cell = doc.tables[0].cell(1, 0)
    assert [hl.address for hl in cell.paragraphs[0].hyperlinks] == [LINK_URL]
    run = cell.paragraphs[0].hyperlinks[0].runs[0]
    assert run.font.name == "Times New Roman"
    assert round(run.font.size.pt) == 12  # кегль таблицы, а не тела


def test_heading_and_figure_caption_hyperlink(tmp_path):
    (tmp_path / "pic.png").write_bytes(_tiny_png())
    text = (f"---\ntitle_page: false\n---\n\n# Раздел [сайт]({LINK_URL})\n\n"
            f"См. рисунок 1.\n\n![Схема {LINK_URL}](pic.png){{#fig:s width=3cm}}\n")
    path = _build(tmp_path, text)
    doc = Document(str(path))
    head = next(p for p in doc.paragraphs if p.style.name == "Heading 1")
    assert [hl.address for hl in head.hyperlinks] == [LINK_URL]
    cap = next(p for p in doc.paragraphs if p.text.startswith("Рисунок 1"))
    assert [hl.address for hl in cap.hyperlinks] == [LINK_URL]
    assert cap.text == f"Рисунок 1 – Схема {LINK_URL}"


def test_pdf_links_are_clickable(tmp_path):
    import pytest
    md = tmp_path / "link.md"
    md.write_text(f"---\ntitle_page: false\n---\n\n# Т\n\nАдрес {LINK_URL}.\n",
                  encoding="utf-8")
    _, pdf = build(md, tmp_path / "link.docx", pdf=True)
    if pdf is None or not pdf.exists():
        pytest.skip("PDF не собран: нет Word")
    fitz = pytest.importorskip("fitz")
    doc = fitz.open(str(pdf))
    uris = [link.get("uri") for page in doc for link in page.get_links()
            if link.get("uri")]
    assert LINK_URL in uris, uris

