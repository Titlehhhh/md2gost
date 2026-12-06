"""Тесты конфигурации оформления, профилей и встраивания шрифтов."""
from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from md2gost import build, verify
from md2gost.core import make_skeleton
from md2gost.styles import DEFAULT_STYLES, load_styles

SIMPLE = """---
title_page: false
---

# Раздел

Текст с `inline` кодом.

```python
print("hi")
```
"""


def _md(tmp_path: Path, text: str = SIMPLE, name: str = "doc.md") -> Path:
    path = tmp_path / name
    path.write_text(text, encoding="utf-8")
    return path


def _build(tmp_path: Path, text: str = SIMPLE):
    return build(_md(tmp_path, text), tmp_path / "doc.docx")[0]


def test_defaults_are_gost():
    body = DEFAULT_STYLES["fonts"]["body"]
    assert body == {"name": "Times New Roman", "size": 14}
    assert DEFAULT_STYLES["fonts"]["code"] == {"name": "Courier New", "size": 11}
    assert DEFAULT_STYLES["fonts"]["inline"]["name"] == "Courier New"
    assert DEFAULT_STYLES["export"]["embed_fonts"] is True
    assert DEFAULT_STYLES["objects"]["table_caption_align"] == "right"


def test_project_yaml_sets_body_font(tmp_path):
    (tmp_path / "gost.yaml").write_text(
        "styles:\n  fonts:\n    body: {name: Arial, size: 13}\n", encoding="utf-8"
    )
    styles = load_styles(tmp_path)
    assert styles["fonts"]["body"] == {"name": "Arial", "size": 13}
    doc = Document(str(_build(tmp_path)))
    assert doc.styles["Normal"].font.name == "Arial"
    assert doc.styles["Normal"].font.size.pt == 13
    assert not [i for i in verify(tmp_path / "doc.docx") if "шрифт Normal" in i or "кегль Normal" in i]


def test_front_matter_overrides_project(tmp_path):
    (tmp_path / "gost.yaml").write_text(
        "styles:\n  fonts:\n    body: {name: Arial, size: 13}\n", encoding="utf-8"
    )
    text = SIMPLE.replace(
        "title_page: false\n",
        "title_page: false\nstyles:\n  fonts:\n    body: {name: Georgia, size: 15}\n",
    )
    doc = Document(str(_build(tmp_path, text)))
    assert doc.styles["Normal"].font.name == "Georgia"
    assert doc.styles["Normal"].font.size.pt == 15


def test_profile_is_layer_between_defaults_and_file(tmp_path):
    (tmp_path / "gost.yaml").write_text(
        "styles:\n  profile: consolas\n  fonts:\n    body: {name: Arial, size: 13}\n",
        encoding="utf-8",
    )
    styles = load_styles(tmp_path)
    assert styles["fonts"]["body"]["name"] == "Arial"
    assert styles["fonts"]["code"]["name"] == "Consolas"
    assert styles["fonts"]["code"]["size"] == 12


def test_front_matter_can_pick_profile(tmp_path):
    text = SIMPLE.replace(
        "title_page: false\n", "title_page: false\nstyles:\n  profile: jetbrains\n"
    )
    doc = Document(str(_build(tmp_path, text)))
    code = [p for p in doc.paragraphs if p.style.name == "Code"]
    assert code
    for p in code:
        for r in p.runs:
            assert r.font.name == "JetBrains Mono"
            assert r.font.size.pt == 11
    inline = next(r for p in doc.paragraphs for r in p.runs if r.text == "inline")
    assert inline.font.name == "JetBrains Mono"
    assert inline.font.size.pt == 13


def test_consolas_profile_sizes(tmp_path):
    text = SIMPLE.replace(
        "title_page: false\n", "title_page: false\nstyles:\n  profile: consolas\n"
    )
    doc = Document(str(_build(tmp_path, text)))
    code = next(p for p in doc.paragraphs if p.style.name == "Code" and p.runs)
    assert code.runs[0].font.name == "Consolas"
    assert code.runs[0].font.size.pt == 12
    inline = next(r for p in doc.paragraphs for r in p.runs if r.text == "inline")
    assert inline.font.name == "Consolas"
    assert inline.font.size.pt == 14


def test_unknown_config_key_fails_with_file(tmp_path):
    path = tmp_path / "gost.yaml"
    path.write_text(
        "styles:\n  fonts:\n    body: {name: Arial, size: 14, weight: 700}\n",
        encoding="utf-8",
    )
    with pytest.raises(SystemExit) as e:
        load_styles(tmp_path)
    message = str(e.value)
    assert "fonts.body.weight" in message
    assert "gost.yaml" in message
    assert e.value.code not in (0, None)


def test_broken_yaml_reports_file_and_line(tmp_path):
    (tmp_path / "gost.yaml").write_text("styles:\n  fonts: [\n", encoding="utf-8")
    with pytest.raises(SystemExit) as e:
        load_styles(tmp_path)
    message = str(e.value)
    assert "YAML" in message
    assert "gost.yaml" in message
    assert "строка" in message
    assert e.value.code not in (0, None)


def test_missing_profile_reports_available(tmp_path):
    (tmp_path / "gost.yaml").write_text("styles:\n  profile: nope\n", encoding="utf-8")
    with pytest.raises(SystemExit) as e:
        load_styles(tmp_path)
    message = str(e.value)
    assert "nope" in message and "gost" in message and "jetbrains" in message
    assert e.value.code not in (0, None)


def test_embed_fonts_flag_default_true(tmp_path):
    doc = Document(str(_build(tmp_path)))
    el = doc.settings.element.find(qn("w:embedTrueTypeFonts"))
    assert el is not None
    assert el.get(qn("w:val")) == "true"


def test_embed_fonts_can_be_disabled(tmp_path):
    text = SIMPLE.replace(
        "title_page: false\n",
        "title_page: false\nstyles:\n  export:\n    embed_fonts: false\n",
    )
    doc = Document(str(_build(tmp_path, text)))
    assert doc.settings.element.find(qn("w:embedTrueTypeFonts")) is None


def test_heading_settings_from_config(tmp_path):
    text = SIMPLE.replace(
        "title_page: false\n",
        "title_page: false\nstyles:\n  headings:\n    h1: {size: 16, bold: false, space_before: 24, space_after: 6}\n",
    )
    doc = Document(str(_build(tmp_path, text)))
    h1 = doc.styles["Heading 1"]
    assert h1.font.size.pt == 16
    assert h1.font.bold is False
    assert h1.paragraph_format.space_before.pt == 24


def test_continuation_alignment_matches_caption(tmp_path):
    from md2gost.wordexport import add_continuation_paragraphs

    doc = Document()
    doc.add_paragraph("Таблица 1 – Данные")
    doc.add_table(rows=1, cols=2)
    doc.add_paragraph("")
    doc.add_table(rows=1, cols=2)
    path = tmp_path / "cont.docx"
    doc.save(str(path))
    assert add_continuation_paragraphs(path, "right") == 1
    p = next(p for p in Document(str(path)).paragraphs if p.text.startswith("Продолжение"))
    assert p.alignment == WD_ALIGN_PARAGRAPH.RIGHT

    doc = Document()
    doc.add_paragraph("Таблица 2 – Данные")
    doc.add_table(rows=1, cols=2)
    doc.add_paragraph("")
    doc.add_table(rows=1, cols=2)
    path2 = tmp_path / "cont2.docx"
    doc.save(str(path2))
    assert add_continuation_paragraphs(path2, "left") == 1
    p = next(p for p in Document(str(path2)).paragraphs if p.text.startswith("Продолжение"))
    assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT


def test_verify_reports_unreferenced_figure(tmp_path):
    (tmp_path / "pic.png").write_bytes(_tiny_png())
    md = _md(tmp_path, "---\ntitle_page: false\n---\n\n# Т\n\n![Схема](pic.png){#fig:a}\n")
    out, _ = build(md, tmp_path / "doc.docx")
    issues = verify(out)
    assert any("на рисунок @fig:a нет ссылки" in i for i in issues)


def test_verify_reports_reference_without_figure(tmp_path):
    md = _md(tmp_path, "---\ntitle_page: false\n---\n\n# Т\n\nСм. @fig:nope.\n")
    out, _ = build(md, tmp_path / "doc.docx")
    issues = verify(out)
    assert any("нет рисунка с меткой #fig:nope" in i for i in issues)


def test_verify_reports_missing_include(tmp_path):
    (tmp_path / "a.yml").write_text("a: 1\n", encoding="utf-8")
    md = _md(tmp_path, "---\ntitle_page: false\n---\n\n# Т\n\n!include a.yml\n\nТекст.\n")
    out, _ = build(md, tmp_path / "doc.docx")
    md.write_text(
        "---\ntitle_page: false\n---\n\n# Т\n\n!include nope.yml\n\nТекст.\n", encoding="utf-8"
    )
    future = out.stat().st_mtime + 3600
    import os
    os.utime(out, (future, future))
    issues = verify(out)
    assert any("!include: файл не найден: nope.yml" in i for i in issues)


def test_no_bom_in_generated_files(tmp_path):
    md = make_skeleton(tmp_path / "new.md", "lab")
    assert not md.read_bytes().startswith(b"\xef\xbb\xbf")
    out = _build(tmp_path)
    assert not out.read_bytes().startswith(b"\xef\xbb\xbf")


def test_no_bom_in_sources():
    root = Path(__file__).parent.parent
    files = [root / "pyproject.toml", root / "md2gost" / "gost.yaml"]
    files += list((root / "md2gost").glob("*.py"))
    for path in files:
        assert not path.read_bytes().startswith(b"\xef\xbb\xbf"), path


def _tiny_png() -> bytes:
    import base64
    return base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
    )
