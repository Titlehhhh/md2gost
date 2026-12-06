"""Сборка docx по ГОСТ 7.32-2017 из Markdown.

Публичный API:
    build(md_path, out_path, pdf=False, overrides=None) -> (docx, pdf|None)
    verify(docx_path, pdf_path=None) -> list[str]
    make_template(out_path, meta=None) -> Path
"""
from __future__ import annotations

import copy
import json
import os
import re
import sys
from datetime import date
from pathlib import Path

import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.run import Run

from .omml import latex_to_omml, omml_available
from .styles import DEFAULT_STYLES, load_styles, read_yaml

FONT = "Times New Roman"
SIZE = 14
SIZE_SMALL = 12
OBJECT_SPACE_PT = 10  # воздух между рисунком/таблицей и следующим абзацем
TEXT_WIDTH_CM = 16.5
TWIP_PER_CM = 566.929

_DEFAULTS_FILE = Path(__file__).with_name("gost.defaults.yaml")
BUILTIN_TEMPLATE = Path(__file__).parent / "templates" / "title_example.docx"
DEFAULT_META = {
    "toc": False,
    "page_numbers": True,
    "heading_numbers": "strip",
    "h1_page_break": False,
    "table_captions": True,
    "table_keep_together": True,
    "table_continuation": True,
    "figure_captions": True,
    "formula_numbers": True,
    "latex": True,
    "title_page": None,
    "title_template": "",
    "author": "",
    "city": "",
    "year": 0,
    "university_lines": [
        "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ",
        "РОССИЙСКОЙ ФЕДЕРАЦИИ",
        "Федеральное государственное автономное",
        "образовательное учреждение высшего образования",
        "«Название университета»",
    ],
    "faculty": "Факультет",
    "department": "Кафедра",
    "direction": "Направление: 00.00.00 — Название",
    "student": "",
    "group": "",
    "teacher": "",
    "work_type": "",
    "discipline": "",
    "topic": "",
    "variant": "",
}

INLINE_RE = re.compile(
    r"(\*\*.+?\*\*|__.+?__|\*[^*\n]+?\*|`[^`\n]+?`|~~.+?~~|\$[^$\n]+?\$|\[[^\]]+\]\([^)]+\))"
)
# голый адрес: только http(s)://, хвостовая пунктуация отрезается отдельно
URL_RE = re.compile(r"https?://[^\s<>\"'«»]+", re.IGNORECASE)
_MD_LINK_RE = re.compile(r"\[[^\]]+\]\([^)]+\)")
_TRAIL_PUNCT = ".,;:!?…"
_TRAIL_QUOTES = "\"'»”’"
_CLOSERS = {")": "(", "]": "[", "}": "{", ">": "<"}
HYPERLINK_COLOR = RGBColor(0x05, 0x63, 0xC1)
CAPTION_RE = re.compile(r"^(?:Таблица|Рисунок)\s*[\d.]*\s*[–—-]?\s*")
CONFIG_FILES = ("gost.yaml", "gost.yml", ".gost.yaml")

# !include <путь> [lang=...] — вставить файл как блок кода
INCLUDE_RE = re.compile(
    r"^!include\s+(?P<path>.+?)(?:\s+lang=(?P<lang>[A-Za-z0-9_+#.-]+))?\s*$"
)
INCLUDE_LANGS = {
    ".yml": "yaml",
    ".yaml": "yaml",
    ".py": "python",
    ".json": "json",
    ".toml": "toml",
    ".ps1": "powershell",
    ".conf": "ini",
    ".ini": "ini",
}


# ---------------------------------------------------------------- конфиг
def _read_text(path: Path) -> str:
    """UTF-8 (с BOM или без), иначе — внятная ошибка с подсказкой про cp1251."""
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise SystemExit(
        f"Не удалось прочитать {path}: файл не в UTF-8. "
        "Пересохрани его в UTF-8 (Word: «Сохранить как» → «Текст в кодировке UTF-8»)."
    )


def _read_yaml(path: Path) -> dict:
    return read_yaml(path)


def load_config(md_dir: Path) -> dict:
    meta = dict(DEFAULT_META)
    if _DEFAULTS_FILE.exists():
        meta.update(_read_yaml(_DEFAULTS_FILE))
    # пользовательский конфиг
    home = Path(os.environ.get("USERPROFILE", Path.home()))
    for p in (home / ".config" / "md2gost" / "gost.yaml", home / "md2gost.yaml"):
        if p.exists():
            meta.update(_read_yaml(p))
    # проектный конфиг рядом с md
    for name in CONFIG_FILES:
        p = md_dir / name
        if p.exists():
            meta.update(_read_yaml(p))
            break
    if not meta.get("year"):
        meta["year"] = date.today().year
    return meta


def parse_front_matter(raw: str) -> tuple[dict, str]:
    if raw.startswith("---"):
        parts = raw.split("---", 2)
        if len(parts) >= 3:
            data = yaml.safe_load(parts[1]) or {}
            if isinstance(data, dict):
                return data, parts[2]
    return {}, raw


# ---------------------------------------------------------------- XML helpers
def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def set_run_font(run, name=FONT, size=None, bold=None, italic=None, color=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = _el("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(attr)) is not None:
            del rf.attrib[qn(attr)]
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color


def style_font(style, name=FONT, size=SIZE, bold=None):
    style.font.name = name
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = _el("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(attr)) is not None:
            del rf.attrib[qn(attr)]
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = _el("w:lang")
        rpr.append(lang)
    lang.set(qn("w:val"), "ru-RU")
    lang.set(qn("w:eastAsia"), "ru-RU")
    lang.set(qn("w:bidi"), "ar-SA")


def field(paragraph, instr: str, placeholder: str = ""):
    run = paragraph.add_run()
    run._r.append(_el("w:fldChar", fldCharType="begin"))
    run = paragraph.add_run()
    it = _el("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    run._r.append(it)
    run = paragraph.add_run()
    run._r.append(_el("w:fldChar", fldCharType="separate"))
    if placeholder:
        paragraph.add_run(placeholder)
    run = paragraph.add_run()
    run._r.append(_el("w:fldChar", fldCharType="end"))


def set_style_paragraph(style, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=Cm(1.25),
                        spacing=1.5, before=0, after=0, left=0, keep_next=False):
    pf = style.paragraph_format
    pf.alignment = align
    pf.first_line_indent = first_line
    pf.line_spacing = spacing
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.left_indent = left
    pf.keep_with_next = keep_next
    pf.widow_control = True


# w:suppressAutoHyphens по схеме pPr обязан стоять здесь — до spacing/ind/rPr
_PPR_AFTER_SUPPRESS = (
    "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
    "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
    "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
    "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection",
    "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId",
    "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
)


def no_autohyphens(element):
    """Отключает автоперенос для абзаца (w:p) или стиля абзаца."""
    ppr = element.get_or_add_pPr()
    if ppr.find(qn("w:suppressAutoHyphens")) is None:
        ppr.insert_element_before(_el("w:suppressAutoHyphens", val="1"),
                                  *_PPR_AFTER_SUPPRESS)


def add_hyphenation(doc):
    settings = doc.settings.element
    for tag, val in (("w:autoHyphenation", "1"), ("w:hyphenationZone", "360"),
                     ("w:consecutiveHyphenLimit", "2")):
        el = settings.find(qn(tag))
        if el is None:
            el = _el(tag)
            settings.append(el)
        el.set(qn("w:val"), val)
    uf = settings.find(qn("w:updateFields"))
    if uf is None:
        uf = _el("w:updateFields")
        settings.append(uf)
    uf.set(qn("w:val"), "true")


def fix_theme_fonts(doc, name: str = FONT):
    """Ставит TNR в тему docx (majorFont/minorFont).

    Word строит стили TOC от minorFont темы: по умолчанию там Cambria, и
    оглавление получается не ГОСТ-шрифтом.
    """
    from lxml import etree

    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    for part in doc.part.package.iter_parts():
        if "theme" not in str(part.partname):
            continue
        try:
            root = etree.fromstring(part.blob)
        except Exception:
            continue
        changed = False
        for tag in ("majorFont", "minorFont"):
            for font in root.iter(f"{{{ns}}}{tag}"):
                for latin in font.findall(f"{{{ns}}}latin"):
                    if latin.get("typeface") != name:
                        latin.set("typeface", name)
                        changed = True
        if changed:
            part._blob = etree.tostring(root, xml_declaration=True,
                                        encoding="UTF-8", standalone=True)


def set_embed_fonts(doc, enabled: bool = True):
    """Включает встраивание TrueType-шрифтов в docx (w:embedTrueTypeFonts)."""
    settings = doc.settings.element
    el = settings.find(qn("w:embedTrueTypeFonts"))
    if not enabled:
        if el is not None:
            settings.remove(el)
        return
    if el is None:
        el = _el("w:embedTrueTypeFonts")
        settings.append(el)
    el.set(qn("w:val"), "true")


def calc_col_widths(header: list[str], rows: list[list[str]], total: float = TEXT_WIDTH_CM) -> list[float]:
    """Ширины колонок по содержимому: длинное слово не рвётся, сумма ровно total."""
    ncols = len(header)
    mins, weights = [], []
    for j in range(ncols):
        cells = [header[j]] + [r[j] if j < len(r) else "" for r in rows]
        words = [w for c in cells for w in re.split(r"\s+", c) if w]
        longest_word = max((len(w) for w in words), default=5)
        natural = max((len(c) for c in cells), default=5)
        mins.append(min(5.0, max(1.4, longest_word * 0.21 + 0.45)))
        weights.append(max(1.5, min(natural * 0.20, 8.0)))
    s = sum(weights)
    widths = [w / s * total for w in weights]
    # дотягиваем колонки до минимума за счёт самых широких
    for _ in range(4):
        deficit = sum(max(0.0, m - w) for m, w in zip(mins, widths))
        if deficit <= 0.01:
            break
        for i, (m, w) in enumerate(zip(mins, widths)):
            if w < m - 0.01:
                widths[i] = m
        excess = sum(widths) - total
        donors = [i for i, w in enumerate(widths) if w - mins[i] > 0.2]
        pool = sum(widths[i] - mins[i] for i in donors)
        if excess > 0 and pool > 0:
            for i in donors:
                widths[i] -= (widths[i] - mins[i]) / pool * excess
    s = sum(widths)
    return [w * total / s for w in widths]


def set_cell_margins(table, top=40, bottom=40, left=80, right=80):
    tblPr = table._tbl.tblPr
    mar = tblPr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = _el("w:tblCellMar")
        tblPr.append(mar)
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = mar.find(qn("w:" + side))
        if e is None:
            e = _el("w:" + side)
            mar.append(e)
        e.set(qn("w:w"), str(val))
        e.set(qn("w:type"), "dxa")


def fix_table(table, widths_cm: list[float]):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = _el("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = _el("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(sum(widths_cm) * TWIP_PER_CM)))
    tblW.set(qn("w:type"), "dxa")
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc in list(grid):
            grid.remove(gc)
        for w in widths_cm:
            gc = _el("w:gridCol")
            gc.set(qn("w:w"), str(int(w * TWIP_PER_CM)))
            grid.append(gc)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(_el("w:cantSplit"))
    if len(table.rows):
        trPr = table.rows[0]._tr.get_or_add_trPr()
        if trPr.find(qn("w:tblHeader")) is None:
            trPr.append(_el("w:tblHeader"))
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            if i < len(widths_cm):
                cell.width = Cm(widths_cm[i])
    set_cell_margins(table)


# ---------------------------------------------------------------- inline
def _inline_config(inline: dict | None) -> dict:
    cfg = (DEFAULT_STYLES["fonts"]["inline"] if inline is None else inline)
    return {"name": cfg.get("name", "Courier New"),
            "size": cfg.get("size"),
            "bold": cfg.get("bold", False)}


def trim_url(url: str) -> str:
    """Срезает хвостовую пунктуацию: точка/запятая/скобка не часть адреса."""
    while url:
        ch = url[-1]
        if ch in _TRAIL_PUNCT or ch in _TRAIL_QUOTES:
            url = url[:-1]
            continue
        if ch in _CLOSERS and url.count(ch) > url.count(_CLOSERS[ch]):
            url = url[:-1]
            continue
        break
    return url


def has_link(text: str) -> bool:
    """Есть ли в тексте markdown-ссылка или голый http(s)-адрес."""
    return bool(_MD_LINK_RE.search(text) or URL_RE.search(text))


def hyperlink_style(doc):
    """Стиль «Hyperlink» из шаблона, иначе None (тогда красим run вручную)."""
    try:
        st = doc.styles["Hyperlink"]
        if st.type == WD_STYLE_TYPE.CHARACTER:
            return st
    except KeyError:
        pass
    return None


def add_hyperlink(paragraph, url: str, text: str, size: int = SIZE,
                  bold: bool = False, font: str = FONT):
    """Run-ссылка с relationship: w:hyperlink + r:id (reltype hyperlink)."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    paragraph._p.append(hl)
    r = OxmlElement("w:r")
    hl.append(r)
    run = Run(r, paragraph)
    run.text = text
    styled = hyperlink_style(paragraph.part.document)
    if styled is not None:
        run.style = styled.name
    # кегль и гарнитуру ставим явно: размер в таблицах/подписях не должен «ехать»
    set_run_font(run, name=font, size=size, bold=bold or None)
    if styled is None:
        run.font.color.rgb = HYPERLINK_COLOR
        run.font.underline = True
    return run


def add_text_with_links(paragraph, text: str, size: int = SIZE, bold: bool = False,
                        font: str = FONT):
    """Обычный текст, в котором голые http(s)-адреса становятся ссылками."""
    pos = 0
    for m in URL_RE.finditer(text):
        url = trim_url(m.group(0))
        if not url:
            continue
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            set_run_font(r, name=font, size=size, bold=bold or None)
        add_hyperlink(paragraph, url, url, size=size, bold=bold, font=font)
        pos = m.start() + len(url)
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, name=font, size=size, bold=bold or None)


def add_inline(paragraph, text: str, size: int = SIZE, base_bold: bool = False,
               latex: bool = True, inline: dict | None = None):
    cfg = _inline_config(inline)

    def code_size() -> float:
        # в мелких абзацах (таблицы) инлайн-код остаётся на 1 пт меньше текста
        if cfg["size"] is not None and size >= cfg["size"]:
            return cfg["size"]
        return size - 1

    for tok in INLINE_RE.split(text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            set_run_font(r, size=size, bold=True)
        elif tok.startswith("__") and tok.endswith("__"):
            r = paragraph.add_run(tok[2:-2])
            set_run_font(r, size=size, bold=True)
        elif tok.startswith("`") and tok.endswith("`"):
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, name=cfg["name"], size=code_size(),
                         bold=cfg["bold"] or None)
        elif tok.startswith("~~") and tok.endswith("~~"):
            r = paragraph.add_run(tok[2:-2])
            set_run_font(r, size=size)
            r.font.strike = True
        elif tok.startswith("$") and tok.endswith("$") and len(tok) > 2:
            add_formula_inline(paragraph, tok[1:-1], size, latex)
        elif tok.startswith("[") and "](" in tok:
            label = tok[1:tok.index("]")]
            url = tok[tok.index("](") + 2:-1].strip()
            if url.startswith("<") and url.endswith(">"):
                url = url[1:-1].strip()
            if url:
                add_hyperlink(paragraph, url, label, size=size, bold=base_bold)
            else:
                r = paragraph.add_run(label)
                set_run_font(r, size=size, bold=base_bold)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, size=size, italic=True, bold=base_bold)
        else:
            add_text_with_links(paragraph, tok, size=size, bold=base_bold)


def add_formula_inline(paragraph, latex: str, size: int = SIZE, use_omml: bool = True):
    if use_omml:
        omml = latex_to_omml(latex)
        if omml is not None:
            paragraph._p.append(copy.deepcopy(omml))
            return
    r = paragraph.add_run(latex)
    set_run_font(r, name="Cambria Math", size=size)


# ---------------------------------------------------------------- include
def include_lang(path: str | Path) -> str:
    """Язык блока кода по расширению файла (для .conf/.ini и прочего — text)."""
    return INCLUDE_LANGS.get(Path(path).suffix.lower(), "text")


def read_include(raw_path: str, base_dir: Path) -> str:
    """Читает файл для `!include`: UTF-8 без BOM, хвостовые пустые строки срезаны.

    Отсутствие файла или путь на каталог — ошибка сборки, не пустой блок.
    """
    name = raw_path.strip()
    if len(name) >= 2 and name[0] == name[-1] and name[0] in "\"'":
        name = name[1:-1]
    src = Path(name)
    if not src.is_absolute():
        src = base_dir / src
    if not src.is_file():
        raise SystemExit(f"!include: файл не найден: {name}")
    try:
        text = src.read_bytes().decode("utf-8-sig")
    except UnicodeDecodeError:
        raise SystemExit(f"!include: файл не в UTF-8: {name}") from None
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines)


# ---------------------------------------------------------------- parser
def parse_blocks(lines: list[str], base_dir: Path | str | None = None) -> list[dict]:
    base_dir = Path(base_dir) if base_dir is not None else Path.cwd()
    blocks: list[dict] = []
    i, n = 0, len(lines)
    while i < n:
        line = lines[i]
        s = line.strip()
        if not s:
            i += 1
            continue
        if s in ("<!-- pagebreak -->", "<!--pagebreak-->", "\\newpage"):
            blocks.append({"type": "pagebreak"})
            i += 1
            continue
        if s in ("<!-- toc -->", "<!--toc-->", "{{toc}}"):
            blocks.append({"type": "toc"})
            i += 1
            continue
        m = INCLUDE_RE.match(s)
        if m:
            lang = m.group("lang") or include_lang(Path(m.group("path").strip().strip("\"'")))
            text = read_include(m.group("path"), base_dir)
            blocks.append({"type": "code", "text": text, "lang": lang})
            i += 1
            continue
        if s.startswith("```"):
            lang = s[3:].strip()
            buf = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append({"type": "code", "text": "\n".join(buf), "lang": lang})
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            blocks.append({"type": "heading", "level": min(len(m.group(1)), 3), "text": m.group(2).strip()})
            i += 1
            continue
        if "|" in s and i + 1 < n and re.match(r"^\s*\|?[\s:|-]+\|[\s:|-]*$", lines[i + 1]):
            header = [c.strip() for c in s.strip("|").split("|")]
            rows = []
            i += 2
            while i < n and "|" in lines[i] and lines[i].strip():
                rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            blocks.append({"type": "table", "header": header, "rows": rows})
            continue
        m = re.match(r"^\$\$(.+?)\$\$\s*$", s)
        if m:
            blocks.append({"type": "formula", "text": m.group(1).strip()})
            i += 1
            continue
        m = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$", line)
        if m:
            items = []
            ordered = m.group(2)[0].isdigit()
            while i < n:
                mm = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$", lines[i])
                if not mm:
                    break
                items.append(mm.group(3).strip())
                i += 1
            blocks.append({"type": "list", "ordered": ordered, "items": items})
            continue
        m = re.match(r"^!\[(.*?)\]\((.*?)\)(?:\{(.*?)\})?\s*$", s)
        if m:
            attrs = {}
            if m.group(3):
                raw = m.group(3)
                lm = re.search(r"#(fig|tbl|eq):([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)", raw)
                if lm:
                    attrs["#"] = f"#{lm.group(1)}:{lm.group(2)}"
                    raw = raw.replace(lm.group(0), "")
                for kv in raw.split(","):
                    if "=" in kv:
                        k, v = kv.split("=", 1)
                        attrs[k.strip()] = v.strip()
            blocks.append({"type": "image", "alt": m.group(1), "src": m.group(2), "attrs": attrs})
            i += 1
            continue
        if s.startswith(">"):
            buf = []
            while i < n and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append({"type": "quote", "text": " ".join(buf)})
            continue
        buf = [s]
        i += 1
        while i < n:
            t = lines[i].strip()
            if (not t or t.startswith(("#", "```", ">", "|", "$$")) or
                    re.match(r"^(-{3,}|\*{3,}|<!--)", t) or
                    re.match(r"^(\s*)([-*+]|\d+[.)])\s+", lines[i]) or
                    re.match(r"^!\[", t) or t.startswith("!include ")):
                break
            buf.append(t)
            i += 1
        blocks.append({"type": "para", "text": " ".join(buf)})
    return blocks


def strip_number(text: str) -> str:
    return re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", text)


LABEL_RE = re.compile(r"\{#(fig|tbl|eq):([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)\}")
REF_RE = re.compile(r"@(fig|tbl|eq):([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)")
REF_NAMES = {"fig": "рисунок", "tbl": "таблица", "eq": "формула"}


def collect_labels(blocks: list[dict], meta: dict) -> tuple[dict[str, int], list[str]]:
    """Номера для меток в порядке документа: fig/tbl/eq -> число."""
    labels: dict[str, int] = {}
    errors: list[str] = []
    fig_no = tbl_no = eq_no = 0
    pending_tbl: str | None = None
    for i, b in enumerate(blocks):
        t = b["type"]
        if t == "para":
            m = re.search(r"\{#tbl:([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)\}\s*$", b["text"])
            if m and i + 1 < len(blocks) and blocks[i + 1]["type"] == "table":
                pending_tbl = m.group(1)
        elif t == "table":
            if meta.get("table_captions", True):
                tbl_no += 1
                if pending_tbl:
                    key = f"tbl:{pending_tbl}"
                    if key in labels:
                        errors.append(f"метка @{key} уже занята")
                    labels[key] = tbl_no
            pending_tbl = None
        elif t == "image":
            m = re.search(r"#fig:([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)", b["alt"] + " " + b.get("attrs", {}).get("#", ""))
            if m and b["alt"] and meta.get("figure_captions", True):
                fig_no += 1
                key = f"fig:{m.group(1)}"
                if key in labels:
                    errors.append(f"метка @{key} уже занята")
                labels[key] = fig_no
        elif t == "formula":
            m = re.search(r"\{#eq:([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)\}", b["text"])
            if meta.get("formula_numbers", True):
                tag = re.search(r"\\tag\{(\d+)\}", b["text"])
                if tag:
                    eq_no = max(eq_no, int(tag.group(1)))
                    num = int(tag.group(1))
                else:
                    eq_no += 1
                    num = eq_no
                if m:
                    key = f"eq:{m.group(1)}"
                    if key in labels:
                        errors.append(f"метка @{key} уже занята")
                    labels[key] = num
    return labels, errors


def _subst_refs(text: str, labels: dict[str, int], missing: set[str]) -> str:
    def rep(m: re.Match) -> str:
        key = f"{m.group(1)}:{m.group(2)}"
        if key in labels:
            return str(labels[key])
        missing.add(key)
        return m.group(0)

    return REF_RE.sub(rep, text)


def apply_refs(blocks: list[dict], labels: dict[str, int]) -> set[str]:
    """Подставляет номера вместо @fig:/@tbl:/@eq: во всех текстах, кроме кода."""
    missing: set[str] = set()
    for b in blocks:
        if b["type"] in ("para", "heading", "quote"):
            b["text"] = _subst_refs(b["text"], labels, missing)
        elif b["type"] == "list":
            b["items"] = [_subst_refs(x, labels, missing) for x in b["items"]]
        elif b["type"] == "table":
            b["header"] = [_subst_refs(x, labels, missing) for x in b["header"]]
            b["rows"] = [[_subst_refs(x, labels, missing) for x in row] for row in b["rows"]]
        elif b["type"] == "image":
            b["alt"] = _subst_refs(b["alt"], labels, missing)
        elif b["type"] == "formula":
            b["text"] = _subst_refs(b["text"], labels, missing)
    return missing


def lint(md_path, meta: dict | None = None) -> list[str]:
    """Проверки исходника .md до сборки. Возвращает список замечаний."""
    md_path = Path(md_path)
    issues: list[str] = []
    if not md_path.exists():
        return [f"файл не найден: {md_path}"]
    fm, body = parse_front_matter(_read_text(md_path))
    meta = {**(meta or {}), **fm}
    try:
        blocks = parse_blocks(body.splitlines(), md_path.parent)
    except SystemExit as e:
        return [str(e)]

    labels, lerrors = collect_labels(blocks, meta)
    issues.extend(lerrors)
    missing = apply_refs(blocks, labels)
    for key in sorted(missing):
        issues.append(f"не найдена метка @{key}")

    # пустые разделы
    for i, b in enumerate(blocks):
        if b["type"] == "heading":
            nxt = blocks[i + 1] if i + 1 < len(blocks) else None
            if nxt is None or nxt["type"] == "heading":
                issues.append(f"пустой раздел «{b['text'][:50]}»")

    # заголовки с номерами (в режиме strip)
    if meta.get("heading_numbers") != "keep":
        for b in blocks:
            if b["type"] == "heading" and re.match(r"^\d+(?:\.\d+)*\.?\s", b["text"]):
                issues.append(f"номер в заголовке (будет вырезан): «{b['text'][:50]}»")

    # картинки существуют
    for b in blocks:
        if b["type"] == "image":
            src = Path(b["src"])
            if not src.is_absolute():
                src = md_path.parent / src
            if not src.exists():
                issues.append(f"нет файла изображения: {b['src']}")

    # незаполненные метаданные
    for key in ("topic", "discipline"):
        if key in meta and str(meta[key]).strip() in ("", "…", "..."):
            issues.append(f"не заполнено поле {key}")

    # таблицы без подписи
    if meta.get("table_captions", True):
        for i, b in enumerate(blocks):
            if b["type"] != "table":
                continue
            prev = blocks[i - 1] if i else None
            if not prev or prev["type"] != "para" or not prev["text"].strip().startswith("Таблица"):
                issues.append(f"таблица без подписи «Таблица N – …» (позиция {i})")

    return issues


# ---------------------------------------------------------------- builder
class GostBuilder:
    def __init__(self, meta: dict, base_doc=None, styles: dict | None = None):
        self.meta = meta
        self.styles = styles or DEFAULT_STYLES
        self.font_body = self.styles["fonts"]["body"]["name"]
        self.size_body = self.styles["fonts"]["body"]["size"]
        self.font_code = self.styles["fonts"]["code"]["name"]
        self.size_code = self.styles["fonts"]["code"]["size"]
        self.inline = self.styles["fonts"]["inline"]
        self.table_caption_align = self.styles["objects"].get("table_caption_align", "right")
        self.doc = base_doc or Document()
        self.table_no = 0
        self.figure_no = 0
        self.formula_no = 0
        self._pending_break = False
        self._omml, self._omml_err = omml_available()
        self._setup()

    def _setup(self):
        doc = self.doc
        sec = doc.sections[0]
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(1.5)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.header_distance = Cm(1.0)
        sec.footer_distance = Cm(1.0)

        normal = doc.styles["Normal"]
        style_font(normal, self.font_body, self.size_body)
        set_style_paragraph(normal)

        for lvl in (1, 2, 3):
            hc = self.styles["headings"][f"h{lvl}"]
            align = WD_ALIGN_PARAGRAPH.CENTER if lvl == 1 else WD_ALIGN_PARAGRAPH.LEFT
            first = Cm(0) if lvl == 1 else Cm(1.25)
            bold = bool(hc.get("bold", True))
            italic = bool(hc.get("italic", False))
            before = hc.get("space_before", 12)
            after = hc.get("space_after", 8)
            st = doc.styles[f"Heading {lvl}"]
            style_font(st, self.font_body, hc.get("size", self.size_body), bold=bold)
            st.font.italic = italic
            st.font.color.rgb = RGBColor(0, 0, 0)
            set_style_paragraph(st, align=align, first_line=first, spacing=1.5,
                                before=before, after=after, keep_next=True)
            no_autohyphens(st.element)
            ppr = st.element.get_or_add_pPr()
            ol = ppr.find(qn("w:outlineLvl"))
            if ol is None:
                ol = _el("w:outlineLvl")
                ppr.append(ol)
            ol.set(qn("w:val"), str(lvl - 1))

        try:
            cap = doc.styles["Caption"]
        except KeyError:
            cap = doc.styles.add_style("Caption", 1)
        style_font(cap, self.font_body, SIZE_SMALL)
        set_style_paragraph(cap, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0),
                            spacing=1.0, before=0, after=0)
        cap.font.italic = False
        cap.font.bold = False

        # стиль кода: моноширинный из конфига, без автопереносов и inline-разметки
        self.code_style = "Code"
        try:
            code = doc.styles["Code"]
            if code.type != 1:  # шаблон мог принести символьный стиль «Code»
                self.code_style = "Code Block"
                code = doc.styles.add_style("Code Block", 1)
        except KeyError:
            code = doc.styles.add_style("Code", 1)
        style_font(code, self.font_code, self.size_code)
        set_style_paragraph(code, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0),
                            spacing=1.0, before=0, after=0)
        no_autohyphens(code.element)

        add_hyphenation(doc)
        if self.meta.get("page_numbers", True):
            self._footer_pagenum(sec)
        self._fix_aux_styles()
        self._ensure_hyperlink_style()
        fix_theme_fonts(doc, self.font_body)
        set_embed_fonts(doc, self.styles.get("export", {}).get("embed_fonts", True))

        props = doc.core_properties
        props.author = self.meta.get("author") or "Автор"
        props.title = self.meta.get("topic") or self.meta.get("title") or ""
        props.subject = self.meta.get("discipline", "")
        props.last_modified_by = props.author
        props.comments = ""
        props.category = ""

    def _ensure_hyperlink_style(self):
        """Символьный стиль «Hyperlink»: TNR, кегль тела, синий + подчёркивание."""
        doc = self.doc
        try:
            st = doc.styles["Hyperlink"]
        except KeyError:
            st = doc.styles.add_style("Hyperlink", WD_STYLE_TYPE.CHARACTER)
        # шаблон мог принести абзацный стиль с таким именем — не трогаем его
        if st.type != WD_STYLE_TYPE.CHARACTER:
            return
        st.font.name = self.font_body
        st.font.size = Pt(self.size_body)
        st.font.color.rgb = HYPERLINK_COLOR
        st.font.underline = True
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = _el("w:rFonts")
            rpr.insert(0, rf)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(attr), self.font_body)
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(attr)) is not None:
                del rf.attrib[qn(attr)]

    def _fix_aux_styles(self):
        """Убирает theme-шрифты у всех стилей: иначе Word подставляет Calibri."""
        for st in self.doc.styles:
            try:
                rpr = st.element.find(qn("w:rPr"))
                if rpr is None:
                    continue
                rf = rpr.find(qn("w:rFonts"))
                if rf is None:
                    continue
                for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                    if rf.get(qn(attr)) is not None:
                        del rf.attrib[qn(attr)]
                for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                    rf.set(qn(attr), self.font_body)
            except Exception:
                continue

    def _footer_pagenum(self, sec):
        sec.different_first_page_header_footer = self.meta.get("title_page", True) is not False
        footer = sec.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        field(p, "PAGE", "1")
        for r in p.runs:
            set_run_font(r, name=self.font_body, size=SIZE_SMALL)

    def para(self, text="", style=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             first_line=Cm(1.25), size=None, space_before=0, space_after=0,
             keep_next=False, left=0, italic=False, bold=False, spacing=1.5):
        size = self.size_body if size is None else size
        p = self.doc.add_paragraph(style=style)
        self._take_break(p)
        pf = p.paragraph_format
        pf.alignment = align
        pf.first_line_indent = first_line
        pf.line_spacing = spacing
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        pf.keep_with_next = keep_next
        pf.left_indent = left
        if text:
            add_inline(p, text, size=size, base_bold=bold, latex=self.meta.get("latex", True),
                       inline=self.inline)
            if italic:
                for r in p.runs:
                    r.font.italic = True
                for hl in getattr(p, "hyperlinks", []):
                    for r in hl.runs:
                        r.font.italic = True
        return p

    def pagebreak(self):
        self._pending_break = True

    def _take_break(self, p):
        if self._pending_break:
            p.paragraph_format.page_break_before = True
            self._pending_break = False
        return p

    # ---- титул из метаданных
    def title_page(self):
        m = self.meta
        d = self.doc

        def line(text, size=12, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0):
            p = d.add_paragraph()
            self._take_break(p)
            pf = p.paragraph_format
            pf.alignment = align
            pf.first_line_indent = Cm(0)
            pf.line_spacing = 1.0
            pf.space_before = Pt(before)
            pf.space_after = Pt(after)
            no_autohyphens(p._p)
            if text:
                r = p.add_run(text)
                set_run_font(r, name=self.font_body, size=size, bold=bold)
            return p

        for ln in m.get("university_lines") or []:
            line(ln, 12)
        if m.get("faculty"):
            line(m["faculty"], 14, before=18)
        if m.get("department"):
            line(m["department"], 14)
        if m.get("direction"):
            line(m["direction"], 14, after=24)
        line(m.get("work_type", "ОТЧЁТ"), 16, bold=True, after=6)
        if m.get("discipline"):
            line(f"по дисциплине «{m['discipline']}»", 14, after=6)
        topic = m.get("topic") or m.get("title")
        if topic:
            line(f"Тема: «{topic}»", 14, bold=True, after=6)
        if m.get("variant"):
            line(f"Вариант {m['variant']}", 14, after=6)
        if m.get("student"):
            label = f"Выполнил: студент группы {m['group']}" if m.get("group") else "Выполнил:"
            line(label, 14, align=WD_ALIGN_PARAGRAPH.RIGHT, before=24)
            line(str(m["student"]).replace("\n", " "), 14, align=WD_ALIGN_PARAGRAPH.RIGHT)
        if m.get("teacher"):
            line(f"Проверил: {m['teacher']}", 14, align=WD_ALIGN_PARAGRAPH.RIGHT, before=12)
        self.title_city()
        self.pagebreak()

    def title_city(self):
        """Город и год — в нижнем колонтитуле первой страницы, у самого края."""
        m = self.meta
        city = m.get("city")
        if not city:
            return
        sec = self.doc.sections[0]
        sec.different_first_page_header_footer = True
        footer = sec.first_page_footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Cm(0)
        pf.line_spacing = 1.0
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        no_autohyphens(p._p)
        p.add_run(city).add_break()
        p.add_run(str(m.get("year") or date.today().year))
        for r in p.runs:
            set_run_font(r, name=self.font_body, size=14)

    def toc(self):
        h = self.para("Содержание", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=Cm(0),
                      bold=True, keep_next=True)
        self._take_break(h)
        p = self.doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.5
        field(p, 'TOC \\o "1-2" \\h \\z \\u', "Обновите поле (Ctrl+A, F9) — оглавление появится здесь.")
        self.pagebreak()

    # ---- блоки
    def render(self, blocks: list[dict], base_dir: Path):
        m = self.meta
        for idx, b in enumerate(blocks):
            t = b["type"]
            if t == "pagebreak":
                self.pagebreak()
            elif t == "toc":
                self.toc()
            elif t == "heading":
                text = LABEL_RE.sub("", b["text"]).strip()
                if m.get("heading_numbers") != "keep":
                    text = strip_number(text)
                if b["level"] == 1 and m.get("h1_page_break"):
                    self.pagebreak()
                hp = self.doc.add_paragraph(style=f"Heading {b['level']}")
                self._take_break(hp)
                no_autohyphens(hp._p)
                if has_link(text):
                    hc = self.styles["headings"][f"h{b['level']}"]
                    add_inline(hp, text, size=hc.get("size", self.size_body),
                               base_bold=bool(hc.get("bold", True)),
                               latex=False, inline=self.inline)
                else:
                    hp.add_run(text)
            elif t == "para":
                text = LABEL_RE.sub("", b["text"]).strip()
                nxt = blocks[idx + 1]["type"] if idx + 1 < len(blocks) else None
                if re.match(r"^Таблица\s", text) and nxt == "table":
                    self.para(text, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0),
                              size=SIZE_SMALL, spacing=1.0, keep_next=True)
                else:
                    self.para(text)
            elif t == "list":
                for j, item in enumerate(b["items"], 1):
                    marker = f"{j}. " if b["ordered"] else "– "
                    self.para(marker + LABEL_RE.sub("", item))
            elif t == "quote":
                self.para(LABEL_RE.sub("", b["text"]), left=Cm(1.0), italic=True)
            elif t == "code":
                self.code_block(b["text"])
            elif t == "table":
                self.render_table(b)
            elif t == "image":
                self.render_image(b, base_dir)
            elif t == "formula":
                self.render_formula(b["text"])

    def code_block(self, text: str):
        """Код попадает в docx дословно: без inline-разметки, переносов и схлопывания пробелов."""
        for line in text.split("\n"):
            p = self.doc.add_paragraph(style=self.code_style)
            self._take_break(p)
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            no_autohyphens(p._p)
            if not line:
                continue
            r = p.add_run()
            r.text = line
            for t in r._r.findall(qn("w:t")):
                t.set(qn("xml:space"), "preserve")
            set_run_font(r, name=self.font_code, size=self.size_code)

    def render_table(self, b):
        header, rows = b["header"], b["rows"]
        ncols = len(header)
        widths = calc_col_widths(header, rows)
        prev = self.doc.paragraphs[-1] if self.doc.paragraphs else None
        has_caption = bool(prev is not None and prev.text.strip().startswith("Таблица"))
        table = self.doc.add_table(rows=1 + len(rows), cols=ncols)
        table.style = self.doc.styles["Table Grid"]
        for j, txt in enumerate(header):
            p = table.cell(0, j).paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            add_inline(p, LABEL_RE.sub("", txt), size=SIZE_SMALL, base_bold=True,
                       latex=self.meta.get("latex", True), inline=self.inline)
        for i, row in enumerate(rows, 1):
            for j in range(ncols):
                txt = LABEL_RE.sub("", row[j]) if j < len(row) else ""
                p = table.cell(i, j).paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.line_spacing = 1.0
                add_inline(p, txt, size=SIZE_SMALL, latex=self.meta.get("latex", True),
                           inline=self.inline)
        fix_table(table, widths)
        if self.meta.get("table_keep_together", True):
            # не разрывать таблицу между страницами (пока помещается)
            for row in table.rows[:-1]:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.keep_with_next = True
        if not self.meta.get("table_captions", True):
            return
        self.table_no += 1
        if has_caption:
            self._renumber_caption(prev, "Таблица", self.table_no)
        else:
            p = self.doc.add_paragraph()
            p.alignment = self._caption_align()
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.keep_with_next = True
            r = p.add_run(f"Таблица {self.table_no}")
            set_run_font(r, name=self.font_body, size=SIZE_SMALL)
            table._tbl.addprevious(p._p)

    def _caption_align(self):
        return {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }[self.table_caption_align]

    def _renumber_caption(self, p, kind: str, num: int):
        body = CAPTION_RE.sub("", p.text.strip()).strip(" –—-")
        new = f"{kind} {num}" + (f" – {body}" if body else "")
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        for hl in p._p.findall(qn("w:hyperlink")):
            p._p.remove(hl)
        # подпись таблицы выравнивается по objects.table_caption_align (по умолчанию справа)
        p.alignment = (self._caption_align() if kind == "Таблица"
                       else WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.keep_with_next = True
        if has_link(new):
            add_inline(p, new, size=SIZE_SMALL, latex=False, inline=self.inline)
        else:
            r = p.add_run(new)
            set_run_font(r, name=self.font_body, size=SIZE_SMALL)

    def render_image(self, b, base_dir: Path):
        src = Path(b["src"])
        if not src.is_absolute():
            src = (base_dir / src).resolve()
        if not src.exists():
            self.para(f"[нет файла: {b['src']}]", italic=True)
            return
        width_cm = 16.0
        w = b["attrs"].get("width")
        if w:
            mm = re.match(r"([\d.]+)\s*(cm|мм|mm)?", w)
            if mm:
                width_cm = float(mm.group(1))
                if mm.group(2) in ("мм", "mm"):
                    width_cm /= 10
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.keep_with_next = True
        try:
            from PIL import Image
            with Image.open(src) as im:
                iw, ih = im.size
            max_h = 17.5
            if width_cm * ih / iw > max_h:
                width_cm = max_h * iw / ih
        except Exception:
            pass
        p.add_run().add_picture(str(src), width=Cm(width_cm))
        if b["alt"] and self.meta.get("figure_captions", True):
            self.figure_no += 1
            alt = LABEL_RE.sub("", b["alt"]).strip()
            alt = CAPTION_RE.sub("", alt).strip() or alt
            cap = self.doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.paragraph_format.first_line_indent = Cm(0)
            cap.paragraph_format.line_spacing = 1.0
            cap.paragraph_format.space_after = Pt(0)
            prefix = f"Рисунок {self.figure_no} – "
            if has_link(alt):
                r = cap.add_run(prefix)
                set_run_font(r, name=self.font_body, size=SIZE_SMALL)
                add_inline(cap, alt, size=SIZE_SMALL, latex=False, inline=self.inline)
            else:
                r = cap.add_run(prefix + alt)
                set_run_font(r, name=self.font_body, size=SIZE_SMALL)

    def render_formula(self, text):
        text = LABEL_RE.sub("", text).strip()
        num = None
        mt = re.search(r"\\tag\{([^}]+)\}", text)
        if mt:
            num = mt.group(1)
            text = text.replace(mt.group(0), "").strip()
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.line_spacing = 1.5
        pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER)
        pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t")
        add_formula_inline(p, text, self.size_body, self.meta.get("latex", True) and self._omml)
        if self.meta.get("formula_numbers", True):
            if num:
                if num.isdigit():
                    self.formula_no = max(self.formula_no, int(num))
            else:
                self.formula_no += 1
                num = str(self.formula_no)
            r = p.add_run("\t(" + num + ")")
            set_run_font(r, size=self.size_body)

    def omml_note(self) -> str:
        return "" if self._omml else self._omml_err


def apply_object_spacing(doc, space_pt: float = OBJECT_SPACE_PT):
    """Воздух после рисунка (с подписью) и таблицы — через space_before следующего абзаца.

    Так отступ не дублируется с space_after подписи и не отрывает подпись от
    объекта: сами подпись/рисунок помечены keep_with_next.
    """
    from docx.text.paragraph import Paragraph

    body = doc.element.body
    children = list(body)
    for i, child in enumerate(children):
        end = None
        if child.tag == qn("w:tbl"):
            end = i
        elif child.tag == qn("w:p") and child.findall(".//" + qn("w:drawing")):
            end = i
            nxt = children[i + 1] if i + 1 < len(children) else None
            if nxt is not None and nxt.tag == qn("w:p"):
                text = "".join(t.text or "" for t in nxt.findall(".//" + qn("w:t")))
                if re.match(r"^Рисунок\s+\d+", text.strip()):
                    end = i + 1
        if end is None:
            continue
        after = children[end + 1] if end + 1 < len(children) else None
        if after is None or after.tag != qn("w:p"):
            continue
        p = Paragraph(after, doc)
        if p.style.name.startswith("Heading"):
            continue  # у заголовка свой space_before из стиля
        current = p.paragraph_format.space_before
        if current is None or current < Pt(space_pt):
            p.paragraph_format.space_before = Pt(space_pt)


# ---------------------------------------------------------------- шаблон титула
EMPTY_LABEL_RE = re.compile(
    r"^(?:Выполнил:?(?:\s*студент\s+группы)?|Проверил:?|Вариант|"
    r"Тема:?\s*«?»?|по\s+дисциплине\s*«?»?)\s*$",
    re.IGNORECASE,
)


def _replace_in_paragraph(p, mapping: dict) -> bool:
    full = p.text
    had = False
    for k, v in mapping.items():
        token = "{{" + k + "}}"
        if token in full:
            had = True
    if not had:
        return False
    for run in p.runs:
        for k, v in mapping.items():
            token = "{{" + k + "}}"
            if token in run.text:
                run.text = run.text.replace(token, str(v))
    p_text = p.text
    for k, v in mapping.items():
        token = "{{" + k + "}}"
        if token in p_text:
            # плейсхолдер разорван между run'ами — пересобираем абзац
            p_text = p_text.replace(token, str(v))
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            r = p.add_run(p_text)
            set_run_font(r)
    return had


def open_template(path: Path, mapping: dict):
    """Открывает docx-шаблон, подставляет плейсхолдеры и обрезает тело после титула."""
    doc = Document(str(path))
    for p in list(doc.paragraphs):
        had = _replace_in_paragraph(p, mapping)
        if had:
            text = p.text.strip()
            if not text or EMPTY_LABEL_RE.match(text) or text.endswith("группы"):
                p._p.getparent().remove(p._p)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _replace_in_paragraph(p, mapping)
                    no_autohyphens(p._p)
    for p in doc.paragraphs:
        no_autohyphens(p._p)

    body = doc.element.body
    children = list(body)
    cut = None
    for i, child in enumerate(children):
        if child.tag == qn("w:p") and child.findall(".//" + qn("w:br")):
            brs = child.findall(".//" + qn("w:br"))
            if any(b.get(qn("w:type")) == "page" for b in brs):
                cut = i
                break
    if cut is None:
        # ищем маркер конца титула
        for i, child in enumerate(children):
            if child.tag == qn("w:p"):
                text = "".join(t.text or "" for t in child.findall(".//" + qn("w:t")))
                if text.strip().upper() in ("СОДЕРЖАНИЕ", "СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ"):
                    cut = i - 1
                    break
    if cut is not None:
        for child in children[cut + 1:]:
            if child.tag != qn("w:sectPr"):
                body.remove(child)
        # сам абзац с разрывом больше не нужен: тело начнётся с новой страницы
        if cut < len(children) and children[cut].tag == qn("w:p"):
            body.remove(children[cut])
    return doc


# ---------------------------------------------------------------- word/pdf
def word_export(docx_path: Path, pdf_path: Path | None = None, timeout: int = 180,
                table_continuation: bool = True, table_caption_align: str = "right",
                embed_fonts: bool = True):
    """Обновляет поля (TOC), режет длинные таблицы и экспортирует PDF через Word.

    Зависший Word убивается по таймауту, сборка docx при этом остаётся целой.
    """
    import subprocess

    docx_path = Path(docx_path).resolve()
    pdf_path = Path(pdf_path).resolve() if pdf_path else None
    cmd = [sys.executable, "-X", "utf8", "-m", "md2gost.wordexport",
           str(docx_path), str(pdf_path or ""), "1" if table_continuation else "0",
           table_caption_align, "1" if embed_fonts else "0"]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout,
                           creationflags=0x08000000 if sys.platform == "win32" else 0)
    except subprocess.TimeoutExpired:
        if sys.platform == "win32":
            subprocess.run(["taskkill", "/F", "/IM", "WINWORD.EXE"], capture_output=True)
        raise TimeoutError(f"Word не ответил за {timeout} с (процесс убит)")
    if p.returncode != 0:
        err = (p.stderr or b"").decode("utf-8", "replace").strip()[-500:]
        raise RuntimeError(f"Word COM: {err or 'код ' + str(p.returncode)}")
    if pdf_path and not pdf_path.exists():
        raise RuntimeError("Word не создал PDF")
    if pdf_path and pdf_path.stat().st_mtime < docx_path.stat().st_mtime - 1:
        raise RuntimeError("PDF старше docx — вероятно, остался от прошлой сборки")


# ---------------------------------------------------------------- verify
def _iter_body(doc):
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def _is_code_paragraph(p) -> bool:
    """Абзац кода/моноширинного текста: пустые строки в нём — не «пустые абзацы»."""
    if "code" in p.style.name.lower():
        return True
    for run in p.runs:
        rf = run._element.find(qn("w:rPr") + "/" + qn("w:rFonts"))
        if rf is None:
            continue
        name = (rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi")) or "").lower()
        if any(k in name for k in ("courier", "consolas", "mono")):
            return True
    return False


def md_reference_issues(md_path: Path) -> list[str]:
    """Проверки исходника .md: ссылки @fig: и существование !include.

    Вызывается из verify, если рядом с docx лежит .md.
    """
    md_path = Path(md_path)
    issues: list[str] = []
    try:
        fm, body = parse_front_matter(_read_text(md_path))
    except SystemExit as e:
        return [str(e)]

    # !include — файл должен существовать до разбора блоков
    for line in body.splitlines():
        m = INCLUDE_RE.match(line.strip())
        if not m:
            continue
        name = m.group("path").strip()
        if len(name) >= 2 and name[0] == name[-1] and name[0] in "\"'":
            name = name[1:-1]
        src = Path(name)
        if not src.is_absolute():
            src = md_path.parent / src
        if not src.is_file():
            issues.append(f"!include: файл не найден: {name}")

    try:
        blocks = parse_blocks(body.splitlines(), md_path.parent)
    except SystemExit as e:
        return issues + [str(e)]

    image_labels: set[str] = set()
    for b in blocks:
        if b["type"] != "image":
            continue
        raw = b.get("attrs", {}).get("#", "") + " " + b.get("alt", "")
        m = re.search(r"#fig:([A-Za-z0-9](?:[A-Za-z0-9_.-]*[A-Za-z0-9])?)", raw)
        if m:
            image_labels.add(m.group(1))
        else:
            issues.append(f"рисунок без метки #fig: — на него нельзя сослаться через @fig: ({b.get('src', '')})")

    refs: set[str] = set()

    def scan(text: str) -> None:
        refs.update(key for kind, key in REF_RE.findall(text) if kind == "fig")

    for b in blocks:
        if b["type"] in ("para", "heading", "quote", "formula"):
            scan(b.get("text", ""))
        elif b["type"] == "list":
            for item in b.get("items", []):
                scan(item)
        elif b["type"] == "table":
            for cell in b.get("header", []):
                scan(cell)
            for row in b.get("rows", []):
                for cell in row:
                    scan(cell)

    for key in sorted(image_labels - refs):
        issues.append(f"на рисунок @fig:{key} нет ссылки @fig:{key} в тексте")
    for key in sorted(refs - image_labels):
        issues.append(f"нет рисунка с меткой #fig:{key} (есть ссылка @fig:{key})")
    return issues


def _styles_for_docx(docx_path: Path) -> dict:
    """Стили из соседнего .md, иначе дефолтные (профиль gost)."""
    md = Path(docx_path).with_suffix(".md")
    if md.exists():
        try:
            fm, _ = parse_front_matter(_read_text(md))
            return load_styles(md.parent, fm.get("styles"))
        except SystemExit:
            pass
    return DEFAULT_STYLES


def verify(docx_path: Path, pdf_path: Path | None = None, strict: bool = False,
           vkr: bool = False, styles: dict | None = None) -> list[str]:
    issues: list[str] = []
    docx_path = Path(docx_path)
    styles = styles or _styles_for_docx(docx_path)
    body_font = styles["fonts"]["body"]["name"]
    body_size = styles["fonts"]["body"]["size"]
    doc = Document(str(docx_path))
    sec = doc.sections[0]

    def cm(v):
        return round(v.cm, 2)

    if (cm(sec.page_width), cm(sec.page_height)) != (21.0, 29.7):
        issues.append(f"формат страницы {cm(sec.page_width)}×{cm(sec.page_height)} см, нужен A4 21×29,7")
    margins = (cm(sec.left_margin), cm(sec.right_margin), cm(sec.top_margin), cm(sec.bottom_margin))
    if margins != (3.0, 1.5, 2.0, 2.0):
        issues.append(f"поля {margins} см, нужно (3, 1.5, 2, 2)")
    normal = doc.styles["Normal"]
    if normal.font.name != body_font:
        issues.append(f"шрифт Normal = {normal.font.name}, нужен {body_font}")
    if normal.font.size and normal.font.size.pt != body_size:
        issues.append(f"кегль Normal = {normal.font.size.pt}, нужен {body_size}")
    if normal.paragraph_format.line_spacing not in (1.5, None):
        issues.append(f"интервал Normal = {normal.paragraph_format.line_spacing}, нужен 1.5")

    for p in doc.paragraphs:
        if (not vkr and p.style.name.startswith("Heading")
                and re.match(r"^\d+(?:\.\d+)*\.?\s", p.text)):
            issues.append(f"заголовок с номером: «{p.text[:60]}»")
        if (p.style.name.startswith("Heading") and len(p.text) > 4 and p.text.isupper()
                and p.text.strip() not in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")):
            issues.append(f"заголовок капсом: «{p.text[:60]}»")

    if vkr:
        structural = {"СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ", "ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ",
                      "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ЛИТЕРАТУРЫ",
                      "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ", "ПРИЛОЖЕНИЯ"}
        for p in doc.paragraphs:
            if not p.style.name.startswith("Heading"):
                continue
            t = p.text.strip()
            if t.upper() in structural:
                continue
            if not re.match(r"^\d+(?:\.\d+)*\.?\s+\S", t):
                issues.append(f"ВКР: заголовок без номера: «{t[:60]}»")

    # подпись таблицы должна быть НАД таблицей
    from docx.table import Table
    body = list(_iter_body(doc))
    for i, item in enumerate(body):
        if not isinstance(item, Table):
            continue
        nxt = body[i + 1] if i + 1 < len(body) else None
        if nxt is not None and not isinstance(nxt, Table) and re.match(r"^Таблица\s+\d+", nxt.text.strip()):
            issues.append(f"подпись «{nxt.text[:40]}» стоит под таблицей, должна быть над ней")

    # номер страницы в колонтитуле
    footer_xml = doc.sections[0].footer.paragraphs[0]._p.xml if doc.sections[0].footer.paragraphs else ""
    if "PAGE" not in footer_xml:
        issues.append("в нижнем колонтитуле нет поля PAGE (номер страницы)")
    first_heading = next((i for i, p in enumerate(doc.paragraphs)
                          if p.style.name.startswith("Heading")), 0)

    def harmless_empty(i, p) -> bool:
        if p._p.findall(".//" + qn("w:fldChar")) or p._p.findall(".//" + qn("w:br")):
            return True
        nxt = p._p.getnext()
        if nxt is None or nxt.tag == qn("w:sectPr"):
            return True  # Word требует абзац в конце документа
        prev_style = doc.paragraphs[i - 1].style.name.lower() if i > 0 else ""
        return prev_style.startswith("toc") or prev_style.startswith("содержание")

    empties = [i for i, p in enumerate(doc.paragraphs)
               if i > first_heading and not p.text.strip()
               and not _is_code_paragraph(p)
               and not p._p.findall(".//" + qn("w:drawing"))
               and not harmless_empty(i, p)]
    if empties:
        issues.append(f"пустые абзацы: {len(empties)} (например, #{empties[:5]})")
    for ti, table in enumerate(doc.tables, 1):
        tblPr = table._tbl.tblPr
        layout = tblPr.find(qn("w:tblLayout"))
        if layout is None or layout.get(qn("w:type")) != "fixed":
            issues.append(f"таблица {ti}: раскладка не fixed")
        widths = [round(c.width.cm, 2) for c in table.rows[0].cells if c.width]
        if widths and abs(sum(widths) - TEXT_WIDTH_CM) > 0.5:
            issues.append(f"таблица {ti}: сумма ширин {sum(widths):.2f} см, нужно ≈{TEXT_WIDTH_CM}")
    author = doc.core_properties.author
    if not author or author == "python-docx":
        issues.append(f"автор в свойствах = {author!r}, нужен ФИО (meta.author)")
    # незаполненные плейсхолдеры шаблона
    left = [p.text.strip()[:40] for p in doc.paragraphs
            if not _is_code_paragraph(p) and ("{{" in p.text or "}}" in p.text)]
    if left:
        issues.append(f"не подставлены плейсхолдеры: {left[:3]}")

    # устаревшая сборка: .md рядом новее docx
    md_sibling = docx_path.with_suffix(".md")
    try:
        if md_sibling.exists() and md_sibling.stat().st_mtime > docx_path.stat().st_mtime + 1:
            issues.append(f"docx старше {md_sibling.name} — пересоберите документ")
        elif md_sibling.exists():
            issues.extend(md_reference_issues(md_sibling))
    except OSError:
        pass

    # незамеченные маркеры отсутствующих файлов
    no_files = [p.text.strip()[:60] for p in doc.paragraphs
                if not _is_code_paragraph(p) and "[нет файла:" in p.text]
    if no_files:
        issues.append(f"в документе маркеры «[нет файла: …]»: {no_files[:3]}")

    # дубли номеров формул (OMML или текстовый фолбэк)
    eqnums = []
    for p in doc.paragraphs:
        m = re.search(r"\((\d+)\)\s*$", p.text)
        if not m:
            continue
        if p._p.findall(".//" + qn("m:oMath")) or "\t" in p.text:
            eqnums.append(int(m.group(1)))
    dups = sorted({n for n in eqnums if eqnums.count(n) > 1})
    if dups:
        issues.append(f"повторяются номера формул: {dups}")

    # ровно один sectPr и якорь колонтитула
    sect_prs = doc.element.body.findall(qn("w:sectPr"))
    all_sect = doc.element.body.findall(".//" + qn("w:sectPr"))
    if len(all_sect) != 1:
        issues.append(f"в документе {len(all_sect)} sectPr, нужен ровно один")
    if not sect_prs:
        issues.append("нет w:sectPr в body — Word откроет документ с чужими полями")

    # theme-шрифты в стилях (Calibri/Cambria в обход TNR)
    for st in doc.styles:
        try:
            rpr = st.element.find(qn("w:rPr"))
            if rpr is None:
                continue
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                continue
            themes = [a for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")
                      if rf.get(qn(a)) is not None]
            if themes:
                issues.append(f"стиль «{st.name}» использует theme-шрифт ({', '.join(themes)})")
        except Exception:
            continue

    # подписи таблиц/рисунков и ссылки на них в тексте (без самих подписей)
    body_paras = [p.text for p in doc.paragraphs
                  if not re.match(r"^(Таблица|Рисунок)\s+\d+", p.text.strip())
                  and not re.match(r"^Продолжение таблицы", p.text.strip())]
    full_text = "\n".join(body_paras).lower()
    cap_nums = sorted({int(m.group(1)) for p in doc.paragraphs
                       if not p.style.name.lower().startswith(("toc", "содержание"))
                       for m in [re.match(r"^Таблица\s+(\d+)(?:\s*[–—-]|\s*$)", p.text.strip())] if m})
    for n in cap_nums:
        if not re.search(rf"таблиц[а-я]*\s*{n}\b", full_text):
            issues.append(f"нет ссылки «таблица {n}» в тексте (объект есть, ссылки нет)")
    fig_nums = [int(m.group(1)) for p in doc.paragraphs
                for m in [re.match(r"^Рисунок\s+(\d+)\s+[–—−-]", p.text.strip())] if m]
    for n in fig_nums:
        if not re.search(rf"рисун[а-я]*\s*{n}\b", full_text):
            issues.append(f"нет ссылки «рисунок {n}» в тексте")

    # нумерация списка источников не слипается («10.Опубликовано»)
    in_sources = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if re.match(r"^Список использованных источников$", t, re.I):
            in_sources = True
            continue
        if in_sources:
            if p.style.name.startswith("Heading"):
                break
            if re.match(r"^\d+\.[^\s\d]", t):
                issues.append(f"слипшаяся нумерация источника: «{t[:40]}»")

    # PDF: шрифты (Calibri/Cambria = theme-подмена) и пустые страницы
    if pdf_path and Path(pdf_path).exists():
        try:
            import fitz
            pdf = fitz.open(str(pdf_path))
            has_formula = bool(doc.element.body.findall(".//" + qn("m:oMath")))
            bad_fonts = set()
            for page in pdf:
                for f in page.get_fonts():
                    name = (f[3] or "").lower()
                    if "calibri" in name:
                        bad_fonts.add(f[3])
                    if "cambria" in name and "math" not in name and not has_formula:
                        bad_fonts.add(f[3])
            if bad_fonts:
                issues.append(f"PDF использует не ГОСТ-шрифты: {sorted(bad_fonts)}")
            for i, page in enumerate(pdf):
                if not page.get_text().strip() and not page.get_images():
                    issues.append(f"PDF: страница {i + 1} пустая")

            # разрывы таблиц между страницами
            pages_norm = [" ".join(p.get_text().split()).lower() for p in pdf]

            def page_of(text: str):
                t = " ".join(text.split()).lower()
                if len(t) < 6:
                    return None
                for idx, ptext in enumerate(pages_norm):
                    if t in ptext:
                        return idx
                return None

            for ti, table in enumerate(doc.tables, 1):
                row_pages = set()
                first_row_page = None
                for ri, row in enumerate(table.rows):
                    txt = " ".join(c.text for c in row.cells)
                    pg = page_of(txt)
                    if pg is None:
                        continue
                    row_pages.add(pg)
                    if ri == 0:
                        first_row_page = pg
                if len(row_pages) > 1:
                    issues.append(f"таблица {ti} разорвана между страницами "
                                  f"{sorted(p + 1 for p in row_pages)}")
                cap = next((p.text for p in doc.paragraphs
                            if not p.style.name.lower().startswith(("toc", "содержание"))
                            and re.match(rf"^Таблица\s+{ti}\s*[–—-]", p.text.strip())), None)
                if cap:
                    cap_page = page_of(cap)
                    if (cap_page is not None and first_row_page is not None
                            and cap_page != first_row_page):
                        issues.append(f"подпись таблицы {ti} на стр. {cap_page + 1}, "
                                      f"таблица начинается на стр. {first_row_page + 1}")

            print(f"PDF: {pdf.page_count} страниц")
        except ImportError:
            pass

    import hashlib
    from datetime import datetime as _dt
    docx_path = Path(docx_path)
    h = hashlib.sha256(docx_path.read_bytes()).hexdigest()[:16]
    try:
        print(f"docx: {docx_path.stat().st_size} bytes, "
              f"{_dt.fromtimestamp(docx_path.stat().st_mtime):%Y-%m-%d %H:%M}, sha256:{h}")
    except UnicodeEncodeError:
        print(f"docx: {docx_path.stat().st_size} bytes, sha256:{h}")
    return issues


# ---------------------------------------------------------------- build
def _title_needed(meta: dict) -> bool:
    if meta.get("title_page") is not None:
        return bool(meta["title_page"])
    return bool(meta.get("work_type") or meta.get("topic") or meta.get("title"))


def build(md_path, out_path=None, pdf: bool = False, overrides: dict | None = None):
    md_path = Path(md_path).resolve()
    out_path = Path(out_path).resolve() if out_path else md_path.with_suffix(".docx")
    raw = _read_text(md_path)
    fm, body = parse_front_matter(raw)

    meta = load_config(md_path.parent)
    meta.update(fm)
    if overrides:
        meta.update(overrides)
    styles = load_styles(md_path.parent, fm.get("styles"))

    blocks = parse_blocks(body.splitlines(), md_path.parent)
    labels, lerrors = collect_labels(blocks, meta)
    for e in lerrors:
        print(f"! {e}", file=sys.stderr)
    missing = apply_refs(blocks, labels)
    for key in sorted(missing):
        print(f"! не найдена метка @{key}", file=sys.stderr)
    if meta.get("toc") and not any(b["type"] == "toc" for b in blocks):
        blocks.insert(0, {"type": "toc"})

    base_doc = None
    tmpl = meta.get("title_template")
    if tmpl:
        if str(tmpl).lower() in ("builtin", "example"):
            tp = BUILTIN_TEMPLATE
        else:
            tp = Path(tmpl)
            if not tp.is_absolute():
                cand = (md_path.parent / tp)
                tp = cand if cand.exists() else tp.resolve()
        if tp.exists():
            base_doc = open_template(tp, meta)
        else:
            print(f"! шаблон титула не найден: {tp}", file=sys.stderr)

    gb = GostBuilder(meta, base_doc, styles)
    if base_doc is None and _title_needed(meta):
        if not (meta.get("topic") or meta.get("title")):
            print("! тема не задана (topic) — титул будет с пустой темой", file=sys.stderr)
        gb.title_page()
    elif base_doc is not None:
        gb._pending_break = True
    gb.render(blocks, md_path.parent)
    apply_object_spacing(gb.doc, styles["objects"].get("space_after", OBJECT_SPACE_PT))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    gb.doc.save(str(out_path))
    note = gb.omml_note()
    if note:
        print(f"! формулы как текст: {note}", file=sys.stderr)

    pdf_path = None
    if pdf:
        pdf_path = out_path.with_suffix(".pdf")
        try:
            word_export(out_path, pdf_path,
                        table_continuation=(styles["export"].get("table_continuation", True)
                                            and meta.get("table_continuation", True)),
                        table_caption_align=styles["objects"].get("table_caption_align", "right"),
                        embed_fonts=styles["export"].get("embed_fonts", True))
        except Exception as e:  # noqa: BLE001
            where = "Windows + Microsoft Word" if sys.platform == "win32" else "Windows (на этой ОС PDF не собирается)"
            print(f"! PDF не собран ({e}). Нужен {where}. docx готов — поля обнови в Word вручную.",
                  file=sys.stderr)
            pdf_path = None
    return out_path, pdf_path


def make_template(out_path, meta: dict | None = None) -> Path:
    """Создаёт docx-титул с плейсхолдерами {{key}} для последующего редактирования."""
    out_path = Path(out_path)
    vals = {k: "{{" + k + "}}" for k in
            ("work_type", "discipline", "topic", "variant", "group", "student",
             "teacher", "faculty", "department", "direction", "city", "year")}
    base = dict(DEFAULT_META)
    if meta:
        base.update(meta)
    base.update({k: v for k, v in vals.items()})
    base.setdefault("university_lines", DEFAULT_META["university_lines"])
    gb = GostBuilder(base)
    gb.title_page()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    gb.doc.save(str(out_path))
    return out_path


SKELETONS = {
    "lab-shvarc": [
        ("Цель работы", "Кратко: 2–4 предложения, что делаем и зачем."),
        ("Задание", "Данные варианта таблицей.\n\nТаблица 1 – Данные варианта\n\n| Параметр | Значение |\n|---|---|\n|  |  |"),
        ("Математическая модель", "Переменные, целевая функция, ограничения.\n\n$$F = ... \\tag{1}$$"),
        ("Решение в MS Excel", "Один лист книги, рисунок с решением, результат.\n\n![Решение в Excel](img/solution.png){width=16cm}"),
        ("Ответы на контрольные вопросы", "По пунктам методички, если они есть."),
    ],
    "lab": [
        ("Цель работы", "2–4 предложения."),
        ("Задание", "Что дано и что найти."),
        ("Ход работы", "По пунктам задания; таблицы и рисунки со ссылками в тексте."),
        ("Вывод", "Что получилось и какой вывод."),
    ],
    "practice": [
        ("Введение", "Ситуация, проблема, цель."),
        ("Основная часть", "Разделы по вопросам задания."),
        ("Заключение", "Выводы."),
        ("Список использованных источников", "По ГОСТ Р 7.0.100-2018, ссылки [1] в тексте."),
    ],
    "case": [
        ("Введение", "Ситуация, проблема, цель."),
        ("Анализ", "Разделы по вопросам кейса."),
        ("Рекомендации", "Что делать и почему."),
        ("Заключение", "Выводы."),
        ("Список использованных источников", "По ГОСТ Р 7.0.100-2018."),
    ],
    "report": [
        ("Постановка задачи", ""),
        ("Стенд и окружение", ""),
        ("Ход работ", ""),
        ("Тестирование", ""),
        ("Выводы", ""),
    ],
    "vkr-chapter": [
        ("Обзор", ""),
        ("Методика", ""),
        ("Результаты", ""),
        ("Выводы по главе", ""),
    ],
    "blank": [],
}


def make_skeleton(out_path, kind: str = "lab", meta: dict | None = None) -> Path:
    out_path = Path(out_path)
    m = load_config(out_path.parent if out_path.parent.exists() else Path.cwd())
    work_types = {
        "lab": "ОТЧЁТ ПО ЛАБОРАТОРНОЙ РАБОТЕ",
        "lab-shvarc": "ОТЧЁТ ПО ЛАБОРАТОРНОЙ РАБОТЕ",
        "practice": "ОТЧЁТ ПО ПРАКТИКЕ",
        "case": "ОТЧЁТ ПО КЕЙСУ",
        "report": "ОТЧЁТ",
        "vkr-chapter": "ГЛАВА ВКР",
        "blank": "",
    }
    m.update({
        "work_type": work_types.get(kind, "ОТЧЁТ"),
        "discipline": m.get("discipline") or "…",
        "topic": m.get("topic") or "…",
        "variant": "",
        "year": date.today().year,
        "toc": kind in ("practice", "case", "vkr-chapter"),
    })
    if meta:
        m.update(meta)
    lines = ["---"]
    for k, v in m.items():
        if v in ("", None) or callable(v):
            continue
        if isinstance(v, list):
            lines.append(f"{k}:")
            for item in v:
                lines.append(f"  - {json.dumps(item, ensure_ascii=False)}")
        else:
            lines.append(f"{k}: {json.dumps(v, ensure_ascii=False)}")
    lines.append("---")
    lines.append("")
    if m.get("toc"):
        lines += ["<!-- toc -->", ""]
    for title, hint in SKELETONS.get(kind, []):
        lines += [f"# {title}", "", hint, ""]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(lines), encoding="utf-8")
    return out_path
