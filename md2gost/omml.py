"""LaTeX → OMML (нативная формула Word) через MathML и MML2OMML.XSL из Office."""
from __future__ import annotations

import os
from pathlib import Path

from lxml import etree

_XSL_CANDIDATES = [
    Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft Office/root/Office16/MML2OMML.XSL",
    Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft Office/root/Office16/MML2OMML.XSL",
    Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft Office/root/Office15/MML2OMML.XSL",
]

_xsl = None
_unavailable = None


def _stylesheet():
    global _xsl, _unavailable
    if _xsl is not None:
        return _xsl
    if _unavailable:
        return None
    for p in _XSL_CANDIDATES:
        if p.exists():
            _xsl = etree.XSLT(etree.parse(str(p)))
            return _xsl
    _unavailable = "не найден MML2OMML.XSL (нужен установленный Microsoft Office)"
    return None


def latex_to_omml(latex: str):
    """Возвращает lxml-элемент <m:oMath> или None, если конвертация недоступна."""
    try:
        from latex2mathml.converter import convert
    except ImportError:
        return None
    xsl = _stylesheet()
    if xsl is None:
        return None
    try:
        mathml = convert(latex)
    except Exception:
        return None
    try:
        tree = etree.fromstring(mathml.encode("utf-8"))
        result = xsl(tree)
        root = result.getroot()
        if root is None:
            return None
        return root
    except Exception:
        return None


def omml_available() -> tuple[bool, str]:
    try:
        import latex2mathml  # noqa: F401
    except ImportError:
        return False, "не установлен пакет latex2mathml (pip install latex2mathml)"
    if _stylesheet() is None:
        return False, _unavailable or "не найден MML2OMML.XSL"
    return True, ""
