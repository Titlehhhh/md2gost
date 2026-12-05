"""CLI: md2gost build|verify|template|info."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import core


def _pairs(items: list[str]) -> dict:
    def coerce(v: str):
        low = v.lower()
        if low in ("true", "yes", "on"):
            return True
        if low in ("false", "no", "off"):
            return False
        if v.isdigit():
            return int(v)
        return v

    out = {}
    for it in items or []:
        if "=" not in it:
            raise SystemExit(f"--set ожидает key=value, получено: {it!r}")
        k, v = it.split("=", 1)
        out[k.strip()] = coerce(v.strip())
    return out


def main(argv: list[str] | None = None) -> int:
    # Кириллица в консолях Windows (cp1252/cp866) не должна ронять CLI.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass

    ap = argparse.ArgumentParser(prog="md2gost", description="Markdown -> docx по ГОСТ 7.32-2017")
    import md2gost as _pkg
    ap.add_argument("--version", action="version", version=f"md2gost {_pkg.__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    b = sub.add_parser("build", help="собрать docx (и PDF)")
    b.add_argument("md")
    b.add_argument("-o", "--out")
    b.add_argument("--pdf", action="store_true", help="обновить поля и собрать PDF через Word")
    b.add_argument("--toc", dest="toc", action="store_true", default=None, help="вставить содержание")
    b.add_argument("--no-toc", dest="toc", action="store_false")
    b.add_argument("--numbered-headings", action="store_true", help="оставить номера в заголовках (ВКР)")
    b.add_argument("--vkr", action="store_true", help="проверять по правилам ВКР (нумерованные заголовки)")
    b.add_argument("--title-template", help="docx-шаблон титульного листа с {{плейсхолдерами}}")
    b.add_argument("--no-title", action="store_true", help="не генерировать титульный лист")
    b.add_argument("--set", action="append", metavar="key=value", help="переопределить метаданные")
    b.add_argument("--quiet", action="store_true")

    v = sub.add_parser("verify", help="проверить готовый docx")
    v.add_argument("docx")
    v.add_argument("--pdf")
    v.add_argument("--strict", action="store_true", help="ненулевой код при любом замечании")
    v.add_argument("--json", action="store_true", help="вывести замечания как JSON")
    v.add_argument("--vkr", action="store_true", help="правила ВКР: заголовки нумеруются")

    t = sub.add_parser("template", help="создать docx-титул с плейсхолдерами")
    t.add_argument("out")
    t.add_argument("--set", action="append", metavar="key=value")

    n = sub.add_parser("new", help="создать заготовку .md под тип работы")
    n.add_argument("out")
    n.add_argument("--type", default="lab", choices=sorted(core.SKELETONS))
    n.add_argument("--set", action="append", metavar="key=value")

    ln = sub.add_parser("lint", help="проверить .md до сборки")
    ln.add_argument("md")
    ln.add_argument("--json", action="store_true")

    sub.add_parser("info", help="что установлено и какие дефолты")

    args = ap.parse_args(argv)

    if args.cmd == "build":
        md = Path(args.md)
        if not md.exists():
            print(f"Файл не найден: {md}", file=sys.stderr)
            return 2
        overrides = _pairs(args.set)
        if args.toc is not None:
            overrides["toc"] = args.toc
        if args.numbered_headings:
            overrides["heading_numbers"] = "keep"
        if args.title_template:
            overrides["title_template"] = args.title_template
        if args.no_title:
            overrides["title_page"] = False
        docx_path, pdf_path = core.build(args.md, args.out, args.pdf, overrides)
        if not args.quiet:
            print(f"docx: {docx_path}")
            if pdf_path:
                print(f"pdf:  {pdf_path}")
        issues = core.verify(docx_path, pdf_path, vkr=getattr(args, "vkr", False))
        if issues:
            print("Проверка нашла замечания:")
            for i in issues:
                print("  -", i)
        else:
            if not args.quiet:
                print("Проверка пройдена.")
        if args.pdf and not pdf_path:
            print("PDF не собран: нужен Windows + Microsoft Word.", file=sys.stderr)
            return 1
        return 0

    if args.cmd == "verify":
        issues = core.verify(Path(args.docx), Path(args.pdf) if args.pdf else None, vkr=args.vkr)
        if args.json:
            print(json.dumps({"ok": not issues, "issues": issues}, ensure_ascii=False, indent=2))
            return 1 if (issues and args.strict) else 0
        if issues:
            print("Замечания:")
            for i in issues:
                print("  -", i)
            return 1 if args.strict else 0
        print("Проверка пройдена.")
        return 0

    if args.cmd == "template":
        path = core.make_template(args.out, _pairs(args.set))
        print(f"шаблон: {path}")
        print("Открой в Word, поправь текст под свой вуз, сохрани. Плейсхолдеры {{...}} не удаляй.")
        return 0

    if args.cmd == "new":
        path = core.make_skeleton(args.out, args.type, _pairs(args.set))
        print(f"заготовка: {path}")
        print("Заполни front matter и разделы, затем: md2gost build " + str(path))
        return 0

    if args.cmd == "lint":
        issues = core.lint(args.md)
        if args.json:
            print(json.dumps({"ok": not issues, "issues": issues}, ensure_ascii=False, indent=2))
        else:
            for i in issues:
                print("  -", i)
            print("Линт пройден." if not issues else f"Замечаний: {len(issues)}")
        return 1 if issues else 0

    if args.cmd == "info":
        import platform
        import sys as _sys
        ok, err = core.omml_available()
        word_ok = False
        if _sys.platform == "win32":
            try:
                import win32com.client  # noqa: F401
                word_ok = True
            except ImportError:
                word_ok = False
        info = {
            "version": __import__("md2gost").__version__,
            "platform": platform.system(),
            "python": platform.python_version(),
            "pdf_via_word": word_ok,
            "latex_to_omml": ok,
            "latex_note": err,
            "builtin_title_template": str(core.BUILTIN_TEMPLATE)
            if core.BUILTIN_TEMPLATE.exists() else "",
            "defaults": core.DEFAULT_META,
        }
        print(json.dumps(info, ensure_ascii=False, indent=2, default=str))
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main())
