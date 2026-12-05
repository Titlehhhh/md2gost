# Changelog

## 0.2.0 — 2026-12-05

- Кросс-ссылки `@fig:`, `@tbl:`, `@eq:` с автонумерацией.
- `md2gost lint` — проверки `.md` до сборки (битые ссылки, пустые разделы,
  отсутствующие картинки, таблицы без подписи).
- `ruff` + `pre-commit`, CI-джоба линта, `llms.txt`, шаблон issue, `SECURITY.md`.

## 0.1.0 — 2026-12-05

Первый публичный релиз.

- `md2gost build` — Markdown → docx по ГОСТ 7.32-2017, самопроверка.
- Титульный лист из docx-шаблона с `{{плейсхолдерами}}`, команда `template`.
- Заготовки `.md`: `new --type lab|lab-shvarc|practice|case|report|vkr-chapter`.
- Формулы LaTeX → OMML (нужен Microsoft Office).
- PDF и обновление TOC через Word COM (Windows).
- `verify`: поля, шрифты, theme-атрибуты, таблицы, подписи, ссылки, библиография,
  режим `--vkr`.
- Скилл для ИИ-агентов в `skills/md2gost/`.
