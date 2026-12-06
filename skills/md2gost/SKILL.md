---
name: md2gost
description: 'Сборка docx и PDF по ГОСТ 7.32-2017 из Markdown одной командой. Использовать, когда нужно сделать или пересобрать учебный документ: лабораторную, практику, кейс, реферат, отчёт, ВКР. Триггеры: «собери docx», «сделай по ГОСТу», «md в word», «оформи отчёт», «собери pdf», «пересобери документ».'
---

# md2gost

Markdown → docx/PDF по ГОСТ 7.32-2017. Текст работы пишется в `.md`,
документ собирается командой, а не руками через python-docx.

## Порядок работы

1. Создай заготовку: `md2gost new report.md --type lab` (или `practice`,
   `case`, `report`, `vkr-chapter`).
2. Заполни YAML front matter: `work_type`, `discipline`, `topic`, `variant`,
   при необходимости `toc: true`.
3. Собери: `md2gost build report.md --pdf`.
4. Разбери вывод самопроверки и правь `.md`, а не docx.

## Команды

```
md2gost build report.md --pdf
md2gost build report.md --numbered-headings   # ВКР
md2gost verify report.docx --json --vkr
md2gost template title.docx                   # шаблон титула с {{...}}
md2gost new report.md --type lab|practice|case|report|vkr-chapter|lab-shvarc
md2gost info
```

## Что уже сделано за тебя

- A4, поля 30/15/20/20, Times New Roman 14, интервал 1,5, отступ 1,25 см.
- Профили шрифтов `gost` / `jetbrains` / `consolas`, шрифты встраиваются в docx.
- Заголовки без номеров (ВКР — флаг), H1 по центру.
- Таблицы 12 пт, ширины по содержимому, подпись «Таблица N – …» сверху, справа.
- Рисунки по центру, подпись снизу, высота ≤ 17,5 см.
- Формулы LaTeX в нативные формулы Word (нужен Office).
- Гиперссылки: `[текст](https://…)` и голые `https://…` — настоящие ссылки в
  docx и кликабельные в PDF (в коде и `!include` не трогаются).
- Титул, содержание (поле TOC), нумерация страниц, PDF.

## Оформление и профили

Шрифты, кегли и отступы — в конфиге, не в коде. Приоритет: встроенные значения
< `profile` < `gost.yaml` рядом с `.md` (иначе `~/.config/md2gost/gost.yaml`)
< `styles:` во front matter.

Профили: `gost` (TNR 14, Courier New 11/13), `jetbrains` (JetBrains Mono 11/13),
`consolas` (Consolas 12/14). Пример:

```yaml
styles:
  profile: jetbrains
  fonts:
    body: {name: "Times New Roman", size: 14}
  objects:
    table_caption_align: right
  export:
    embed_fonts: true
```

Шрифты встраиваются в docx (`export.embed_fonts`, по умолчанию `true`).
Неизвестный ключ или кривой YAML — ошибка с файлом/строкой и ненулевым кодом.

## Код из файлов репозитория

Не копируй конфиги в `.md` руками — они разойдутся с репозиторием. Отдельной
строкой:

```markdown
!include rabbitmq/docker-compose.yml
!include rabbitmq/rabbitmq.conf lang=ini
```

Путь относительный к `.md`, `..` разрешён. Файл попадает в docx как обычный
блок кода (Courier New, дословно, без разметки и переносов). Язык — по
расширению (`.yml`/`.yaml` → yaml, `.py` → python, `.json` → json, `.toml` →
toml, `.ps1` → powershell, `.conf`/`.ini` → ini, иначе text), `lang=`
переопределяет. UTF-8, BOM отбрасывается, хвостовые пустые строки обрезаются.
Нет файла или это каталог — сборка падает: `!include: файл не найден: <путь>`.

## Ссылки

В обычном тексте, ячейках таблиц, заголовках и подписях рисунков работают
`[текст](https://example.com)` и голые адреса `https://example.com/a`.
В docx это `w:hyperlink` с relationship (reltype hyperlink), в PDF — рабочие
аннотации `uri`. Оформление — стиль `Hyperlink` (TNR, кегль текста, синий,
подчёркивание); хвостовая пунктуация после адреса в ссылку не попадает.
В блоках кода и `!include` адреса остаются текстом.

## Ограничения

- PDF и обновление TOC — только Windows + Microsoft Word.
- На Linux/macOS собирается docx, поля обновляются при открытии в Word.
- Формулы без Office вставляются текстом (с предупреждением).

## Чего не делать

- Не править docx после сборки: правка — в `.md`, потом пересборка.
- Не собирать при открытом docx в Word: закрой файл (на Windows —
  `Stop-Process -Name WINWORD -Force`).
- Не добавлять разделы, которых нет в методичке.
- Не считать «Проверка пройдена» приёмкой: открой PDF глазами.
