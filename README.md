# md2gost

[![CI](https://github.com/Titlehhhh/md2gost/actions/workflows/ci.yml/badge.svg)](https://github.com/Titlehhhh/md2gost/actions/workflows/ci.yml)

**Markdown → готовый docx по ГОСТ 7.32-2017 одной командой.**
Пишешь работу в `.md` — получаешь `.docx` (и PDF) с полями 30/15/20/20,
Times New Roman 14, интервалом 1,5, заголовками без цифр, таблицами,
рисунками, формулами, титульным листом и содержанием.

```bash
pip install git+https://github.com/Titlehhhh/md2gost
md2gost new report.md --type lab
md2gost build report.md --pdf
```

Для кого: студенты и все, кто сдаёт учебные документы по ГОСТ 7.32-2017
(лабораторные, практики, кейсы, рефераты, ВКР).

## Что умеет

| Возможность | Как |
|---|---|
| Страница и текст | A4, 30/15/20/20 мм, TNR 14, 1,5, отступ 1,25 см, по ширине, автоперенос; шрифты и кегли настраиваются |
| Профили оформления | `gost`, `jetbrains`, `consolas` в `styles.profile` или `gost.yaml` |
| Заголовки | H1 по центру, H2/H3 слева; номера вырезаются, для ВКР — `--numbered-headings`; интервалы и кегли из конфига |
| Таблицы | сетка, фиксированные ширины по содержимому (16,5 см), 12 пт, подпись справа, шапка повторяется, «Продолжение таблицы N» на новой странице |
| Рисунки | по центру, ≤ 17,5 см, подпись «Рисунок N – …» снизу |
| Формулы | LaTeX `$$...$$` → нативная формула Word (OMML), номер справа |
| Титул | из docx-шаблона с `{{плейсхолдерами}}` или из метаданных |
| Содержание | поле TOC, обновляется Word |
| PDF | через Word COM (Windows + Microsoft Word); гиперссылки кликабельны |
| Ссылки | `[текст](https://…)` и голые `https://…` → настоящие `w:hyperlink` с relationship, в PDF — кликабельные |
| Шрифты в docx | встраиваются (`export.embed_fonts`), документ выглядит одинаково без установленного шрифта |
| Самопроверка | `md2gost verify` — поля, шрифты, таблицы, подписи, ссылки, библиография, `@fig:` и `!include` |

## Установка

```bash
git clone https://github.com/Titlehhhh/md2gost
cd md2gost
python -m venv .venv
# Windows: .venv\Scripts\activate    Linux/macOS: source .venv/bin/activate
pip install -e ".[formulas]"          # + ".[pdf]" на Windows для PDF
```

Минимально нужен Python 3.10+. Зависимости: `python-docx`, `PyYAML`, `lxml`,
`Pillow`.

> В PyPI имя `md2gost` занято другим проектом, поэтому пакет ставится из
> GitHub (или из собранного wheel), а не через `pip install md2gost`.

Опционально:

- `.[formulas]` — `latex2mathml` для формул (плюс Microsoft Office на машине:
  берётся `MML2OMML.XSL`);
- `.[pdf]` — `pywin32` (только Windows) и `PyMuPDF` для проверки PDF.

## Быстрый старт

`report.md`:

```markdown
---
work_type: "ОТЧЁТ ПО ЛАБОРАТОРНОЙ РАБОТЕ № 1"
discipline: "Информационные технологии"
topic: "Работа с RabbitMQ"
variant: 1
toc: true
---

# Цель работы

Проверить, что документ собирается по ГОСТ.

## Задание

1. Первый пункт.
2. Второй пункт.

Таблица 1 – Параметры

| Параметр | Значение |
|---|---|
| Формат | A4 |

Схема показана на рисунке 1.

![Схема](img/scheme.png){width=12cm}

$$E = mc^2 \tag{1}$$
```

Сборка:

```bash
md2gost build report.md --pdf
```

Результат: `report.docx` (+ `report.pdf`), затем отчёт самопроверки.

## Метаданные

Приоритет: дефолты пакета < `~/.config/md2gost/gost.yaml` < `gost.yaml` рядом
с `.md` < front matter < `--set key=value`.

Основные поля: `work_type`, `discipline`, `topic`, `variant`, `student`,
`group`, `teacher`, `author`, `faculty`, `department`, `direction`, `city`,
`year`, `toc`, `title_template`, `heading_numbers`, `page_numbers`,
`table_keep_together`, `table_continuation`.

Пример конфигурации — [`examples/university.yaml`](examples/university.yaml).

## Оформление: конфиг и профили

Шрифты, кегли, интервалы и экспорт задаются не в коде, а в конфиге. Порядок
применения (позже перекрывает раньше):

1. встроенные значения (`md2gost/gost.yaml`);
2. профиль `profile: gost | jetbrains | consolas`;
3. `gost.yaml` / `gost.yml` / `.gost.yaml` рядом с `.md`; если рядом нет —
   `~/.config/md2gost/gost.yaml`;
4. ключ `styles:` в front matter документа.

```yaml
styles:
  profile: jetbrains
  fonts:
    body:   {name: "Times New Roman", size: 14}
    code:   {name: "JetBrains Mono", size: 11}
    inline: {name: "JetBrains Mono", size: 13, bold: false}
  headings:
    h1: {size: 14, bold: true, space_before: 18, space_after: 12}
    h2: {size: 14, bold: true, space_before: 12, space_after: 8}
    h3: {size: 14, bold: true, italic: true, space_before: 12, space_after: 8}
  objects:
    space_after: 10
    table_caption_align: right
  export:
    embed_fonts: true
    table_continuation: true
```

Профили:

- `gost` — текущее поведение: Times New Roman 14, код Courier New 11,
  инлайн Courier New 13;
- `jetbrains` — код и инлайн `JetBrains Mono`, блоки 11 пт, инлайн 13 пт;
- `consolas` — то же на Consolas, блоки 12 пт, инлайн 14 пт.

В `gost.yaml` стили можно писать под ключом `styles:`, а рядом — обычные
метаданные (`topic`, `student`, …). В front matter используется только
`styles:`. Неизвестный ключ, кривой YAML или неизвестный профиль — ошибка с
файлом и строкой, код возврата не 0.

`export.embed_fonts: true` (по умолчанию) встраивает TrueType-шрифты в docx:
документ открывается одинаково на машине без нужного шрифта. Если Word не
смог — сборка не падает, выводится предупреждение.

## Титульный лист

```bash
md2gost template my_title.docx
```

Открой шаблон в Word, поправь вуз и кафедру, сохрани. Плейсхолдеры
`{{topic}}`, `{{student}}`, `{{group}}`, `{{variant}}`, `{{teacher}}`,
`{{work_type}}`, `{{discipline}}`, `{{faculty}}`, `{{department}}`,
`{{direction}}`, `{{city}}`, `{{year}}` не удаляй. Титул должен заканчиваться
разрывом страницы.

В `.md`: `title_template: my_title.docx`. Встроенный шаблон-пример:
`--title-template builtin`.

## CLI

```
md2gost build report.md [-o out.docx] [--pdf] [--toc|--no-toc]
                        [--numbered-headings] [--vkr]
                        [--title-template path|builtin] [--no-title]
                        [--set key=value ...]
md2gost verify report.docx [--pdf report.pdf] [--strict] [--json] [--vkr]
md2gost template out.docx [--set key=value ...]
md2gost new report.md --type lab|lab-shvarc|practice|case|report|vkr-chapter|blank
md2gost lint report.md [--json]
md2gost info
```

`build` возвращает 1, если просили PDF, а собрать не удалось. `verify` без
`--strict` возвращает 0, но печатает замечания; `--strict` — ненулевой код при
любом замечании. `--json` — машинный вывод для агентов.

`lint` проверяет `.md` до сборки: битые кросс-ссылки, пустые разделы, картинки
без файлов, таблицы без подписи, незаполненные поля, номера в заголовках.

## Как библиотека

```python
from md2gost import build, verify

docx, pdf = build("report.md", "report.docx", pdf=True, overrides={"toc": True})
issues = verify(docx, pdf)
```

## Синтаксис Markdown

- `#`, `##`, `###` — заголовки;
- `- пункт`, `1. пункт` — списки;
- таблицы GFM; подпись — строка «Таблица N – …» перед таблицей;
- `![Подпись](img.png){width=16cm}` — рисунок с подписью;
- `$$...$$` — формула, `\tag{N}` — номер;
- ` ```lang ` — блок кода, `!include путь` — блок кода из файла (см. ниже);
- `> цитата`;
- `<!-- pagebreak -->` — разрыв страницы;
- `<!-- toc -->` или `toc: true` — содержание;
- кросс-ссылки: `@fig:flow`, `@tbl:data`, `@eq:energy` — подставляются номера;
  метки ставятся так: `![Подпись](img.png){#fig:flow}`, `Таблица 1 – … {#tbl:data}`,
  `$$...$$ {#eq:energy}`;
- гиперссылки: `[текст](https://example.com)` и голый адрес `https://example.com/a`
  в обычном тексте, ячейках таблиц, заголовках и подписях рисунков. Адрес
  кликабельный в docx и PDF; хвостовая пунктуация (`.`, `,`, `)`) в ссылку не
  попадает. В блоках кода и `!include` ссылки не создаются — текст дословный;
- инлайн: `**жирный**`, `*курсив*`, `` `код` ``, `~~зачёркнутое~~`, `$x^2$`.

## Ссылки

Оформление ссылки — символьный стиль `Hyperlink`: Times New Roman, кегль
окружающего текста (12 в таблицах, 14 в теле), синий цвет и подчёркивание.
Если в шаблоне титула уже есть свой стиль `Hyperlink`, берётся он, а кегль
и гарнитура всё равно выставляются явно, чтобы размер не «ехал».

## Вставка файлов: `!include`

Конфиги и листинги не надо копировать в `.md` руками — текст подтягивается из
репозитория и не расходится с ним. Отдельной строкой:

```markdown
Конфигурация RabbitMQ приведена ниже.

!include rabbitmq/docker-compose.yml

Параметры брокера:

!include rabbitmq/rabbitmq.conf lang=ini
```

- Путь относительный к `.md`-файлу, `..` разрешён.
- Файл вставляется как блок кода: Courier New, без inline-разметки,
  смарт-кавычек, автопереносов и схлопывания пробелов — дословно.
- Язык по расширению: `.yml`/`.yaml` → yaml, `.py` → python, `.json` → json,
  `.toml` → toml, `.ps1` → powershell, `.conf`/`.ini` → ini, остальное → text.
  `lang=...` переопределяет.
- Кодировка UTF-8, BOM отбрасывается, хвостовые пустые строки обрезаются.
- Файла нет (или путь ведёт в каталог) — сборка падает с
  `!include: файл не найден: <путь>` и ненулевым кодом возврата; пустой блок
  не подставляется.

## Платформы и ограничения

| | Windows | Linux / macOS |
|---|---|---|
| Сборка docx | да | да |
| Формулы OMML | да (с Office) | да (с Office и `MML2OMML.XSL`) |
| PDF | да (Microsoft Word) | нет |
| Обновление TOC в docx | да (Word) | при открытии в Word/LibreOffice |

- PDF и автоматическое обновление оглавления требуют **Microsoft Word**
  (COM). Без Word docx собирается, поля обновятся при открытии.
- Разрезание длинных таблиц с «Продолжение таблицы N» тоже выполняется на шаге
  PDF (Word); без Word таблица останется цельной и разорвётся по странице.
- Шрифт Times New Roman в docx задаётся по имени; для корректного вида на
  Linux нужен установленный TNR (или его метрический аналог).
- Объединённые ячейки таблиц, сноски и многоколоночная вёрстка не
  поддерживаются — для них правь docx после сборки.

## Для ИИ-агентов

В репозитории есть `skills/md2gost/SKILL.md` и `AGENTS.md`. Скопируй скилл в
свой агент:

```bash
# OpenCode
cp -r skills/md2gost ~/.config/opencode/skills/
# Claude Code / Cursor (в проект)
mkdir -p .claude/skills && cp -r skills/md2gost .claude/skills/
```

Агенту достаточно правила: писать текст в `.md`, собирать `md2gost build`,
правки вносить в `.md`, а не в docx.

## Лицензия

MIT. Встроенный титульный шаблон — обезличенный пример, а не официальный бланк.
