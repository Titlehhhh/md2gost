"""Конфигурация оформления md2gost: дефолты, профили и слои.

Порядок применения (позже перекрывает раньше):
    1. встроенные значения;
    2. профиль (``profile: gost|jetbrains|consolas``);
    3. ``gost.yaml`` рядом с ``.md`` (иначе ``~/.config/md2gost/gost.yaml``);
    4. ключ ``styles:`` в front matter документа.
"""
from __future__ import annotations

import copy
import os
from pathlib import Path

import yaml

CONFIG_FILES = ("gost.yaml", "gost.yml", ".gost.yaml")
PROFILE_NAMES = ("gost", "jetbrains", "consolas")

STYLE_KEYS = ("profile", "fonts", "headings", "objects", "export")
FONT_KEYS = ("body", "code", "inline")
FONT_PROPS = ("name", "size", "bold")
HEADING_KEYS = ("h1", "h2", "h3")
HEADING_PROPS = ("size", "bold", "italic", "space_before", "space_after", "align")
OBJECT_KEYS = ("space_after", "table_caption_align")
EXPORT_KEYS = ("embed_fonts", "table_continuation")
ALIGNMENTS = ("left", "center", "right")

# Встроенный профиль повторяет поведение 0.3.x.
_GOST = {
    "profile": "gost",
    "fonts": {
        "body": {"name": "Times New Roman", "size": 14},
        "code": {"name": "Courier New", "size": 11},
        "inline": {"name": "Courier New", "size": 13, "bold": False},
    },
    "headings": {
        "h1": {"size": 14, "bold": True, "space_before": 18, "space_after": 12},
        "h2": {"size": 14, "bold": True, "space_before": 12, "space_after": 8},
        "h3": {"size": 14, "bold": True, "italic": True, "space_before": 12, "space_after": 8},
    },
    "objects": {"space_after": 10, "table_caption_align": "right"},
    "export": {"embed_fonts": True, "table_continuation": True},
}

PROFILES = {
    "gost": _GOST,
    "jetbrains": {
        "profile": "jetbrains",
        "fonts": {
            "code": {"name": "JetBrains Mono", "size": 11},
            "inline": {"name": "JetBrains Mono", "size": 13, "bold": False},
        },
    },
    "consolas": {
        "profile": "consolas",
        "fonts": {
            "code": {"name": "Consolas", "size": 12},
            "inline": {"name": "Consolas", "size": 14, "bold": False},
        },
    },
}

DEFAULT_STYLES = copy.deepcopy(_GOST)


class ConfigError(SystemExit):
    """Ошибка конфигурации: печатается как сообщение, код возврата — 1."""


def _read_text(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ConfigError(
        f"Не удалось прочитать {path}: файл не в UTF-8. "
        "Пересохрани его в UTF-8 (Word: «Сохранить как» → «Текст в кодировке UTF-8»)."
    )


def read_yaml(path: Path) -> dict:
    """Читает YAML с понятной ошибкой: файл и строка."""
    try:
        data = yaml.safe_load(_read_text(path))
    except yaml.YAMLError as e:
        mark = getattr(e, "problem_mark", None)
        where = f", строка {mark.line + 1}" if mark is not None else ""
        problem = getattr(e, "problem", None) or str(e)
        raise ConfigError(f"Ошибка в YAML-конфиге {path}{where}: {problem}") from None
    if data is None:
        return {}
    if not isinstance(data, dict):
        raise ConfigError(f"Ошибка в YAML-конфиге {path}: ожидался словарь, получено {type(data).__name__}")
    return data


def _merge(base: dict, extra: dict) -> dict:
    out = copy.deepcopy(base)
    for key, value in extra.items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _merge(out[key], value)
        else:
            out[key] = copy.deepcopy(value)
    return out


def _check_keys(section: str, data: dict, allowed: tuple[str, ...], source: str) -> None:
    for key in data:
        if key not in allowed:
            prefix = f"{section}." if section else ""
            raise ConfigError(
                f"Неизвестный ключ конфига {prefix}{key} в {source}. "
                f"Разрешены: {', '.join(allowed)}"
            )


def _check_alignment(value, source: str) -> None:
    if value not in ALIGNMENTS:
        raise ConfigError(
            f"objects.table_caption_align = {value!r} в {source}: "
            f"нужно одно из {', '.join(ALIGNMENTS)}"
        )


def validate(layer: dict, source: str) -> None:
    """Проверяет ключи и типы слоя конфигурации."""
    if not isinstance(layer, dict):
        raise ConfigError(f"Конфиг в {source} должен быть словарём")
    _check_keys("", layer, STYLE_KEYS, source)
    fonts = layer.get("fonts", {})
    if not isinstance(fonts, dict):
        raise ConfigError(f"fonts в {source} должен быть словарём")
    _check_keys("fonts", fonts, FONT_KEYS, source)
    for name, font in fonts.items():
        if not isinstance(font, dict):
            raise ConfigError(f"fonts.{name} в {source} должен быть словарём")
        _check_keys(f"fonts.{name}", font, FONT_PROPS, source)
        if "name" in font and not isinstance(font["name"], str):
            raise ConfigError(f"fonts.{name}.name в {source} должно быть строкой")
        if "size" in font and not isinstance(font["size"], (int, float)):
            raise ConfigError(f"fonts.{name}.size в {source} должно быть числом")
    headings = layer.get("headings", {})
    if not isinstance(headings, dict):
        raise ConfigError(f"headings в {source} должен быть словарём")
    _check_keys("headings", headings, HEADING_KEYS, source)
    for name, heading in headings.items():
        if not isinstance(heading, dict):
            raise ConfigError(f"headings.{name} в {source} должен быть словарём")
        _check_keys(f"headings.{name}", heading, HEADING_PROPS, source)
        for key in ("size", "space_before", "space_after"):
            if key in heading and not isinstance(heading[key], (int, float)):
                raise ConfigError(f"headings.{name}.{key} в {source} должно быть числом")
        if "align" in heading:
            _check_alignment(heading["align"], source)
    objects = layer.get("objects", {})
    if not isinstance(objects, dict):
        raise ConfigError(f"objects в {source} должен быть словарём")
    _check_keys("objects", objects, OBJECT_KEYS, source)
    if "space_after" in objects and not isinstance(objects["space_after"], (int, float)):
        raise ConfigError(f"objects.space_after в {source} должно быть числом")
    if "table_caption_align" in objects:
        _check_alignment(objects["table_caption_align"], source)
    export = layer.get("export", {})
    if not isinstance(export, dict):
        raise ConfigError(f"export в {source} должен быть словарём")
    _check_keys("export", export, EXPORT_KEYS, source)
    for key in ("embed_fonts", "table_continuation"):
        if key in export and not isinstance(export[key], bool):
            raise ConfigError(f"export.{key} в {source} должно быть true/false")


def apply_layer(config: dict, layer: dict, source: str) -> dict:
    """Накладывает один слой: сначала профиль из слоя, затем его ключи."""
    validate(layer, source)
    out = copy.deepcopy(config)
    profile = layer.get("profile")
    if profile is not None:
        if profile not in PROFILES:
            raise ConfigError(
                f"Неизвестный профиль «{profile}» в {source}. "
                f"Доступны: {', '.join(PROFILE_NAMES)}"
            )
        out = _merge(out, PROFILES[profile])
    rest = {k: v for k, v in layer.items() if k != "profile"}
    return _merge(out, rest)


def extract_layer(data: dict, source: str) -> dict:
    """Достаёт стилевой слой из файла, где рядом лежат метаданные."""
    if "styles" in data:
        layer = data["styles"] or {}
        if not isinstance(layer, dict):
            raise ConfigError(f"styles в {source} должен быть словарём")
        return layer
    return {k: data[k] for k in STYLE_KEYS if k in data}


def _home() -> Path:
    return Path(os.environ.get("USERPROFILE", Path.home()))


def config_layers(md_dir: Path) -> list[tuple[Path, str]]:
    """Файлы конфигурации: проектный рядом с .md, иначе пользовательский."""
    for name in CONFIG_FILES:
        path = Path(md_dir) / name
        if path.exists():
            return [(path, str(path))]
    home = _home() / ".config" / "md2gost" / "gost.yaml"
    if home.exists():
        return [(home, str(home))]
    return []


def load_styles(md_dir: Path, front: dict | None = None) -> dict:
    """Собирает конфигурацию оформления по слоям."""
    out = copy.deepcopy(DEFAULT_STYLES)
    for path, label in config_layers(md_dir):
        data = read_yaml(path)
        out = apply_layer(out, extract_layer(data, label), label)
    if front is not None:
        if not isinstance(front, dict):
            raise ConfigError("styles в front matter должен быть словарём")
        out = apply_layer(out, front, "front matter")
    return out


def from_file(path: Path) -> dict:
    """Читает отдельный файл стилей (для тестов и внешних вызовов)."""
    out = copy.deepcopy(DEFAULT_STYLES)
    data = read_yaml(Path(path))
    return apply_layer(out, extract_layer(data, str(path)), str(path))
