"""Логіка GUI без tkinter (щоб її можна було тестувати): форма ↔ налаштування, фільтри, стан."""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Iterable

from .settings import (ALIGN_NAMES_UA, GROUPS, PARAMS, RULES, SEVERITIES, Param, Settings, coerce_severity,
                       coerce_value, user_profiles_dir)

SEV_LABELS = {"ERROR": "Помилка", "WARNING": "Попередження", "INFO": "Інформація", "OFF": "Вимкнено"}
SEV_FROM_LABEL = {v: k for k, v in SEV_LABELS.items()}
POSITION_LABELS = {"TOP": "у верхньому колонтитулі", "BOTTOM": "у нижньому колонтитулі", "ANY": "будь-де"}


def choice_labels(param: Param) -> dict[str, str]:
    if param.key == "page.margin_check":
        return {"EXACT": "точно як задано", "AT_LEAST": "не менше заданого"}
    if param.key.endswith("position"):
        return {c: POSITION_LABELS.get(c, c) for c in param.choices}
    if "alignment" in param.key:
        return {c: ALIGN_NAMES_UA.get(c, c) for c in param.choices}
    return {c: c for c in param.choices}


def format_value(param: Param, value: Any) -> Any:
    """Значення для віджета: bool → bool, choice → підпис, список → рядки, число → '2.5'."""
    if param.type == "bool":
        return bool(value)
    if param.type == "choice":
        return choice_labels(param).get(value, value)
    if param.type in {"list", "regex_list", "float_list"}:
        return "\n".join(f"{x:g}" if isinstance(x, float) else str(x) for x in (value or []))
    if value is None:
        return ""
    if isinstance(value, float):
        return f"{value:g}"
    return str(value)


def parse_widget_value(param: Param, raw: Any) -> Any:
    if param.type == "choice" and isinstance(raw, str):
        back = {v: k for k, v in choice_labels(param).items()}
        raw = back.get(raw, raw)
    return coerce_value(param, raw)


def apply_form(base: Settings, values: dict[str, Any], severities: dict[str, str],
               checks: dict[str, bool]) -> tuple[Settings, list[tuple[str, str]]]:
    """Збирає Settings із значень форми. Повертає (settings, [(ключ, помилка), ...])."""
    s = base.copy()
    errors: list[tuple[str, str]] = []
    by_key = {p.key: p for p in PARAMS}
    for key, raw in values.items():
        p = by_key[key]
        try:
            s.values[key] = parse_widget_value(p, raw)
        except ValueError as exc:
            errors.append((key, f"{p.label}: {exc}"))
    for rid, raw in severities.items():
        try:
            s.severities[rid] = coerce_severity(SEV_FROM_LABEL.get(raw, raw))
        except ValueError as exc:
            errors.append((rid, str(exc)))
    s.checks.update(checks)
    if s.values.get("page_count.min_pages", 0) > s.values.get("page_count.max_pages", 10**6):
        errors.append(("page_count.min_pages", "мінімальна кількість сторінок більша за максимальну"))
    return s, errors


def params_for(section: str, advanced: bool) -> list[Param]:
    return [p for p in PARAMS if p.section == section and (advanced or not p.advanced)]


def sections_in_order() -> list[str]:
    out: list[str] = []
    for p in PARAMS:
        if p.section not in out:
            out.append(p.section)
    return out


def rules_by_group() -> list[tuple[Any, list[Any]]]:
    return [(g, [r for r in RULES if r.group == g.id]) for g in GROUPS]


def filter_issues(issues: Iterable[Any], severities: set[str], query: str = "") -> list[Any]:
    q = query.strip().lower()
    out = []
    for i in issues:
        if i.severity not in severities:
            continue
        if q and q not in f"{i.message} {i.location} {i.rule} {' '.join(i.details)}".lower():
            continue
        out.append(i)
    return out


def search_text(issue: Any) -> str:
    """Фрагмент для Ctrl+F у Word."""
    m = re.search(r"Пошук у Word: «(.+?)…?»", issue.location or "")
    return m.group(1) if m else ""


_TRANSLIT = dict(zip("абвгґдеєжзиіїйклмнопрстуфхцчшщьюя",
                     ["a", "b", "v", "h", "g", "d", "e", "ie", "zh", "z", "y", "i", "i", "i", "k", "l", "m", "n", "o",
                      "p", "r", "s", "t", "u", "f", "kh", "ts", "ch", "sh", "shch", "", "iu", "ia"]))


def slugify(name: str) -> str:
    s = "".join(_TRANSLIT.get(c, c) for c in name.lower())
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    return s[:50] or "profile"


def user_profile_path(name: str) -> Path:
    base = user_profiles_dir() / f"{slugify(name)}.yaml"
    path, k = base, 2
    while path.exists():
        path = base.with_name(f"{base.stem}_{k}.yaml")
        k += 1
    return path


# ---------------------------------------------------------------------------
# Стан між запусками
# ---------------------------------------------------------------------------

def state_path() -> Path:
    return user_profiles_dir().parent / "gui_state.json"


def load_state() -> dict[str, Any]:
    try:
        return json.loads(state_path().read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_state(state: dict[str, Any]) -> None:
    try:
        p = state_path()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def open_path(path: Path) -> None:
    """Відкрити файл/папку програмою за замовчуванням."""
    path = Path(path)
    if sys.platform.startswith("win"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def test_regex(pattern: str, sample: str) -> str:
    try:
        rx = re.compile(pattern)
    except re.error as exc:
        return f"Помилка у виразі: {exc}"
    m = rx.search(sample)
    if not m:
        return "Не збігається."
    groups = {k: v for k, v in m.groupdict().items() if v is not None}
    extra = "; групи: " + ", ".join(f"{k}={v!r}" for k, v in groups.items()) if groups else ""
    return f"Збігається: «{m.group(0)}»{extra}"


SEVERITY_CHOICES = [SEV_LABELS[s] for s in SEVERITIES]


# ---------------------------------------------------------------------------
# Новий інтерфейс: теми зауважень, картки вимог, людські підсумки
# ---------------------------------------------------------------------------

def plural(n: int, one: str, few: str, many: str) -> str:
    """plural(3, 'помилка', 'помилки', 'помилок') → '3 помилки'."""
    n10, n100 = n % 10, n % 100
    word = one if n10 == 1 and n100 != 11 else (few if 2 <= n10 <= 4 and not 12 <= n100 <= 14 else many)
    return f"{n} {word}"


def errors_text(n: int) -> str:
    return plural(n, "помилка", "помилки", "помилок")


def remarks_text(n: int) -> str:
    return plural(n, "зауваження", "зауваження", "зауважень")


TOPICS: list[tuple[str, str, set[str]]] = [
    ("page", "Сторінка й нумерація", {"page_setup", "page_numbering", "page_count"}),
    ("structure", "Структура й зміст", {"structure", "section_endings"}),
    ("headings", "Заголовки", {"headings"}),
    ("text", "Текст і шрифт", {"paragraph_formatting", "empty_paragraphs", "typography", "document_hygiene"}),
    ("objects", "Рисунки, таблиці, формули", {"captions_and_references", "formulas", "tables", "images"}),
    ("appendices", "Додатки", {"appendices"}),
    ("sources", "Список джерел і посилання", {"bibliography", "source_references"}),
]
TOPIC_TITLES = {t: title for t, title, _ in TOPICS}
_RULE_TOPIC_OVERRIDES = {"heading_numbering_sequence": "headings", "caption_numbering_sequence": "objects",
                         "caption_chapter_mismatch": "objects"}


def topic_of(rule_id: str) -> str:
    from .settings import RULE_BY_ID
    if rule_id in _RULE_TOPIC_OVERRIDES:
        return _RULE_TOPIC_OVERRIDES[rule_id]
    r = RULE_BY_ID.get(rule_id)
    if r is not None:
        for tid, _, groups in TOPICS:
            if r.group in groups:
                return tid
    return "text"


def group_by_topic(issues: Iterable[Any], show_info: bool = False) -> list[tuple[str, str, list[Any]]]:
    """[(topic_id, назва, [зауваження: помилки першими, далі за порядком у документі])] лише для непорожніх тем."""
    buckets: dict[str, list[Any]] = {t: [] for t, _, _ in TOPICS}
    for i in issues:
        if i.severity == "OFF" or (i.severity == "INFO" and not show_info):
            continue
        buckets[topic_of(i.rule)].append(i)
    order = {"ERROR": 0, "WARNING": 1, "INFO": 2}
    out = []
    for tid, title, _ in TOPICS:
        items = buckets[tid]
        if items:
            items.sort(key=lambda i: order.get(i.severity, 3))
            out.append((tid, title, items))
    return out


def clean_topics(issues: Iterable[Any], settings: Settings) -> list[str]:
    """Назви тем без жодного зауваження (лише з увімкненими перевірками)."""
    busy = {topic_of(i.rule) for i in issues if i.severity in {"ERROR", "WARNING"}}
    out = []
    for tid, title, groups in TOPICS:
        if tid not in busy and any(settings.enabled(g) for g in groups):
            out.append(title.lower() if out else title)
    return out


def outcome_badge(result: Any) -> tuple[str, str]:
    """(текст, тон) для позначки біля роботи: тон error | warning | ok."""
    if result.fatal:
        return "не відкрилась", "error"
    if result.errors:
        return errors_text(result.errors), "error"
    if result.warnings:
        return remarks_text(result.warnings), "warning"
    return "✓ Гаразд", "ok"


def issue_place(issue: Any) -> str:
    """«Розділ 1 › 1.2 · знайти у Word: «…»» для другого рядка зауваження."""
    loc = issue.location or ""
    ctx = ""
    m = re.search(r"^Розділ: (.+)$", loc, re.M)
    if m:
        ctx = m.group(1).replace(" > ", " › ")
    elif loc:
        ctx = loc.splitlines()[0]
    find = search_text(issue)
    parts = [p for p in (ctx, f"знайти у Word: «{find}»" if find else "") if p]
    return " · ".join(parts)


# --- картки вимог ---------------------------------------------------------

def _num(v: Any) -> str:
    return f"{v:g}".replace(".", ",") if isinstance(v, (int, float)) else str(v)


def _align(v: str) -> str:
    return ALIGN_NAMES_UA.get(v, v)


def _summary_page(s: Settings) -> str:
    fmt = "A4" if (s["page.width_cm"], s["page.height_cm"]) == (21.0, 29.7) else f"{_num(s['page.width_cm'])}×{_num(s['page.height_cm'])} см"
    least = " (не менше)" if s["page.margin_check"] == "AT_LEAST" else ""
    return (f"{fmt} · поля{least}: ліве {_num(s['page.margin_left_cm'])}, праве {_num(s['page.margin_right_cm'])}, "
            f"верхнє {_num(s['page.margin_top_cm'])}, нижнє {_num(s['page.margin_bottom_cm'])} см")


def _summary_text(s: Settings) -> str:
    return (f"{s['body_text.font_name']} {_num(s['body_text.font_size_pt'])} · інтервал {_num(s['body_text.line_spacing'])} · "
            f"відступ {_num(s['body_text.first_line_indent_cm'])} см · {_align(s['body_text.alignment'])}")


def _summary_numbering(s: Settings) -> str:
    if not s.enabled("page_numbering"):
        return "Не перевіряється"
    pos = {"TOP": "Зверху", "BOTTOM": "Знизу", "ANY": "Зверху або знизу"}[s["page_numbering.position"]]
    al = {"LEFT": " ліворуч", "CENTER": " по центру", "RIGHT": " праворуч", "ANY": ""}[s["page_numbering.alignment"]]
    start = ", починаючи зі змісту" if s["page_numbering.start_from_toc"] else ""
    return f"{pos}{al}{start}"


def _summary_objects(s: Settings) -> str:
    def where(key: str) -> str:
        v = s[key]
        return "" if v == "ANY" else f" {_align(v)}"
    dot = "дозволена" if s["captions.allow_trailing_dot"] else "без крапки в кінці"
    return (f"«Рис. 1.1 — Назва»{where('captions.figure_alignment')} під рисунком · "
            f"«Таблиця 1.1 — Назва»{where('captions.table_alignment')} над таблицею · {dot}").replace("дозволена", "крапка в кінці дозволена")


def _summary_sources(s: Settings) -> str:
    parts = []
    if s.enabled("page_count"):
        parts.append(f"обсяг {s['page_count.min_pages']}–{s['page_count.max_pages']} стор.")
    parts.append("посилання виду [1]")
    if s.sev("source_ref_order") != "OFF":
        parts.append("джерела в порядку згадки")
    if not s["bibliography.online_requires_year"]:
        parts.append("сайти без року дозволені")
    out = " · ".join(parts)
    return out[:1].upper() + out[1:]


def _summary_checks(s: Settings) -> str:
    from .settings import GROUPS
    on = [g for g in GROUPS if s.enabled(g.id)]
    off = [g.title.lower() for g in GROUPS if not s.enabled(g.id)]
    return f"Увімкнено {len(on)} з {len(GROUPS)} груп" + (f" · вимкнено: {', '.join(off[:3])}" + (" …" if len(off) > 3 else "") if off else "")


CARDS: list[dict[str, Any]] = [
    {"id": "page", "title": "Сторінка", "summary": _summary_page,
     "keys": ["page.margin_left_cm", "page.margin_right_cm", "page.margin_top_cm", "page.margin_bottom_cm", "page.margin_check",
              "page.width_cm", "page.height_cm", "page.skip_first_word_section", "page.allow_landscape_sections"]},
    {"id": "text", "title": "Основний текст", "summary": _summary_text,
     "keys": ["body_text.font_name", "body_text.font_size_pt", "body_text.line_spacing", "body_text.first_line_indent_cm",
              "body_text.alignment", "body_text.space_before_pt", "body_text.space_after_pt", "body_text.skip_list_items"]},
    {"id": "numbering", "title": "Номер сторінки", "summary": _summary_numbering,
     "keys": ["page_numbering.position", "page_numbering.alignment", "page_numbering.start_from_toc"], "checks": ["page_numbering"]},
    {"id": "objects", "title": "Рисунки й таблиці", "summary": _summary_objects,
     "keys": ["captions.figure_alignment", "captions.table_alignment", "captions.allow_trailing_dot",
              "captions.figures_in_layout_tables", "tables.allowed_font_sizes_pt", "images.min_dpi"]},
    {"id": "sources", "title": "Обсяг і джерела", "summary": _summary_sources,
     "keys": ["page_count.min_pages", "page_count.max_pages", "bibliography.online_requires_year", "bibliography.min_length"],
     "checks": ["page_count"], "severities": ["source_ref_order"]},
    {"id": "checks", "title": "Що перевіряти", "summary": _summary_checks, "keys": [], "all_checks": True},
]


def card_summary(card_id: str, s: Settings) -> str:
    card = next(c for c in CARDS if c["id"] == card_id)
    try:
        return card["summary"](s)
    except Exception:
        return ""


def reveal_path(path: Path) -> None:
    """Показати файл у провіднику (з виділенням, де це можливо)."""
    path = Path(path)
    if sys.platform.startswith("win"):
        subprocess.Popen(["explorer", "/select,", str(path)])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path.parent)])


def user_copy_name(name: str) -> str:
    return name if name.endswith("(мій)") else f"{name} (мій)"
