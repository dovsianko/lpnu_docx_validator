"""Профіль «Магістерська кваліфікаційна робота (МКР, 2026)» на синтетичній МКР."""

import pytest
from docx.shared import Cm

from conftest import rules_of
from docbuilder import A, CourseworkBuilder

UA_SRC = "Петренко П. П. Захист інформації в комп'ютерних мережах : навч. посіб. Львів : Вид-во НУЛП, {y}. {p} с."
EN_SRC = "Stallings W. Cryptography and Network Security: Principles and Practice. 8th ed. Pearson, {y}. {p} p."


def para(n_chars: int, refs: str = "") -> str:
    base = "Захист інформації в розподілених системах потребує комплексного підходу до аналізу загроз. "
    return (base * (n_chars // len(base) + 1))[:n_chars].rstrip() + (f" {refs}" if refs else "") + "."


def mkr_doc(*, sources: int = 20, foreign: int = 6, ai: bool = True, annotation: int = 500, intro: int = 3000,
            shares=(2000, 4000, 4000), appendix_align=A.RIGHT):
    b = CourseworkBuilder().title_page()
    for s in b.doc.sections:
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(3), Cm(1), Cm(2), Cm(2)
    b.p("ЗАВДАННЯ НА МКР", alignment=A.CENTER, first_line_indent=Cm(0))
    b.heading("АНОТАЦІЯ")
    b.body(para(annotation))
    b.body(("This master's thesis studies network security methods. " * 20)[:annotation])
    toc = ["ВСТУП", "РОЗДІЛ 1 ТЕОРЕТИЧНІ ОСНОВИ", "1.1 Огляд методів", "РОЗДІЛ 2 АНАЛІЗ", "РОЗДІЛ 3 РЕКОМЕНДАЦІЇ",
           "ВИСНОВКИ", "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"] + (["АТРИБУЦІЯ ВИКОРИСТАННЯ ШТУЧНОГО ІНТЕЛЕКТУ"] if ai else []) + ["Додаток А"]
    b.page_break()
    b.toc(toc)
    b.heading("ВСТУП")
    refs = iter(range(1, sources + 1))
    b.body(para(intro, f"[{next(refs)}]"))
    for n, (title, size) in enumerate(zip(("ТЕОРЕТИЧНІ ОСНОВИ", "АНАЛІЗ", "РЕКОМЕНДАЦІЇ"), shares), start=1):
        b.heading(f"РОЗДІЛ {n}")
        b.doc.add_heading(title, 1)
        if n == 1:
            b.heading("1.1 Огляд методів", 2, new_page=False)
            b.body("Класифікацію методів наведено на рис. 1.1, а лістинг — у додатку А.")
            b.figure("1.1", caption="Класифікація методів")
            b.doc.paragraphs[-1].text = "Рис. 1.1. Класифікація методів"
        chunk = [next(refs, None) for _ in range(sources // 3 + 1)]
        b.body(para(size, " ".join(f"[{r}]" for r in chunk if r)))
    b.heading("ВИСНОВКИ")
    b.body(para(2000))
    entries = [(EN_SRC if k < foreign else UA_SRC).format(y=2015 + k % 10, p=100 + k) for k in range(sources)]
    b.bibliography(entries)
    if ai:
        b.heading("АТРИБУЦІЯ ВИКОРИСТАННЯ ШТУЧНОГО ІНТЕЛЕКТУ")
        b.body("Під час виконання магістерської кваліфікаційної роботи системи штучного інтелекту не використовувались.")
    h = b.heading("Додаток А")
    h.alignment = appendix_align
    b.p("Лістинг програми", alignment=A.CENTER, first_line_indent=Cm(0))
    return b


@pytest.fixture
def mkr():
    from lpnu_docx_validator.settings import load_profile
    s = load_profile("mkr")
    s.checks["page_count"] = False  # обсяг — окремим тестом (LibreOffice тут не потрібен)
    return s


def test_clean_mkr(check, mkr):
    res = check(mkr_doc(), mkr)
    noisy = [(i.rule, i.message) for i in res.issues if i.severity != "INFO"]
    assert noisy == []
    ch = [b for b in res.model.blocks if b.text == "ТЕОРЕТИЧНІ ОСНОВИ"][0]
    assert ch.extra.get("chapter_title") and ch.chapter == "1"
    fig = next(b for b in res.model.blocks if b.kind == "figure_caption")
    assert fig.chapter == "1"


def test_sources_count_and_foreign_share(check, mkr):
    rules = rules_of(check(mkr_doc(sources=12, foreign=2), mkr))
    assert "bibliography_too_few" in rules and "bibliography_foreign_share" in rules


def test_ai_attribution_required(check, mkr):
    res = check(mkr_doc(ai=False), mkr)
    assert any("АТРИБУЦІЯ" in i.message for i in res.issues if i.rule == "structure_missing")


def test_annotation_intro_and_shares(check, mkr):
    res = check(mkr_doc(annotation=1500, intro=11000, shares=(6000, 2000, 4000)), mkr)
    msgs = {i.rule: i.message for i in res.issues}
    assert "українською" in msgs["annotation_too_long"]
    assert "Вступ" in msgs["part_too_long"]
    shares = [i.message for i in res.issues if i.rule == "chapter_share"]
    assert any(m.startswith("розділ 1") for m in shares) and any(m.startswith("розділ 2") for m in shares)


def test_appendix_heading_alignment(check, mkr):
    res = check(mkr_doc(appendix_align=A.CENTER), mkr)
    hits = [i for i in res.issues if i.rule == "heading_alignment"]
    assert len(hits) == 1 and "праворуч" in hits[0].message


def test_appendix_sentence_is_not_heading(check, mkr):
    b = mkr_doc()
    res = check(b, mkr)
    assert not [x for x in res.model.blocks if x.kind == "heading" and x.text.startswith("Класифікацію")]


def test_page_count_without_appendices(check, mkr, monkeypatch):
    from lpnu_docx_validator.checks import page
    mkr.checks["page_count"] = True
    pages = ["Титул", "Завдання", "АНОТАЦІЯ", "ЗМІСТ\nВСТУП 5\nДодаток А 70", "ВСТУП\nтекст"] + ["текст"] * 60 + ["Додаток А\nЛістинг"] + ["код"] * 20
    monkeypatch.setattr(page, "_render_via_libreoffice", lambda p: (len(pages), pages))
    res = check(mkr_doc(), mkr)
    infos = [i.message for i in res.issues if i.rule in {"info", "page_count_out_of_range"} and "обсяг" in i.message]
    assert any("без додатків: 65 стор." in m for m in infos)
    # без LibreOffice: загальна кількість більша за норму → лише прохання перевірити вручну
    monkeypatch.setattr(page, "_render_via_libreoffice", lambda p: None)
    monkeypatch.setattr(page, "_pages_from_props", lambda p: 95)
    res = check(mkr_doc(), mkr)
    assert "page_count_out_of_range" not in rules_of(res)
    assert any("разом із додатками 95" in i.message for i in res.issues if i.rule == "page_count_unknown")
