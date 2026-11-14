"""Smoke-тест нового GUI на підробленому tkinter: екрани, перевірка, вимоги, вимкнення правила, збереження.

Справжнє вікно запускається в CI під xvfb і фотографується (tests/gui_real_smoke.py).
"""

import importlib
import sys
import time

import pytest

import fake_tk
from docbuilder import CourseworkBuilder, good_coursework


@pytest.fixture
def app(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)  # щоб не підхопився docx_validator_config.yaml з кореня репозиторію
    monkeypatch.setattr(sys, "argv", [str(tmp_path / "x")])
    real = {k: sys.modules.get(k) for k in ("tkinter", "tkinter.ttk", "tkinter.messagebox", "tkinter.filedialog", "tkinter.font")}
    ctl = fake_tk.install()
    gui = importlib.import_module("lpnu_docx_validator.gui")
    a = gui.App(fake_tk.Tk())
    a._ctl, a._gui = ctl, gui
    yield a
    for k, v in real.items():
        if v is None:
            sys.modules.pop(k, None)
        else:
            sys.modules[k] = v
    sys.modules.pop("lpnu_docx_validator.gui", None)


def wait_done(app):
    for _ in range(200):
        if not app.queue.empty() and app.queue.queue[-1][0] in {"done", "error"}:
            break
        time.sleep(0.05)
    app._poll()


def test_starts_on_home_with_builtin_profile(app):
    assert app.current == "home"
    assert app.settings.name.startswith("Курсова") and app.settings_builtin and not app.dirty


def test_check_flow_and_results(app, tmp_path):
    b = CourseworkBuilder().title_page()
    b.toc(["ВСТУП"])
    b.heading("ВСТУП")
    b.body("Текст  з подвійним пробілом.")
    bad = b.save(tmp_path / "bad.docx")
    good = good_coursework(tmp_path / "good.docx")
    (tmp_path / "~$lock.docx").write_bytes(b"")
    app.add_paths([tmp_path])
    assert sorted(f.name for f in app.files) == ["bad.docx", "good.docx"]
    app.run_check()
    assert app.running
    wait_done(app)
    assert not app.running and app.current == "results"
    r = app.results
    assert [o.result.path for o in r.outcomes] == [bad, good]
    assert r.selected == 0  # першою показується робота з помилками
    assert r.outcomes[0].outputs.get("html") and r.outcomes[0].outputs.get("docx")
    issue = next(i for i in r._issues(r.outcomes[0].result) if i.rule == "double_space")
    app.copy_search(issue)
    assert app.root.clip.startswith("Текст з подвійним")
    r.select(1)
    assert r.selected == 1


def test_disable_rule_creates_user_copy(app, tmp_path):
    good_coursework(tmp_path / "g.docx")
    app.add_paths([tmp_path / "g.docx"])
    app.run_check()
    wait_done(app)
    app._ctl["answers"]["askyesnocancel"] = True
    app.disable_rule("double_space")
    assert not app.settings_builtin
    assert app.settings.name.endswith("(мій)")
    assert app.settings_path.exists()
    from lpnu_docx_validator.settings import load_settings_file
    assert load_settings_file(app.settings_path).sev("double_space") == "OFF"


def test_requirements_card_edit_and_save(app, monkeypatch):
    app.show("requirements")
    req = app.requirements
    from lpnu_docx_validator.gui_logic import CARDS
    card_spec = next(c for c in CARDS if c["id"] == "text")
    view = app._gui.CardView(req.scroll.inner, req, card_spec, open_=True)
    view.fields["body_text.first_line_indent_cm"].set("1")
    view.fields["body_text.line_spacing"].set("1,0")
    view.apply()
    assert app.dirty
    assert app.settings["body_text.first_line_indent_cm"] == 1.0
    assert app.settings["body_text.line_spacing"] == 1.0
    view = app._gui.CardView(req.scroll.inner, req, card_spec, open_=True)
    view.fields["body_text.font_size_pt"].set("abc")
    view.apply()
    assert "Розмір шрифту" in view.error.cget("text")
    checks = app._gui.CardView(req.scroll.inner, req, next(c for c in CARDS if c["id"] == "checks"), open_=True)
    checks.check_vars["typography"].set(False)
    checks.apply()
    assert app.settings.enabled("typography") is False
    monkeypatch.setattr(app._gui, "NameDialog", lambda master, name: type("D", (), {"result": ("Кафедра БІТ", "profile")})())
    assert app.save_settings_ui()
    assert not app.dirty and app.settings_path.name == "kafedra_bit.yaml"
    app.back()
    assert app.current == "home"


def test_advanced_dialog_applies(app):
    dlg = app._gui.AdvancedDialog(app)
    dlg.fields["page.margin_left_cm"].set("3")
    dlg.sevs["hyphen_instead_of_dash"].set("Вимкнено")
    dlg.apply()
    assert app.settings["page.margin_left_cm"] == 3.0
    assert app.settings.sev("hyphen_instead_of_dash") == "OFF"
    dlg = app._gui.AdvancedDialog(app)
    dlg.fields["captions.figure_caption_pattern"].set("(Рис")
    dlg.apply()
    assert app._ctl["shown"][-1][0] == "showerror"


def test_close_saves_state(app):
    app.on_close()
    from lpnu_docx_validator.gui_logic import load_state
    assert "profile_path" in load_state()
