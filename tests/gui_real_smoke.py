"""Справжнє вікно tkinter (у CI під xvfb): проходить усі екрани й робить знімки.

    xvfb-run -a -s "-screen 0 1280x860x24" python tests/gui_real_smoke.py screenshots/
"""

import os
import shutil
import subprocess
import sys
import tempfile
import tkinter as tk
from pathlib import Path

sys.path[:0] = [str(Path(__file__).resolve().parents[1]), str(Path(__file__).resolve().parent)]
out = Path(sys.argv[1] if len(sys.argv) > 1 else "screenshots").resolve()  # до chdir
tmp = Path(tempfile.mkdtemp())
os.environ["DOCX_VALIDATOR_PROFILES"] = str(tmp / "profiles")
os.chdir(tmp)

from docbuilder import CourseworkBuilder, good_coursework  # noqa: E402
from lpnu_docx_validator.gui import AdvancedDialog, App  # noqa: E402

out.mkdir(parents=True, exist_ok=True)


def shot(name: str) -> None:
    for _ in range(5):
        root.update()
    target = out / f"{name}.png"
    if shutil.which("import"):
        subprocess.run(["import", "-window", "root", str(target)], check=False)
    print("screenshot:", target, target.exists())


root = tk.Tk()
root.geometry("1180x780+0+0")
app = App(root)
shot("1_home_empty")

works = tmp / "роботи"
works.mkdir()
good_coursework(works / "Іваненко_курсова.docx")
b = CourseworkBuilder().title_page()
b.toc(["ВСТУП"])
b.heading("ВСТУП")
b.body("Текст  з подвійним пробілом і словом рoзділ.")
b.figure("1.1")
b.heading("РОЗДІЛ 1. Аналіз", new_page=False)
b.heading("1.1. огляд методів.", 2, new_page=False)
b.body("Текст без посилань.")
b.figure(caption=None)
b.table(caption=None)
b.save(works / "Петренко_КР.docx")
app.add_paths([works])
app.home.toggle_more()
shot("2_home_files")

app.run_check()
for _ in range(400):
    root.update()
    if not app.running:
        break
    root.after(50)
assert not app.running and app.current == "results", "перевірка не завершилась"
app.results.select(next(k for k, o in enumerate(app.results.outcomes) if o.result.errors))
shot("3_results")

app.show("requirements")
app.requirements.open_card = "text"
app.requirements._cards()
shot("4_requirements")

dlg = AdvancedDialog(app)
dlg.geometry("980x720+40+20")
shot("5_advanced")
dlg.destroy()
print("GUI OK:", app.status.cget("text"))
root.destroy()
