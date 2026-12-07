#!/usr/bin/env python3
"""Димові тести для scripts/. Запуск: python3 tests/test_scripts.py
Створює тимчасові КТП (.xlsx, .docx), урок і перевіряє, що скрипти працюють."""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
S = ROOT / "scripts"
PY = sys.executable
failed = 0


def run(*args, expect=0):
    r = subprocess.run([PY, *map(str, args)], capture_output=True, text=True, encoding="utf-8")
    if r.returncode != expect:
        raise AssertionError(f"{args[0]} → код {r.returncode}\n{r.stdout}\n{r.stderr}")
    return r.stdout


def case(name):
    def deco(fn):
        global failed
        try:
            fn()
            print("OK  ", name)
        except Exception as e:
            failed += 1
            print("FAIL", name, "\n   ", e)
        return fn
    return deco


tmp = Path(tempfile.mkdtemp())


@case("ktp_to_md: xlsx із заголовком документа, об'єднаними розділами і датами")
def _():
    import datetime
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Календарно-тематичне планування, 10 клас"])
    ws.append([])
    ws.append(["№", "Дата", "Тема уроку", "Примітки"])
    ws.append(["Розділ 1. Моделювання"])
    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=4)
    ws.append([1, datetime.date(2026, 9, 2), "Інформація і дані", ""])
    ws.append([2, None, "Електронні таблиці", "ДЗ: §2"])
    ws.append(["Розділ 2. Бази даних"])
    ws.append([3, None, "Що таке БД", ""])
    f = tmp / "ktp.xlsx"
    wb.save(f)
    out = tmp / "ktp" / "10-А.md"
    run(S / "ktp_to_md.py", f, "--out", out)
    md = out.read_text(encoding="utf-8")
    assert "Уроків: 3" in md, md
    assert "| 1 | 2026-09-02 | Розділ 1. Моделювання | Інформація і дані |" in md, md
    assert "| 3 |  | Розділ 2. Бази даних | Що таке БД |" in md, md


@case("ktp_to_md: docx без колонки №, розділ у колонці теми")
def _():
    import docx
    d = docx.Document()
    t = d.add_table(rows=1, cols=2)
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Тема", "Години"
    for a, b in [("Розділ 1. Алгоритми", ""), ("Що таке алгоритм", "1"), ("Виконавці", "1")]:
        r = t.add_row().cells
        r[0].text, r[1].text = a, b
    f = tmp / "ktp.docx"
    d.save(f)
    md = run(S / "ktp_to_md.py", f)
    assert "Уроків: 2" in md, md
    assert "| 2 |  | Розділ 1. Алгоритми | Виконавці | 1 |" in md, md


@case("make_pptx: усі типи слайдів, попередження про питання без відповіді")
def _():
    spec = {"theme": {"primary": "123456"}, "slides": [
        {"type": "title", "title": "Посилання в таблицях", "subtitle": "10 клас"},
        {"type": "problem", "title": "Ціна помилки", "text": "Скопіював формулу — і все зламалось.",
         "bullets": ["Чому?"]},
        {"type": "question", "title": "Питання", "question": "Що змінилось у формулі?", "hint": "Дивись на адресу"},
        {"type": "answer", "title": "Відповідь", "answer": "Адреса зсунулась", "bullets": ["Відносні посилання"]},
        {"type": "two_columns", "title": "Порівняння", "left": {"heading": "A2", "bullets": ["рухається"]},
         "right": {"heading": "$A$2", "bullets": ["стоїть"]}},
        {"type": "table", "title": "Типи", "rows": [["Вигляд", "Що фіксує"], ["A2", "нічого"], ["$A$2", "все"]]},
        {"type": "code", "title": "Формула", "code": "=C2*$B$1", "caption": "F4 перемикає тип"},
        {"type": "bullets", "title": "Підсумок", "bullets": ["a", ["b", "c"]], "notes": "для вчителя"},
        {"type": "question", "title": "Ще питання", "question": "Без відповіді?"},
        {"type": "task", "title": "Практика", "bullets": ["Завдання в Classroom"]},
    ]}
    j = tmp / "slides.json"
    j.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    out = run(S / "make_pptx.py", j, tmp / "p.pptx")
    assert "10 слайдів" in out, out
    assert "Слайд 9 — питання" in out, out
    txt = run(S / "extract_text.py", tmp / "p.pptx")
    assert "=== Слайд 10 ===" in txt and "[Нотатки] для вчителя" in txt and "$A$2 | все" in txt, txt


@case("check_lesson: правильний урок проходить, зламаний — ні")
def _():
    import openpyxl
    good = tmp / "lessons" / "10-А" / "Урок 05 - Посилання"
    good.mkdir(parents=True)
    (good / "Бриф.md").write_text("# Бриф", encoding="utf-8")
    (good / "Джерела.md").write_text(
        "| № | Твердження | Де | Джерело |\n|---|---|---|---|\n| 1 | F4 | слайд 3 | ПЕРЕВІРИТИ |\n",
        encoding="utf-8")
    (good / "Відповіді (для вчителя).txt").write_text("1) 1125", encoding="utf-8")
    (good / "Завдання Classroom.txt").write_text(
        "Прайс\n\nЗавдання 1 (4 бали). Порахуй.\nЗавдання 2 (10 балів). Скопіюй.\n\nРазом: 14 балів.\n",
        encoding="utf-8")
    (tmp / "p.pptx").replace(good / "Презентація.pptx")
    (good / "Інтерактивний урок.html").write_text(
        "<html><body><a href='https://mon.gov.ua'>МОН</a><script>let x=1;</script></body></html>",
        encoding="utf-8")
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=1+1"
    wb.save(good / "Стартова таблиця.xlsx")
    out = run(S / "check_lesson.py", good)
    assert "разом 14 балів — сходиться" in out and "«ПЕРЕВІРИТИ»: 1" in out, out
    assert "Технічна перевірка пройдена" in out, out

    bad = tmp / "bad"
    bad.mkdir()
    (bad / "Конспект.md").write_text("x", encoding="utf-8")
    (bad / "Завдання Classroom.txt").write_text(
        "**Робота**\nЗавдання 1 (4 бали).\nЗавдання 2 (5 балів).\nРазом: 10 балів.\n", encoding="utf-8")
    (bad / "Інтерактивний урок.html").write_text(
        "<script src='https://cdn.example.com/x.js'></script><script>localStorage.x=1</script>",
        encoding="utf-8")
    out = run(S / "check_lesson.py", bad, expect=1)
    for s in ["немає файлу «Бриф.md»", "сума балів за завданнями 9", "зовнішні ресурси", "Markdown",
              "сховище браузера"]:
        assert s in out, (s, out)


@case("check_lesson: урок без Classroom — Завдання.md і роздатка; витік відповіді в роздатці")
def _():
    import docx
    d = tmp / "lessons" / "7" / "Урок 03 - Клітина"
    d.mkdir(parents=True)
    (d / "Бриф.md").write_text("# Бриф", encoding="utf-8")
    (d / "Джерела.md").write_text("| № | Т | Де | Дж |\n|---|---|---|---|\n| 1 | x | y | z |\n", encoding="utf-8")
    (d / "Відповіді (для вчителя).txt").write_text("1) ядро", encoding="utf-8")
    (d / "Конспект.md").write_text("# План", encoding="utf-8")
    (d / "Завдання.md").write_text(
        "## Завдання на урок\n\n**Завдання 1 (3 бали).** Підпиши частини клітини (на роздатці).\n"
        "- Завдання 2 (2 бали). Усно: чим рослинна клітина відрізняється?\n\nРазом: 5 балів.\n", encoding="utf-8")
    h = docx.Document()
    h.add_paragraph("Прізвище, ім'я ____ Клас ____")
    h.add_paragraph("Завдання 1 (3 бали). Підпиши частини клітини.")
    h.add_paragraph("Відповідь: ______________")
    h.add_paragraph("Разом: 3 бали.")
    h.save(d / "Роздатка.docx")
    out = run(S / "check_lesson.py", d)
    assert "Завдання.md: 2 завдань, разом 5 балів — сходиться" in out, out
    assert "Технічна перевірка пройдена" in out and "немає файлу завдань" not in out, out

    h.add_paragraph("Відповідь: ядро, цитоплазма, мембрана")
    h.save(d / "Роздатка.docx")
    out = run(S / "check_lesson.py", d, expect=1)
    assert "у роздатці є відповідь" in out, out

    (d / "Роздатка.docx").unlink()
    (d / "Завдання.md").unlink()
    out = run(S / "check_lesson.py", d)
    assert "немає файлу завдань для учнів" in out, out


@case("extract_text: xlsx показує формули і pdf попереджає про скан")
def _():
    out = run(S / "extract_text.py", tmp / "lessons" / "10-А" / "Урок 05 - Посилання" / "Стартова таблиця.xlsx")
    assert "A1: =1+1" in out, out
    from pypdf import PdfWriter
    w = PdfWriter()
    w.add_blank_page(width=595, height=842)
    with open(tmp / "scan.pdf", "wb") as f:
        w.write(f)
    out = run(S / "extract_text.py", tmp / "scan.pdf", "--pages", "1")
    assert "схоже на скан" in out, out


@case("check_web_textbook: правильна сторінка проходить, зламана — ні")
def _():
    d = tmp / "textbooks" / "web" / "7"
    d.mkdir(parents=True)
    (d / "Урок 03 - Клітина.md").write_text(
        "# Урок 03: Будова клітини\n\n## Зміст\n\nКлітина — одиниця життя [S1]. Ядро є не у всіх [S1, S2]. "
        "Щось сумнівне [ПЕРЕВІРИТИ].\n\n## Джерела\n\n"
        "| ID | Назва | URL | Рівень | Що звідти взято | Відкрито | Якір (дослівно, до 25 слів) |\n"
        "|---|---|---|---|---|---|---|\n"
        "| S1 | ЕСУ: Клітина | https://esu.com.ua/article-1 | B | визначення | 2026-12-07 | «клітина — елементарна одиниця» |\n"
        "| S2 | Програма МОН | https://mon.gov.ua/x | A | обсяг | 2026-12-07 | «будова клітини» |\n",
        encoding="utf-8")
    out = run(S / "check_web_textbook.py", d)
    assert "джерел 2 (A:1, B:1), «ПЕРЕВІРИТИ»: 1" in out and "перевірка пройдена" in out, out

    (d / "Урок 04 - Зле.md").write_text(
        "# Урок 04: Тканини\n\nТканини [S1] і органи [S3].\n\n## Джерела\n\n"
        "| ID | Назва | URL | Рівень | Якір |\n|---|---|---|---|---|\n"
        "| S1 | Блог | не знаю | D | |\n| S2 | Вікі | https://uk.wikipedia.org/wiki/X | Z | «x y z» |\n",
        encoding="utf-8")
    out = run(S / "check_web_textbook.py", d, expect=1)
    for s in ["[S3], але в таблиці", "не схоже на URL", "рівень має бути", "S2 є в таблиці, але в тексті",
              "S1 — немає якоря"]:
        assert s in out, (s, out)


@case("портативність: агенти без Claude-специфічних полів, маніфести валідні")
def _():
    for a in (ROOT / "agents").glob("*.md"):
        fm = a.read_text(encoding="utf-8").split("---")[1]
        keys = {l.split(":")[0].strip() for l in fm.splitlines() if ":" in l}
        assert keys == {"name", "description"}, (a.name, keys)
    for j in [".claude-plugin/plugin.json", ".claude-plugin/marketplace.json", "plugin.json",
              ".agents/plugins/marketplace.json", "gemini-extension.json"]:
        json.loads((ROOT / j).read_text(encoding="utf-8"))
    for sk in (ROOT / "skills").glob("*/SKILL.md"):
        t = sk.read_text(encoding="utf-8")
        assert t.startswith("---\nname: " + sk.parent.name + "\n"), sk
        bare = t.replace("у Claude Code це `${CLAUDE_PLUGIN_ROOT}`", "")
        assert "CLAUDE_PLUGIN_ROOT" not in bare and "/urok-kit:" not in bare, sk


print(f"\n{'Усе гаразд' if not failed else f'Провалено: {failed}'}  (тимчасові файли: {tmp})")
sys.exit(1 if failed else 0)
