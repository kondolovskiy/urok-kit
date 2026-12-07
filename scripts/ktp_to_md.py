#!/usr/bin/env python3
"""Перетворює КТП (.xlsx / .docx / .csv) на нормалізовану markdown-таблицю.

Використання:
    python3 ktp_to_md.py "КТП 10 клас.xlsx" --out ktp/10-А.md [--sheet "Аркуш1"]

Що робить:
- шукає рядок заголовків, у якому є колонка з «тема» (або «topic»);
- визначає колонки № / дата / тема / години / примітки / розділ, якщо вони є;
- рядки, де заповнено лише одну клітинку зі словом «розділ», «тема N.», «модуль»
  чи «семестр», вважає заголовками розділів і переносить назву розділу в кожен урок;
- нумерує уроки, якщо колонки № немає.

Результат треба звірити з оригіналом: структури КТП бувають дуже різні.
"""
import argparse
import csv
import re
import sys
from pathlib import Path

SECTION_RE = re.compile(r"^\s*(розділ|модуль|семестр|частина|section|unit|chapter)\b", re.I)
HEADER_KEYS = {
    "num": ["№", "n", "no", "номер", "#", "урок"],
    "date": ["дата", "date"],
    "topic": ["тема", "topic", "зміст"],
    "hours": ["год", "hours"],
    "section": ["розділ", "модуль", "section", "unit"],
    "notes": ["примітк", "дз", "домашн", "notes", "homework"],
}


def clean(v):
    if v is None:
        return ""
    s = str(v).replace("\n", " ").replace("|", "/").strip()
    s = re.sub(r"\s+", " ", s)
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d{4}-\d{2}-\d{2} 00:00:00", s):
        s = s[:10]
    return s


def read_rows(path, sheet=None):
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        return [[clean(c) for c in row] for row in ws.iter_rows(values_only=True)]
    if ext == ".docx":
        import docx
        d = docx.Document(str(path))
        if not d.tables:
            sys.exit("У .docx немає таблиць.")
        # Беремо найбільшу таблицю (зазвичай це КТП); суміжні таблиці з тим самим
        # числом колонок склеюємо — Word часто розриває одну таблицю на кілька.
        tables = sorted(d.tables, key=lambda t: len(t.rows), reverse=True)
        ncols = len(tables[0].columns)
        rows = []
        for t in d.tables:
            if len(t.columns) != ncols:
                continue
            for r in t.rows:
                cells = []
                prev = None
                for c in r.cells:
                    # об'єднані клітинки python-docx повертає кілька разів
                    txt = clean(c.text)
                    cells.append("" if c._tc is prev else txt)
                    prev = c._tc
                rows.append(cells)
        return rows
    if ext in (".csv", ".tsv"):
        delim = "\t" if ext == ".tsv" else None
        with open(path, encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096)
            f.seek(0)
            if delim is None:
                try:
                    delim = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
                except csv.Error:
                    delim = ","
            return [[clean(c) for c in row] for row in csv.reader(f, delimiter=delim)]
    sys.exit(f"Непідтримуваний формат: {ext}. Збережи КТП як .xlsx, .docx або .csv.")


def find_header(rows):
    for i, row in enumerate(rows[:40]):
        low = [c.lower() for c in row if c]
        # Рядок заголовків: щонайменше 2 заповнені клітинки, і одна з них — коротка назва колонки
        # з «тема» (щоб не спіймати назву документа «Календарно-тематичне планування»).
        if len(set(low)) >= 2 and any(
                re.search(rf"(^|\s){k}", c) and len(c) <= 40 for c in low for k in HEADER_KEYS["topic"]):
            return i
    return None


def map_columns(header):
    cols = {}
    low = [c.lower() for c in header]
    for key in ["topic", "date", "hours", "notes", "section", "num"]:
        for j, c in enumerate(low):
            if j in cols.values() or not c:
                continue
            words = HEADER_KEYS[key]
            if key == "num":
                hit = c in words or c.startswith("№") or c.startswith("n ")
            else:
                hit = any(w in c for w in words)
            if hit:
                cols[key] = j
                break
    return cols


def convert(rows):
    h = find_header(rows)
    if h is None:
        sys.exit("Не знайшов рядка заголовків з колонкою «Тема». Перевір файл або вкажи --sheet.")
    cols = map_columns(rows[h])
    t = cols["topic"]
    section = ""
    lessons = []
    for row in rows[h + 1:]:
        row = row + [""] * (len(rows[h]) - len(row))
        filled = [c for c in row if c]
        if not filled:
            continue
        uniq = list(dict.fromkeys(filled))
        num = row[cols["num"]] if "num" in cols else ""
        topic = row[t]
        # Заголовок розділу: в рядку одне значення (часто об'єднана клітинка) і
        # або воно починається зі слова «Розділ/Модуль/...», або стоїть не в колонці теми.
        if len(uniq) == 1 and not re.fullmatch(r"\d+", num):
            if SECTION_RE.match(uniq[0]) or not topic:
                section = uniq[0]
                continue
        if not topic:
            continue
        if SECTION_RE.match(topic) and not re.fullmatch(r"\d+", num):
            section = topic
            continue
        lessons.append({
            "num": num,
            "date": row[cols["date"]] if "date" in cols else "",
            "section": row[cols["section"]] if "section" in cols and row[cols["section"]] else section,
            "topic": topic,
            "hours": row[cols["hours"]] if "hours" in cols else "",
            "notes": row[cols["notes"]] if "notes" in cols else "",
        })
    # Нумерація, якщо її немає або вона нечислова
    if not any(re.fullmatch(r"\d+", l["num"]) for l in lessons):
        for i, l in enumerate(lessons, 1):
            l["num"] = str(i)
    return lessons, cols


def to_markdown(lessons, source_name):
    out = [
        f"# КТП (джерело: {source_name})",
        "",
        f"Уроків: {len(lessons)}. Згенеровано ktp_to_md.py — звір з оригіналом.",
        "",
        "| № | Дата | Розділ | Тема | Год | Примітки |",
        "|---|---|---|---|---|---|",
    ]
    for l in lessons:
        out.append(f"| {l['num']} | {l['date']} | {l['section']} | {l['topic']} | {l['hours']} | {l['notes']} |")
    return "\n".join(out) + "\n"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--out", help="куди зберегти .md (інакше — у stdout)")
    ap.add_argument("--sheet", help="назва аркуша Excel")
    a = ap.parse_args()
    path = Path(a.file)
    lessons, cols = convert(read_rows(path, a.sheet))
    md = to_markdown(lessons, path.name)
    if a.out:
        Path(a.out).parent.mkdir(parents=True, exist_ok=True)
        Path(a.out).write_text(md, encoding="utf-8")
        found = ", ".join(sorted(cols)) or "—"
        print(f"OK: {len(lessons)} уроків → {a.out}. Розпізнані колонки: {found}")
    else:
        sys.stdout.write(md)


if __name__ == "__main__":
    main()
