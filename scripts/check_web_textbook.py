#!/usr/bin/env python3
"""Технічна перевірка сторінок веб-довідника (без ШІ). Запускають скіл web-textbook і агент source-researcher.

Використання:
    python3 check_web_textbook.py "textbooks/web/10-А"            # усі файли в папці
    python3 check_web_textbook.py "textbooks/web/10-А/Урок 05 - Посилання.md"

Перевіряє кожен файл «Урок *.md»:
- є заголовок «# Урок NN: ...» і розділ «## Джерела» з таблицею;
- у кожного джерела є ID (S1, S2…), URL http(s) і рівень A/B/C/D;
- кожне [Sn] у тексті є в таблиці, і кожне джерело з таблиці використано в тексті;
- рахує «ПЕРЕВІРИТИ» і джерела за рівнями;
- попереджає, якщо немає якоря або всі джерела рівня D.
Код виходу 1, якщо є ПОМИЛКИ (попередження не впливають).
"""
import re
import sys
from pathlib import Path

errors, warns, info = [], [], []


def split_row(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def check_file(p):
    t = p.read_text(encoding="utf-8")
    name = p.name
    if not re.search(r"^# Урок \d+", t, re.M):
        warns.append(f"{name}: немає заголовка «# Урок NN: тема»")

    m = re.search(r"^## Джерела\s*$", t, re.M)
    if not m:
        errors.append(f"{name}: немає розділу «## Джерела»")
        return
    body, tail = t[: m.start()], t[m.end():]
    nxt = re.search(r"^## ", tail, re.M)
    table = tail[: nxt.start()] if nxt else tail
    rows = [l for l in table.splitlines() if l.strip().startswith("|")]
    if len(rows) < 3:
        if "Надійних джерел не знайдено" in t:
            warns.append(f"{name}: джерел немає (позначено «Надійних джерел не знайдено»)")
        else:
            errors.append(f"{name}: таблиця джерел порожня")
        return
    header = [h.lower() for h in split_row(rows[0])]

    def col(*keys):
        for i, h in enumerate(header):
            if any(k in h for k in keys):
                return i
        return None

    ci, cu, cl, ca = col("id"), col("url"), col("рівень"), col("якір")
    if ci is None or cu is None:
        errors.append(f"{name}: у таблиці джерел немає колонок ID і URL")
        return

    ids, levels = set(), {}
    for r in rows[2:]:
        c = split_row(r)
        if len(c) <= max(ci, cu):
            errors.append(f"{name}: неповний рядок у таблиці джерел: {r.strip()[:60]}")
            continue
        sid = c[ci]
        if not re.fullmatch(r"S\d+", sid):
            errors.append(f"{name}: дивний ID джерела «{sid}» (має бути S1, S2…)")
            continue
        if sid in ids:
            errors.append(f"{name}: ID {sid} повторюється")
        ids.add(sid)
        url = c[cu]
        if not re.fullmatch(r"<?https?://[^\s/]+\.[^\s]+>?", url):
            errors.append(f"{name}: {sid} — не схоже на URL: «{url[:60]}»")
        if cl is not None and len(c) > cl:
            lv = c[cl].strip().upper()[:1]
            if lv not in "ABCD" or not lv:
                errors.append(f"{name}: {sid} — рівень має бути A, B, C або D, а не «{c[cl]}»")
            else:
                levels[sid] = lv
        if ca is not None and (len(c) <= ca or len(c[ca].strip(" «»\"-—")) < 3):
            warns.append(f"{name}: {sid} — немає якоря (цитати для перевірки)")

    used = set()
    for grp in re.findall(r"\[(S\d+(?:\s*,\s*S\d+)*)\]", body):
        used.update(s.strip() for s in grp.split(","))
    for s in sorted(used - ids, key=lambda x: int(x[1:])):
        errors.append(f"{name}: у тексті є [{s}], але в таблиці джерел його немає")
    for s in sorted(ids - used, key=lambda x: int(x[1:])):
        warns.append(f"{name}: джерело {s} є в таблиці, але в тексті не використане")

    if levels and set(levels.values()) == {"D"}:
        warns.append(f"{name}: усі джерела рівня D — фактам не можна довіряти без перевірки")
    check = len(re.findall(r"ПЕРЕВІРИТИ", body))
    by = {k: sum(v == k for v in levels.values()) for k in "ABCD"}
    lv = ", ".join(f"{k}:{n}" for k, n in by.items() if n)
    info.append(f"{name}: джерел {len(ids)} ({lv or 'рівні не вказано'}), «ПЕРЕВІРИТИ»: {check}")


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    p = Path(sys.argv[1])
    if p.is_dir():
        files = sorted(f for f in p.glob("*.md") if f.name.startswith("Урок"))
        if not files:
            sys.exit(f"У {p} немає файлів «Урок *.md»")
    elif p.is_file():
        files = [p]
    else:
        sys.exit(f"Немає такого шляху: {p}")
    for f in files:
        check_file(f)

    for title, items in (("ПОМИЛКИ", errors), ("ПОПЕРЕДЖЕННЯ", warns), ("ІНФО", info)):
        if items:
            print(f"## {title}")
            for i in items:
                print("-", i)
    if not errors:
        print(f"\nВеб-довідник: технічна перевірка пройдена ({len(files)} файл(ів)).")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
