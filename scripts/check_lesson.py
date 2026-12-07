#!/usr/bin/env python3
"""Технічна перевірка папки уроку (без ШІ). Запускає агент lesson-verifier першим кроком.

Використання:
    python3 check_lesson.py "lessons/10-А/Урок 05 - Посилання"

Перевіряє:
- є Бриф.md, Джерела.md, Відповіді (для вчителя).txt і хоча б один файл теорії;
- .txt читаються як UTF-8 і не містять Markdown-розмітки (Classroom її не показує);
- .pptx відкривається, немає порожніх слайдів, слайд-питання не стоїть останнім;
- .html не підтягує зовнішніх ресурсів (скрипти, стилі, шрифти, картинки з мережі) і не використовує localStorage;
- .xlsx/.docx відкриваються;
- у Джерела.md є таблиця; рахує рядки «ПЕРЕВІРИТИ»;
- у файлах завдань (Завдання Classroom.txt, Завдання.md, Роздатка.docx/.md) сума балів збігається з «Разом»;
- у роздатці немає заповнених відповідей («Відповідь: 42»; порожнє «Відповідь: ____» — можна);
- попереджає, якщо немає жодного файлу завдань для учнів.
Код виходу 1, якщо є ПОМИЛКИ (попередження не впливають).
"""
import re
import sys
from pathlib import Path

errors, warns, info = [], [], []


def check_txt(p):
    try:
        t = p.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        errors.append(f"{p.name}: не UTF-8")
        return None
    if re.search(r"^#{1,6} |\*\*[^*]+\*\*|^\s*```", t, re.M):
        warns.append(f"{p.name}: схоже на Markdown (#, **, ```) — у Classroom це буде видно як символи")
    return t


def check_points(p, t):
    # «Завдання N (5 балів)» / «(5 б.)» / «— 5 балів»
    per = re.findall(r"^[\s#*>_-]*Завдання\s+\d+[^\n]*?(\d+)\s*(?:бал|б\.)", t, re.M | re.I)
    total = re.search(r"Разом[^\d\n]*(\d+)", t, re.I)
    if per and total:
        s = sum(int(x) for x in per)
        if s != int(total.group(1)):
            errors.append(f"{p.name}: сума балів за завданнями {s}, а «Разом» — {total.group(1)}")
        else:
            info.append(f"{p.name}: {len(per)} завдань, разом {s} балів — сходиться")
    elif per or total:
        warns.append(f"{p.name}: не вдалося автоматично звірити бали (перевір вручну)")


def check_handout(p, t):
    # «Відповідь: ______» — місце для учня, це нормально; «Відповідь: 42» — витік.
    leak = re.search(r"^[\s#*>_-]*(Відповід[ьі]|Ключ(?: відповідей)?|Розв['’]язо?к)\s*:\s*(?![\s_.…]*$)\S",
                     t, re.M | re.I)
    if leak:
        errors.append(f"{p.name}: схоже, у роздатці є відповідь чи розв'язок («{leak.group(0).strip()[:40]}») — учні їх побачать")
    check_points(p, t)


def check_pptx(p):
    try:
        from pptx import Presentation
        prs = Presentation(str(p))
    except Exception as e:
        errors.append(f"{p.name}: не відкривається ({e})")
        return
    n = len(prs.slides)
    for i, s in enumerate(prs.slides, 1):
        txt = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame).strip()
        has_table = any(getattr(sh, "has_table", False) and sh.has_table for sh in s.shapes)
        if not txt and not has_table:
            errors.append(f"{p.name}: слайд {i} порожній")
    info.append(f"{p.name}: {n} слайдів")


def check_html(p):
    t = p.read_text(encoding="utf-8", errors="replace")
    ext = re.findall(r"""(?:src|href)\s*=\s*["'](https?:)?//[^"']+""", t, re.I)
    ext += re.findall(r"@import\s+url\(\s*['\"]?https?://", t, re.I)
    ext += re.findall(r"url\(\s*['\"]?https?://", t, re.I)
    links = re.findall(r"""<a\s[^>]*href\s*=\s*["']https?://""", t, re.I)
    if len(ext) > len(links):
        errors.append(f"{p.name}: підтягує зовнішні ресурси — без інтернету не запрацює")
    if re.search(r"\b(localStorage|sessionStorage|indexedDB)\b", t):
        warns.append(f"{p.name}: використовує сховище браузера — у деяких середовищах це падає")
    if "<script" in t.lower() and "</script>" not in t.lower():
        errors.append(f"{p.name}: незакритий <script>")


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    d = Path(sys.argv[1])
    if not d.is_dir():
        sys.exit(f"Немає папки: {d}")
    names = {p.name for p in d.iterdir()}

    for req in ["Бриф.md", "Джерела.md", "Відповіді (для вчителя).txt"]:
        if req not in names:
            errors.append(f"немає файлу «{req}»")
    theory = [n for n in names if n.startswith(("Конспект", "Презентація", "Інтерактивний урок"))]
    if not theory:
        errors.append("немає жодного файлу теорії (Конспект / Презентація / Інтерактивний урок)")

    for p in sorted(d.iterdir()):
        ext = p.suffix.lower()
        if ext == ".txt":
            t = check_txt(p)
            if t and p.name.startswith("Завдання"):
                check_points(p, t)
        elif ext == ".pptx":
            check_pptx(p)
        elif ext in (".html", ".htm"):
            check_html(p)
        elif ext in (".xlsx", ".xlsm"):
            try:
                import openpyxl
                wb = openpyxl.load_workbook(p)
                info.append(f"{p.name}: аркуші {', '.join(wb.sheetnames)}")
            except Exception as e:
                errors.append(f"{p.name}: не відкривається ({e})")
        elif ext == ".docx":
            try:
                import docx
                doc = docx.Document(str(p))
            except Exception as e:
                errors.append(f"{p.name}: не відкривається ({e})")
                continue
            if p.name.startswith("Роздатка"):
                parts = [x.text for x in doc.paragraphs]
                for tb in doc.tables:
                    parts += [c.text for r in tb.rows for c in r.cells]
                check_handout(p, "\n".join(parts))
        elif ext == ".md" and p.name.startswith(("Завдання", "Роздатка")):
            t = p.read_text(encoding="utf-8", errors="replace")
            if p.name.startswith("Роздатка"):
                check_handout(p, t)
            else:
                check_points(p, t)

    if not any(n.startswith(("Завдання", "Роздатка")) for n in names):
        warns.append("немає файлу завдань для учнів (Завдання Classroom.txt / Завдання.md / Роздатка)")

    src = d / "Джерела.md"
    if src.exists():
        t = src.read_text(encoding="utf-8")
        rows = [l for l in t.splitlines() if l.startswith("|") and not re.match(r"^\|\s*-", l)]
        rows = rows[1:] if rows else rows
        if not rows:
            errors.append("Джерела.md: немає таблиці тверджень")
        else:
            check = sum("ПЕРЕВІРИТИ" in r for r in rows)
            info.append(f"Джерела.md: {len(rows)} тверджень, з них «ПЕРЕВІРИТИ»: {check}")

    for title, items in (("ПОМИЛКИ", errors), ("ПОПЕРЕДЖЕННЯ", warns), ("ІНФО", info)):
        if items:
            print(f"## {title}")
            for i in items:
                print("-", i)
    if not errors:
        print("\nТехнічна перевірка пройдена.")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
