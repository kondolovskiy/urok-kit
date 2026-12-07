#!/usr/bin/env python3
"""Дістає текст із файлів уроку для перевірки: .pptx, .docx, .xlsx, .pdf, .html, .txt, .md.

Використання:
    python3 extract_text.py <файл> [--pages 1-15]   # --pages лише для PDF

Для .pptx показує номер слайда і нотатки доповідача; для .xlsx — аркуші й адреси
клітинок разом із формулами (не лише значеннями).
"""
import argparse
import re
import sys
from pathlib import Path


def pptx_text(p):
    from pptx import Presentation
    prs = Presentation(str(p))
    out = []
    for i, s in enumerate(prs.slides, 1):
        out.append(f"=== Слайд {i} ===")
        for sh in s.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                out.append(sh.text_frame.text.strip())
            if getattr(sh, "has_table", False) and sh.has_table:
                for r in sh.table.rows:
                    out.append(" | ".join(c.text for c in r.cells))
        if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip():
            out.append("[Нотатки] " + s.notes_slide.notes_text_frame.text.strip())
    return "\n".join(out)


def docx_text(p):
    import docx
    d = docx.Document(str(p))
    out = [para.text for para in d.paragraphs if para.text.strip()]
    for ti, t in enumerate(d.tables, 1):
        out.append(f"=== Таблиця {ti} ===")
        for r in t.rows:
            out.append(" | ".join(c.text.strip() for c in r.cells))
    return "\n".join(out)


def xlsx_text(p):
    import openpyxl
    wb_f = openpyxl.load_workbook(p, data_only=False)
    wb_v = openpyxl.load_workbook(p, data_only=True)
    out = []
    for ws in wb_f.worksheets:
        wv = wb_v[ws.title]
        out.append(f"=== Аркуш «{ws.title}» ({ws.max_row}×{ws.max_column}) ===")
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                v = wv[c.coordinate].value
                if isinstance(c.value, str) and c.value.startswith("="):
                    out.append(f"{c.coordinate}: {c.value}  → {v if v is not None else '(не пораховано)'}")
                else:
                    out.append(f"{c.coordinate}: {c.value}")
    return "\n".join(out)


def pdf_text(p, pages=None):
    from pypdf import PdfReader
    r = PdfReader(str(p))
    n = len(r.pages)
    a, b = 1, n
    if pages:
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", pages)
        if not m:
            sys.exit("--pages має бути на кшталт 5 або 5-12")
        a = int(m.group(1))
        b = int(m.group(2) or a)
    out = [f"PDF: {n} сторінок"]
    empty = 0
    for i in range(max(1, a), min(n, b) + 1):
        t = (r.pages[i - 1].extract_text() or "").strip()
        if len(t) < 20:
            empty += 1
        out.append(f"=== Сторінка PDF {i} ===\n{t}")
    total = min(n, b) - max(1, a) + 1
    if total and empty / total > 0.5:
        out.append(f"\nУВАГА: на {empty}/{total} сторінках майже немає тексту — схоже на скан. "
                   "Читай сторінки як зображення (Read з параметром pages).")
    return "\n".join(out)


def html_text(p):
    raw = Path(p).read_text(encoding="utf-8", errors="replace")
    raw = re.sub(r"<(script|style)\b.*?</\1>", " ", raw, flags=re.S | re.I)
    txt = re.sub(r"<[^>]+>", " ", raw)
    return re.sub(r"\s+\n", "\n", re.sub(r"[ \t]+", " ", txt)).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--pages")
    a = ap.parse_args()
    p = Path(a.file)
    ext = p.suffix.lower()
    fn = {".pptx": pptx_text, ".docx": docx_text, ".xlsx": xlsx_text, ".xlsm": xlsx_text,
          ".html": html_text, ".htm": html_text}.get(ext)
    if ext == ".pdf":
        print(pdf_text(p, a.pages))
    elif fn:
        print(fn(p))
    elif ext in (".txt", ".md", ".json", ".csv"):
        print(p.read_text(encoding="utf-8"))
    else:
        sys.exit(f"Невідомий формат: {ext}")


if __name__ == "__main__":
    main()
