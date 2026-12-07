#!/usr/bin/env python3
"""Збирає .pptx зі специфікації slides.json. Презентацію можна імпортувати в Google Slides.

Використання:
    python3 make_pptx.py slides.json "Презентація.pptx"

Формат slides.json:
{
  "theme": {                      # необов'язково; кольори hex без #
    "primary": "1F3A5F", "accent": "F2A541", "background": "FFFFFF",
    "text": "222222", "font": "Calibri"
  },
  "slides": [
    {"type": "title",       "title": "...", "subtitle": "..."},
    {"type": "problem",     "title": "...", "text": "ситуація/задача", "bullets": ["..."]},
    {"type": "bullets",     "title": "...", "bullets": ["пункт", ["підпункт", "підпункт"], "пункт"]},
    {"type": "two_columns", "title": "...",
        "left":  {"heading": "...", "bullets": ["..."]},
        "right": {"heading": "...", "bullets": ["..."]}},
    {"type": "table",       "title": "...", "rows": [["Заголовок 1", "Заголовок 2"], ["a", "b"]]},
    {"type": "code",        "title": "...", "code": "print('hi')", "caption": "..."},
    {"type": "question",    "title": "...", "question": "питання до класу", "hint": "..."},
    {"type": "answer",      "title": "...", "answer": "головна відповідь", "bullets": ["..."]},
    {"type": "task",        "title": "...", "bullets": ["що робимо на практиці"]}
  ]
}
Кожен слайд може мати "notes" — нотатки доповідача (для вчителя).
Слайд "question" ніколи не містить відповіді: відповідь — на наступному слайді "answer".
Списки: до 6 пунктів на слайд, інакше скрипт попередить.
"""
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

W, H = Inches(13.333), Inches(7.5)
DEFAULT_THEME = {"primary": "1F3A5F", "accent": "F2A541", "background": "FFFFFF",
                 "text": "222222", "font": "Calibri"}
warnings = []


def rgb(h):
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


class Builder:
    def __init__(self, theme):
        self.t = {**DEFAULT_THEME, **(theme or {})}
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = W, H
        self.blank = self.prs.slide_layouts[6]

    # ---------- примітиви ----------
    def new_slide(self, spec):
        s = self.prs.slides.add_slide(self.blank)
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = rgb(self.t["background"])
        if spec.get("notes"):
            s.notes_slide.notes_text_frame.text = spec["notes"]
        return s

    def rect(self, s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        r = s.shapes.add_shape(shape, x, y, w, h)
        r.fill.solid()
        r.fill.fore_color.rgb = rgb(color)
        r.line.fill.background()
        r.shadow.inherit = False
        return r

    def text(self, s, x, y, w, h, txt, size=20, bold=False, color=None, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, font=None):
        tb = s.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        lines = str(txt).split("\n")
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            r = p.add_run()
            r.text = line
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.name = font or self.t["font"]
            r.font.color.rgb = rgb(color or self.t["text"])
        return tb

    def bullets(self, s, x, y, w, h, items, size=22, title_for_warning=""):
        flat = [i for i in items if not isinstance(i, list)]
        if len(flat) > 6:
            warnings.append(f"«{title_for_warning}»: {len(flat)} пунктів (рекомендовано до 6)")
        tb = s.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        first = True

        def add(line, level):
            nonlocal first
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.level = level
            p.space_after = Pt(8)
            r = p.add_run()
            r.text = ("• " if level == 0 else "– ") + str(line)
            r.font.size = Pt(size - 3 * level)
            r.font.name = self.t["font"]
            r.font.color.rgb = rgb(self.t["text"])

        for it in items:
            if isinstance(it, list):
                for sub in it:
                    add(sub, 1)
            else:
                add(it, 0)
        return tb

    def header(self, s, title, color=None):
        self.rect(s, 0, 0, W, Inches(1.2), color or self.t["primary"])
        self.rect(s, 0, Inches(1.2), W, Inches(0.08), self.t["accent"])
        self.text(s, Inches(0.6), Inches(0.15), Inches(12.1), Inches(0.95), title, size=32, bold=True,
                  color="FFFFFF", anchor=MSO_ANCHOR.MIDDLE)

    # ---------- типи слайдів ----------
    def s_title(self, sp):
        s = self.new_slide(sp)
        self.rect(s, 0, 0, W, H, self.t["primary"])
        self.rect(s, Inches(0.6), Inches(4.1), Inches(2.5), Inches(0.1), self.t["accent"])
        self.text(s, Inches(0.6), Inches(1.6), Inches(12), Inches(2.4), sp.get("title", ""), size=44,
                  bold=True, color="FFFFFF", anchor=MSO_ANCHOR.BOTTOM)
        if sp.get("subtitle"):
            self.text(s, Inches(0.6), Inches(4.4), Inches(12), Inches(1.5), sp["subtitle"], size=24,
                      color="FFFFFF")

    def s_bullets(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", ""))
        self.bullets(s, Inches(0.8), Inches(1.7), Inches(11.7), Inches(5.4), sp.get("bullets", []),
                     title_for_warning=sp.get("title", ""))

    def s_problem(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", "Проблема"))
        box = self.rect(s, Inches(0.8), Inches(1.7), Inches(11.7), Inches(2.4), "FFF4E0",
                        MSO_SHAPE.ROUNDED_RECTANGLE)
        box.line.color.rgb = rgb(self.t["accent"])
        box.line.width = Pt(2.5)
        self.text(s, Inches(1.1), Inches(1.85), Inches(11.1), Inches(2.1), sp.get("text", ""), size=24,
                  anchor=MSO_ANCHOR.MIDDLE)
        if sp.get("bullets"):
            self.bullets(s, Inches(0.8), Inches(4.4), Inches(11.7), Inches(2.8), sp["bullets"],
                         title_for_warning=sp.get("title", ""))

    def s_two_columns(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", ""))
        for i, key in enumerate(["left", "right"]):
            col = sp.get(key, {})
            x = Inches(0.6 + i * 6.2)
            self.rect(s, x, Inches(1.6), Inches(5.9), Inches(0.7),
                      self.t["accent"] if i else self.t["primary"])
            self.text(s, x + Inches(0.2), Inches(1.6), Inches(5.5), Inches(0.7), col.get("heading", ""),
                      size=22, bold=True, color="FFFFFF", anchor=MSO_ANCHOR.MIDDLE)
            self.bullets(s, x + Inches(0.1), Inches(2.5), Inches(5.7), Inches(4.7), col.get("bullets", []),
                         size=20, title_for_warning=sp.get("title", ""))

    def s_table(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", ""))
        rows = sp.get("rows", [])
        if not rows:
            warnings.append(f"«{sp.get('title','')}»: порожня таблиця")
            return
        ncols = max(len(r) for r in rows)
        size = 18 if len(rows) <= 6 else 14
        shape = s.shapes.add_table(len(rows), ncols, Inches(0.6), Inches(1.7), Inches(12.1),
                                   Inches(0.6) * len(rows))
        tbl = shape.table
        for i, r in enumerate(rows):
            for j in range(ncols):
                cell = tbl.cell(i, j)
                cell.text = str(r[j]) if j < len(r) else ""
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(size)
                        run.font.name = self.t["font"]
                        run.font.bold = i == 0
                        run.font.color.rgb = rgb("FFFFFF" if i == 0 else self.t["text"])
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(self.t["primary"] if i == 0 else
                                               ("F3F5F8" if i % 2 else "FFFFFF"))

    def s_code(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", ""))
        self.rect(s, Inches(0.8), Inches(1.7), Inches(11.7), Inches(4.6), "1E1E1E",
                  MSO_SHAPE.ROUNDED_RECTANGLE)
        self.text(s, Inches(1.1), Inches(1.9), Inches(11.1), Inches(4.2), sp.get("code", ""), size=20,
                  color="E6E6E6", font="Consolas")
        if sp.get("caption"):
            self.text(s, Inches(0.8), Inches(6.5), Inches(11.7), Inches(0.8), sp["caption"], size=18)

    def s_question(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", "Питання"))
        badge = self.rect(s, Inches(0.8), Inches(2.2), Inches(1.6), Inches(1.6), self.t["accent"],
                          MSO_SHAPE.OVAL)
        badge.text_frame.text = "?"
        p = badge.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.runs[0].font.size = Pt(66)
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = rgb("FFFFFF")
        self.text(s, Inches(2.8), Inches(1.9), Inches(9.8), Inches(2.4), sp.get("question", ""), size=32,
                  bold=True, anchor=MSO_ANCHOR.MIDDLE)
        if sp.get("hint"):
            self.text(s, Inches(2.8), Inches(4.6), Inches(9.8), Inches(1.5), "Підказка: " + sp["hint"],
                      size=20, color="666666")

    def s_answer(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", "Відповідь"))
        self.rect(s, Inches(0.8), Inches(1.7), Inches(0.15), Inches(1.5), self.t["accent"])
        self.text(s, Inches(1.2), Inches(1.7), Inches(11.3), Inches(1.5), sp.get("answer", ""), size=28,
                  bold=True, anchor=MSO_ANCHOR.MIDDLE)
        if sp.get("bullets"):
            self.bullets(s, Inches(0.8), Inches(3.5), Inches(11.7), Inches(3.7), sp["bullets"],
                         title_for_warning=sp.get("title", ""))

    def s_task(self, sp):
        s = self.new_slide(sp)
        self.header(s, sp.get("title", "Практика"), color=self.t["accent"])
        self.bullets(s, Inches(0.8), Inches(1.7), Inches(11.7), Inches(5.4), sp.get("bullets", []),
                     title_for_warning=sp.get("title", ""))

    def build(self, slides):
        for i, sp in enumerate(slides, 1):
            kind = sp.get("type", "bullets")
            fn = getattr(self, "s_" + kind, None)
            if fn is None:
                sys.exit(f"Слайд {i}: невідомий тип «{kind}»")
            fn(sp)
            if kind == "question" and i < len(slides) and slides[i].get("type") != "answer":
                warnings.append(f"Слайд {i} — питання, але наступний слайд не «answer»")


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    spec = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    slides = spec.get("slides", spec if isinstance(spec, list) else [])
    if not slides:
        sys.exit("У slides.json немає слайдів.")
    b = Builder(spec.get("theme") if isinstance(spec, dict) else None)
    b.build(slides)
    b.prs.save(sys.argv[2])
    print(f"OK: {len(slides)} слайдів → {sys.argv[2]}")
    for w in warnings:
        print("УВАГА:", w)


if __name__ == "__main__":
    main()
