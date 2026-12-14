# -*- coding: utf-8 -*-
"""Генератор презентации (PPTX) для защиты проектной работы
«Визуализация многокритериальных задач в условиях риска».

Автор: Али уулу Эшполот
Научный руководитель: Толобаева Кылымкан
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image
import numpy as np

from core import solve
from demo_data import (MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS,
                       STRATEGIES, STRATEGIES_SHORT)

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(BASE, "docs", "figures")
OUT = os.path.join(BASE, "docs", "Презентация_Визуализация_многокритериальных_задач.pptx")

AUTHOR = "Али уулу Эшполот"
SUPERVISOR = "Толобаева Кылымкан"
TITLE = "Визуализация многокритериальных задач в условиях риска"

NAVY = RGBColor(0x1F, 0x4E, 0x79)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
LIGHT = RGBColor(0xEF, 0xF4, 0xFA)
PALE = RGBColor(0xF7, 0xFA, 0xFC)
DARK = RGBColor(0x1C, 0x27, 0x33)
MUTED = RGBColor(0x5B, 0x6B, 0x7C)
RED = RGBColor(0xC0, 0x00, 0x00)
GREEN = RGBColor(0x54, 0x82, 0x35)
PURPLE = RGBColor(0x70, 0x30, 0xA0)
GOLD = RGBColor(0x7F, 0x60, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD9, 0xE2, 0xEC)

A = np.array(MATRIX, dtype=float)
P = np.array(PROBS, dtype=float)
R = solve(MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS)
MU = A @ P
SIGMA = np.sqrt(((A - MU[:, None]) ** 2) @ P)
CV = SIGMA / np.abs(MU)

def n(x, d=2):
    return f"{x:.{d}f}".replace(".", ",")

def signed(x, d=0):
    v = f"{abs(x):.{d}f}".replace(".", ",")
    return ("−" + v) if x < 0 else v

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

def add_slide():
    return prs.slides.add_slide(BLANK)

def rect(slide, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    shp = slide.shapes.add_shape(shape, x, y, w, h)
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line; shp.line.width = Pt(1.2)
    shp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    return shp

def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    return tb, tf

def para(tf, text, size=18, color=DARK, bold=False, italic=False, first=False,
         align=PP_ALIGN.LEFT, space_before=0, space_after=6, font="Calibri", level=0):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.level = level
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    # поддержка **жирного** внутри строки
    parts = text.split("**")
    for i, part in enumerate(parts):
        if not part:
            continue
        r = p.add_run()
        r.text = part
        r.font.size = Pt(size)
        r.font.name = font
        r.font.color.rgb = color
        r.font.bold = bold or (i % 2 == 1)
        r.font.italic = italic
    return p

def slide_header(slide, title, num=None, subtitle=None):
    """Шапка контентного слайда."""
    rect(slide, 0, 0, SW, Inches(0.09), fill=NAVY)
    tb, tf = textbox(slide, Inches(0.55), Inches(0.22), SW - Inches(1.1), Inches(0.7))
    para(tf, title, size=27, color=NAVY, bold=True, first=True, space_after=0)
    if num is not None:
        circ = rect(slide, SW - Inches(1.05), Inches(0.24), Inches(0.52), Inches(0.52),
                    fill=LIGHT, shape=MSO_SHAPE.OVAL)
        tf2 = circ.text_frame; tf2.word_wrap = False
        tf2.margin_left = tf2.margin_right = 0
        para(tf2, str(num), size=15, color=NAVY, bold=True, first=True, align=PP_ALIGN.CENTER, space_after=0)
    yy = Inches(0.95) if subtitle else Inches(0.86)
    rect(slide, Inches(0.55), yy, Inches(1.6), Inches(0.045), fill=BLUE)
    if subtitle:
        tb3, tf3 = textbox(slide, Inches(0.55), yy + Inches(0.08), SW - Inches(1.1), Inches(0.4))
        para(tf3, subtitle, size=14, color=MUTED, first=True, space_after=0)

def footer(slide, idx, total=None):
    tb, tf = textbox(slide, Inches(0.55), SH - Inches(0.44), Inches(9.5), Inches(0.32))
    para(tf, f"{TITLE}  ·  {AUTHOR}", size=10.5, color=MUTED, first=True, space_after=0)
    tb2, tf2 = textbox(slide, SW - Inches(1.15), SH - Inches(0.44), Inches(0.6), Inches(0.32))
    para(tf2, str(idx), size=10.5, color=MUTED, first=True, align=PP_ALIGN.RIGHT, space_after=0)

def bullets(slide, x, y, w, h, items, size=17, color=DARK, gap=7):
    """items: список строк; строки, начинающиеся с '#' — подзаголовок-акцент."""
    tb, tf = textbox(slide, x, y, w, h)
    first = True
    for it in items:
        if it.startswith("#"):
            para(tf, it[1:].strip(), size=size, color=NAVY, bold=True, first=first,
                 space_before=0 if first else 8, space_after=3)
            first = False
        elif it.startswith("-"):
            para(tf, "•  " + it[1:].strip(), size=size, color=color, first=first, space_after=gap)
            first = False
        else:
            para(tf, it, size=size, color=color, first=first, space_after=gap)
            first = False
    return tb

def add_picture_fit(slide, filename, x, y, max_w, max_h, border=True):
    path = os.path.join(FIG, filename)
    w, h = Image.open(path).size
    scale = min(max_w / w, max_h / h)
    pw, ph = int(w * scale), int(h * scale)
    px = int(x + (max_w - pw) / 2)
    py = int(y + (max_h - ph) / 2)
    if border:
        rect(slide, px - Inches(0.06), py - Inches(0.06), pw + Inches(0.12), ph + Inches(0.12),
             fill=WHITE, line=LINE)
    return slide.shapes.add_picture(path, px, py, pw, ph)

def set_col_widths(tbl, widths_in):
    for j, w in enumerate(widths_in):
        tbl.columns[j].width = Inches(w)

def caption(slide, x, y, w, text, size=12.5, color=MUTED):
    tb, tf = textbox(slide, x, y, w, Inches(0.4))
    para(tf, text, size=size, color=color, italic=True, first=True, align=PP_ALIGN.CENTER, space_after=0)

def card(slide, x, y, w, h, title, body, accent=NAVY, title_size=15, body_size=13,
         fill=PALE, title_color=None):
    rect(slide, x, y, w, h, fill=fill, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
    rect(slide, x, y, Inches(0.09), h, fill=accent, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.4)
    tb, tf = textbox(slide, x + Inches(0.22), y + Inches(0.1), w - Inches(0.34), h - Inches(0.16))
    para(tf, title, size=title_size, color=title_color or accent, bold=True, first=True, space_after=3)
    if body:
        para(tf, body, size=body_size, color=DARK, space_after=0)

# ============================================================================
# СЛАЙД 1 — титульный
# ============================================================================
s = add_slide()
rect(s, 0, 0, SW, SH, fill=NAVY)
rect(s, 0, 0, Inches(0.22), SH, fill=BLUE)
# декоративные круги
for cx, cy, d, col in [(SW - Inches(2.6), -Inches(1.2), Inches(4.6), RGBColor(0x2A, 0x5F, 0x8F)),
                       (SW - Inches(0.6), SH - Inches(2.2), Inches(3.4), RGBColor(0x2A, 0x5F, 0x8F)),
                       (SW - Inches(3.4), SH - Inches(0.9), Inches(2.0), BLUE)]:
    rect(s, cx, cy, d, d, fill=col, shape=MSO_SHAPE.OVAL)

tb, tf = textbox(s, Inches(0.9), Inches(1.15), SW - Inches(3.6), Inches(0.5))
para(tf, "ПРОЕКТНАЯ РАБОТА", size=17, color=RGBColor(0xBD, 0xD7, 0xEE), bold=True, first=True, space_after=0)

tb, tf = textbox(s, Inches(0.9), Inches(1.75), SW - Inches(2.0), Inches(2.4))
para(tf, TITLE, size=46, color=WHITE, bold=True, first=True, space_after=8)
para(tf, "многокритериальный выбор и визуализация:", size=22, color=RGBColor(0xBD, 0xD7, 0xEE), space_after=0)
para(tf, "критерии Вальда · Лапласа · Байеса · Сэвиджа · Гурвица", size=22, color=RGBColor(0xBD, 0xD7, 0xEE), space_after=0)

rect(s, Inches(0.95), Inches(5.15), Inches(1.9), Inches(0.05), fill=RGBColor(0xF2, 0xB3, 0x3D))

tb, tf = textbox(s, Inches(0.9), Inches(5.35), Inches(7.6), Inches(1.5))
para(tf, "Автор:  " + AUTHOR, size=20, color=WHITE, bold=True, first=True, space_after=6)
para(tf, "Научный руководитель:  " + SUPERVISOR, size=20, color=WHITE, space_after=0)

tb, tf = textbox(s, Inches(0.9), SH - Inches(0.85), Inches(6.0), Inches(0.5))
para(tf, "Бишкек — 2026", size=15, color=RGBColor(0xBD, 0xD7, 0xEE), first=True, space_after=0)

# ============================================================================
# СЛАЙД 2 — актуальность и цель
# ============================================================================
s = add_slide()
slide_header(s, "Актуальность, цель и задачи", 2)
bullets(s, Inches(0.6), Inches(1.25), Inches(6.55), Inches(5.4), [
    "#Актуальность",
    "- Решения принимаются в условиях неполной информации о будущем: спрос, курс, действия конкурентов",
    "- Нужно учитывать сразу несколько противоречивых требований: максимум прибыли, минимум риска, гарантия результата",
    "- Критерии Вальда, Лапласа, Байеса, Сэвиджа, Гурвица дают разные рекомендации — выбор нужно обосновать и наглядно представить",
    "#Цель",
    "- Разработать интерактивную модель (веб-приложение) для визуализации и анализа многокритериальных задач в условиях риска",
], size=15.5, gap=5)

card(s, Inches(7.35), Inches(1.25), Inches(5.4), Inches(2.35),
     "Задачи работы", "", accent=BLUE, title_size=17)
bullets(s, Inches(7.6), Inches(1.82), Inches(5.05), Inches(1.75), [
    "- изучить критерии Вальда, Лапласа, Байеса, Сэвиджа, Гурвица",
    "- разработать алгоритм и реализовать приложение",
    "- проверить на контрольном примере",
    "- решить демонстрационную задачу, провести анализ устойчивости",
], size=13.5, gap=3)

card(s, Inches(7.35), Inches(3.75), Inches(5.4), Inches(1.55),
     "Объект и предмет", "Объект — процесс принятия решений в условиях риска.\n"
     "Предмет — многокритериальные критерии выбора и средства визуализации.",
     accent=GREEN, title_size=16, body_size=13)

card(s, Inches(7.35), Inches(5.45), Inches(5.4), Inches(1.35),
     "Методы", "Теория принятия решений, экономико-математическое моделирование, "
     "вычислительный эксперимент, веб-программирование (HTML5, CSS3, JavaScript).",
     accent=PURPLE, title_size=16, body_size=13)
footer(s, 2)

# ============================================================================
# СЛАЙД 3 — постановка задачи
# ============================================================================
s = add_slide()
slide_header(s, "Постановка задачи в условиях риска", 3,
             "Матрица полезностей A = (aᵢⱼ), вероятности состояний p = (p₁, …, pₙ)")
add_picture_fit(s, "fig1_matrix.png", Inches(6.6), Inches(1.3), Inches(6.2), Inches(4.5))
caption(s, Inches(6.6), Inches(5.9), Inches(6.2), "Тепловая карта матрицы полезностей демонстрационной задачи")

bullets(s, Inches(0.6), Inches(1.35), Inches(5.8), Inches(3.6), [
    "- m стратегий (решений) A₁ … Aₘ — строки матрицы",
    "- n состояний внешней среды S₁ … Sₙ — столбцы",
    "- aᵢⱼ — полезность (прибыль) стратегии i при состоянии j",
    "- pⱼ — вероятность состояния j:  pⱼ ≥ 0, Σpⱼ = 1",
    "- риск: Bᵢ = Σpⱼ·aᵢⱼ,  σᵢ = √(Σpⱼ(aᵢⱼ − Bᵢ)²)",
], size=15, gap=4)

card(s, Inches(0.6), Inches(4.75), Inches(5.8), Inches(1.95),
     "Демонстрационная задача", "Предприятие осваивает новый рынок: 4 стратегии (постепенное расширение, "
     "агрессивная экспансия, диверсификация, партнёрство) и 4 состояния среды (рост, стабильность, спад, кризис). "
     "α = 0,60; p = (0,25; 0,35; 0,25; 0,15).", accent=BLUE, title_size=15, body_size=12.5)
footer(s, 3)

# ============================================================================
# СЛАЙД 4 — критерии (формулы)
# ============================================================================
s = add_slide()
slide_header(s, "Пять критериев выбора", 4, "Каждый критерий по-своему «свёртывает» матрицу полезностей в оценку стратегии")
cards = [
    ("Критерий Вальда", "максимин · крайний пессимизм", "Wᵢ = minⱼ aᵢⱼ → max", NAVY),
    ("Критерий Лапласа", "равновероятные состояния", "Lᵢ = (1/n)·Σⱼ aᵢⱼ → max", BLUE),
    ("Критерий Байеса", "максимум ожидаемой полезности", "Bᵢ = Σⱼ pⱼ·aᵢⱼ → max", RED),
    ("Критерий Сэвиджа", "минимакс сожаления", "rᵢⱼ = maxᵢaᵢⱼ − aᵢⱼ\nSᵢ = maxⱼ rᵢⱼ → min", GOLD),
    ("Критерий Гурвица", "пессимизма-оптимизма, α — склонность к риску", "Hᵢ = α·maxⱼaᵢⱼ + (1−α)·minⱼaᵢⱼ → max", GREEN),
]
cw, ch = Inches(2.38), Inches(2.7)
xx = Inches(0.6)
for i, (t, sub, f, col) in enumerate(cards):
    x = xx + i * (cw + Inches(0.16))
    rect(s, x, Inches(1.55), cw, ch, fill=PALE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07)
    rect(s, x, Inches(1.55), cw, Inches(0.09), fill=col)
    tb, tf = textbox(s, x + Inches(0.14), Inches(1.75), cw - Inches(0.28), ch - Inches(0.3))
    para(tf, t, size=15, color=col, bold=True, first=True, space_after=2)
    para(tf, sub, size=11.5, color=MUTED, space_after=10)
    para(tf, f, size=15.5, color=DARK, bold=True, space_after=0)

card(s, Inches(0.6), Inches(4.55), Inches(6.0), Inches(2.15),
     "Коэффициент склонности к риску α",
     "α = 0 — крайний пессимизм (критерий Гурвица вырождается в критерий Вальда);\n"
     "α = 1 — крайний оптимизм (выбирается максимум);\n"
     "α > 0,5 — склонность к риску, α < 0,5 — осторожность.",
     accent=GREEN, title_size=15, body_size=13)

card(s, Inches(6.9), Inches(4.55), Inches(5.85), Inches(2.15),
     "Критическое значение α*",
     "Точка смены лидера: Hᵢ(α) = Hₖ(α), откуда\n"
     "α* = (min aₖⱼ − min aᵢⱼ) / [(max aᵢⱼ − min aᵢⱼ) − (max aₖⱼ − min aₖⱼ)].\n"
     "Показывает, насколько устойчив выбор по Гурвицу.",
     accent=GOLD, title_size=15, body_size=13)
footer(s, 4)

# ============================================================================
# СЛАЙД 5 — алгоритм (схема)
# ============================================================================
s = add_slide()
slide_header(s, "Алгоритм решения задачи", 5)
add_picture_fit(s, "fig7_scheme.png", Inches(0.55), Inches(1.12), Inches(6.4), Inches(6.1))
bullets(s, Inches(7.35), Inches(1.4), Inches(5.45), Inches(5.5), [
    "#Последовательность решения",
    "- Ввод матрицы полезностей A и вероятностей p",
    "- Расчёт оценок по пяти критериям",
    "- Построение матрицы сожалений rᵢⱼ",
    "- Определение оптимальной стратегии по каждому критерию",
    "- Приведение оценок к шкале [0; 1] и взвешенное (компромиссное) решение",
    "- Показатели риска: Bᵢ, σᵢ, CVᵢ",
    "- Анализ чувствительности: α* и критическая вероятность p₁*",
    "- Визуализация: радар, профили Hᵢ(α), столбчатые диаграммы, график устойчивости",
], size=14.5, gap=3)
footer(s, 5)

# ============================================================================
# СЛАЙД 6 — приложение
# ============================================================================
s = add_slide()
slide_header(s, "Интерактивное веб-приложение", 6, "Один файл index.html — без установки, интернета и внешних библиотек")
add_picture_fit(s, "fig9_app_top.png", Inches(0.55), Inches(1.35), Inches(7.4), Inches(5.3))
bullets(s, Inches(8.25), Inches(1.45), Inches(4.6), Inches(5.3), [
    "#Функции",
    "- редактируемая матрица и вероятности",
    "- 3 типовые ситуации + сброс",
    "- ползунок α — мгновенный пересчёт",
    "- 5 критериев + компромиссное решение",
    "- 4 интерактивные диаграммы (canvas)",
    "- автоматические выводы и рекомендации",
    "- печать / сохранение в PDF",
    "- автосохранение в браузере (localStorage)",
], size=14, gap=4)
footer(s, 6)

# ============================================================================
# СЛАЙД 7 — проверка на контрольном примере
# ============================================================================
s = add_slide()
slide_header(s, "Проверка корректности: контрольный пример", 7,
             "Матрица 3×3, p = (0,5; 0,3; 0,2), α = 0,6 — совпадение с ручным расчётом")

# таблица контрольного примера
rows_, cols_ = 4, 4
tbl = s.shapes.add_table(rows_, cols_, Inches(0.6), Inches(1.55), Inches(5.6), Inches(2.2)).table
set_col_widths(tbl, [2.0, 1.2, 1.2, 1.2])
data = [["Стратегия", "S1", "S2", "S3"],
        ["A1", "20", "10", "−5"],
        ["A2", "25", "15", "−10"],
        ["A3", "5", "8", "12"]]
for i in range(rows_):
    for j in range(cols_):
        c = tbl.cell(i, j)
        c.text = data[i][j]
        c.fill.solid()
        c.fill.fore_color.rgb = NAVY if i == 0 else (LIGHT if i % 2 == 0 else WHITE)
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.size = Pt(15); r.font.bold = (i == 0)
            r.font.color.rgb = WHITE if i == 0 else DARK
    tbl.rows[i].height = Inches(0.45)

tbl2 = s.shapes.add_table(7, 4, Inches(6.55), Inches(1.35), Inches(6.2), Inches(3.6)).table
set_col_widths(tbl2, [1.75, 2.5, 1.05, 0.9])
data2 = [["Критерий", "Оценки A1; A2; A3", "Оптимум", "Значение"],
         ["Вальда", "−5; −10; 5", "A3", "5"],
         ["Лапласа", "8,33; 10,00; 8,33", "A2", "10,00"],
         ["Байеса", "12,00; 15,00; 7,30", "A2", "15,00"],
         ["Сэвиджа", "17; 22; 20", "A1", "17"],
         ["Гурвица (α = 0,6)", "10,00; 11,00; 9,20", "A2", "11,00"],
         ["Совпадение с эталоном", "✓ все значения", "✓", "✓"]]
for i in range(7):
    for j in range(4):
        c = tbl2.cell(i, j)
        c.text = data2[i][j]
        c.fill.solid()
        if i == 0:
            c.fill.fore_color.rgb = NAVY
        elif i == 6:
            c.fill.fore_color.rgb = RGBColor(0xE2, 0xEF, 0xDA)
        else:
            c.fill.fore_color.rgb = LIGHT if i % 2 == 0 else WHITE
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.size = Pt(13); r.font.bold = (i in (0, 6) or j == 2)
            r.font.color.rgb = WHITE if i == 0 else (GREEN if i == 6 else DARK)
    tbl2.rows[i].height = Inches(0.48)

card(s, Inches(0.6), Inches(4.15), Inches(5.6), Inches(2.4),
     "Матрица сожалений",
     "R = [[5; 5; 17], [0; 0; 22], [20; 7; 0]]\n"
     "rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ\n"
     "S(A1)=17; S(A2)=22; S(A3)=20 → минимум у A1",
     accent=GOLD, title_size=15, body_size=13.5)
card(s, Inches(6.55), Inches(5.15), Inches(6.2), Inches(1.4),
     "Вывод", "Расчётное ядро реализовано корректно: все критерии дают значения, "
     "совпадающие с ручным расчётом. Приложение готово к решению задач.", accent=GREEN,
     title_size=15, body_size=13)
footer(s, 7)

# ============================================================================
# СЛАЙД 8 — исходные данные демонстрационной задачи
# ============================================================================
s = add_slide()
slide_header(s, "Демонстрационная задача: исходные данные", 8,
             "Прибыль, млн сом; вероятности: S1 — 0,25; S2 — 0,35; S3 — 0,25; S4 — 0,15")
tbl3 = s.shapes.add_table(5, 8, Inches(0.6), Inches(1.45), Inches(12.1), Inches(2.9)).table
tbl3.first_row = True
hdr = ["Стр.", "S1\nрост", "S2\nстабильн.", "S3\nспад", "S4\nкризис", "Bᵢ\n(Байес)", "σᵢ", "CVᵢ"]
set_col_widths(tbl3, [1.0, 1.55, 1.55, 1.55, 1.55, 2.0, 1.45, 1.45])
for j, htxt in enumerate(hdr):
    c = tbl3.cell(0, j); c.text = htxt
    c.fill.solid(); c.fill.fore_color.rgb = NAVY
    for pp in c.text_frame.paragraphs:
        pp.alignment = PP_ALIGN.CENTER
        for r in pp.runs:
            r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = WHITE
for i in range(4):
    c = tbl3.cell(i + 1, 0); c.text = STRATEGIES_SHORT[i]
    c.fill.solid(); c.fill.fore_color.rgb = LIGHT
    c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    for r in c.text_frame.paragraphs[0].runs:
        r.font.size = Pt(15); r.font.bold = True; r.font.color.rgb = DARK
    vals = [signed(A[i, j], 0) for j in range(4)] + [n(MU[i]), n(SIGMA[i]), n(CV[i])]
    for j, v in enumerate(vals):
        cc = tbl3.cell(i + 1, j + 1); cc.text = v
        cc.fill.solid(); cc.fill.fore_color.rgb = WHITE if i % 2 == 0 else PALE
        cc.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        for r in cc.text_frame.paragraphs[0].runs:
            r.font.size = Pt(13.5); r.font.color.rgb = (RED if (j < 4 and A[i, j] < 0 and j < 4) else DARK)
            r.font.bold = (j >= 4)
    tbl3.rows[i + 1].height = Inches(0.52)
tbl3.rows[0].height = Inches(0.62)

card(s, Inches(0.6), Inches(4.75), Inches(3.85), Inches(1.9),
     "Стратегии", "A1 — постепенное расширение\nA2 — агрессивная экспансия\nA3 — диверсификация\nA4 — партнёрство / франшиза",
     accent=BLUE, title_size=15, body_size=12.5)
card(s, Inches(4.7), Inches(4.75), Inches(3.85), Inches(1.9),
     "Состояния среды", "S1 — рост спроса (0,25)\nS2 — стабильный спрос (0,35)\nS3 — спад спроса (0,25)\nS4 — кризис (0,15)",
     accent=GREEN, title_size=15, body_size=12.5)
card(s, Inches(8.8), Inches(4.75), Inches(3.9), Inches(1.9),
     "О чём говорит матрица",
     "A2 — максимальный потенциал (32) и максимальный убыток (−22); "
     "A3 — узкий разброс (12…5); риск: σ(A2) = 18,74 против σ(A3) = 2,69.",
     accent=GOLD, title_size=15, body_size=12.5)
footer(s, 8)

# ============================================================================
# СЛАЙД 9 — решения по критериям (карточки)
# ============================================================================
s = add_slide()
slide_header(s, "Результаты по каждому критерию", 9, "Демонстрационная задача · α = 0,60 · p = (0,25; 0,35; 0,25; 0,15)")

res_cards = [
    ("Вальда", "A3 · Диверсификация", f"W = {n(R.scores['wald'][2])}", "минимум по строке, затем максимум; гарантия результата", NAVY),
    ("Лапласа", "A3 · Диверсификация", f"L = {n(R.scores['laplace'][2])}", "равновероятные состояния: Lᵢ = (1/4)·Σaᵢⱼ", BLUE),
    ("Байеса", "A3 · Диверсификация", f"B = {n(R.scores['bayes'][2])}", "максимум ожидаемой прибыли с учётом pⱼ", RED),
    ("Сэвиджа", "A4 · Партнёрство", f"S = {n(R.scores['savage'][3])}", "минимизация максимального сожаления", GOLD),
    ("Гурвица (α = 0,6)", "A2 · Агрессивная экспансия", f"H = {n(R.scores['hurwicz'][1])}", "α·max + (1−α)·min — склонность к риску", GREEN),
    ("Компромисс", "A3 · Диверсификация", f"C = {n(R.weighted[2], 3)}", "взвешенная оценка нормированных значений", PURPLE),
]
cw, ch = Inches(4.0), Inches(2.05)
for i, (t, best, val, sub, col) in enumerate(res_cards):
    x = Inches(0.6) + (i % 3) * (cw + Inches(0.16))
    y = Inches(1.5) + (i // 3) * (ch + Inches(0.2))
    rect(s, x, y, cw, ch, fill=PALE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07)
    rect(s, x, y, Inches(0.09), ch, fill=col, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.4)
    tb, tf = textbox(s, x + Inches(0.22), y + Inches(0.1), cw - Inches(0.35), ch - Inches(0.16))
    para(tf, t.upper(), size=12.5, color=col, bold=True, first=True, space_after=1)
    para(tf, best, size=17, color=DARK, bold=True, space_after=1)
    para(tf, val, size=14.5, color=col, bold=True, space_after=2)
    para(tf, sub, size=11.5, color=MUTED, space_after=0)
footer(s, 9)

# ============================================================================
# СЛАЙД 10 — сводная таблица
# ============================================================================
s = add_slide()
slide_header(s, "Сводная таблица оценок", 10, "Зелёным выделены лучшие значения по каждому критерию")
tbl4 = s.shapes.add_table(5, 8, Inches(0.6), Inches(1.5), Inches(12.1), Inches(3.6)).table
set_col_widths(tbl4, [2.55, 1.36, 1.36, 1.36, 1.36, 1.5, 1.36, 1.25])
hdr = ["Стратегия", "Вальд\n↑", "Лаплас\n↑", "Байес\n↑", "Сэвидж\n↓", "Гурвиц\nα = 0,6 ↑", "Обобщ. Гурвиц\n↑", "Компромисс\n↑"]
for j, h in enumerate(hdr):
    c = tbl4.cell(0, j); c.text = h
    c.fill.solid(); c.fill.fore_color.rgb = NAVY
    for pp in c.text_frame.paragraphs:
        pp.alignment = PP_ALIGN.CENTER
        for r in pp.runs:
            r.font.size = Pt(12.5); r.font.bold = True; r.font.color.rgb = WHITE
keys = ["wald", "laplace", "bayes", "savage", "hurwicz", "hurwicz_gen", "comp"]
WIN = RGBColor(0xE2, 0xEF, 0xDA)
for i in range(4):
    c = tbl4.cell(i + 1, 0); c.text = STRATEGIES_SHORT[i] + ". " + STRATEGIES[i].split(". ", 1)[1]
    c.fill.solid(); c.fill.fore_color.rgb = LIGHT
    c.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    for r in c.text_frame.paragraphs[0].runs:
        r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = DARK
    for j, k in enumerate(keys):
        val = R.weighted[i] if k == "comp" else R.scores[k][i]
        winners = R.best_weighted if k == "comp" else R.best[k]
        win = i in winners
        cc = tbl4.cell(i + 1, j + 1)
        cc.text = n(val, 3 if k == "comp" else 2)
        cc.fill.solid(); cc.fill.fore_color.rgb = WIN if win else (WHITE if i % 2 == 0 else PALE)
        cc.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        for r in cc.text_frame.paragraphs[0].runs:
            r.font.size = Pt(13); r.font.bold = win
            r.font.color.rgb = GREEN if win else DARK
    tbl4.rows[i + 1].height = Inches(0.6)
tbl4.rows[0].height = Inches(0.7)

card(s, Inches(0.6), Inches(5.4), Inches(5.9), Inches(1.55),
     "Ключевое наблюдение", "Мнения критериев расходятся: A3 — по Вальду, Лапласу, Байесу и компромиссу; "
     "A4 — по Сэвиджу; A2 — по Гурвицу при α = 0,6.", accent=PURPLE, title_size=14.5, body_size=12.5)
card(s, Inches(6.75), Inches(5.4), Inches(5.95), Inches(1.55),
     "Почему так", "A2 даёт максимум при росте спроса, но убыток 22 в кризисе; A3 — стабильна при любом состоянии среды. "
     "Различие критериев — это различие отношения к риску.", accent=GOLD, title_size=14.5, body_size=12.5)
footer(s, 10)

# ============================================================================
# СЛАЙД 11 — диаграммы по критериям
# ============================================================================
s = add_slide()
slide_header(s, "Столбчатые диаграммы оценок", 11)
add_picture_fit(s, "fig5_bars.png", Inches(0.5), Inches(1.2), Inches(12.35), Inches(5.5))
footer(s, 11)

# ============================================================================
# СЛАЙД 12 — радар
# ============================================================================
s = add_slide()
slide_header(s, "Лепестковая диаграмма: профили стратегий", 12, "Нормированные оценки по пяти критериям (1 — лучшая среди стратегий)")
add_picture_fit(s, "fig3_radar.png", Inches(0.7), Inches(1.3), Inches(5.9), Inches(5.6))
bullets(s, Inches(6.95), Inches(1.45), Inches(5.85), Inches(5.3), [
    "#Как читать диаграмму",
    "- Каждая ось — один из пяти критериев; чем дальше точка от центра, тем лучше оценка стратегии",
    "- Насыщенная фигура — стратегия сильна по большинству критериев",
    "#Что видно",
    "- A3 «Диверсификация» имеет широкий и ровный профиль: лучшие оценки по Вальду, Лапласу, Байесу и Сэвиджу — «универсальный» выбор",
    "- A2 «Агрессивная экспансия» вытянута только по критерию Гурвица и «проваливается» по Вальду и Сэвиджу — стратегия «для склонных к риску»",
    "- A4 «Партнёрство» близка к A3, но уступает ей по большинству критериев",
], size=14.5, gap=4)
footer(s, 12)

# ============================================================================
# СЛАЙД 13 — Гурвиц α
# ============================================================================
s = add_slide()
slide_header(s, "Критерий Гурвица: чувствительность к α", 13,
             "Hᵢ(α) = α·maxⱼaᵢⱼ + (1−α)·minⱼaᵢⱼ — линейные профили стратегий")
add_picture_fit(s, "fig4_hurwicz.png", Inches(0.6), Inches(1.35), Inches(7.3), Inches(5.35))
astar = R.alpha_star_pair
bullets(s, Inches(8.15), Inches(1.5), Inches(4.65), Inches(5.1), [
    "#Ключевые точки",
    f"- α* ≈ {n(astar[0], 3)} — критическая точка смены лидера:",
    f"- при α < {n(astar[0], 3)} оптимальна A3 (осторожность)",
    f"- при α > {n(astar[0], 3)} — A2 (склонность к риску)",
    f"- принято α = 0,60 — лишь на 0,013 выше критического",
    "#Вывод",
    "- выбор A2 по Гурвицу неустойчив: он определяется склонностью ЛПР к риску, а не свойствами самой задачи",
    "- в приложении α задаётся ползунком: профили и решение пересчитываются мгновенно",
], size=14.5, gap=4)
footer(s, 13)

# ============================================================================
# СЛАЙД 14 — Сэвидж
# ============================================================================
s = add_slide()
slide_header(s, "Критерий Сэвиджа: матрица сожалений", 14)
add_picture_fit(s, "fig2_regret.png", Inches(0.6), Inches(1.25), Inches(7.2), Inches(5.4))
bullets(s, Inches(8.05), Inches(1.45), Inches(4.75), Inches(5.2), [
    "- rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ — упущенная выгода",
    "- Sᵢ = maxⱼ rᵢⱼ — максимальное сожаление стратегии",
    "- Минимизируется: A* = arg min Sᵢ",
    "#Результат",
    "- S(A1) = 14, S(A2) = 27, S(A3) = 20, S(A4) = 13",
    "- Оптимальна A4 (S = 13 млн сом)",
    "- A2 имеет наибольшее сожаление (27): провал в кризисе обходится дороже всего",
    "- A3 имеет большое сожаление в S1 (20): при росте спроса упускает много",
], size=14.5, gap=5)
footer(s, 14)

# ============================================================================
# СЛАЙД 15 — риск-доходность
# ============================================================================
s = add_slide()
slide_header(s, "Карта «риск — доходность»", 15, "Ожидаемая прибыль Bᵢ (Байес) и риск σᵢ = √(Σpⱼ(aᵢⱼ − Bᵢ)²)")
add_picture_fit(s, "fig8_risk_return.png", Inches(0.6), Inches(1.3), Inches(6.9), Inches(5.5))
bullets(s, Inches(7.8), Inches(1.5), Inches(5.0), Inches(5.2), [
    "#Что видно на карте",
    f"- A3 — наибольшая ожидаемая прибыль ({n(MU[2])}) при минимальном риске (σ = {n(SIGMA[2])}, CV = {n(CV[2])})",
    f"- A1 — ниже доход (10,80) при умеренном риске (σ = {n(SIGMA[0])})",
    f"- A4 — доход 10,05 при риске σ = {n(SIGMA[3])}",
    f"- A2 — высокий риск (σ = {n(SIGMA[1])}, CV = {n(CV[1])}) при доходе 8,80 — худшее соотношение",
    "#Вывод",
    "- A3 доминирует по соотношению «риск — доходность»: левый верхний угол карты",
    "- вероятностный риск и байесовский доход указывают на одну и ту же стратегию",
], size=14, gap=4)
footer(s, 15)

# ============================================================================
# СЛАЙД 16 — устойчивость
# ============================================================================
s = add_slide()
slide_header(s, "Анализ устойчивости байесовского решения", 16,
             "Вероятности задаются экспертно — проверим, при каких p₁ меняется выбор")
add_picture_fit(s, "fig6_stability.png", Inches(0.6), Inches(1.35), Inches(7.3), Inches(5.3))
crit = R.stability["bayes_p1_crit"]
gap = R.stability["bayes_gap"]
bullets(s, Inches(8.15), Inches(1.5), Inches(4.65), Inches(5.1), [
    "#Результат",
    f"- Решение A3 сохраняется, пока p₁ не превысит {n(crit, 3)}",
    f"- Запас устойчивости: {n(gap, 3)} по вероятности S1",
    f"- При p₁ > {n(crit, 3)} лидером становится A1, а свыше ≈ 0,344 — A2",
    "- остальные вероятности перераспределяются пропорционально",
    "#Вывод",
    "- решение чувствительно к точности экспертных оценок вероятностей",
    "- при практическом использовании рекомендуется уточнение оценок pⱼ",
], size=14.5, gap=4)
footer(s, 16)

# ============================================================================
# СЛАЙД 17 — выводы
# ============================================================================
s = add_slide()
slide_header(s, "Выводы и рекомендации", 17)
bullets(s, Inches(0.6), Inches(1.25), Inches(7.3), Inches(5.6), [
    "#Основные результаты",
    "- Изучены и реализованы критерии Вальда, Лапласа, Байеса, Сэвиджа и Гурвица (включая обобщённый критерий Гурвица)",
    "- Разработан алгоритм и создано автономное веб-приложение с 4 интерактивными диаграммами и автоматическими выводами",
    "- Корректность подтверждена контрольным примером",
    "- По Вальду, Лапласу, Байесу и компромиссу оптимальна A3 «Диверсификация»; по Сэвиджу — A4; по Гурвицу (α = 0,6) — A2",
    f"- Найдены критические параметры: α* ≈ {n(astar[0], 3)} (смена лидера по Гурвицу) и p₁* = {n(crit, 3)} (по Байесу)",
    "#Рекомендация",
    "- Стратегия A3 — наилучшее соотношение «риск — доходность» (B = 11,30; σ = 2,69; CV = 0,24)",
    "- При склонности к риску (α > 0,587) допустима A2 — поэтапно, с корректировкой по мере уточнения вероятностей",
], size=14.5, gap=4)

card(s, Inches(8.2), Inches(1.35), Inches(4.55), Inches(2.6),
     "Практическая значимость",
     "Приложение работает в любом браузере без установки и интернета, позволяет вводить произвольную "
     "матрицу и вероятности, мгновенно получать оценки по 5 критериям, критические параметры "
     "устойчивости и наглядные диаграммы.", accent=GREEN, title_size=15.5, body_size=13)

card(s, Inches(8.2), Inches(4.1), Inches(4.55), Inches(2.3),
     "Развитие",
     "Дополнительные критерии (Ходжа—Лемана, составные), матрицы больших размеров, "
     "экспорт в Excel, карты решений в координатах (α, p₁).", accent=PURPLE, title_size=15.5, body_size=13)
footer(s, 17)

# ============================================================================
# СЛАЙД 18 — финальный
# ============================================================================
s = add_slide()
rect(s, 0, 0, SW, SH, fill=NAVY)
rect(s, 0, 0, Inches(0.22), SH, fill=BLUE)
for cx, cy, d, col in [(SW - Inches(2.4), -Inches(1.0), Inches(4.2), RGBColor(0x2A, 0x5F, 0x8F)),
                       (SW - Inches(0.7), SH - Inches(2.0), Inches(3.0), RGBColor(0x2A, 0x5F, 0x8F))]:
    rect(s, cx, cy, d, d, fill=col, shape=MSO_SHAPE.OVAL)
tb, tf = textbox(s, Inches(0.9), Inches(2.35), SW - Inches(2.5), Inches(1.6))
para(tf, "Спасибо за внимание!", size=46, color=WHITE, bold=True, first=True, space_after=14)
para(tf, "Готов ответить на ваши вопросы", size=22, color=RGBColor(0xBD, 0xD7, 0xEE), space_after=0)
rect(s, Inches(0.95), Inches(4.3), Inches(1.9), Inches(0.05), fill=RGBColor(0xF2, 0xB3, 0x3D))
tb, tf = textbox(s, Inches(0.9), Inches(4.55), Inches(9.5), Inches(1.4))
para(tf, "Автор: " + AUTHOR, size=20, color=WHITE, bold=True, first=True, space_after=6)
para(tf, "Научный руководитель: " + SUPERVISOR, size=20, color=WHITE, space_after=0)


# ============================================================================
# ЗАМЕТКИ ДОКЛАДЧИКА
# ============================================================================
NOTES = [
    "Здравствуйте! Тема моей проектной работы — «Визуализация многокритериальных задач в условиях риска». "
    "Автор — Али уулу Эшполот, научный руководитель — Толобаева Кылымкан. "
    "Работа посвящена выбору наилучшего решения, когда результаты зависят от состояния внешней среды с известными вероятностями, "
    "а оценивать решение приходится сразу по нескольким критериям.",

    "Актуальность: решения в экономике принимаются при неполной информации, и требования к ним противоречивы — "
    "больше прибыли, меньше риска, надёжная гарантия. Пять классических критериев дают разные ответы, поэтому нужно "
    "наглядно показать расхождения и обосновать выбор. Цель — разработать интерактивное приложение для визуализации и анализа таких задач.",

    "Формальная постановка: есть m стратегий и n состояний среды; aᵢⱼ — прибыль стратегии i при состоянии j; "
    "pⱼ — вероятности состояний, в сумме равные единице. Дополнительно считаем риск: ожидаемую прибыль Bᵢ и "
    "среднее квадратическое отклонение σᵢ. В демонстрационной задаче 4 стратегии и 4 состояния среды.",

    "Пять критериев: Вальд — максимин, крайний пессимизм; Лаплас — среднее при равновероятных состояниях; "
    "Байес — максимум ожидаемой полезности с учётом вероятностей; Сэвидж — минимакс сожаления по матрице rᵢⱼ = max aᵢⱼ − aᵢⱼ; "
    "Гурвиц — комбинация лучшего и худшего результата с коэффициентом склонности к риску α. "
    "При α = 0 Гурвиц превращается в Вальда, при α = 1 — в крайний оптимизм. Критическое значение α* показывает, где меняется лидер.",

    "Алгоритм: ввод матрицы и вероятностей → расчёт оценок по пяти критериям → матрица сожалений → выбор оптимума по каждому критерию → "
    "нормировка и взвешенное компромиссное решение → анализ чувствительности (α*, критическая вероятность) → визуализация.",

    "Приложение — один файл index.html: без установки, без интернета, без внешних библиотек. "
    "Ввод матрицы редактируемый, есть три типовые ситуации, ползунок α, четыре интерактивные диаграммы на canvas, "
    "автоматические выводы, печать в PDF и автосохранение в браузере.",

    "Корректность проверена контрольным примером 3×3: все оценки по пяти критериям и матрица сожалений совпали с ручным расчётом. "
    "Например, по Вальду оптимум A3 со значением 5, по Байесу — A2 с ожидаемой прибылью 15.",

    "Демонстрационная задача: A1 — постепенное расширение, A2 — агрессивная экспансия, A3 — диверсификация, "
    "A4 — партнёрство. Состояния: рост, стабильность, спад, кризис с вероятностями 0,25; 0,35; 0,25; 0,15. "
    "Обратите внимание: у A2 максимум 32 и минимум −22, у A3 разброс всего от 5 до 12.",

    "Результаты: по Вальду, Лапласу и Байесу оптимальна A3 «Диверсификация»; по Сэвиджу — A4; "
    "по Гурвицу при α = 0,6 — A2; по взвешенной компромиссной оценке — снова A3.",

    "В сводной таблице видно расхождение критериев. Это не ошибка, а отражение разного отношения к риску: "
    "A2 выигрывает, когда ЛПР готово рисковать, A3 — когда важна стабильность.",

    "Столбчатые диаграммы показывают оценки по каждому критерию: красным выделена оптимальная стратегия.",

    "Лепестковая диаграмма показывает «профиль» стратегии сразу по пяти критериям: у A3 профиль широкий и ровный, "
    "у A2 — вытянут только по Гурвицу и проваливается по Вальду и Сэвиджу.",

    "Профили Гурвица: критическая точка α* ≈ 0,587. Левее неё лидирует A3, правее — A2. "
    "Принятое α = 0,60 лишь немного выше критического, значит выбор A2 неустойчив и определяется склонностью к риску.",

    "Матрица сожалений: минимаксное сожаление у A4 — 13 млн сом. У A2 сожаление максимально — 27: провал в кризисе обходится дороже всего.",

    "Карта «риск — доходность»: A3 — наибольшая ожидаемая прибыль при минимальном риске (CV = 0,24). "
    "A2 — высокий риск (σ = 18,74) при меньшем ожидаемом доходе. A3 доминирует по соотношению «риск — доходность».",

    "Анализ устойчивости: решение A3 по Байесу сохраняется, пока вероятность роста спроса не превысит 0,308; "
    "запас устойчивости 0,058 — небольшой, поэтому экспертные вероятности стоит уточнять. Далее лидером становится A1, затем A2.",

    "Выводы: A3 «Диверсификация» — рекомендуемая стратегия: максимум ожидаемой прибыли при минимальном риске. "
    "При склонности к риску (α > 0,587) допустима A2, но поэтапно. Приложение готово к использованию в учебном процессе.",

    "Спасибо за внимание! Готов ответить на вопросы.",
]
for i, sl in enumerate(prs.slides):
    if i < len(NOTES):
        sl.notes_slide.notes_text_frame.text = NOTES[i]

prs.save(OUT)
print("Сохранено:", OUT, "· слайдов:", len(prs.slides._sldIdLst))
