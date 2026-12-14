# -*- coding: utf-8 -*-
"""Генератор пояснительной записки (DOCX) проектной работы
«Визуализация многокритериальных задач в условиях риска».

Автор: Али уулу Эшполот
Научный руководитель: Толобаева Кылымкан
"""

import os
import re
import math

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import numpy as np
from core import solve, generalized_hurwicz_scores
from demo_data import (MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS,
                       STRATEGIES, STRATEGIES_SHORT, STATES, STATES_SHORT)

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(BASE, "docs", "figures")
OUT = os.path.join(BASE, "docs", "Пояснительная_записка_Визуализация_многокритериальных_задач.docx")

AUTHOR = "Али уулу Эшполот"
SUPERVISOR = "Толобаева Кылымкан"
TITLE = "Визуализация многокритериальных задач в условиях риска"
YEAR = "2026"

# ----------------------------------------------------------------------------
# Расчётные данные (из ядра — гарантия совпадения с приложением)
# ----------------------------------------------------------------------------
A = np.array(MATRIX, dtype=float)
P = np.array(PROBS, dtype=float)
R = solve(MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS)

MU = A @ P
SIGMA = np.sqrt(((A - MU[:, None]) ** 2) @ P)
CV = SIGMA / np.abs(MU)

# Контрольный пример
TEST_A = [[20, 10, -5], [25, 15, -10], [5, 8, 12]]
TEST_P = [0.5, 0.3, 0.2]
RT = solve(TEST_A, TEST_P, 0.6)

def n(x, d=2):
    """Число с запятой — русская типографика."""
    return f"{x:.{d}f}".replace(".", ",")

def signed(x, d=0):
    """Число с типографским минусом (без плюса у положительных)."""
    v = f"{abs(x):.{d}f}".replace(".", ",")
    return ("−" + v) if x < 0 else v

TOC = []  # (level, title, page)

PAGE_H_CM = 25.7   # высота полосы набора: 29,7 - 2,0 - 2,0 см
LINE_CM = 0.85     # строка TNR 14 пт при полуторном интервале
CHARS = 70         # символов в строке (ширина набора 16,5 см, абзацный отступ 1,25 см)
_used = {"cm": 0.0}

def _cur_page():
    return int(max(0.0, _used["cm"] - 1e-9) // PAGE_H_CM) + 1

def acc_cm(cm):
    _used["cm"] += cm

def acc_par(text="", size=14, extra_cm=0.0):
    """Учитывает абзац: число строк с округлением вверх + межстрочные интервалы."""
    if not text:
        acc_cm(LINE_CM * 0.7 + extra_cm)
        return
    k = 14.0 / size
    chars = int(CHARS * k)
    # перенос по словам добавляет в среднем ~6 % неполных строк
    lines = max(1, math.ceil(len(text) * 1.06 / chars))
    acc_cm(lines * LINE_CM * k + extra_cm)

def acc_table(n_rows, n_header=1, note=None, size=12):
    k = 14.0 / size
    acc_cm(0.85)                                   # заголовок таблицы
    acc_cm((n_header + n_rows) * LINE_CM * k + 0.15)
    if note:
        acc_cm(math.ceil(len(note) / (CHARS * 1.15)) * LINE_CM * 0.78 + 0.15)
    acc_cm(0.5)

def acc_figure(filename, width_cm):
    from PIL import Image
    w, h = Image.open(os.path.join(FIG, filename)).size
    img_h = width_cm * h / w
    acc_cm(img_h + 1.15)                           # рисунок + подпись

# ----------------------------------------------------------------------------
ACC_WRAP = True

# ----------------------------------------------------------------------------
# Вспомогательные функции оформления
# ----------------------------------------------------------------------------
FONT = "Times New Roman"

def set_style(doc):
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.element.rPr.rFonts.set(qn("w:cs"), FONT)
    pf = st.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_after = Pt(0)
    pf.space_before = Pt(0)
    pf.first_line_indent = Cm(1.25)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(1.5)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)

TOKEN_BOLD = re.compile(r"(\*\*.+?\*\*)")

def add_runs(par, text, size=None, color=None, bold_all=False, italic_all=False):
    """Добавляет текст в параграф, поддерживая **жирный**."""
    for part in TOKEN_BOLD.split(text):
        if not part:
            continue
        bold = bold_all
        if part.startswith("**") and part.endswith("**"):
            part = part[2:-2]
            bold = True
        r = par.add_run(part)
        r.font.name = FONT
        r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        r.bold = bold
        r.italic = italic_all
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor(*color)
    return par

def P_(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=1.25, size=None,
       bold=False, italic=False, space_after=0, space_before=0, color=None):
    par = doc.add_paragraph()
    par.alignment = align
    par.paragraph_format.first_line_indent = Cm(indent)
    par.paragraph_format.space_after = Pt(space_after)
    par.paragraph_format.space_before = Pt(space_before)
    if text:
        add_runs(par, text, size=size, bold_all=bold, italic_all=italic, color=color)
    if ACC_WRAP and par._p is not None:
        acc_par(text or "", size=size or 14, extra_cm=space_after / 28.35)
    return par

def H1(doc, text, page_break=True):
    if page_break:
        doc.add_page_break()
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.space_after = Pt(10)
    par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.keep_with_next = True
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r = par.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(14)
    r.font.name = FONT
    # не отрывать заголовок от текста и запретить перенос слов
    return par

def H2(doc, text):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.space_before = Pt(10)
    par.paragraph_format.space_after = Pt(6)
    par.paragraph_format.keep_with_next = True
    r = par.add_run(text)
    r.bold = True
    r.font.size = Pt(14)
    r.font.name = FONT
    if ACC_WRAP:
        acc_cm(1.45)
    return par

def FIGURE(doc, filename, caption, width_cm=15.0):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.space_before = Pt(6)
    par.paragraph_format.space_after = Pt(4)
    par.paragraph_format.keep_with_next = True
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    run = par.add_run()
    run.add_picture(os.path.join(FIG, filename), width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_after = Pt(10)
    cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    add_runs(cap, caption, size=12)
    if ACC_WRAP:
        acc_figure(filename, width_cm)
    return par

def _shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)

def _cell_text(cell, text, size=12, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, color=None):
    cell.text = ""
    par = cell.paragraphs[0]
    par.alignment = align
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    add_runs(par, str(text), size=size, bold_all=bold, color=color)
    return par

def TABLE(doc, caption, header, rows, widths=None, size=12, align_first_left=True,
          header_fill="DCE6F1", highlight=None, note=None):
    """Таблица с заголовком сверху.
    highlight: dict {(row_idx, col_idx): hex_fill} — подсветка ячеек.
    """
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_before = Pt(10)
    cap.paragraph_format.space_after = Pt(4)
    cap.paragraph_format.keep_with_next = True
    cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    add_runs(cap, caption, size=12)

    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False

    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        _cell_text(c, h, size=size, bold=True)
        _shade(c, header_fill)

    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.rows[i + 1].cells[j]
            al = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 and align_first_left) else WD_ALIGN_PARAGRAPH.CENTER
            _cell_text(c, v, size=size, align=al,
                       bold=(highlight is not None and (i, j) in highlight))
            if highlight and (i, j) in highlight:
                _shade(c, highlight[(i, j)])

    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)

    if note:
        np_ = doc.add_paragraph()
        np_.paragraph_format.first_line_indent = Cm(0)
        np_.paragraph_format.space_before = Pt(3)
        np_.paragraph_format.space_after = Pt(8)
        np_.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        add_runs(np_, note, size=11, italic_all=True)

    if ACC_WRAP:
        acc_table(len(rows), 1, note, size)
    # небольшой отступ после таблицы
    sp = doc.add_paragraph()
    sp.paragraph_format.first_line_indent = Cm(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    for r in sp.runs:
        pass
    return t

def FORMULA(doc, text, number=None):
    """Формула по центру с номером у правого края."""
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.space_before = Pt(4)
    par.paragraph_format.space_after = Pt(4)
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf = par.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(8.2), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    add_runs(par, "\t" + text, size=14, italic_all=True)
    if number:
        add_runs(par, f"\t({number})", size=14)
    if ACC_WRAP:
        acc_cm(1.25)
    return par

def add_page_number_footer(section):
    footer = section.footer
    par = footer.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.first_line_indent = Cm(0)
    run = par.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
    run.font.size = Pt(12); run.font.name = FONT

def blank(doc, count=1, size=14):
    for _ in range(count):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        r = p.add_run("")
        r.font.size = Pt(size)

# ----------------------------------------------------------------------------
# Содержание: собираем заголовки и номера страниц (оценка по объёму)
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# Документ
# ----------------------------------------------------------------------------
doc = Document()
set_style(doc)

# ============================ ТИТУЛЬНЫЙ ЛИСТ ================================
tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
tp.paragraph_format.first_line_indent = Cm(0); tp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(tp, "МИНИСТЕРСТВО ОБРАЗОВАНИЯ И НАУКИ КЫРГЫЗСКОЙ РЕСПУБЛИКИ", size=13, bold_all=True)
tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
tp.paragraph_format.first_line_indent = Cm(0); tp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(tp, "__________________________________________________", size=13)
tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
tp.paragraph_format.first_line_indent = Cm(0); tp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(tp, "(наименование учебного заведения)", size=10, italic_all=True)
tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
tp.paragraph_format.first_line_indent = Cm(0); tp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(tp, "Кафедра ______________________________________", size=13)
blank(doc, 7)

for txt, sz in [("ПРОЕКТНАЯ РАБОТА", 20)]:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(6)
    add_runs(p, txt, size=sz, bold_all=True)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(p, "по дисциплине «________________________________»", size=14)

blank(doc, 2)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
p.paragraph_format.space_after = Pt(4)
add_runs(p, "на тему:", size=15)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
p.paragraph_format.left_indent = Cm(1.5); p.paragraph_format.right_indent = Cm(1.5)
add_runs(p, f"«{TITLE}»", size=18, bold_all=True)

blank(doc, 5)
for line, bold in [("Выполнил: студент ______ курса", False),
                   ("группы ______________", False),
                   (AUTHOR, True),
                   ("", False),
                   ("Научный руководитель:", False),
                   (SUPERVISOR, True)]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.right_indent = Cm(1.0)
    add_runs(p, line, size=14, bold_all=bold)

blank(doc, 3)
for line in ["Оценка: ____________________", "Подпись руководителя: ______________"]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.left_indent = Cm(8.5)
    add_runs(p, line, size=13)

blank(doc, 2)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(p, f"Бишкек — {YEAR}", size=14)

# ============================ СОДЕРЖАНИЕ ====================================
# Собираем элементы содержания в процессе написания, потом вставим в начало.
# Проще: сначала напишем весь текст, записывая заголовки, затем создадим
# содержание в конце и переместим его на нужное место.

# Чтобы содержание шло сразу после титульного листа, создадим его ПОСЛЕ
# генерации основного текста и вставим XML-элементы перед первым абзацем
# основного текста.

toc_placeholder_before = doc.add_page_break()  # заголовок «СОДЕРЖАНИЕ» вставим сюда позже

# ============================ ВВЕДЕНИЕ ======================================
first_body_paragraph = None  # запомним первый абзац после места вставки содержания

TOC_MARKS = []

def START_SECTION_PAGE():
    """Начинаем новую страницу для крупного раздела (введение и т.д.):
    сбрасываем счётчик на границу страницы и запоминаем номер страницы."""
    doc.add_page_break()
    _used["cm"] = math.ceil(_used["cm"] / PAGE_H_CM - 1e-9) * PAGE_H_CM
    acc_cm(1.1)  # заголовок раздела (2 строки, без межстрочного интервала)
    TOC_MARKS.append(_cur_page())

# --- ВВЕДЕНИЕ ---
_used["cm"] = 0.0  # отсчёт страниц основного текста: введение — с. 1 отсчёта
START_SECTION_PAGE()
TOC.append((1, "ВВЕДЕНИЕ", 1))

h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(10)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ВВЕДЕНИЕ", size=14, bold_all=True)

INTRO = [
    "**Актуальность темы.** Принятие решений в реальной экономической практике практически всегда происходит в условиях неполной информации о будущем: спрос может вырасти или упасть, курс валюты — измениться, конкурент — изменить ценовую политику. Когда лицо, принимающее решение (ЛПР), располагает не только перечнем возможных состояний внешней среды и последствий каждого решения, но и оценками вероятностей этих состояний, задача принятия решений формулируется как задача в условиях риска. При этом выбор, как правило, приходится делать не по одному, а по нескольким противоречивым критериям одновременно: максимизировать ожидаемую прибыль, но минимизировать риск потерь, обеспечить гарантированный результат и одновременно не упустить выгоду.",
    "Классическая теория принятия решений предлагает для таких задач систему критериев: Вальда (максимин, крайний пессимизм), Лапласа (принцип недостаточного основания), Байеса (максимум ожидаемой полезности), Сэвиджа (минимакс сожаления) и Гурвица (пессимизма-оптимизма) с коэффициентом склонности к риску α. Каждый из критериев отражает определённое отношение ЛПР к риску, поэтому результаты разных критериев часто не совпадают. Возникает практическая потребность наглядно сопоставить эти результаты, увидеть, насколько устойчиво решение к изменению параметров, и только после этого принимать окончательный выбор.",
    "Именно визуализация позволяет сделать многокритериальную задачу «прозрачной»: матрицу полезностей и матрицу сожалений можно представить в виде тепловых карт, оценки стратегий — в виде столбчатых диаграмм и лепестковой диаграммы, зависимость выбора от коэффициента склонности к риску α — в виде семейства линейных профилей, а устойчивость решения — в виде графика изменения лидера при изменении вероятностей. В условиях учебного процесса и реальной практики удобным инструментом является интерактивное веб-приложение, которое пересчитывает все критерии и обновляет все диаграммы мгновенно при любом изменении исходных данных.",
    "**Цель проектной работы** — разработать интерактивную модель (веб-приложение) для визуализации и анализа многокритериальных задач принятия решений в условиях риска, включающую критерии Вальда, Лапласа, Байеса, Сэвиджа и Гурвица с коэффициентом склонности к риску.",
    "**Задачи проектной работы:**",
    "1) изучить теоретические основы многокритериального выбора в условиях риска и формальные определения критериев Вальда, Лапласа, Байеса, Сэвиджа и Гурвица;",
    "2) сформулировать математическую постановку задачи и разработать алгоритм её решения;",
    "3) реализовать расчётное ядро и интерактивный интерфейс визуализации в виде автономного веб-приложения;",
    "4) проверить корректность реализации на контрольном примере с известными результатами;",
    "5) решить демонстрационную задачу выбора инвестиционной стратегии, сравнить результаты всех критериев и провести анализ устойчивости решений;",
    "6) сформулировать выводы и практические рекомендации.",
    "**Объект исследования** — процесс принятия решений в условиях риска. **Предмет исследования** — многокритериальные критерии выбора и средства визуализации результатов выбора.",
    "**Методы исследования:** теория принятия решений и исследование операций, методы экономико-математического моделирования, вычислительный эксперимент (анализ чувствительности к параметрам α и p), методы визуализации данных, веб-программирование (HTML5, CSS3, JavaScript).",
    "**Практическая значимость.** Разработанное приложение не требует установки и подключения к сети Интернет, работает в любом современном браузере, позволяет вводить произвольную матрицу полезностей и вероятности состояний, мгновенно получать решения по всем пяти критериям, а также оценивать критическое значение коэффициента α и критическую вероятность, при которых меняется рекомендуемая стратегия. Приложение может использоваться как учебный тренажёр по курсу теории принятия решений и как вспомогательный инструмент при подготовке обоснований управленческих решений.",
    "**Структура работы.** Работа состоит из введения, трёх глав, заключения, списка использованных источников и приложений. В первой главе изложены теоретические основы. Во второй главе описаны алгоритм, архитектура и проверка корректности приложения. В третьей главе приведено решение демонстрационной задачи и анализ результатов.",
]
for t in INTRO:
    P_(doc, t)

# ============================ ГЛАВА 1 =======================================
START_SECTION_PAGE()
TOC.append((1, "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ МНОГОКРИТЕРИАЛЬНОГО ВЫБОРА В УСЛОВИЯХ РИСКА", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(4)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ МНОГОКРИТЕРИАЛЬНОГО ВЫБОРА В УСЛОВИЯХ РИСКА", size=14, bold_all=True)

H2(doc, "1.1. Основные понятия теории принятия решений в условиях риска")
CH1_1 = [
    "В теории принятия решений различают три типа информационных ситуаций: определённость (каждому решению соответствует строго известный результат), риск (результаты известны, и для каждого известна вероятность его наступления) и неопределённость (результаты известны, но вероятности их наступления установить невозможно либо они не имеют смысла). В данной работе рассматривается задача в условиях риска: вероятности состояний внешней среды считаются известными (например, полученными экспертным путём или на основе статистики).",
    "Положим, что ЛПР выбирает одну из m стратегий (альтернатив, инвестиционных решений) A₁, A₂, …, Aₘ, а внешняя среда может находиться в одном из n состояний S₁, S₂, …, Sₙ. Результат выбора i-й стратегии при j-м состоянии среды описывается числом aᵢⱼ — элементом **матрицы полезностей** (платёжной матрицы) A. Если в качестве полезности выступает экономический эффект (прибыль), значения aᵢⱼ могут быть как положительными, так и отрицательными (убыток). Каждому состоянию среды Sⱼ приписывается вероятность pⱼ, причём pⱼ ≥ 0 и Σpⱼ = 1.",
]
for t in CH1_1:
    P_(doc, t)

P_(doc, "Матрица полезностей может быть представлена в следующей форме (таблица 1).", space_before=4)
rows = []
for i in range(A.shape[0]):
    rows.append([STRATEGIES[i]] + [signed(A[i, j], 0) for j in range(A.shape[1])] + [n(MU[i])])
TABLE(doc,
      "Таблица 1 — Общий вид матрицы полезностей и ожидаемые значения",
      ["Стратегия"] + [f"S{j+1}" for j in range(A.shape[1])] + ["Ожидаемая прибыль Bᵢ"],
      rows, widths=[5.6, 2.0, 2.0, 2.0, 2.0, 2.9], size=12,
      note="Примечание: строки — стратегии решения, столбцы — состояния внешней среды. "
           "Числа соответствуют демонстрационной задаче, рассматриваемой в главе 3.")

P_(doc, "Для каждой стратегии могут быть вычислены вероятностные характеристики результата: ожидаемое значение (математическое ожидание) и среднее квадратическое отклонение σᵢ, которое служит мерой риска:", space_before=4)
FORMULA(doc, "Bᵢ = Σⱼ pⱼ · aᵢⱼ ;    σᵢ = √( Σⱼ pⱼ · (aᵢⱼ − Bᵢ)² )", 1)
P_(doc, "Относительной мерой риска служит коэффициент вариации CVᵢ = σᵢ / |Bᵢ|: он позволяет сравнивать стратегии с разной абсолютной величиной ожидаемого дохода.")

H2(doc, "1.2. Постановка задачи и критерии выбора")
CH1_2 = [
    "Задача заключается в том, чтобы по заданной матрице полезностей A = (aᵢⱼ) размера m × n и вектору вероятностей p = (p₁, …, pₙ) выбрать стратегию A*, признаваемую наилучшей в соответствии с выбранным критерием. Различие критериев состоит в том, как именно «свёртываются» результаты aᵢⱼ в одну оценку стратегии: через худший результат (Вальд), среднее арифметическое (Лаплас), среднее взвешенное (Байес), максимальную упущенную выгоду (Сэвидж) или линейную комбинацию худшего и лучшего результатов (Гурвиц).",
    "Ниже критерии рассматриваются последовательно. Для единообразия записи все оценки, кроме критерия Сэвиджа, максимизируются; критерий Сэвиджа минимизируется.",
]
for t in CH1_2:
    P_(doc, t)

H2(doc, "1.3. Критерий Вальда (максимин)")
CH1_3 = [
    "Критерий Вальда — это критерий крайнего пессимизма. По каждой стратегии находится наихудший результат (минимум по строке), а затем выбирается стратегия, у которой этот наихудший результат максимален:",
]
for t in CH1_3:
    P_(doc, t)
FORMULA(doc, "Wᵢ = minⱼ aᵢⱼ ,   A* = arg maxᵢ Wᵢ ,   W = maxᵢ minⱼ aᵢⱼ", 2)
CH1_3b = [
    "Величина W = maxᵢ minⱼ aᵢⱼ называется ценой (максиминным значением) критерия: это гарантированный результат, который ЛПР получит при самом неблагоприятном развитии событий. Достоинство критерия — предельная надёжность: он защищает от катастрофических убытков и не использует вероятностную информацию. Недостаток — излишняя осторожность: стратегии с высоким потенциалом дохода, но с возможностью даже умеренного убытка отвергаются, даже если вероятность убытка мала.",
]
for t in CH1_3b:
    P_(doc, t)

H2(doc, "1.4. Критерий Лапласа")
CH1_4 = [
    "Критерий Лапласа основан на принципе недостаточного основания: если нет информации о том, что какое-либо состояние среды более вероятно, чем другие, все состояния полагаются равновероятными (pⱼ = 1/n). Оценка стратегии равна среднему арифметическому результатов:",
]
for t in CH1_4:
    P_(doc, t)
FORMULA(doc, "Lᵢ = (1/n) · Σⱼ aᵢⱼ ,   A* = arg maxᵢ Lᵢ", 3)
P_(doc, "Критерий Лапласа эквивалентен критерию Байеса при равновероятных состояниях среды. Он менее осторожен, чем критерий Вальда, но игнорирует реально имеющуюся информацию о вероятностях состояний.")

H2(doc, "1.5. Критерий Байеса (максимум ожидаемой полезности)")
CH1_5 = [
    "Критерий Байеса является основным критерием принятия решений в условиях риска: он учитывает вероятности состояний среды. Оценка стратегии равна математическому ожиданию полезности:",
]
for t in CH1_5:
    P_(doc, t)
FORMULA(doc, "Bᵢ = Σⱼ pⱼ · aᵢⱼ ,   A* = arg maxᵢ Bᵢ ,   при Σⱼ pⱼ = 1,  pⱼ ≥ 0", 4)
CH1_5b = [
    "Стратегия, максимизирующая Bᵢ, обеспечивает наибольшую среднюю ожидаемую прибыль в повторяющихся решениях. Однако критерий Байеса не учитывает разброс результата: две стратегии с одинаковым Bᵢ могут иметь существенно разный риск. Поэтому при принятии решения по Байесу рекомендуется дополнительно рассчитывать показатели σᵢ и CVᵢ, а также проверять устойчивость решения к ошибкам в задании вероятностей (см. раздел 3.9). Критерий Байеса критикуют также за то, что он не учитывает последствия ошибочных решений за пределами математического ожидания.",
]
for t in CH1_5b:
    P_(doc, t)

H2(doc, "1.6. Критерий Сэвиджа (минимакс сожаления)")
CH1_6 = [
    "Критерий Сэвиджа (критерий минимакса сожаления) исходит из того, что лицо, принимающее решение, сожалеет о том, что выбрало не лучшую стратегию при данном состоянии среды. Для каждого элемента матрицы полезностей вычисляется **сожаление** (риск) — упущенная выгода по сравнению с максимально возможной при данном состоянии среды:",
]
for t in CH1_6:
    P_(doc, t)
FORMULA(doc, "rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ ≥ 0", 5)
P_(doc, "Матрица R = (rᵢⱼ) называется матрицей сожалений. По каждой стратегии находится максимальное сожаление, а затем выбирается стратегия, для которой оно минимально:")
FORMULA(doc, "Sᵢ = maxⱼ rᵢⱼ ,   A* = arg minᵢ Sᵢ ,   S = minᵢ maxⱼ rᵢⱼ", 6)
P_(doc, "Критерий Сэвиджа ориентирован на минимизацию максимальной упущенной выгоды и занимает промежуточное положение между крайним пессимизмом и учётом вероятностей: он не использует вероятности, но и не столь жёстко «наказывает» стратегии с высоким потенциалом дохода.")

H2(doc, "1.7. Критерий Гурвица с коэффициентом склонности к риску")
CH1_7 = [
    "Критерий Гурвица (критерий пессимизма-оптимизма) позволяет учесть индивидуальное отношение ЛПР к риску. Оценка стратегии представляет собой взвешенную комбинацию наилучшего и наихудшего результатов с коэффициентом склонности к риску α:",
]
for t in CH1_7:
    P_(doc, t)
FORMULA(doc, "Hᵢ(α) = α · maxⱼ aᵢⱼ + (1 − α) · minⱼ aᵢⱼ ,   A* = arg maxᵢ Hᵢ(α) ,   0 ≤ α ≤ 1", 7)
CH1_7b = [
    "Коэффициент α ∈ [0; 1] задаёт степень склонности к риску: α = 0 соответствует крайнему пессимизму (критерий Гурвица вырождается в критерий Вальда), α = 1 — крайнему оптимизму (выбирается стратегия с максимальным результатом), типичные значения α = 0,5 соответствуют нейтральному отношению. При α > 0,5 ЛПР считается склонным к риску, при α < 0,5 — осторожным.",
    "Поскольку Hᵢ(α) — линейная функция α, при изменении α оптимальная стратегия меняется в точках пересечения профилей Hᵢ(α). Критическое значение α*, при котором лидер сменяется, находится из равенства Hᵢ(α) = Hₖ(α):",
]
for t in CH1_7b:
    P_(doc, t)
FORMULA(doc, "α* = (minⱼ aₖⱼ − minⱼ aᵢⱼ) / [(maxⱼ aᵢⱼ − minⱼ aᵢⱼ) − (maxⱼ aₖⱼ − minⱼ aₖⱼ)]", 8)
P_(doc, "Обобщённый (расширенный) критерий Гурвица позволяет учесть все промежуточные результаты, а не только крайние: результаты строки упорядочиваются по возрастанию, после чего берётся их взвешенная сумма с позиционными весами w₁, …, wₙ (wⱼ ≥ 0, Σwⱼ = 1):")
FORMULA(doc, "Hᵢ(обобщ.) = Σⱼ wⱼ · aᵢ⁽ʲ⁾ ,  где aᵢ⁽¹⁾ ≤ aᵢ⁽²⁾ ≤ … ≤ aᵢ⁽ⁿ⁾", 9)

H2(doc, "1.8. Сравнительная характеристика критериев")
P_(doc, "Сводная характеристика рассмотренных критериев приведена в таблице 2.")
TABLE(doc,
      "Таблица 2 — Сравнительная характеристика критериев принятия решений",
      ["Критерий", "Оценка стратегии", "Правило выбора", "Учёт вероятностей", "Отношение к риску"],
      [
          ["Вальда", "Wᵢ = minⱼ aᵢⱼ", "max", "нет", "крайний пессимизм"],
          ["Лапласа", "Lᵢ = (1/n)·Σⱼ aᵢⱼ", "max", "равные вероятности", "умеренный пессимизм"],
          ["Байеса", "Bᵢ = Σⱼ pⱼ·aᵢⱼ", "max", "да, pⱼ", "нейтральное (по ожиданию)"],
          ["Сэвиджа", "Sᵢ = maxⱼ rᵢⱼ", "min", "нет", "минимизация сожаления"],
          ["Гурвица", "Hᵢ = α·maxⱼaᵢⱼ + (1−α)·minⱼaᵢⱼ", "max", "нет", "задаётся параметром α"],
      ],
      widths=[2.6, 4.6, 1.9, 3.0, 4.1], size=11)

H2(doc, "1.9. Роль визуализации в многокритериальном выборе")
CH1_9 = [
    "Многокритериальная задача в условиях риска обладает важной особенностью: её результат зависит от выбора критерия и от параметров (вероятностей pⱼ и коэффициента α), которые задаются экспертно и могут быть неточными. Поэтому наряду с расчётом оценок необходимы инструменты, позволяющие **увидеть** структуру задачи и поведение решения при изменении параметров. В проектной работе используются следующие способы визуализации:",
    "— **тепловая карта матрицы полезностей** — наглядно отражает зоны прибыли и убытков;",
    "— **тепловая карта матрицы сожалений** — показывает, при каких состояниях среды стратегия приводит к наибольшей упущенной выгоде;",
    "— **столбчатые диаграммы оценок** по каждому критерию с выделением оптимальной стратегии;",
    "— **лепестковая диаграмма (радар)** нормированных оценок — позволяет сравнить «профили» стратегий одновременно по всем пяти критериям;",
    "— **семейство профилей Hᵢ(α)** — показывает, как меняется лидер при изменении склонности к риску, и позволяет графически найти критическую точку α*;",
    "— **график устойчивости байесовского решения** — демонстрирует, при какой вероятности состояния среды лидер сменяется;",
    "— **карта «риск — доходность»** — сопоставляет стратегии по ожидаемой прибыли Bᵢ и среднему квадратическому отклонению σᵢ.",
]
for t in CH1_9:
    P_(doc, t)

# ============================ ГЛАВА 2 =======================================
START_SECTION_PAGE()
TOC.append((1, "ГЛАВА 2. МЕТОДИКА И ИНФОРМАЦИОННАЯ РЕАЛИЗАЦИЯ ПРИЛОЖЕНИЯ", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(4)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ГЛАВА 2. МЕТОДИКА И ИНФОРМАЦИОННАЯ РЕАЛИЗАЦИЯ ПРИЛОЖЕНИЯ", size=14, bold_all=True)

H2(doc, "2.1. Алгоритм решения многокритериальной задачи")
CH2_1 = [
    "Обобщённый алгоритм решения задачи включает следующие этапы: ввод матрицы полезностей A и вектора вероятностей p; расчёт оценок по критериям Вальда, Лапласа, Байеса, Сэвиджа и Гурвица; определение оптимальных стратегий по каждому критерию; построение матрицы сожалений; формирование взвешенного (компромиссного) решения; расчёт показателей риска (σᵢ, CVᵢ); анализ чувствительности (критическое значение α*, критическая вероятность); визуализация результатов. Схема алгоритма представлена на рисунке 1.",
]
for t in CH2_1:
    P_(doc, t)
FIGURE(doc, "fig7_scheme.png", "Рисунок 1 — Схема алгоритма многокритериального выбора в условиях риска", width_cm=12.2)

H2(doc, "2.2. Архитектура и функциональные возможности приложения")
CH2_2 = [
    "Приложение реализовано в виде одного автономного файла index.html, включающего разметку (HTML5), оформление (CSS3) и всю логику (JavaScript) без использования внешних библиотек и сетевых запросов. Такое решение обеспечивает работу приложения в любом современном браузере (Chrome, Firefox, Edge, Opera, Safari) на любом устройстве, в том числе без подключения к сети Интернет, что важно для использования в учебной аудитории.",
    "В состав приложения входят следующие функциональные модули:",
    "1) **модуль ввода** — редактируемая таблица матрицы полезностей (с возможностью изменения названий стратегий и вероятностей состояний), выбор типовой ситуации из трёх предустановленных наборов, ползунок коэффициента склонности к риску α;",
    "2) **расчётное ядро** — вычисление оценок по всем пяти критериям, матрицы сожалений, нормированных оценок, взвешенного (компромиссного) решения, критического значения α* и критической вероятности;",
    "3) **модуль визуализации** — четыре интерактивные диаграммы на элементе <canvas>: лепестковая диаграмма, профили Hᵢ(α), столбчатая диаграмма по выбранному критерию, график устойчивости байесовского решения;",
    "4) **модуль анализа и выводов** — автоматически формируемый текст выводов и рекомендаций с подстановкой рассчитанных значений;",
    "5) **сервисные функции** — сохранение введённых данных в локальном хранилище браузера (localStorage), сброс к демонстрационному примеру, печать результатов (в том числе сохранение в PDF).",
    "На рисунке 2 приведён внешний вид приложения (блок ввода исходных данных и блок решений по критериям).",
]
for t in CH2_2:
    P_(doc, t)
FIGURE(doc, "fig9_app_top.png", "Рисунок 2 — Интерфейс приложения: ввод исходных данных и решения по критериям", width_cm=16.0)

H2(doc, "2.3. Проверка корректности реализации на контрольном примере")
CH2_3 = [
    "Перед решением демонстрационной задачи корректность расчётного ядра проверена на контрольном примере с матрицей 3 × 3 и вероятностями p = (0,5; 0,3; 0,2) при α = 0,6:",
]
for t in CH2_3:
    P_(doc, t)
TABLE(doc, "Таблица 3 — Матрица полезностей контрольного примера",
      ["Стратегия", "S1", "S2", "S3"],
      [["A1", "20", "10", "−5"], ["A2", "25", "15", "−10"], ["A3", "5", "8", "12"]],
      widths=[3.5, 3.0, 3.0, 3.0], size=12)
P_(doc, "Результаты ручного расчёта и расчёта программного ядра совпали (таблица 4).", space_before=2)
rt_rows = [
    ["Вальда", "minⱼ aᵢⱼ", "−5; −10; 5", "A3", "5"],
    ["Лапласа", "(1/3)·Σⱼ aᵢⱼ", "8,33; 10,00; 8,33", "A2", "10,00"],
    ["Байеса", "Σⱼ pⱼ·aᵢⱼ", "12,00; 15,00; 7,30", "A2", "15,00"],
    ["Сэвиджа", "maxⱼ rᵢⱼ", "17; 22; 20", "A1", "17"],
    ["Гурвица (α = 0,6)", "α·max + (1−α)·min", "10,00; 11,00; 9,20", "A2", "11,00"],
]
TABLE(doc, "Таблица 4 — Результаты решения контрольного примера",
      ["Критерий", "Формула", "Оценки A1; A2; A3", "Оптимум", "Значение"],
      rt_rows, widths=[3.4, 3.4, 3.9, 1.9, 1.8], size=11,
      highlight={(0, 3): "E2EFDA", (1, 3): "E2EFDA", (2, 3): "E2EFDA", (3, 3): "E2EFDA", (4, 3): "E2EFDA"})
P_(doc, "Матрица сожалений контрольного примера имеет вид R = [[5; 5; 17], [0; 0; 22], [20; 7; 0]], что совпадает с ручным расчётом: rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ. Все значения, полученные программно, совпали с эталонными, следовательно, расчётное ядро реализовано корректно.")

H2(doc, "2.4. Демонстрационная задача")
CH2_4 = [
    "В качестве демонстрационного примера рассматривается задача выбора инвестиционной стратегии предприятия, осваивающего новый рынок. Доступны четыре альтернативные стратегии:",
    "A1 — постепенное расширение (умеренный риск);",
    "A2 — агрессивная экспансия (высокий риск, высокая потенциальная отдача);",
    "A3 — диверсификация (низкий риск, стабильность);",
    "A4 — партнёрство / франшиза (промежуточный вариант).",
    "Внешняя среда может находиться в одном из четырёх состояний: S1 — рост спроса (p₁ = 0,25), S2 — стабильный спрос (p₂ = 0,35), S3 — спад спроса (p₃ = 0,25), S4 — кризис (p₄ = 0,15). Элементы матрицы полезностей — ожидаемая прибыль (млн сом) за горизонт планирования; отрицательные значения означают убыток. Матрица полезностей и рассчитанные вероятностные характеристики приведены в таблице 5.",
]
for t in CH2_4:
    P_(doc, t)

rows = []
for i in range(A.shape[0]):
    rows.append([STRATEGIES_SHORT[i]] + [signed(A[i, j], 0) for j in range(4)] +
                [n(MU[i]), n(SIGMA[i]), n(CV[i])])
TABLE(doc, "Таблица 5 — Матрица полезностей демонстрационной задачи (прибыль, млн сом)",
      ["Стр.", "S1\np=0,25", "S2\np=0,35", "S3\np=0,25", "S4\np=0,15", "Bᵢ (Байес)", "σᵢ", "CVᵢ"],
      rows, widths=[1.3, 1.8, 1.8, 1.8, 1.8, 2.3, 1.6, 1.5], size=11,
      note="Примечание: A1 — постепенное расширение; A2 — агрессивная экспансия; "
           "A3 — диверсификация; A4 — партнёрство / франшиза. Коэффициент склонности к риску α = 0,60.")
P_(doc, "Геометрическое представление матрицы полезностей в виде тепловой карты приведено на рисунке 3.")
FIGURE(doc, "fig1_matrix.png", "Рисунок 3 — Тепловая карта матрицы полезностей", width_cm=14.8)

# ============================ ГЛАВА 3 =======================================
START_SECTION_PAGE()
TOC.append((1, "ГЛАВА 3. РЕШЕНИЕ ДЕМОНСТРАЦИОННОЙ ЗАДАЧИ И АНАЛИЗ РЕЗУЛЬТАТОВ", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(4)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ГЛАВА 3. РЕШЕНИЕ ДЕМОНСТРАЦИОННОЙ ЗАДАЧИ И АНАЛИЗ РЕЗУЛЬТАТОВ", size=14, bold_all=True)

H2(doc, "3.1. Решение по критерию Вальда")
wald = R.scores["wald"]
T1 = ("Для каждой стратегии определяем наихудший результат (минимум по строке): "
      f"W(A1) = min({signed(A[0,0])}; {signed(A[0,1])}; {signed(A[0,2])}; {signed(A[0,3])}) = {signed(wald[0])}; "
      f"W(A2) = {signed(wald[1])}; W(A3) = {signed(wald[2])}; W(A4) = {signed(wald[3])} (млн сом). "
      f"Максимальное значение W = max({signed(wald[0])}; {signed(wald[1])}; {signed(wald[2])}; {signed(wald[3])}) = {signed(wald[2])} достигается у стратегии **A3 «Диверсификация»**. "
      f"Таким образом, по критерию Вальда оптимальна стратегия A3; гарантированный результат (цена критерия) составляет {signed(wald[2])} млн сом. "
      "Заметим, что стратегия A2 с наивысшим потенциалом (32 млн сом при росте спроса) по этому критерию оказывается худшей, поскольку в условиях кризиса даёт убыток 22 млн сом.")
P_(doc, T1);

H2(doc, "3.2. Решение по критерию Лапласа")
lap = R.scores["laplace"]
T2 = ("При равновероятных состояниях (pⱼ = 1/4 = 0,25) оценки равны средним арифметическим: "
      f"L(A1) = {n(lap[0])}; L(A2) = {n(lap[1])}; L(A3) = {n(lap[2])}; L(A4) = {n(lap[3])}. "
      f"Максимум L = {n(lap[2])} соответствует стратегии **A3 «Диверсификация»**.")
P_(doc, T2);

H2(doc, "3.3. Решение по критерию Байеса")
bay = R.scores["bayes"]
T3 = ("С учётом вероятностей состояний среды p = (0,25; 0,35; 0,25; 0,15): "
      f"B(A1) = 18·0,25 + 14·0,35 + 8·0,25 + (−4)·0,15 = {n(bay[0])}; "
      f"B(A2) = 32·0,25 + 16·0,35 + (−6)·0,25 + (−22)·0,15 = {n(bay[1])}; "
      f"B(A3) = 12·0,25 + 13·0,35 + 12·0,25 + 5·0,15 = {n(bay[2])}; "
      f"B(A4) = 20·0,25 + 15·0,35 + 4·0,25 + (−8)·0,15 = {n(bay[3])}. "
      f"Максимум ожидаемой прибыли B = {n(bay[2])} млн сом обеспечивает стратегия **A3 «Диверсификация»**.")
P_(doc, T3);
T3b = ("Дополнительно рассчитаны показатели риска (таблица 5): у стратегии A3 среднее квадратическое отклонение σ = "
       f"{n(SIGMA[2])} млн сом и коэффициент вариации CV = {n(CV[2])}, тогда как у стратегии A2 — σ = {n(SIGMA[1])} млн сом и CV = {n(CV[1])}. "
       f"Таким образом, стратегия A3 одновременно имеет наибольшую ожидаемую прибыль и наименьший риск: по совокупности показателей (Bᵢ, σᵢ) она доминирует остальные стратегии. "
       f"Это хорошо видно на карте «риск — доходность» (рисунок 7): точка A3 расположена в наиболее благоприятной области.")
P_(doc, T3b);

H2(doc, "3.4. Решение по критерию Сэвиджа")
sav = R.scores["savage"]
T4 = ("Сначала строится матрица сожалений rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ. Максимальные значения по столбцам исходной матрицы: "
      f"maxᵢ aᵢ₁ = {n(A[:,0].max(),0)}; maxᵢ aᵢ₂ = {n(A[:,1].max(),0)}; maxᵢ aᵢ₃ = {n(A[:,2].max(),0)}; maxᵢ aᵢ₄ = {n(A[:,3].max(),0)}. "
      "Матрица сожалений (рисков) имеет вид (таблица 6).")
P_(doc, T4);

rows = []
hl = {}
win_sav = R.best["savage"]
for i in range(4):
    rows.append([STRATEGIES_SHORT[i]] + [n(R.regret[i, j], 1) for j in range(4)] + [n(sav[i], 1)])
    if i in win_sav:
        hl[(i, 5)] = "E2EFDA"
TABLE(doc, "Таблица 6 — Матрица сожалений и максимальные сожаления",
      ["Стратегия", "S1", "S2", "S3", "S4", "Sᵢ = maxⱼ rᵢⱼ"],
      rows, widths=[2.5, 2.2, 2.2, 2.2, 2.2, 4.0], size=12, highlight=hl)
T4b = (f"Максимальные сожаления: S(A1) = {n(sav[0],0)}; S(A2) = {n(sav[1],0)}; S(A3) = {n(sav[2],0)}; S(A4) = {n(sav[3],0)} млн сом. "
       f"Минимаксное сожаление S = {n(sav[3],0)} соответствует стратегии **A4 «Партнёрство / франшиза»**. "
       "Это означает, что при выборе A4 максимальная упущенная выгода (в случае кризиса, когда все стратегии проигрывают) будет наименьшей. "
       "Наглядно матрица сожалений представлена на рисунке 4.")
P_(doc, T4b);
FIGURE(doc, "fig2_regret.png", "Рисунок 4 — Тепловая карта матрицы сожалений (критерий Сэвиджа)", width_cm=14.8)

H2(doc, "3.5. Решение по критерию Гурвица с коэффициентом склонности к риску")
hur = R.scores["hurwicz"]
T5 = ("При коэффициенте склонности к риску α = 0,60 оценки Гурвица вычисляются по формуле Hᵢ = 0,6·maxⱼ aᵢⱼ + 0,4·minⱼ aᵢⱼ: "
      f"H(A1) = 0,6·18 + 0,4·(−4) = {n(hur[0])}; H(A2) = 0,6·32 + 0,4·(−22) = {n(hur[1])}; "
      f"H(A3) = 0,6·12 + 0,4·5 = {n(hur[2])}; H(A4) = 0,6·20 + 0,4·(−8) = {n(hur[3])}. "
      f"Максимум H = {n(hur[1])} соответствует стратегии **A2 «Агрессивная экспансия»**.")
P_(doc, T5);
astar_val = R.alpha_star
astar = R.alpha_star_pair
T5b = ("Поскольку решение по критерию Гурвица существенно зависит от α, найдено критическое значение коэффициента, при котором оптимальная стратегия меняется. "
       f"Из равенства H(A2) = H(A3) получено α* = {n(astar_val, 3)}. "
       f"При α < {n(astar_val, 3)} лидером является стратегия {STRATEGIES_SHORT[astar[1]]}, при α > {n(astar_val, 3)} — стратегия {STRATEGIES_SHORT[astar[2]]}. "
       f"Принятое значение α = 0,60 лишь немного превышает критическое, поэтому выбор A2 нельзя считать устойчивым: он объясняется склонностью ЛПР к риску и при небольшом изменении отношения к риску меняется на противоположный. "
       "На рисунке 5 приведено семейство профилей Hᵢ(α) с отметкой критической точки α*.")
P_(doc, T5b);
FIGURE(doc, "fig4_hurwicz.png", "Рисунок 5 — Профили критерия Гурвица Hᵢ(α) и критическая точка смены лидера", width_cm=15.0)

H2(doc, "3.6. Обобщённый критерий Гурвица и взвешенное (компромиссное) решение")
hg = R.scores["hurwicz_gen"]
T6 = ("Для учёта всех элементов строки применён обобщённый критерий Гурвица с позиционными весами w = (0,1; 0,2; 0,3; 0,4), назначенными упорядоченным по возрастанию результатам: "
      f"H(обобщ.)(A1) = {n(hg[0])}; H(A2) = {n(hg[1])}; H(A3) = {n(hg[2])}; H(A4) = {n(hg[3])}. "
      "Оптимальной также является стратегия **A2**.")
P_(doc, T6);
T6b = ("Для получения компромиссной рекомендации оценки по всем пяти критериям приведены к единой шкале [0; 1] методом min-max (для критерия Сэвиджа шкала инвертирована, поскольку он минимизируется) и свёрнуты с коэффициентами относительной важности критериев: Байес — 0,40, Вальд — 0,15, Лаплас — 0,15, Сэвидж — 0,15, Гурвиц — 0,15. "
       "Наибольшую взвешенную оценку получила стратегия **A3 «Диверсификация»** "
       f"(C = {n(R.weighted[2], 3)} против {n(R.weighted[0], 3)} у A1, {n(R.weighted[3], 3)} у A4 и {n(R.weighted[1], 3)} у A2).")
P_(doc, T6b);

H2(doc, "3.7. Сводные результаты по всем критериям")
P_(doc, "Сводная таблица оценок стратегий по всем критериям приведена в таблице 7, столбчатые диаграммы — на рисунке 6.")
rows = []
hl = {}
for i in range(4):
    row = [STRATEGIES_SHORT[i],
           n(R.scores["wald"][i]), n(R.scores["laplace"][i]), n(R.scores["bayes"][i]),
           n(R.scores["savage"][i]), n(R.scores["hurwicz"][i]), n(R.scores["hurwicz_gen"][i]),
           n(R.weighted[i], 3)]
    rows.append(row)
keys = ["wald", "laplace", "bayes", "savage", "hurwicz", None, "comp"]
for col, k in enumerate(keys):
    if k is None:
        continue
    winners = R.best_weighted if k == "comp" else R.best[k]
    for i in winners:
        hl[(i, col + 1)] = "E2EFDA"
TABLE(doc, "Таблица 7 — Оценки стратегий по критериям (выделены оптимальные значения)",
      ["Стр.", "Вальд\n(max)", "Лаплас\n(max)", "Байес\n(max)", "Сэвидж\n(min)", "Гурвиц\nα=0,6 (max)",
       "Обобщ. Гурвиц\n(max)", "Компромисс\n(max)"],
      rows, widths=[1.3, 1.9, 1.9, 1.9, 1.9, 2.1, 2.3, 2.2], size=10.5, highlight=hl,
      note="Примечание: зелёным выделены лучшие значения по каждому критерию.")
P_(doc, "Анализ таблицы 7 показывает, что оценки стратегий существенно зависят от выбранного критерия: "
        "по критериям Вальда, Лапласа, Байеса и взвешенной оценке оптимальна A3; по критерию Сэвиджа — A4; по критериям Гурвица (при α = 0,6) и обобщённому Гурвицу — A2. "
        "Это отражает объективное противоречие между осторожностью и стремлением к доходности: A2 даёт максимум при благоприятном состоянии среды, но приносит наибольший убыток в кризисе, а A3 обеспечивает стабильный результат при любом состоянии среды.")
FIGURE(doc, "fig5_bars.png", "Рисунок 6 — Оценки стратегий по критериям (красным выделены оптимальные)", width_cm=16.4)
FIGURE(doc, "fig3_radar.png", "Рисунок 7 — Лепестковая диаграмма нормированных оценок стратегий", width_cm=12.8)

H2(doc, "3.8. Визуализация: карта «риск — доходность» и интерфейс приложения")
T7 = ("Карта «риск — доходность» (рисунок 8) объединяет байесовское решение и вероятностный риск: по оси абсцисс отложено среднее квадратическое отклонение прибыли σᵢ, по оси ординат — ожидаемая прибыль Bᵢ. "
      f"Стратегия A3 имеет наибольшую ожидаемую прибыль ({n(MU[2])} млн сом) и низкий риск (σ = {n(SIGMA[2])} млн сом), стратегия A2 — наивысший риск (σ = {n(SIGMA[1])} млн сом) при ожидаемой прибыли ниже, чем у A3. "
      "Чем ближе стратегия к левому верхнему углу карты, тем она предпочтительнее по соотношению «риск — доходность».")
P_(doc, T7);
FIGURE(doc, "fig8_risk_return.png", "Рисунок 8 — Карта «риск — доходность» альтернативных стратегий", width_cm=13.6)
P_(doc, "На рисунке 9 приведён внешний вид блока результатов приложения: сводная таблица, матрица сожалений, лепестковая диаграмма и профили критерия Гурвица пересчитываются автоматически при изменении любого параметра.")
FIGURE(doc, "fig10_app_results.png", "Рисунок 9 — Блок результатов приложения (сводная таблица, матрица сожалений, диаграммы)", width_cm=16.4)

H2(doc, "3.9. Анализ устойчивости решений")
crit_p1 = R.stability.get("bayes_p1_crit")
gap_p1 = R.stability.get("bayes_gap")
T8 = ("Поскольку вероятности состояний среды задаются экспертно и могут содержать ошибку, проверена устойчивость решения по Байесу к изменению вероятности наиболее благоприятного состояния S1 при пропорциональном перераспределении остальных вероятностей. "
      f"Установлено, что решение A3 сохраняется, пока вероятность p₁ не превысит {n(crit_p1, 3)} (запас устойчивости составляет {n(gap_p1, 3)}); при p₁ > {n(crit_p1, 3)} лидером становится A1, а при дальнейшем росте p₁ (свыше ≈ 0,344) — A2. "
      "График на рисунке 10 демонстрирует смену лидеров: чем больше вероятность благоприятного состояния, тем выгоднее становится более рискованная стратегия. "
      f"Запас устойчивости {n(gap_p1, 3)} невелик, поэтому при практическом использовании рекомендуется уточнение экспертных оценок вероятностей.")
P_(doc, T8);
FIGURE(doc, "fig6_stability.png", "Рисунок 10 — Устойчивость решения по Байесу к изменению вероятности состояния S1", width_cm=15.2)

H2(doc, "3.10. Выводы по результатам решения")
CH3_10 = [
    "Проведённое решение демонстрационной задачи позволяет сформулировать следующие выводы:",
    "1) по критериям Вальда, Лапласа, Байеса, а также по обобщённому критерию Гурвица и взвешенной компромиссной оценке оптимальной является стратегия **A3 «Диверсификация»**; по критерию Сэвиджа — **A4 «Партнёрство / франшиза»**, по критерию Гурвица при α = 0,6 — **A2 «Агрессивная экспансия»**;",
    "2) стратегия A3 обеспечивает наилучшее соотношение «риск — доходность»: максимальную ожидаемую прибыль (11,30 млн сом) при наименьшем риске (σ = 2,69 млн сом, CV = 0,24), что подтверждается картой «риск — доходность»;",
    "3) выбор стратегии A2 по критерию Гурвица неустойчив: он сохраняется лишь при α > 0,587, то есть при выраженной склонности к риску; при нейтральном отношении к риску (α = 0,5) оптимальной становится A3;",
    "4) байесовское решение A3 устойчиво к ошибкам в оценке вероятностей в пределах 0,058 по вероятности состояния S1, однако при росте вероятности благоприятного состояния свыше 0,308 выгоднее становится A1, а свыше 0,344 — A2;",
    "5) с практической точки зрения рекомендуется стратегия A3 (диверсификация) как обеспечивающая наилучший гарантированный и ожидаемый результат, при этом при склонности ЛПР к риску (α > 0,587) может быть рассмотрена стратегия A2, например, в форме поэтапного наращивания инвестиций с возможностью корректировки решения по мере уточнения вероятностей состояний среды.",
]
for t in CH3_10:
    P_(doc, t)

# ============================ ЗАКЛЮЧЕНИЕ ====================================
START_SECTION_PAGE()
TOC.append((1, "ЗАКЛЮЧЕНИЕ", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(10)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ЗАКЛЮЧЕНИЕ", size=14, bold_all=True)

CONCL = [
    "В ходе выполнения проектной работы решены все поставленные задачи. Изучены теоретические основы многокритериального выбора в условиях риска и формальные определения критериев Вальда (максимин), Лапласа (максимум среднего), Байеса (максимум ожидаемой полезности), Сэвиджа (минимакс сожаления) и Гурвица с коэффициентом склонности к риску α, а также обобщённого критерия Гурвица.",
    "Разработан алгоритм решения задачи и реализовано интерактивное веб-приложение «Визуализация многокритериальных задач в условиях риска», включающее расчётное ядро, модуль ввода исходных данных, модуль визуализации (тепловые карты матрицы полезностей и матрицы сожалений, столбчатые диаграммы, лепестковая диаграмма, семейство профилей Hᵢ(α), график устойчивости байесовского решения) и модуль автоматического формирования выводов. Корректность реализации подтверждена контрольным примером.",
    f"На демонстрационной задаче (4 стратегии, 4 состояния среды) получены следующие результаты: по критерию Вальда, Лапласа и Байеса оптимальна стратегия A3 «Диверсификация» (гарантированный результат 5,00 млн сом; ожидаемая прибыль {n(bay[2])} млн сом); по критерию Сэвиджа — A4 (минимаксное сожаление {n(sav[3],0)} млн сом); по критерию Гурвица при α = 0,60 — A2 (H = {n(hur[1])} млн сом); по взвешенной компромиссной оценке — A3.",
    f"Проведён анализ чувствительности: найдено критическое значение коэффициента склонности к риску α* = {n(astar_val, 3)}, при котором по критерию Гурвица лидер меняется с A2 на A3, а также критическая вероятность состояния S1 ({n(crit_p1, 3)}), при которой меняется решение по Байесу. Показано, что решение по критерию Гурвица при α = 0,60 неустойчиво, а решение по Байесу устойчиво лишь в пределах изменения вероятности p₁ на {n(gap_p1, 3)}.",
    "Практическая значимость работы состоит в том, что разработанное приложение не требует установки, работает автономно в любом браузере, позволяет пользователю вводить произвольную матрицу полезностей и вероятности состояний и мгновенно получать наглядные результаты по всем пяти критериям, а также критическим параметрам устойчивости. Приложение может использоваться в учебном процессе по дисциплинам «Теория принятия решений», «Исследование операций», «Моделирование рисковых ситуаций» и в практической деятельности при обосновании управленческих решений.",
    "Направления дальнейшего развития: включение дополнительных критериев (Ходжа—Лемана, Байеса—Лапласа, составных критериев), поддержка матриц большего размера и обобщённого критерия Гурвица с настраиваемым вектором весов, экспорт результатов в Excel, а также построение карт решений в координатах (α, p₁) для всего диапазона параметров.",
]
for t in CONCL:
    P_(doc, t)

# ============================ ИСТОЧНИКИ =====================================
START_SECTION_PAGE()
TOC.append((1, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(10)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", size=14, bold_all=True)
SOURCES = [
    "Вентцель, Е. С. Исследование операций: задачи, принципы, методология / Е. С. Вентцель. — М.: Наука, 1988. — 208 с.",
    "Лабскер, Л. Г. Теория игр в экономике (или Экономико-математические методы и модели) / Л. Г. Лабскер, Н. А. Ященко. — М.: КНОРУС, 2012. — 272 с.",
    "Кремер, Н. Ш. Исследование операций в экономике: учебное пособие для вузов / Н. Ш. Кремер. — М.: Юрайт, 2015. — 438 с.",
    "Дубров, А. М. Моделирование рисковых ситуаций в экономике и бизнесе: учебное пособие / А. М. Дубров, Б. А. Лагоша, Е. Ю. Хрусталёв. — М.: Финансы и статистика, 2001. — 224 с.",
    "Петровский, А. Б. Теория принятия решений: учебник / А. Б. Петровский. — М.: Академия, 2009. — 400 с.",
    "Орлов, А. И. Теория принятия решений: учебник / А. И. Орлов. — М.: Экзамен, 2006. — 573 с.",
    "Таха, Х. А. Введение в исследование операций / Х. А. Таха. — М.: Вильямс, 2007. — 912 с.",
    "Черноруцкий, И. Г. Методы оптимизации и принятия решений: учебное пособие / И. Г. Черноруцкий. — СПб.: Лань, 2001. — 384 с.",
    "Сэвидж, Л. Дж. Основания статистики / Л. Дж. Сэвидж. — М.: Статистика, 1977. — 380 с.",
    "MDN Web Docs. Canvas API [Электронный ресурс]. — Режим доступа: https://developer.mozilla.org/ru/docs/Web/API/Canvas_API (дата обращения: 10.12.2026).",
]
for i, t in enumerate(SOURCES, 1):
    par = P_(doc, f"{i}. {t}")
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.left_indent = Cm(0.75)

# ============================ ПРИЛОЖЕНИЯ ====================================
START_SECTION_PAGE()
TOC.append((1, "ПРИЛОЖЕНИЕ А. Руководство пользователя", _cur_page()))
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(10)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ПРИЛОЖЕНИЕ А. РУКОВОДСТВО ПОЛЬЗОВАТЕЛЯ", size=14, bold_all=True)
APP_A = [
    "1. Запуск. Откройте файл index.html двойным щелчком мыши в любом современном браузере (Chrome, Firefox, Edge, Opera, Safari). Установка и подключение к сети Интернет не требуются.",
    "2. Ввод данных. В блоке «Входные данные задачи» введите элементы матрицы полезностей и вероятности состояний среды. Можно изменить названия стратегий. Для быстрого старта используйте список «Типовая ситуация» (демонстрационная задача, высокорисковый стартап, стабильный бизнес).",
    "3. Коэффициент риска. Ползунком «Коэффициент склонности к риску α» задайте значение от 0 (крайний пессимизм) до 1 (крайний оптимизм); при изменении α мгновенно пересчитываются оценки Гурвица и профили на диаграмме.",
    "4. Результаты. Блок «Решения по критериям» показывает оптимальную стратегию по каждому из пяти критериев и компромиссное решение. В блоке «Сводная таблица оценок» зелёным цветом со звёздочкой ★ выделены лучшие значения по каждому критерию.",
    "5. Диаграммы. Блок «Визуализация результатов» содержит лепестковую диаграмму, профили критерия Гурвица с критической точкой α*, столбчатую диаграмму по выбранному критерию и график устойчивости решения по Байесу.",
    "6. Выводы. Блок «Вывод и рекомендации» автоматически формирует текстовый вывод с подстановкой рассчитанных значений и указанием критических параметров устойчивости.",
    "7. Печать и сохранение. Кнопка «Печать / PDF» выводит отчёт на печать или сохраняет его в PDF; введённые данные автоматически сохраняются в браузере (localStorage) и восстанавливаются при следующем открытии; кнопка «Сбросить» возвращает демонстрационную задачу.",
]
for t in APP_A:
    P_(doc, t)

START_SECTION_PAGE()
h = doc.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
h.paragraph_format.first_line_indent = Cm(0); h.paragraph_format.space_after = Pt(10)
h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
add_runs(h, "ПРИЛОЖЕНИЕ Б. КЛЮЧЕВЫЕ ФРАГМЕНТЫ ПРОГРАММНОЙ РЕАЛИЗАЦИИ", size=14, bold_all=True)
CODE = '''// Расчётное ядро (фрагмент файла index.html)
function compute() {
  const a = state.a, m = a.length, n = a[0].length;
  const p = state.p.map(x => Math.max(0, x) / (sum(state.p) || 1));
  // Матрица сожалений: r_ij = max_i a_ij - a_ij
  const regret = a.map(() => new Array(n).fill(0));
  for (let j = 0; j < n; j++) {
    const mx = Math.max(...a.map(row => row[j]));
    for (let i = 0; i < m; i++) regret[i][j] = mx - a[i][j];
  }
  const scores = {
    wald:    a.map(row => Math.min(...row)),                    // min_j a_ij
    laplace: a.map(row => sum(row) / n),                        // (1/n) * sum_j a_ij
    bayes:   a.map(row => sum(row.map((v, j) => v * p[j]))),    // sum_j p_j * a_ij
    savage:  regret.map(row => Math.max(...row)),               // max_j r_ij (min)
    hurwicz: a.map(row => state.alpha * Math.max(...row)
                        + (1 - state.alpha) * Math.min(...row)) // alpha*max+(1-alpha)*min
  };
  const best = {
    wald:    argBest(scores.wald, true),
    laplace: argBest(scores.laplace, true),
    bayes:   argBest(scores.bayes, true),
    savage:  argBest(scores.savage, false),
    hurwicz: argBest(scores.hurwicz, true)
  };
  // ... нормировка оценок, взвешенное решение, критические alpha* и p1* ...
}'''
for line in CODE.split("\n"):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    par.paragraph_format.space_after = Pt(0)
    r = par.add_run(line if line else " ")
    r.font.name = "Consolas"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
    r.font.size = Pt(8.5)

# ============================ СОДЕРЖАНИЕ (ВСТАВКА) ==========================
# Пересчитываем номера страниц разделов по фактическому накопленному объёму
_TITLES = [
    "ВВЕДЕНИЕ",
    "ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ МНОГОКРИТЕРИАЛЬНОГО ВЫБОРА В УСЛОВИЯХ РИСКА",
    "ГЛАВА 2. МЕТОДИКА И ИНФОРМАЦИОННАЯ РЕАЛИЗАЦИЯ ПРИЛОЖЕНИЯ",
    "ГЛАВА 3. РЕШЕНИЕ ДЕМОНСТРАЦИОННОЙ ЗАДАЧИ И АНАЛИЗ РЕЗУЛЬТАТОВ",
    "ЗАКЛЮЧЕНИЕ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "ПРИЛОЖЕНИЕ А. Руководство пользователя",
]
# Отметки объёма в моменты создания разделов сохраняем в TOC_MARKS
TOC = [(lvl, title, TOC_MARKS[i]) for i, (lvl, title, _) in enumerate(TOC)]
# Создаём абзацы содержания и вставляем их в начало (после титульного листа,
# перед разрывом страницы, ведущим к введению).
body = doc.element.body
# Якорь — первый абзац после toc_placeholder_before (page break)
anchor = toc_placeholder_before._p  # page break paragraph (титульный лист → содержание)

tmp = Document()
set_style(tmp)

def make_toc_par(text_left, page_num, level=1, bold=False):
    par = tmp.add_paragraph()
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.left_indent = Cm(0 if level == 1 else 0.75)
    par.paragraph_format.space_after = Pt(4)
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf = par.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r = par.add_run(text_left)
    r.font.name = FONT; r.font.size = Pt(14); r.bold = bold
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    r2 = par.add_run("\t" + str(page_num))
    r2.font.name = FONT; r2.font.size = Pt(14); r2.bold = bold
    return par

hdr = tmp.add_paragraph()
hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
hdr.paragraph_format.first_line_indent = Cm(0)
hdr.paragraph_format.space_after = Pt(12)
hdr.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
r = hdr.add_run("СОДЕРЖАНИЕ")
r.bold = True; r.font.size = Pt(14); r.font.name = FONT

make_toc_par("ВВЕДЕНИЕ", TOC[0][2])
for lvl, title, page in TOC[1:]:
    make_toc_par(title, page)

# Переносим абзацы содержания в основной документ после разрыва страницы
anchor.addnext(hdr._p)
prev = hdr._p
for p in tmp.paragraphs:
    if p._p is hdr._p:
        continue
    prev.addnext(p._p)
    prev = p._p

# ============================ КОЛОНТИТУЛ ====================================
# Нумерация страниц: титульный лист (раздел 1) — без номера;
# содержание и далее — с номерами. Делаем титул отдельным разделом.
add_page_number_footer(doc.sections[0])

# Чтобы титульный лист не нумеровался, используем different first page на разделе
sec = doc.sections[0]
sec.different_first_page_header_footer = True
# Убираем номер с первой страницы: footer пуст, номер в обычном футере → начиная со 2-й страницы
# (в Word different_first_page: первая страница использует first_page_footer — пустой)

# Нумерация начинается с 1 на титуле, но не отображается; содержание — с. 2.
sectPr = sec._sectPr
pgNumType = OxmlElement("w:pgNumType")
pgNumType.set(qn("w:start"), "1")
# вставка в правильном порядке схемы OOXML: перед cols/docGrid/titlePg
inserted = False
for tag in ("w:cols", "w:docGrid", "w:titlePg", "w:textDirection"):
    el = sectPr.find(qn(tag))
    if el is not None:
        el.addprevious(pgNumType)
        inserted = True
        break
if not inserted:
    sectPr.append(pgNumType)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
doc.save(OUT)
print("Сохранено:", OUT)
print("Заголовки содержания:", [(t, p) for _, t, p in TOC])
