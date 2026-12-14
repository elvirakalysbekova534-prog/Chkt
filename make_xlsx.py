# -*- coding: utf-8 -*-
"""Генератор расчётной книги Excel (XLSX) с живыми формулами по всем критериям.
Автор: Али уулу Эшполот · Научный руководитель: Толобаева Кылымкан
"""
import os
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from core import solve
from demo_data import (MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS,
                       STRATEGIES, STRATEGIES_SHORT)

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "docs", "Расчётная_книга_многокритериальная_задача.xlsx")

A = np.array(MATRIX, dtype=float)
P = np.array(PROBS, dtype=float)
R = solve(MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS)
MU = A @ P
SIGMA = np.sqrt(((A - MU[:, None]) ** 2) @ P)
CV = SIGMA / np.abs(MU)

NAVY = "1F4E79"
LIGHT = "EEF3FA"
PALE = "F7FAFC"
GREEN = "E2EFDA"
GOLD = "FDF3DC"
RED_F = "FDECEC"
thin = Side(style="thin", color="D9E2EC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = "Calibri"

def st(cell, size=11, bold=False, color="1C2733", fill=None, align="center",
       wrap=False, italic=False, border=True):
    cell.font = Font(name=F, size=size, bold=bold, color=color, italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if border:
        cell.border = BORDER

def title(ws, text, sub=None, width=12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    ws.cell(1, 1, text)
    st(ws.cell(1, 1), size=16, bold=True, color=NAVY, align="left", border=False)
    ws.cell(1, 1).fill = PatternFill("solid", fgColor="FFFFFF")
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
        ws.cell(2, 1, sub)
        st(ws.cell(2, 1), size=10.5, color="5B6B7C", align="left", italic=True, border=False)
    ws.row_dimensions[1].height = 26

wb = Workbook()

# ============================================================================
# ЛИСТ 1. Исходные данные и расчёт
# ============================================================================
ws = wb.active
ws.title = "Расчёт"
title(ws, "Визуализация многокритериальных задач в условиях риска — расчётная книга",
      "Автор: Али уулу Эшполот · Научный руководитель: Толобаева Кылымкан · "
      "Жёлтые ячейки — ввод (числа и вероятности), остальное — формулы")

# вероятности: строка 4
ws.cell(4, 1, "Вероятности состояний pⱼ:")
st(ws.cell(4, 1), bold=True, align="left", fill=LIGHT)
for j in range(4):
    c = ws.cell(4, 2 + j, float(P[j]))
    st(c, bold=True, fill="FFF2CC", color="7F6000")
    c.number_format = "0.00"
ws.cell(4, 6, "=SUM(B4:E4)")
st(ws.cell(4, 6), bold=True, fill=LIGHT)
ws.cell(4, 6).number_format = "0.00"
ws.cell(4, 7, "← сумма должна быть равна 1")
st(ws.cell(4, 7), size=10, color="5B6B7C", align="left", italic=True, border=False)

# матрица: строки 7-10 (заголовок 6)
ws.cell(6, 1, "Матрица полезностей A (прибыль, млн сом)")
st(ws.cell(6, 1), bold=True, align="left", fill=LIGHT)
for j, sname in enumerate(["S1. Рост", "S2. Стабильность", "S3. Спад", "S4. Кризис"]):
    ws.cell(6, 2 + j, sname)
    st(ws.cell(6, 2 + j), bold=True, fill=LIGHT)

for i in range(4):
    r0 = 7 + i
    ws.cell(r0, 1, STRATEGIES_SHORT[i])
    st(ws.cell(r0, 1), bold=True, fill=LIGHT)
    for j in range(4):
        c = ws.cell(r0, 2 + j, float(A[i, j]))
        st(c, fill="FFF2CC", color="7F6000")
        c.number_format = "0.0"
# столбец max по столбцу для матрицы сожалений
ws.cell(6, 7, "max по столбцу")
st(ws.cell(6, 7), bold=True, fill=LIGHT)
for j in range(4):
    col = get_column_letter(2 + j)
    c = ws.cell(11, 2 + j, f"=MAX({col}7:{col}10)")
    st(c, bold=True, fill=PALE)
    c.number_format = "0.0"
ws.cell(11, 1, "maxᵢ aᵢⱼ")
st(ws.cell(11, 1), bold=True, fill=LIGHT)

# коэффициенты
ws.cell(13, 1, "Коэффициент склонности к риску α (критерий Гурвица):")
st(ws.cell(13, 1), bold=True, align="left", fill=LIGHT)
ws.merge_cells(start_row=13, start_column=1, end_row=13, end_column=4)
c = ws.cell(13, 5, float(ALPHA))
st(c, bold=True, fill="FFF2CC", color="7F6000")
c.number_format = "0.00"
ws.cell(13, 6, "0 — пессимизм, 1 — оптимизм")
st(ws.cell(13, 6), size=10, color="5B6B7C", align="left", italic=True, border=False)

# ---- Таблица оценок: строки 16-20 заголовки, 17-20 значения
labels = ["Вальд: Wᵢ = minⱼ aᵢⱼ (max)", "Лаплас: Lᵢ = (1/n)·Σ aᵢⱼ (max)",
          "Байес: Bᵢ = Σ pⱼ·aᵢⱼ (max)", "Сэвидж: Sᵢ = maxⱼ rᵢⱼ (min)",
          "Гурвиц: Hᵢ = α·max + (1−α)·min (max)", "Компромисс (взвеш. оценка, max)"]
ws.cell(16, 1, "Расчёт оценок стратегий по критериям")
st(ws.cell(16, 1), bold=True, align="left", fill=LIGHT)
for j in range(4):
    ws.cell(16, 2 + j, STRATEGIES_SHORT[j])
    st(ws.cell(16, 2 + j), bold=True, fill=LIGHT)

# 17: Вальд
ws.cell(17, 1, labels[0]); st(ws.cell(17, 1), align="left", fill=PALE)
for j in range(4):
    row = 7 + j
    c = ws.cell(17, 2 + j, f"=MIN(B{row}:E{row})")
    st(c); c.number_format = "0.00"
# 18: Лаплас
ws.cell(18, 1, labels[1]); st(ws.cell(18, 1), align="left", fill=PALE)
for j in range(4):
    row = 7 + j
    c = ws.cell(18, 2 + j, f"=AVERAGE(B{row}:E{row})")
    st(c); c.number_format = "0.00"
# 19: Байес
ws.cell(19, 1, labels[2]); st(ws.cell(19, 1), align="left", fill=PALE)
for j in range(4):
    row = 7 + j
    c = ws.cell(19, 2 + j, f"=SUMPRODUCT(B{row}:E{row},$B$4:$E$4)")
    st(c); c.number_format = "0.00"
# 20: Сэвидж
ws.cell(20, 1, labels[3]); st(ws.cell(20, 1), align="left", fill=PALE)
for j in range(4):
    row = 7 + j
    c = ws.cell(20, 2 + j, f"=MAX($B$11-B{row},$C$11-C{row},$D$11-D{row},$E$11-E{row})")
    st(c); c.number_format = "0.00"
# 21: Гурвиц
ws.cell(21, 1, labels[4]); st(ws.cell(21, 1), align="left", fill=PALE)
for j in range(4):
    row = 7 + j
    c = ws.cell(21, 2 + j, f"=$E$13*MAX(B{row}:E{row})+(1-$E$13)*MIN(B{row}:E{row})")
    st(c); c.number_format = "0.00"
# 22: Компромисс — считаем через нормировку min-max
# веса критериев
ws.cell(23, 1, "Веса критериев для компромиссной оценки (Байес 0,40; остальные 0,15)")
st(ws.cell(23, 1), align="left", fill=LIGHT)
ws.merge_cells(start_row=23, start_column=1, end_row=23, end_column=2)
for j, wv in enumerate(CRITERIA_COSTS):
    c = ws.cell(23, 3 + j, float(wv))
    st(c, fill="FFF2CC", color="7F6000")
    c.number_format = "0.00"

# Вспомогательный блок: нормированные оценки (строки 26-31)
ws.cell(26, 1, "Нормированные оценки (min-max; для Сэвиджа шкала инвертирована)")
st(ws.cell(26, 1), bold=True, align="left", fill=LIGHT)
for j in range(4):
    ws.cell(26, 2 + j, STRATEGIES_SHORT[j])
    st(ws.cell(26, 2 + j), bold=True, fill=LIGHT)
# нормировка по строке-критерию: (x - min)/(max - min)
norm_rows = [(27, 17, "Вальд"), (28, 18, "Лаплас"), (29, 19, "Байес"), (31, 21, "Гурвиц")]
for r_out, r_src, nm in norm_rows:
    ws.cell(r_out, 1, f"{nm} (норм.)"); st(ws.cell(r_out, 1), align="left", fill=PALE)
    for j in range(4):
        col = get_column_letter(2 + j)
        c = ws.cell(r_out, 2 + j,
                    f"=IF(MAX($B{r_src}:$E{r_src})=MIN($B{r_src}:$E{r_src}),1,"
                    f"({col}{r_src}-MIN($B{r_src}:$E{r_src}))/(MAX($B{r_src}:$E{r_src})-MIN($B{r_src}:$E{r_src})))")
        st(c); c.number_format = "0.00"
# Сэвидж (инверсия): 30
ws.cell(30, 1, "Сэвидж (норм., инверс.)"); st(ws.cell(30, 1), align="left", fill=PALE)
for j in range(4):
    col = get_column_letter(2 + j)
    c = ws.cell(30, 2 + j,
                f"=IF(MAX($B20:$E20)=MIN($B20:$E20),1,"
                f"(MAX($B20:$E20)-{col}20)/(MAX($B20:$E20)-MIN($B20:$E20)))")
    st(c); c.number_format = "0.00"
# Компромисс (22): сумма весов * нормированных
ws.cell(22, 1, labels[5]); st(ws.cell(22, 1), align="left", fill=PALE)
for j in range(4):
    col = get_column_letter(2 + j)
    c = ws.cell(22, 2 + j,
                f"=$C$23*{col}27+$D$23*{col}28+$E$23*{col}29+$F$23*{col}30+$G$23*{col}31")
    st(c); c.number_format = "0.000"

# Лучшие значения (строка 24? нет — освободим строку под "оптимум")
# Строка 32: оптимумы по критериям
ws.cell(33, 1, "Оптимум по критерию")
st(ws.cell(33, 1), bold=True, align="left", fill=LIGHT)
for j, (r_src, maximize, name) in enumerate([(17, True, "A"), (18, True, "A"), (19, True, "A"),
                                             (20, False, "A"), (21, True, "A"), (22, True, "A")]):
    if maximize:
        fml = f'=INDEX($B$16:$E$16,MATCH(MAX($B{r_src}:$E{r_src}),$B{r_src}:$E{r_src},0))'
    else:
        fml = f'=INDEX($B$16:$E$16,MATCH(MIN($B{r_src}:$E{r_src}),$B{r_src}:$E{r_src},0))'
    c = ws.cell(33, 2 + j, fml)
    st(c, bold=True, fill=GREEN, color="2F5C17")
ws.column_dimensions["A"].width = 46
for j in range(2, 8):
    ws.column_dimensions[get_column_letter(j)].width = 13

# ============================================================================
# ЛИСТ 2. Матрица сожалений
# ============================================================================
ws2 = wb.create_sheet("Сожаления")
title(ws2, "Матрица сожалений (критерий Сэвиджа)",
      "rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ  (формулы ссылаются на лист «Расчёт»)")
ws2.cell(4, 1, "Стратегия"); st(ws2.cell(4, 1), bold=True, fill=LIGHT)
for j, sname in enumerate(["S1", "S2", "S3", "S4"]):
    ws2.cell(4, 2 + j, sname); st(ws2.cell(4, 2 + j), bold=True, fill=LIGHT)
ws2.cell(4, 6, "Sᵢ = maxⱼ rᵢⱼ"); st(ws2.cell(4, 6), bold=True, fill=LIGHT)
for i in range(4):
    r0 = 5 + i
    ws2.cell(r0, 1, STRATEGIES_SHORT[i]); st(ws2.cell(r0, 1), bold=True, fill=LIGHT)
    for j in range(4):
        col = get_column_letter(2 + j)
        c = ws2.cell(r0, 2 + j, f"=Расчёт!{col}11-Расчёт!{col}{7+i}")
        st(c, fill=GOLD); c.number_format = "0.0"
    c = ws2.cell(r0, 6, f"=MAX(B{r0}:E{r0})")
    st(c, bold=True, fill=GOLD); c.number_format = "0.0"
ws2.cell(10, 1, "Минимаксное сожаление S = minᵢ maxⱼ rᵢⱼ"); st(ws2.cell(10, 1), bold=True, fill=LIGHT)
ws2.merge_cells(start_row=10, start_column=1, end_row=10, end_column=5)
c = ws2.cell(10, 6, "=MIN(F5:F8)")
st(c, bold=True, fill=GREEN, color="2F5C17"); c.number_format = "0.0"
ws2.cell(11, 1, "Оптимальная стратегия по Сэвиджу:")
st(ws2.cell(11, 1), bold=True, align="left", fill=LIGHT)
ws2.merge_cells(start_row=11, start_column=1, end_row=11, end_column=5)
c = ws2.cell(11, 6, '=INDEX(B4:B4,1)&""')
# вместо этого — индекс строки
c = ws2.cell(11, 6, "=INDEX($A$5:$A$8,MATCH(MIN(F5:F8),F5:F8,0))")
st(c, bold=True, fill=GREEN, color="2F5C17")
ws2.column_dimensions["A"].width = 42
for j in range(2, 7):
    ws2.column_dimensions[get_column_letter(j)].width = 12

# ============================================================================
# ЛИСТ 3. Риск и доходность
# ============================================================================
ws3 = wb.create_sheet("Риск-доходность")
title(ws3, "Вероятностные характеристики стратегий",
      "Bᵢ = Σpⱼaᵢⱼ;  σᵢ = √(Σpⱼ(aᵢⱼ − Bᵢ)²);  CVᵢ = σᵢ/|Bᵢ|")
hdrs = ["Стратегия", "Bᵢ (ожид. прибыль)", "σᵢ (риск)", "CVᵢ", "min aᵢⱼ", "max aᵢⱼ", "размах"]
for j, h in enumerate(hdrs):
    ws3.cell(4, 1 + j, h); st(ws3.cell(4, 1 + j), bold=True, fill=LIGHT, wrap=True)
for i in range(4):
    r0 = 5 + i
    ws3.cell(r0, 1, STRATEGIES_SHORT[i]); st(ws3.cell(r0, 1), bold=True, fill=LIGHT)
    c = ws3.cell(r0, 2, f"=SUMPRODUCT(Расчёт!B{7+i}:E{7+i},Расчёт!$B$4:$E$4)")
    st(c, bold=True); c.number_format = "0.00"
    c = ws3.cell(r0, 3,
                 f"=SQRT((Расчёт!B{7+i}-B{r0})^2*Расчёт!$B$4+(Расчёт!C{7+i}-B{r0})^2*Расчёт!$C$4+"
                 f"(Расчёт!D{7+i}-B{r0})^2*Расчёт!$D$4+(Расчёт!E{7+i}-B{r0})^2*Расчёт!$E$4)")
    st(c, bold=True, color="C00000"); c.number_format = "0.00"
    c = ws3.cell(r0, 4, f"=C{r0}/ABS(B{r0})")
    st(c); c.number_format = "0.00"
    c = ws3.cell(r0, 5, f"=MIN(Расчёт!B{7+i}:E{7+i})"); st(c); c.number_format = "0.0"
    c = ws3.cell(r0, 6, f"=MAX(Расчёт!B{7+i}:E{7+i})"); st(c); c.number_format = "0.0"
    c = ws3.cell(r0, 7, f"=F{r0}-E{r0}"); st(c); c.number_format = "0.0"
ws3.cell(10, 1, "Лучшее соотношение «риск — доходность» (макс. Bᵢ при мин. σᵢ — см. карту в приложении)")
st(ws3.cell(10, 1), size=10, color="5B6B7C", align="left", italic=True, border=False)
ws3.column_dimensions["A"].width = 14
for j in range(2, 8):
    ws3.column_dimensions[get_column_letter(j)].width = 19

# ============================================================================
# ЛИСТ 4. Критическая точка α
# ============================================================================
ws4 = wb.create_sheet("Критическое α")
title(ws4, "Чувствительность критерия Гурвица к коэффициенту α",
      "Hᵢ(α) = α·max + (1−α)·min;  α* — точка смены лидера")
ws4.cell(4, 1, "α"); st(ws4.cell(4, 1), bold=True, fill=LIGHT)
for j in range(4):
    ws4.cell(4, 2 + j, STRATEGIES_SHORT[j]); st(ws4.cell(4, 2 + j), bold=True, fill=LIGHT)
ws4.cell(4, 6, "Оптимум"); st(ws4.cell(4, 6), bold=True, fill=LIGHT)
alphas = np.round(np.linspace(0, 1, 21), 2)
for k, al in enumerate(alphas):
    r0 = 5 + k
    c = ws4.cell(r0, 1, float(al)); st(c, fill="FFF2CC", color="7F6000"); c.number_format = "0.00"
    for j in range(4):
        c = ws4.cell(r0, 2 + j,
                     f"=$A{r0}*MAX(Расчёт!B{7+j}:E{7+j})+(1-$A{r0})*MIN(Расчёт!B{7+j}:E{7+j})")
        st(c); c.number_format = "0.00"
    c = ws4.cell(r0, 6, f"=INDEX($B$4:$E$4,MATCH(MAX(B{r0}:E{r0}),B{r0}:E{r0},0))")
    st(c, bold=True, fill=GREEN, color="2F5C17")
ws4.cell(27, 1, "Критическое значение α* (смена лидера A3 → A2):")
st(ws4.cell(27, 1), bold=True, align="left", fill=LIGHT)
ws4.merge_cells(start_row=27, start_column=1, end_row=27, end_column=3)
c = ws4.cell(27, 4, "=(MIN(Расчёт!B9:E9)-MIN(Расчёт!B8:E8))/((MAX(Расчёт!B8:E8)-MIN(Расчёт!B8:E8))-(MAX(Расчёт!B9:E9)-MIN(Расчёт!B9:E9)))")
st(c, bold=True, fill=GOLD); c.number_format = "0.000"
ws4.cell(28, 1, "Проверка: α задаётся на листе «Расчёт» (ячейка E13) — все оценки пересчитываются автоматически")
st(ws4.cell(28, 1), size=10, color="5B6B7C", align="left", italic=True, border=False)
ws4.column_dimensions["A"].width = 10
for j in range(2, 7):
    ws4.column_dimensions[get_column_letter(j)].width = 12

wb.save(OUT)
print("Сохранено:", OUT)
