#!/usr/bin/env python3
"""Generate a Google Sheets–ready personal life tracker workbook (.xlsx)."""

from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    NamedStyle,
    PatternFill,
    Side,
)
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import PieChart, Reference
from openpyxl.chart.label import DataLabelList

wb = Workbook()

# ── shared styles ──────────────────────────────────────────────────────────
thin = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)
thick_bottom = Border(bottom=Side(style="medium", color="0F766E"))

fill_header = PatternFill("solid", fgColor="0F766E")
fill_section = PatternFill("solid", fgColor="CCFBF1")
fill_input = PatternFill("solid", fgColor="FEF3C7")
fill_formula = PatternFill("solid", fgColor="E0F2FE")
fill_title = PatternFill("solid", fgColor="134E4A")
fill_alt = PatternFill("solid", fgColor="F8FAFC")
fill_green = PatternFill("solid", fgColor="BBF7D0")
fill_wish = PatternFill("solid", fgColor="FCE7F3")
fill_need = PatternFill("solid", fgColor="DBEAFE")
fill_white = PatternFill("solid", fgColor="FFFFFF")

font_title = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
font_section = Font(name="Calibri", size=13, bold=True, color="134E4A")
font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_label = Font(name="Calibri", size=11, bold=True, color="334155")
font_normal = Font(name="Calibri", size=11, color="0F172A")
font_hint = Font(name="Calibri", size=9, italic=True, color="64748B")
font_money = Font(name="Calibri", size=12, bold=True, color="0F766E")

center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_header_row(ws, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = center
        cell.border = thin


def style_range_border(ws, r1, c1, r2, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = thin


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def money(cell):
    cell.number_format = '#,##0.00 ₽'
    cell.font = font_money


def pct(cell):
    cell.number_format = '0%'


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 1: Финансы
# ═══════════════════════════════════════════════════════════════════════════
ws = wb.active
ws.title = "1. Финансы"
ws.sheet_view.showGridLines = False
set_col_widths(ws, [14, 16, 32, 14, 3, 38, 18, 18, 16, 14])

# Title
ws.merge_cells("A1:D1")
ws["A1"] = "ФИНАНСЫ — ГЛАВНАЯ"
ws["A1"].font = font_title
ws["A1"].fill = fill_title
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 32

ws.merge_cells("A2:D2")
ws["A2"] = 'Сводка за текущий месяц считается автоматически по датам в таблице расходов (MONTH/YEAR = TODAY).'
ws["A2"].font = font_hint

# ── Summary block: Текущие расходы и Бюджет ──
ws.merge_cells("A4:B4")
ws["A4"] = "📊 ТЕКУЩИЕ РАСХОДЫ И БЮДЖЕТ"
ws["A4"].font = font_section
ws["A4"].fill = fill_section

ws["A5"] = "Всего потрачено"
ws["B5"] = (
    '=SUMIFS(D12:D511,A12:A511,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'
    'A12:A511,"<"&DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))'
)
ws["A6"] = "План бюджета на месяц"
ws["B6"] = 50000  # manual
ws["A7"] = "Остаток бюджета"
ws["B7"] = "=B6-B5"

for r, label_hint in (
    (5, "формула SUMIFS по текущему месяцу"),
    (6, "← введите вручную"),
    (7, "формула: План − Потрачено"),
):
    ws.cell(row=r, column=1).font = font_label
    ws.cell(row=r, column=1).alignment = left
    money(ws.cell(row=r, column=2))
    ws.cell(row=r, column=2).border = thin
    ws.cell(row=r, column=1).border = thin

ws["B5"].fill = fill_formula
ws["B6"].fill = fill_input
ws["B7"].fill = fill_formula
ws["C5"] = "формула"
ws["C6"] = "ручной ввод"
ws["C7"] = "формула"
for r in (5, 6, 7):
    ws.cell(row=r, column=3).font = font_hint

# Conditional: negative remainder → red
ws.conditional_formatting.add(
    "B7",
    CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FECACA"),
               font=Font(name="Calibri", size=12, bold=True, color="B91C1C")),
)
ws.conditional_formatting.add(
    "B7",
    CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=PatternFill("solid", fgColor="BBF7D0"),
               font=Font(name="Calibri", size=12, bold=True, color="166534")),
)

# ── Savings block ──
ws.merge_cells("F4:G4")
ws["F4"] = "💰 НАКОПЛЕНИЯ (связано с доходом)"
ws["F4"].font = font_section
ws["F4"].fill = fill_section

ws["F5"] = "Процент от дохода на накопления"
ws["G5"] = 0.10
pct(ws["G5"])
ws["G5"].fill = fill_input
ws["G5"].border = thin
ws["G5"].font = font_money

ws["F6"] = "Доход за месяц"
ws["G6"] = 80000
money(ws["G6"])
ws["G6"].fill = fill_input
ws["G6"].border = thin

ws["F7"] = "Сумма к откладыванию"
ws["G7"] = "=G6*G5"
money(ws["G7"])
ws["G7"].fill = fill_formula
ws["G7"].border = thin

for r in (5, 6, 7):
    ws.cell(row=r, column=6).font = font_label
    ws.cell(row=r, column=6).border = thin

ws["H5"] = "ручной ввод (10% = 0,1)"
ws["H6"] = "ручной ввод"
ws["H7"] = "формула: Доход × Процент"
for r in (5, 6, 7):
    ws.cell(row=r, column=8).font = font_hint

# ── Total capital ──
ws.merge_cells("F9:G9")
ws["F9"] = "🏦 ОБЩИЙ КАПИТАЛ"
ws["F9"].font = font_section
ws["F9"].fill = fill_section

ws["F10"] = "Общий капитал"
ws["G10"] = "=SUM(D42:D61)+G7"
money(ws["G10"])
ws["G10"].fill = fill_formula
ws["G10"].border = thin
ws["G10"].font = Font(name="Calibri", size=14, bold=True, color="0F766E")
ws["F10"].font = font_label
ws["F10"].border = thin
ws["H10"] = "Σ «Уже накоплено» + «Сумма к откладыванию»"
ws["H10"].font = font_hint

ws["F11"] = "Осталось до целей"
ws["G11"] = "=SUM(C42:C61)-SUM(D42:D61)"
money(ws["G11"])
ws["G11"].fill = fill_formula
ws["G11"].border = thin
ws["F11"].font = font_label
ws["F11"].border = thin
ws["H11"] = "Σ Необходимая − Σ Уже накоплено"
ws["H11"].font = font_hint

# ── Expenses table ──
ws.merge_cells("A10:D10")
ws["A10"] = "ТАБЛИЦА РАСХОДОВ  (заполняйте с строки 12)"
ws["A10"].font = font_section
ws["A10"].fill = fill_section

headers_exp = ["Дата", "Категория", "Наименование расхода", "Сумма"]
for i, h in enumerate(headers_exp, 1):
    ws.cell(row=11, column=i, value=h)
style_header_row(ws, 11, 1, 4)

# Sample expenses
today = date.today()
samples = [
    (today.replace(day=1), "Еда", "Продукты на неделю", 4500),
    (today.replace(day=min(3, 28)), "Транспорт", "Метро / проездной", 2300),
    (today.replace(day=min(5, 28)), "ЖКХ", "Коммунальные услуги", 6800),
    (today.replace(day=min(7, 28)), "Развлечения", "Кино", 900),
    (today.replace(day=min(10, 28)), "Здоровье", "Аптека", 1200),
    (today.replace(day=min(12, 28)), "Одежда", "Кроссовки", 5500),
    (today.replace(day=min(15, 28)), "Прочее", "Подарок другу", 2000),
]
for i, (d, cat, name, amount) in enumerate(samples):
    r = 12 + i
    ws.cell(row=r, column=1, value=d).number_format = "DD.MM.YYYY"
    ws.cell(row=r, column=2, value=cat)
    ws.cell(row=r, column=3, value=name)
    ws.cell(row=r, column=4, value=amount).number_format = '#,##0.00 ₽'
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = thin
        ws.cell(row=r, column=c).font = font_normal
        if i % 2:
            ws.cell(row=r, column=c).fill = fill_alt

# Pre-format empty expense rows
for r in range(19, 42):
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = thin
    ws.cell(row=r, column=1).number_format = "DD.MM.YYYY"
    ws.cell(row=r, column=4).number_format = '#,##0.00 ₽'

# Category dropdown
dv_cat = DataValidation(
    type="list",
    formula1='"Еда,Транспорт,ЖКХ,Развлечения,Одежда,Здоровье,Прочее"',
    allow_blank=True,
)
dv_cat.error = "Выберите категорию из списка"
dv_cat.errorTitle = "Категория"
dv_cat.prompt = "Категория расхода"
dv_cat.promptTitle = "Категория"
ws.add_data_validation(dv_cat)
dv_cat.add("B12:B511")

# Category breakdown helper (right side)
ws["F13"] = "Расходы по категориям (текущий месяц)"
ws["F13"].font = font_section
ws.merge_cells("F13:G13")

cats = ["Еда", "Транспорт", "ЖКХ", "Развлечения", "Одежда", "Здоровье", "Прочее"]
ws["F14"] = "Категория"
ws["G14"] = "Сумма"
style_header_row(ws, 14, 6, 7)
for i, cat in enumerate(cats):
    r = 15 + i
    ws.cell(row=r, column=6, value=cat).border = thin
    # SUMIFS for category + current month
    formula = (
        f'=SUMIFS($D$12:$D$511,$B$12:$B$511,F{r},'
        f'$A$12:$A$511,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'
        f'$A$12:$A$511,"<"&DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))'
    )
    cell = ws.cell(row=r, column=7, value=formula)
    cell.number_format = '#,##0.00 ₽'
    cell.border = thin
    cell.fill = fill_formula

# ── Goals table ──
ws.merge_cells("A40:E40")
ws["A40"] = "🎯 ЦЕЛИ НАКОПЛЕНИЙ"
ws["A40"].font = font_section
ws["A40"].fill = fill_section

goal_headers = ["Цель", "Тип", "Необходимая сумма", "Уже накоплено", "Прогресс %"]
for i, h in enumerate(goal_headers, 1):
    ws.cell(row=41, column=i, value=h)
style_header_row(ws, 41, 1, 5)

goals = [
    ("Подушка безопасности", "Общие накопления", 300000, 45000),
    ("Новая сумка", "Новая цель", 15000, 3500),
    ("Отпуск", "Новая цель", 120000, 28000),
    ("Ноутбук", "Новая цель", 90000, 10000),
]
for i, (goal, gtype, need, have) in enumerate(goals):
    r = 42 + i
    ws.cell(row=r, column=1, value=goal).border = thin
    ws.cell(row=r, column=2, value=gtype).border = thin
    ws.cell(row=r, column=3, value=need).number_format = '#,##0.00 ₽'
    ws.cell(row=r, column=3).border = thin
    ws.cell(row=r, column=3).fill = fill_input
    ws.cell(row=r, column=4, value=have).number_format = '#,##0.00 ₽'
    ws.cell(row=r, column=4).border = thin
    ws.cell(row=r, column=4).fill = fill_input
    ws.cell(row=r, column=5, value=f'=IF(C{r}=0,"",D{r}/C{r})')
    ws.cell(row=r, column=5).number_format = "0%"
    ws.cell(row=r, column=5).border = thin
    ws.cell(row=r, column=5).fill = fill_formula

for r in range(46, 62):
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = thin
    ws.cell(row=r, column=3).number_format = '#,##0.00 ₽'
    ws.cell(row=r, column=3).fill = fill_input
    ws.cell(row=r, column=4).number_format = '#,##0.00 ₽'
    ws.cell(row=r, column=4).fill = fill_input
    ws.cell(row=r, column=5, value=f'=IF(OR(C{r}="",C{r}=0),"",D{r}/C{r})')
    ws.cell(row=r, column=5).number_format = "0%"
    ws.cell(row=r, column=5).fill = fill_formula
    ws.cell(row=r, column=5).border = thin

dv_goal = DataValidation(
    type="list",
    formula1='"Новая цель,Общие накопления"',
    allow_blank=True,
)
ws.add_data_validation(dv_goal)
dv_goal.add("B42:B61")

ws["A63"] = "Жёлтые ячейки — ручной ввод. Голубые — формулы (не трогать)."
ws["A63"].font = font_hint
ws.merge_cells("A63:E63")

ws.freeze_panes = "A12"
ws.print_title_rows = "1:1"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 2: Спорт
# ═══════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("2. Спорт")
ws2.sheet_view.showGridLines = False
set_col_widths(ws2, [14, 14, 18, 16, 28, 12])

ws2.merge_cells("A1:E1")
ws2["A1"] = "СПОРТ — КАЛЕНДАРЬ ТРЕНИРОВОК"
ws2["A1"].font = font_title
ws2["A1"].fill = fill_title
ws2.row_dimensions[1].height = 32

ws2.merge_cells("A2:E2")
ws2["A2"] = "Календарь на текущий месяц. Отметьте статус — строка станет зелёной при «Выполнено»."
ws2["A2"].font = font_hint

ws2["A4"] = "Месяц"
ws2["B4"] = '=TEXT(TODAY(),"MMMM YYYY")'
ws2["B4"].font = Font(name="Calibri", size=14, bold=True, color="0F766E")
ws2["A4"].font = font_label

ws2["D4"] = "Выполнено"
ws2["E4"] = '=COUNTIF(D8:D38,"Выполнено")'
ws2["E4"].fill = fill_formula
ws2["E4"].border = thin
ws2["D4"].font = font_label

ws2["D5"] = "Всего дней с планом"
ws2["E5"] = '=COUNTA(C8:C38)'
ws2["E5"].fill = fill_formula
ws2["E5"].border = thin
ws2["D5"].font = font_label

ws2["D6"] = "% выполнения"
ws2["E6"] = '=IF(E5=0,"",E4/E5)'
ws2["E6"].number_format = "0%"
ws2["E6"].fill = fill_formula
ws2["E6"].border = thin
ws2["D6"].font = font_label

sport_headers = ["Дата", "День недели", "Тип тренировки", "Статус", "Заметки"]
for i, h in enumerate(sport_headers, 1):
    ws2.cell(row=7, column=i, value=h)
style_header_row(ws2, 7, 1, 5)

# Build calendar for current month
first = today.replace(day=1)
# last day
if today.month == 12:
    next_month = today.replace(year=today.year + 1, month=1, day=1)
else:
    next_month = today.replace(month=today.month + 1, day=1)
days_in_month = (next_month - first).days

weekdays_ru = ["понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье"]
workout_cycle = ["Бег", "Зал", "Йога", "Выходной", "Бег", "Зал", "Выходной"]

for day_num in range(1, days_in_month + 1):
    r = 7 + day_num
    d = first.replace(day=day_num)
    ws2.cell(row=r, column=1, value=d).number_format = "DD.MM.YYYY"
    ws2.cell(row=r, column=2, value=weekdays_ru[d.weekday()])
    ws2.cell(row=r, column=3, value=workout_cycle[(day_num - 1) % 7])
    status = "Выполнено" if day_num < today.day else "Запланировано"
    if day_num == today.day:
        status = "Запланировано"
    ws2.cell(row=r, column=4, value=status)
    for c in range(1, 6):
        ws2.cell(row=r, column=c).border = thin
        ws2.cell(row=r, column=c).font = font_normal
        ws2.cell(row=r, column=c).alignment = center if c != 5 else left

dv_workout = DataValidation(
    type="list",
    formula1='"Бег,Зал,Йога,Выходной"',
    allow_blank=True,
)
ws2.add_data_validation(dv_workout)
dv_workout.add(f"C8:C{7 + days_in_month}")

dv_status = DataValidation(
    type="list",
    formula1='"Запланировано,Выполнено"',
    allow_blank=True,
)
ws2.add_data_validation(dv_status)
dv_status.add(f"D8:D{7 + days_in_month}")

# Green row when Выполнено
last_sport_row = 7 + days_in_month
ws2.conditional_formatting.add(
    f"A8:E{last_sport_row}",
    FormulaRule(
        formula=['$D8="Выполнено"'],
        fill=fill_green,
        font=Font(name="Calibri", size=11, color="166534"),
    ),
)

ws2.freeze_panes = "A8"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 3: Еда
# ═══════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("3. Еда")
ws3.sheet_view.showGridLines = False
set_col_widths(ws3, [14, 22, 14, 12, 12, 12, 14, 28])

ws3.merge_cells("A1:H1")
ws3["A1"] = "ЕДА — ДНЕВНИК ПИТАНИЯ"
ws3["A1"].font = font_title
ws3["A1"].fill = fill_title
ws3.row_dimensions[1].height = 32

ws3.merge_cells("A2:H2")
ws3["A2"] = "Фиксируйте приёмы пищи. Сводка калорий и воды считается автоматически за текущий день."
ws3["A2"].font = font_hint

ws3["A4"] = "Цель ккал / день"
ws3["B4"] = 2000
ws3["B4"].fill = fill_input
ws3["B4"].border = thin
ws3["A4"].font = font_label

ws3["C4"] = "Съедено сегодня (ккал)"
ws3["D4"] = (
    '=SUMIF(A10:A509,TODAY(),E10:E509)'
)
ws3["D4"].fill = fill_formula
ws3["D4"].border = thin
ws3["C4"].font = font_label

ws3["E4"] = "Остаток ккал"
ws3["F4"] = "=B4-D4"
ws3["F4"].fill = fill_formula
ws3["F4"].border = thin
ws3["E4"].font = font_label

ws3["A5"] = "Цель воды (мл)"
ws3["B5"] = 2000
ws3["B5"].fill = fill_input
ws3["B5"].border = thin
ws3["A5"].font = font_label

ws3["C5"] = "Вода сегодня (мл)"
ws3["D5"] = '=SUMIF(A10:A509,TODAY(),G10:G509)'
ws3["D5"].fill = fill_formula
ws3["D5"].border = thin
ws3["C5"].font = font_label

ws3["E5"] = "Остаток воды"
ws3["F5"] = "=B5-D5"
ws3["F5"].fill = fill_formula
ws3["F5"].border = thin
ws3["E5"].font = font_label

food_headers = [
    "Дата", "Блюдо / продукт", "Приём пищи", "Вес (г)",
    "Ккал", "Белки", "Вода (мл)", "Заметки",
]
for i, h in enumerate(food_headers, 1):
    ws3.cell(row=9, column=i, value=h)
style_header_row(ws3, 9, 1, 8)

food_samples = [
    (today, "Овсянка с ягодами", "Завтрак", 250, 320, 12, 300, ""),
    (today, "Куриная грудка + салат", "Обед", 350, 480, 45, 400, ""),
    (today, "Творог 5%", "Перекус", 150, 180, 27, 200, ""),
    (today, "Рыба + овощи", "Ужин", 300, 420, 35, 350, ""),
]
for i, row in enumerate(food_samples):
    r = 10 + i
    for c, val in enumerate(row, 1):
        cell = ws3.cell(row=r, column=c, value=val)
        cell.border = thin
        cell.font = font_normal
    ws3.cell(row=r, column=1).number_format = "DD.MM.YYYY"

for r in range(14, 60):
    for c in range(1, 9):
        ws3.cell(row=r, column=c).border = thin
    ws3.cell(row=r, column=1).number_format = "DD.MM.YYYY"

dv_meal = DataValidation(
    type="list",
    formula1='"Завтрак,Обед,Ужин,Перекус"',
    allow_blank=True,
)
ws3.add_data_validation(dv_meal)
dv_meal.add("C10:C509")

ws3.freeze_panes = "A10"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 4: Покупки
# ═══════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("4. Покупки")
ws4.sheet_view.showGridLines = False
set_col_widths(ws4, [28, 36, 12, 12, 3, 24, 18, 16, 14])

ws4.merge_cells("A1:D1")
ws4["A1"] = "СПИСОК ПОКУПОК"
ws4["A1"].font = font_title
ws4["A1"].fill = fill_title
ws4.row_dimensions[1].height = 32

ws4.merge_cells("A2:D2")
ws4["A2"] = "Две зоны: «Хотелки» (слева) и «Необходимо купить» (справа)."
ws4["A2"].font = font_hint

# Zone A — Wishes
ws4.merge_cells("A4:D4")
ws4["A4"] = "🎁 ХОТЕЛКИ (ПОДАРКИ)"
ws4["A4"].font = font_section
ws4["A4"].fill = fill_wish

wish_headers = ["Что хочу", "Ссылка / Где купить", "Цена", "Приоритет"]
for i, h in enumerate(wish_headers, 1):
    ws4.cell(row=5, column=i, value=h)
style_header_row(ws4, 5, 1, 4)

wishes = [
    ("Беспроводные наушники", "https://example.com/headphones", 8990, "Высокий"),
    ("Книга по продуктивности", "Буквоед / Литрес", 990, "Средний"),
    ("Механическая клавиатура", "DNS / Ozon", 7500, "Низкий"),
]
for i, (what, link, price, prio) in enumerate(wishes):
    r = 6 + i
    ws4.cell(row=r, column=1, value=what).border = thin
    ws4.cell(row=r, column=2, value=link).border = thin
    ws4.cell(row=r, column=3, value=price).number_format = '#,##0.00 ₽'
    ws4.cell(row=r, column=3).border = thin
    ws4.cell(row=r, column=4, value=prio).border = thin

for r in range(9, 26):
    for c in range(1, 5):
        ws4.cell(row=r, column=c).border = thin
    ws4.cell(row=r, column=3).number_format = '#,##0.00 ₽'

ws4["A27"] = "Сумма хотелок"
ws4["A27"].font = font_label
ws4["C27"] = "=SUM(C6:C25)"
money(ws4["C27"])
ws4["C27"].fill = fill_formula
ws4["C27"].border = thin

dv_prio = DataValidation(
    type="list",
    formula1='"Высокий,Средний,Низкий"',
    allow_blank=True,
)
ws4.add_data_validation(dv_prio)
dv_prio.add("D6:D25")

# Zone B — Necessities
ws4.merge_cells("F4:I4")
ws4["F4"] = "✅ НЕОБХОДИМО КУПИТЬ"
ws4["F4"].font = font_section
ws4["F4"].fill = fill_need

need_headers = ["Продукт / Вещь", "Категория", "Срочность", "Отметка"]
for i, h in enumerate(need_headers, 1):
    ws4.cell(row=5, column=5 + i, value=h)
style_header_row(ws4, 5, 6, 9)

needs = [
    ("Молоко", "Продукты", "Срочно", ""),
    ("Средство для посуды", "Бытовая химия", "Можно подождать", ""),
    ("Носки", "Одежда", "Можно подождать", ""),
    ("Хлеб", "Продукты", "Срочно", "Куплено"),
]
for i, (prod, cat, urg, mark) in enumerate(needs):
    r = 6 + i
    ws4.cell(row=r, column=6, value=prod).border = thin
    ws4.cell(row=r, column=7, value=cat).border = thin
    ws4.cell(row=r, column=8, value=urg).border = thin
    ws4.cell(row=r, column=9, value=mark).border = thin

for r in range(10, 36):
    for c in range(6, 10):
        ws4.cell(row=r, column=c).border = thin

dv_need_cat = DataValidation(
    type="list",
    formula1='"Продукты,Бытовая химия,Одежда"',
    allow_blank=True,
)
ws4.add_data_validation(dv_need_cat)
dv_need_cat.add("G6:G35")

dv_urg = DataValidation(
    type="list",
    formula1='"Срочно,Можно подождать"',
    allow_blank=True,
)
ws4.add_data_validation(dv_urg)
dv_urg.add("H6:H35")

dv_bought = DataValidation(
    type="list",
    formula1='"Куплено,"',
    allow_blank=True,
)
ws4.add_data_validation(dv_bought)
dv_bought.add("I6:I35")

# Strikethrough + gray when Куплено
ws4.conditional_formatting.add(
    "F6:I35",
    FormulaRule(
        formula=['$I6="Куплено"'],
        font=Font(name="Calibri", size=11, color="94A3B8", strike=True),
        fill=PatternFill("solid", fgColor="F1F5F9"),
    ),
)
# Highlight urgent
ws4.conditional_formatting.add(
    "F6:I35",
    FormulaRule(
        formula=['AND($H6="Срочно",$I6<>"Куплено")'],
        fill=PatternFill("solid", fgColor="FEE2E2"),
    ),
)

ws4["F27"] = "Осталось купить"
ws4["F27"].font = font_label
ws4["I27"] = '=COUNTIF(I6:I35,"")-COUNTBLANK(F6:F35)+COUNTA(F6:F35)-COUNTIF(I6:I35,"Куплено")'
# Simpler: count non-empty products that are not bought
ws4["I27"] = '=COUNTA(F6:F35)-COUNTIF(I6:I35,"Куплено")'
ws4["I27"].fill = fill_formula
ws4["I27"].border = thin

ws4["F28"] = "Срочных"
ws4["F28"].font = font_label
ws4["I28"] = '=COUNTIFS(H6:H35,"Срочно",I6:I35,"<>Куплено")'
ws4["I28"].fill = fill_formula
ws4["I28"].border = thin

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 5: To-Do
# ═══════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("5. Дела")
ws5.sheet_view.showGridLines = False
set_col_widths(ws5, [40, 14, 14, 14, 28])

ws5.merge_cells("A1:E1")
ws5["A1"] = "СПИСОК ДЕЛ (TO-DO)"
ws5["A1"].font = font_title
ws5["A1"].fill = fill_title
ws5.row_dimensions[1].height = 32

ws5.merge_cells("A2:E2")
ws5["A2"] = "Статус «Готово» — текст зачёркивается и становится серым (условное форматирование)."
ws5["A2"].font = font_hint

ws5["A4"] = "Всего задач"
ws5["B4"] = "=COUNTA(A9:A108)"
ws5["B4"].fill = fill_formula
ws5["B4"].border = thin
ws5["A4"].font = font_label

ws5["C4"] = "Готово"
ws5["D4"] = '=COUNTIF(D9:D108,"Готово")'
ws5["D4"].fill = fill_formula
ws5["D4"].border = thin
ws5["C4"].font = font_label

ws5["A5"] = "В процессе"
ws5["B5"] = '=COUNTIF(D9:D108,"В процессе")'
ws5["B5"].fill = fill_formula
ws5["B5"].border = thin
ws5["A5"].font = font_label

ws5["C5"] = "Не начато"
ws5["D5"] = '=COUNTIF(D9:D108,"Не начато")'
ws5["D5"].fill = fill_formula
ws5["D5"].border = thin
ws5["C5"].font = font_label

ws5["A6"] = "% выполнения"
ws5["B6"] = '=IF(B4=0,"",D4/B4)'
ws5["B6"].number_format = "0%"
ws5["B6"].fill = fill_formula
ws5["B6"].border = thin
ws5["A6"].font = font_label

todo_headers = ["Задача", "Категория", "Дедлайн", "Статус", "Комментарий"]
for i, h in enumerate(todo_headers, 1):
    ws5.cell(row=8, column=i, value=h)
style_header_row(ws5, 8, 1, 5)

todos = [
    ("Оплатить интернет", "Дом", today + timedelta(days=2), "Не начато", ""),
    ("Подготовить отчёт", "Работа", today + timedelta(days=5), "В процессе", "Черновик готов"),
    ("Записаться к стоматологу", "Личное", today + timedelta(days=10), "Не начато", ""),
    ("Разобрать шкаф", "Дом", today + timedelta(days=7), "Готово", ""),
    ("Созвон с командой", "Работа", today, "В процессе", "15:00"),
]
for i, (task, cat, deadline, status, note) in enumerate(todos):
    r = 9 + i
    ws5.cell(row=r, column=1, value=task).border = thin
    ws5.cell(row=r, column=2, value=cat).border = thin
    ws5.cell(row=r, column=3, value=deadline).number_format = "DD.MM.YYYY"
    ws5.cell(row=r, column=3).border = thin
    ws5.cell(row=r, column=4, value=status).border = thin
    ws5.cell(row=r, column=5, value=note).border = thin

for r in range(14, 109):
    for c in range(1, 6):
        ws5.cell(row=r, column=c).border = thin
    ws5.cell(row=r, column=3).number_format = "DD.MM.YYYY"

dv_todo_cat = DataValidation(
    type="list",
    formula1='"Работа,Дом,Личное"',
    allow_blank=True,
)
ws5.add_data_validation(dv_todo_cat)
dv_todo_cat.add("B9:B108")

dv_todo_status = DataValidation(
    type="list",
    formula1='"Не начато,В процессе,Готово"',
    allow_blank=True,
)
ws5.add_data_validation(dv_todo_status)
dv_todo_status.add("D9:D108")

ws5.conditional_formatting.add(
    "A9:E108",
    FormulaRule(
        formula=['$D9="Готово"'],
        font=Font(name="Calibri", size=11, color="94A3B8", strike=True),
        fill=PatternFill("solid", fgColor="F1F5F9"),
    ),
)
# Overdue highlight: deadline < today and not done
ws5.conditional_formatting.add(
    "A9:E108",
    FormulaRule(
        formula=['AND($C9<>"",$C9<TODAY(),$D9<>"Готово")'],
        fill=PatternFill("solid", fgColor="FEE2E2"),
        font=Font(name="Calibri", size=11, color="B91C1C"),
    ),
)

ws5.freeze_panes = "A9"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 0: Инструкция (first tab for convenience — move to start)
# ═══════════════════════════════════════════════════════════════════════════
ws0 = wb.create_sheet("0. Инструкция", 0)
ws0.sheet_view.showGridLines = False
set_col_widths(ws0, [4, 80])

ws0["B1"] = "ШАБЛОН ЛИЧНОГО УПРАВЛЕНИЯ ЖИЗНЬЮ"
ws0["B1"].font = font_title
ws0["B1"].fill = fill_title
ws0.merge_cells("B1:B1")
ws0.row_dimensions[1].height = 36

instructions = [
    "",
    "Как открыть в Google Sheets",
    "1. Загрузите файл Life_Tracker.xlsx на Google Диск → Открыть с помощью → Google Таблицы.",
    "2. Или: Файл → Импортировать → Загрузка в Google Sheets (создать новую таблицу).",
    "3. После импорта проверьте выпадающие списки: Данные → Проверка данных.",
    "",
    "Вкладки книги",
    "• 1. Финансы — расходы, бюджет месяца, накопления и цели (главные формулы).",
    "• 2. Спорт — календарь тренировок на текущий месяц + статус выполнения.",
    "• 3. Еда — дневник питания, калории и вода за сегодня.",
    "• 4. Покупки — хотелки и список необходимого.",
    "• 5. Дела — to-do со статусами и дедлайнами.",
    "",
    "Легенда цветов",
    "• Жёлтые ячейки — вводите данные вручную.",
    "• Голубые ячейки — формулы, лучше не редактировать.",
    "• Зелёная строка (Спорт) — тренировка «Выполнено».",
    "• Серый зачёркнутый текст — дело/покупка выполнены.",
    "",
    "Подробная карта ячеек и формулы — в файле STRUCTURE.md рядом с этим шаблоном.",
]

ws0["B2"] = ""
row = 3
for line in instructions:
    cell = ws0.cell(row=row, column=2, value=line)
    if line.startswith("Как ") or line.startswith("Вкладки") or line.startswith("Легенда"):
        cell.font = font_section
        cell.fill = fill_section
    elif line.startswith("•") or line[0:1].isdigit() if line else False:
        cell.font = font_normal
    else:
        cell.font = font_hint if not line else font_normal
    row += 1

# Save
out = "/workspace/Life_Tracker.xlsx"
wb.save(out)
print(f"Saved: {out}")
print("Sheets:", wb.sheetnames)