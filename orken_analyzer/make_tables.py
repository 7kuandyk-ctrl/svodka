"""Создаёт две учебные таблицы «Обороты» производителя из реестра КТП (бронежилет Бр4):

  data/ktp_good.xlsx — правильная: реальное производство, все нормы соблюдены, расчёты формулами;
  data/ktp_bad.xlsx  — неправильная: признаки «бумажного» производства и ошибки данных,
                       список заложенных ошибок — на листе «Разметка».

ЦИФРЫ УСЛОВНЫЕ: это не данные ТОО «Оркен Алем», а заготовка по структуре ответа МПС
для отладки программы. Реальные значения подставить из ответа МПС / платформы.
"""
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (AVG_KEYS, COLUMNS, FIRST_DATA_ROW, KEYS, KIND, N_MONTHS, SHEET, TITLE,
                    col_letter)

HERE = Path(__file__).parent
OUT = HERE / "data"
N = json.loads((HERE / "normy.json").read_text(encoding="utf-8"))

FONT = "Arial"
BLUE = Font(name=FONT, color="0000FF")
BLACK = Font(name=FONT, color="000000")
BOLD = Font(name=FONT, bold=True)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="A6A6A6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

INT_KEYS = {"capacity", "prod_units", "sold_units", "panels_in", "panels_used", "ops_done", "staff", "water"}
FMT = {"margin": "0.0%", "vsc_calc": "0.0%", "vsc_declared": "0.0%", "avg_salary": "#,##0.0",
       "power_unit": "#,##0.0", "power": "#,##0.00"}

RULES = [
    ("R01", "ошибка", "Обязательное поле не заполнено", "—"),
    ("R02", "ошибка", "В числовом поле не число (текст, единицы измерения)", "—"),
    ("R03", "ошибка", "Отрицательное значение", "≥ 0"),
    ("R04", "ошибка", "Период: неверный формат, дубль или пропущенный месяц", "12 мес. подряд"),
    ("R05", "ошибка", "Выпуск больше заявленной мощности", "≤ мощность"),
    ("R06", "ошибка", "Реализовано больше, чем выпущено (нарастающим итогом)", "реализация ≤ выпуск"),
    ("R07", "ошибка", "Расход бронепанелей не соответствует выпуску",
     f"{N['панелей_на_изделие']} шт. на изделие"),
    ("R08", "ошибка", "Израсходовано бронепанелей больше, чем ввезено (нарастающим итогом)", "расход ≤ ввоз"),
    ("R09", "ошибка", "Выполнено меньше операций, чем минимальный порог",
     f"≥ {N['мин_операций']} (приказ МПС № 10, поз. 400)"),
    ("R10", "ошибка", "Расчётная ВСЦ ниже минимума", f"≥ {N['всц_мин_доля']:.0%}"),
    ("R11", "ошибка", "Заявленная в реестре ВСЦ расходится с расчётной",
     f"± {N['допуск_всц_заявл_vs_расчёт']:.0%}"),
    ("R12", "ошибка", "Иностранные СМК дороже всей себестоимости", "СМК ≤ себестоимость"),
    ("R13", "ошибка", "Электроэнергии на изделие слишком мало — нет признаков производства",
     f"≥ {N['электроэнергия_мин_квтч_на_изделие']} кВт·ч/шт"),
    ("R14", "ошибка", "Водопотребление слишком мало при наличии персонала и выпуска",
     f"≥ {N['вода_мин_м3_на_работника_в_мес']} м³ на работника в мес."),
    ("R15", "ошибка", "Выработка на работника неправдоподобно высокая",
     f"≤ {N['выработка_макс_шт_на_работника_в_мес']} шт./чел. в мес."),
    ("R16", "ошибка", "Средняя зарплата ниже МЗП или неправдоподобно высокая",
     f"{N['мзп_тенге']:,} – {N['средняя_зп_макс_тенге']:,} ₸".replace(",", " ")),
    ("R17", "ошибка", "Рентабельность вне правдоподобного диапазона",
     f"{N['рентабельность_мин']:.0%} – {N['рентабельность_макс']:.0%}"),
    ("R18", "предупреждение", "Сильное отклонение от медианы за год (скачок, ошибка единиц)",
     f"≤ {N['отклонение_от_медианы_макс']:.0%}"),
    ("R19", "ошибка", "Расчётный столбец не совпадает с пересчётом", f"допуск {N['допуск_расчётов']:.0%}"),
    ("R20", "ошибка", "Итоговая строка не совпадает с суммой/средним месяцев", f"допуск {N['допуск_расчётов']:.0%}"),
]
WARN_CODES = {code for code, lvl, _, _ in RULES if lvl == "предупреждение"}


# ---------------------------------------------------------------- данные ----
def base_rows(seed=11):
    """12 месяцев работы небольшого реального производства бронежилетов."""
    rnd = random.Random(seed)
    rows, stock_panels = [], 0
    for m in range(1, N_MONTHS + 1):
        prod = rnd.randint(120, 180)
        sold = prod + rnd.randint(-15, 5) if m > 1 else prod - 10
        price = rnd.uniform(0.43, 0.47)                       # млн ₸ за комплект
        cost_unit = rnd.uniform(0.32, 0.35)
        used = prod * N["панелей_на_изделие"]
        panels_in = used + 10 if m > 1 else used + 60         # небольшой запас на складе
        staff = 24 + rnd.randint(-1, 2)
        cost = round(prod * cost_unit, 1)
        rows.append({
            "period": f"2026-{m:02d}",
            "capacity": 250,
            "prod_units": prod, "sold_units": sold,
            "revenue": round(sold * price, 1), "cost": cost,
            "foreign_smk": round(cost * rnd.uniform(0.38, 0.44), 1),
            "vsc_declared": None,                             # заполняется ниже
            "panels_in": panels_in, "panels_used": used,
            "ops_done": 20,
            "staff": staff,
            "payroll": round(staff * rnd.uniform(0.29, 0.32), 1),
            "power": round(prod * rnd.uniform(38, 45) / 1000, 2),
            "water": round(staff * rnd.uniform(2.5, 3.2) + prod * 0.05),
            "taxes": round(sold * price * rnd.uniform(0.09, 0.11), 1),
        })
    for r in rows:                                            # заявленная ВСЦ ≈ расчётной
        r["vsc_declared"] = round(1 - r["foreign_smk"] / r["cost"], 3)
    return rows


def num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def calc_values(r):
    """Расчётные столбцы — для «плохой» таблицы, где они вбиты руками."""
    rev, cost, prod = num(r["revenue"]), num(r["cost"]), num(r["prod_units"])
    out = dict.fromkeys(["gross", "margin", "vsc_calc", "avg_salary", "power_unit"])
    if rev is not None and cost is not None:
        out["gross"] = round(rev - cost, 1)
        out["margin"] = round((rev - cost) / rev, 4) if rev else None
    if cost:
        out["vsc_calc"] = round(1 - r["foreign_smk"] / cost, 4)
    if num(r["staff"]):
        out["avg_salary"] = round(r["payroll"] * 1000 / r["staff"], 1)
    if prod:
        out["power_unit"] = round(r["power"] * 1000 / prod, 1)
    return out


# ---------------------------------------------------------- оформление ----
def sheet_header(ws, title, note):
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, bold=True, size=13)
    ws["A2"] = note
    ws["A2"].font = Font(name=FONT, italic=True, color="808080")
    ws["A3"] = "Синий шрифт — данные предприятия / платформы МПС; серая заливка — расчётные столбцы."
    ws["A3"].font = Font(name=FONT, italic=True, color="808080", size=9)
    hr = FIRST_DATA_ROW - 1
    for j, (key, head, kind) in enumerate(COLUMNS, start=1):
        c = ws.cell(row=hr, column=j, value=head)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = 12 if j > 1 else 15
    ws.row_dimensions[hr].height = 72
    ws.freeze_panes = ws.cell(row=FIRST_DATA_ROW, column=2)


def style_cell(c, key):
    c.font = BLUE if KIND[key] == "in" else BLACK
    if KIND[key] == "calc":
        c.fill = CALC_FILL
    c.border = BOX
    if key != "period":
        c.number_format = FMT.get(key, "#,##0" if key in INT_KEYS else "#,##0.0")


def formula_for(key, row):
    L = col_letter
    return {
        "gross": f"={L('revenue')}{row}-{L('cost')}{row}",
        "margin": f"=IF({L('revenue')}{row}=0,0,{L('gross')}{row}/{L('revenue')}{row})",
        "vsc_calc": f"=IF({L('cost')}{row}=0,0,1-{L('foreign_smk')}{row}/{L('cost')}{row})",
        "avg_salary": f"=IF({L('staff')}{row}=0,0,{L('payroll')}{row}*1000/{L('staff')}{row})",
        "power_unit": f"=IF({L('prod_units')}{row}=0,0,{L('power')}{row}*1000/{L('prod_units')}{row})",
    }[key]


def total_formula(key, first, last, row):
    L = col_letter(key)
    if key == "period":
        return "Итого / среднее"
    if key in AVG_KEYS:
        return f"=AVERAGE({L}{first}:{L}{last})"
    if key == "avg_salary":                                   # годовой ФОТ → среднемесячная ЗП
        S, R = col_letter("payroll"), col_letter("staff")
        return f"=IF({R}{row}=0,0,{S}{row}*1000/{R}{row}/COUNT({S}{first}:{S}{last}))"
    if KIND[key] == "calc":
        return formula_for(key, row)
    return f"=SUM({L}{first}:{L}{last})"


def add_norms_sheet(wb):
    ws = wb.create_sheet("Нормы")
    ws["A1"] = "Правила проверки. Пороги — normy.json; кроме порога 20 операций, все значения условные."
    ws["A1"].font = BOLD
    for j, h in enumerate(["Код", "Уровень", "Правило", "Порог"], start=1):
        c = ws.cell(row=2, column=j, value=h)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
    for i, rule in enumerate(RULES, start=3):
        for j, v in enumerate(rule, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font, c.border = Font(name=FONT), BOX
    for col, w in zip("ABCD", (7, 16, 66, 34)):
        ws.column_dimensions[col].width = w


# ------------------------------------------------------- хорошая таблица ----
def build_good(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    sheet_header(ws, "Обороты производителя КТП (бронежилет Бр4) — образец ПРАВИЛЬНОЙ таблицы, 2026 г.",
                 "Цифры условные, для обучения/отладки программы. Не являются данными какого-либо предприятия.")
    first, last = FIRST_DATA_ROW, FIRST_DATA_ROW + len(rows) - 1
    for i, r in enumerate(rows):
        row = first + i
        for j, key in enumerate(KEYS, start=1):
            val = r[key] if KIND[key] == "in" else formula_for(key, row)
            style_cell(ws.cell(row=row, column=j, value=val), key)
    trow = last + 1
    for j, key in enumerate(KEYS, start=1):
        c = ws.cell(row=trow, column=j, value=total_formula(key, first, last, trow))
        style_cell(c, key)
        c.font = BOLD
    add_norms_sheet(wb)
    wb.save(path)


# ------------------------------------------------------- плохая таблица ----
def build_bad(rows, path):
    rows = [dict(r) for r in rows]
    labels = []          # (индекс месяца | "total", ключ, код, описание)

    def lab(i, key, code, text):
        labels.append((i, key, code, text))

    # Январь — не заполнен выпуск
    rows[0]["prod_units"] = None
    lab(0, "prod_units", "R01", "Не заполнен выпуск")
    # Февраль — выручка текстом
    rows[1]["revenue"] = "52,4 млн тг"
    lab(1, "revenue", "R02", "Выручка введена текстом с единицами измерения")
    # Март — выполнено 8 операций из 20
    rows[2]["ops_done"] = 8
    lab(2, "ops_done", "R09", "Выполнено 8 операций из 20 — минимальный порог не выполнен")
    # Апрель — почти всё импортное, а в реестре заявлено 65%
    rows[3]["foreign_smk"] = round(rows[3]["cost"] * 0.88, 1)
    rows[3]["vsc_declared"] = 0.65
    lab(3, "foreign_smk", "R10", "Расчётная ВСЦ 12% — ниже минимума")
    lab(3, "vsc_declared", "R11", "В реестре заявлено 65% при расчётных 12%")
    # Май — выпуск 150+ шт. почти без электроэнергии
    rows[4]["power"] = 0.3
    lab(4, "power", "R13", "≈2 кВт·ч на изделие — прессы/лазер/швейное оборудование не работали")
    # Июнь — панелей израсходовано втрое больше нормы
    rows[5]["panels_used"] = rows[5]["prod_units"] * 3
    rows[5]["panels_in"] = rows[5]["panels_used"] + 10
    lab(5, "panels_used", "R07", "3 бронепанели на изделие при норме 2")
    # Июль — 3 человека «сделали» 150+ бронежилетов
    rows[6]["staff"] = 3
    rows[6]["payroll"] = round(3 * 0.30, 1)
    rows[6]["water"] = round(3 * 2.8 + rows[6]["prod_units"] * 0.05)
    lab(6, "staff", "R15", "Выработка >50 бронежилетов на человека в месяц")
    # Август — бронепанели не ввозились, а расход есть: откуда панели?
    rows[7]["panels_in"] = 0
    lab(7, "panels_used", "R08", "Расход панелей больше, чем ввезено нарастающим итогом")
    rows[8]["panels_in"] = rows[8]["panels_used"] + rows[7]["panels_used"]   # сентябрь «догнали» ввоз
    # Сентябрь — реализовано больше, чем когда-либо выпущено (перепродажа?)
    total_prod = sum(r["prod_units"] or 0 for r in rows[:9])
    total_sold_before = sum(num(r["sold_units"]) or 0 for r in rows[:8])
    rows[8]["sold_units"] = total_prod - total_sold_before + 120
    rows[8]["revenue"] = round(rows[8]["sold_units"] * 0.45, 1)
    rows[8]["taxes"] = round(rows[8]["revenue"] * 0.10, 1)
    lab(8, "sold_units", "R06", "Реализовано на 120 шт. больше, чем выпущено с начала года")
    # Октябрь — выпуск сверх мощности
    rows[9]["prod_units"] = 420
    rows[9]["panels_used"] = 840
    rows[9]["panels_in"] = 850
    rows[9]["cost"] = round(420 * 0.33, 1)
    rows[9]["foreign_smk"] = round(rows[9]["cost"] * 0.41, 1)
    rows[9]["power"] = round(420 * 41 / 1000, 2)
    lab(9, "prod_units", "R05", "Выпуск 420 шт. при заявленной мощности 250")
    # Ноябрь — иностранные комплектующие дороже всей себестоимости
    rows[10]["foreign_smk"] = round(rows[10]["cost"] * 1.15, 1)
    lab(10, "foreign_smk", "R12", "Иностранные СМК на 15% дороже всей себестоимости")
    # Декабрь — зарплата ниже МЗП и вода не потреблялась
    rows[11]["payroll"] = round(rows[11]["staff"] * 0.03, 1)
    lab(11, "payroll", "R16", "Средняя зарплата ≈30 тыс. ₸ — ниже МЗП")
    rows[11]["water"] = 0
    lab(11, "water", "R14", "Нулевое водопотребление при 25 работниках")

    calcs = [calc_values(r) for r in rows]
    # Ноябрь — ещё и валовая прибыль вбита неверно
    calcs[10]["gross"] = round(calcs[10]["gross"] + 15, 1)
    lab(10, "gross", "R19", "Валовая прибыль не равна «выручка − себестоимость» (+15 млн)")
    # Февраль: выручка текстом — в расчётных столбцах «старые» числа
    calcs[1].update({k: v for k, v in calc_values(base_rows()[1]).items() if k in ("gross", "margin")})

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    sheet_header(ws, "Обороты производителя КТП (бронежилет Бр4) — образец НЕПРАВИЛЬНОЙ таблицы, 2026 г.",
                 "Цифры условные. Заложены признаки «бумажного» производства и ошибки данных — см. лист «Разметка».")
    first = FIRST_DATA_ROW
    for i, r in enumerate(rows):
        for j, key in enumerate(KEYS, start=1):
            val = r[key] if KIND[key] == "in" else calcs[i][key]
            style_cell(ws.cell(row=first + i, column=j, value=val), key)

    trow = first + len(rows)                         # итоги вбиты руками, налоги не сходятся
    ws.cell(row=trow, column=1, value="Итого / среднее").font = BOLD
    for key in KEYS[1:]:
        vals = [r[key] if KIND[key] == "in" else calcs[i][key] for i, r in enumerate(rows)]
        nums = [v for v in vals if num(v) is not None]
        if key in AVG_KEYS or KIND[key] == "calc":
            v = round(sum(nums) / len(nums), 4) if nums else None
        else:
            v = round(sum(nums), 1)
        if key == "taxes":
            v = round(v + 40, 1)
        c = ws.cell(row=trow, column=KEYS.index(key) + 1, value=v)
        style_cell(c, key)
        c.font = BOLD
    lab("total", "taxes", "R20", "Итог по налогам не равен сумме месяцев (+40 млн)")

    lw = wb.create_sheet("Разметка")
    head = ["№", "Ячейка", "Период", "Показатель", "Код правила", "Уровень", "Описание ошибки"]
    for j, h in enumerate(head, start=1):
        c = lw.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
    for n, (i, key, code, text) in enumerate(labels, start=1):
        row = trow if i == "total" else first + i
        period = "Итого" if i == "total" else f"2026-{i + 1:02d}"
        level = "предупреждение" if code in WARN_CODES else "ошибка"
        for j, v in enumerate([n, f"{col_letter(key)}{row}", period, TITLE[key], code, level, text], start=1):
            c = lw.cell(row=n + 1, column=j, value=v)
            c.font, c.border = Font(name=FONT), BOX
        cell = ws[f"{col_letter(key)}{row}"]
        prev = cell.comment.text + "\n" if cell.comment else ""
        cell.comment = Comment(f"{prev}{code}: {text}", "разметка")
    for col, w in zip("ABCDEFG", (5, 9, 10, 40, 12, 15, 66)):
        lw.column_dimensions[col].width = w

    add_norms_sheet(wb)
    wb.save(path)


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    rows = base_rows()
    build_good(rows, OUT / "ktp_good.xlsx")
    build_bad(rows, OUT / "ktp_bad.xlsx")
    print("Готово:", OUT / "ktp_good.xlsx", OUT / "ktp_bad.xlsx")
