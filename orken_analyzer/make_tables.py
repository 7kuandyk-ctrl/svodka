"""Создаёт две учебные таблицы «Обороты» по образцу ответа предприятия:

  data/orken_good.xlsx — правильная (все нормы соблюдены, расчёты формулами);
  data/orken_bad.xlsx  — неправильная (заложены типовые ошибки + лист «Разметка»).

ЦИФРЫ УСЛОВНЫЕ: это не данные АО «Оркен», а правдоподобная заготовка
для отладки программы. Реальные значения подставить из ответа МПС.
"""
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import COLUMNS, FIRST_DATA_ROW, HEADERS, KEYS, N_MONTHS, SHEET, col_letter

OUT = Path(__file__).parent / "data"
NORMS = json.loads((Path(__file__).parent / "normy.json").read_text(encoding="utf-8"))

FONT = "Arial"
BLUE = Font(name=FONT, color="0000FF")
BLACK = Font(name=FONT, color="000000")
BOLD = Font(name=FONT, bold=True)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="A6A6A6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT = {
    "margin": "0.0%", "recycled": "0.0%", "vsc": "0.0%",
    "water_spec": "0.00", "staff": "#,##0", "avg_salary": "#,##0.0",
}
DEFAULT_FMT = "#,##0.0"


# ---------------------------------------------------------------- данные ----
def base_rows(seed=7):
    """12 месяцев «нормальной» работы горно-обогатительного предприятия."""
    rnd = random.Random(seed)
    rows = []
    for m in range(1, N_MONTHS + 1):
        season = 0.92 if m in (1, 2, 12) else 1.0          # зимой добыча ниже
        mined = round(430 * season * rnd.uniform(0.96, 1.04), 1)
        proc = round(mined * rnd.uniform(0.97, 1.01), 1)
        conc = round(proc * rnd.uniform(0.44, 0.47), 1)
        sold = round(conc * rnd.uniform(0.95, 1.04), 1)
        price = rnd.uniform(43_000, 47_000)                  # ₸ за тонну концентрата
        revenue = round(sold * 1000 * price / 1e6, 1)        # млн ₸
        cost = round(revenue * rnd.uniform(0.70, 0.78), 1)
        water = round(proc * rnd.uniform(0.80, 0.92), 1)     # тыс. м³ → ~0.85 м³/т
        purch = round(cost * rnd.uniform(0.45, 0.50), 1)
        staff = 2800 + rnd.randint(-25, 25)
        rows.append({
            "period": f"2026-{m:02d}",
            "ore_mined": mined, "ore_proc": proc, "conc_out": conc, "conc_sold": sold,
            "revenue": revenue, "cost": cost,
            "water": water, "recycled": round(rnd.uniform(0.86, 0.91), 3),
            "water_cost": round(water * 1000 * 155 / 1e6, 1),  # 155 ₸/м³
            "power": round(proc * 1000 * rnd.uniform(24, 27) / 1e6, 2),
            "purch": purch, "purch_kz": round(purch * rnd.uniform(0.68, 0.76), 1),
            "staff": staff,
            "payroll": round(staff * rnd.uniform(400_000, 425_000) / 1e6, 1),
            "taxes": round(revenue * rnd.uniform(0.10, 0.12), 1),
        })
    return rows


def calc_values(r):
    """Значения расчётных столбцов (для «плохой» таблицы, где они вбиты руками)."""
    def num(x):
        return x if isinstance(x, (int, float)) else None
    rev, cost, proc = num(r["revenue"]), num(r["cost"]), num(r["ore_proc"])
    out = {"gross": None, "margin": None, "water_spec": None, "vsc": None, "avg_salary": None}
    if rev is not None and cost is not None:
        out["gross"] = round(rev - cost, 1)
        out["margin"] = round((rev - cost) / rev, 4) if rev else None
    if proc:
        out["water_spec"] = round(r["water"] / proc, 2)
    if r["purch"]:
        out["vsc"] = round(r["purch_kz"] / r["purch"], 4)
    if r["staff"]:
        out["avg_salary"] = round(r["payroll"] * 1000 / r["staff"], 1)
    return out


# ---------------------------------------------------------- оформление ----
def sheet_header(ws, title, note):
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, bold=True, size=13)
    ws["A2"] = note
    ws["A2"].font = Font(name=FONT, italic=True, color="808080")
    ws["A3"] = "Синий шрифт — данные предприятия; серая заливка — расчётные столбцы."
    ws["A3"].font = Font(name=FONT, italic=True, color="808080", size=9)
    hr = FIRST_DATA_ROW - 1
    for j, (key, head, kind) in enumerate(COLUMNS, start=1):
        c = ws.cell(row=hr, column=j, value=head)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = 11 if j > 1 else 13
    ws.row_dimensions[hr].height = 58
    ws.freeze_panes = ws.cell(row=FIRST_DATA_ROW, column=2)


def style_cell(c, key):
    kind = dict((k, t) for k, _, t in COLUMNS)[key]
    c.font = BLUE if kind == "in" else BLACK
    if kind == "calc":
        c.fill = CALC_FILL
    c.border = BOX
    if key != "period":
        c.number_format = FMT.get(key, DEFAULT_FMT)


def formula_for(key, row):
    L = col_letter
    f = {
        "gross": f"={L('revenue')}{row}-{L('cost')}{row}",
        "margin": f"=IF({L('revenue')}{row}=0,0,{L('gross')}{row}/{L('revenue')}{row})",
        "water_spec": f"=IF({L('ore_proc')}{row}=0,0,{L('water')}{row}/{L('ore_proc')}{row})",
        "vsc": f"=IF({L('purch')}{row}=0,0,{L('purch_kz')}{row}/{L('purch')}{row})",
        "avg_salary": f"=IF({L('staff')}{row}=0,0,{L('payroll')}{row}*1000/{L('staff')}{row})",
    }
    return f[key]


def total_formula(key, first, last, row):
    L = col_letter(key)
    if key == "period":
        return "Итого / среднее"
    if key in ("recycled", "staff"):                         # средние, а не суммы
        return f"=AVERAGE({L}{first}:{L}{last})"
    if key == "avg_salary":                                  # годовой ФОТ → в месяц
        S, R = col_letter("payroll"), col_letter("staff")
        return f"=IF({R}{row}=0,0,{S}{row}*1000/{R}{row}/COUNT({S}{first}:{S}{last}))"
    if key in ("gross", "margin", "water_spec", "vsc"):
        return formula_for(key, row)
    return f"=SUM({L}{first}:{L}{last})"


# ------------------------------------------------------- хорошая таблица ----
def build_good(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    sheet_header(ws, "Обороты и ресурсы — образец ПРАВИЛЬНОЙ таблицы (2026 г.)",
                 "Цифры условные, для обучения/отладки программы. Не являются данными предприятия.")
    first, last = FIRST_DATA_ROW, FIRST_DATA_ROW + len(rows) - 1
    for i, r in enumerate(rows):
        row = first + i
        for j, (key, _, kind) in enumerate(COLUMNS, start=1):
            c = ws.cell(row=row, column=j, value=r[key] if kind == "in" else formula_for(key, row))
            style_cell(c, key)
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
    labels = []   # (индекс строки | "total", ключ столбца, код правила, описание)

    def lab(i, key, code, text):
        labels.append((i, key, code, text))

    # 1. Январь — пустая ячейка
    rows[0]["ore_proc"] = None
    lab(0, "ore_proc", "R01", "Не заполнена переработка руды")
    # 2. Февраль — текст вместо числа
    rows[1]["revenue"] = "8 450,5 млн"
    lab(1, "revenue", "R02", "Выручка введена текстом с единицами измерения")
    # 3. Март — концентрата больше, чем переработано руды
    rows[2]["conc_out"] = round(rows[2]["ore_proc"] * 1.21, 1)
    lab(2, "conc_out", "R06", "Выход концентрата >100% (концентрата больше, чем руды)")
    # 4. Апрель — перерасход воды
    rows[3]["water"] = round(rows[3]["ore_proc"] * 2.1, 1)
    rows[3]["water_cost"] = round(rows[3]["water"] * 1000 * 155 / 1e6, 1)
    lab(3, "water", "R09", "Удельный расход воды 2,1 м³/т при нормативе 1,2")
    # 5. Май — мало оборотной воды
    rows[4]["recycled"] = 0.45
    lab(4, "recycled", "R10", "Доля оборотной воды 45% при минимуме 80%")
    # 6. Июнь — казахстанских закупок больше, чем всего закупок
    rows[5]["purch_kz"] = round(rows[5]["purch"] * 1.12, 1)
    lab(5, "purch_kz", "R11", "Закупки КЗ больше общих закупок → ВСЦ 112%")
    # 7. Июль — отрицательная численность
    rows[6]["staff"] = -rows[6]["staff"]
    lab(6, "staff", "R03", "Отрицательная численность")
    # 8. Август — период продублирован (август пропал)
    rows[7]["period"] = "2026-07"
    lab(7, "period", "R04", "Дубль периода 2026-07, нет 2026-08")
    # 9. Сентябрь — тонны вместо тысяч тонн
    rows[8]["ore_mined"] = round(rows[8]["ore_mined"] * 1000)
    lab(8, "ore_mined", "R15", "Добыча в тоннах вместо тыс. т (в 1000 раз больше обычного)")
    # 10. Октябрь — убыток 60%
    rows[9]["cost"] = round(rows[9]["revenue"] * 1.6, 1)
    lab(9, "cost", "R08", "Себестоимость в 1,6 раза выше выручки (рентабельность −60%)")
    # 11. Декабрь — ФОТ слишком мал (зарплата ниже МЗП) и низкая ВСЦ
    rows[11]["payroll"] = round(rows[11]["staff"] * 30_000 / 1e6, 1)
    lab(11, "payroll", "R13", "Средняя зарплата 30 тыс. ₸ — ниже МЗП")
    rows[11]["purch_kz"] = round(rows[11]["purch"] * 0.30, 1)
    lab(11, "purch_kz", "R12", "ВСЦ 30% — ниже целевого уровня 50%")

    calcs = [calc_values(r) for r in rows]
    # 12. Ноябрь — валовая прибыль не равна выручка − себестоимость
    calcs[10]["gross"] = round(calcs[10]["gross"] + 750, 1)
    lab(10, "gross", "R16", "Валовая прибыль не равна «выручка − себестоимость» (+750 млн)")
    # Февраль: выручка текстом — в расчётных столбцах остались «старые» числа
    good_feb = base_rows()[1]
    calcs[1].update({k: v for k, v in calc_values(good_feb).items() if k in ("gross", "margin")})

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    sheet_header(ws, "Обороты и ресурсы — образец НЕПРАВИЛЬНОЙ таблицы (2026 г.)",
                 "Цифры условные. Заложены типовые ошибки, их список — на листе «Разметка».")
    first = FIRST_DATA_ROW
    for i, r in enumerate(rows):
        row = first + i
        for j, (key, _, kind) in enumerate(COLUMNS, start=1):
            val = r[key] if kind == "in" else calcs[i][key]   # в плохой — всё вбито руками
            style_cell(ws.cell(row=row, column=j, value=val), key)

    # Итоговая строка: значения вбиты руками, выручка не сходится
    trow = first + len(rows)
    ws.cell(row=trow, column=1, value="Итого / среднее").font = BOLD
    for key in KEYS[1:]:
        vals = [r[key] if key in r else calcs[i][key] for i, r in enumerate(rows)]
        nums = [v for v in vals if isinstance(v, (int, float))]
        if key in ("recycled", "staff", "margin", "water_spec", "vsc", "avg_salary"):
            v = round(sum(nums) / len(nums), 4) if nums else None
        else:
            v = round(sum(nums), 1)
        if key == "taxes":
            v = round(v + 1_200, 1)
        c = ws.cell(row=trow, column=KEYS.index(key) + 1, value=v)
        style_cell(c, key)
        c.font = BOLD
    lab("total", "taxes", "R17", "Итог по налогам не равен сумме месяцев (+1 200 млн)")

    # Лист разметки — «правильные ответы» для обучения/проверки программы
    lw = wb.create_sheet("Разметка")
    head = ["№", "Ячейка", "Период", "Показатель", "Код правила", "Уровень", "Описание ошибки"]
    for j, h in enumerate(head, start=1):
        c = lw.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
    for n, (i, key, code, text) in enumerate(labels, start=1):
        row = trow if i == "total" else first + i
        period = "Итого" if i == "total" else base_rows()[i]["period"]
        level = "предупреждение" if code in ("R12", "R15") else "ошибка"
        vals = [n, f"{col_letter(key)}{row}", period, dict((k, h) for k, h, _ in COLUMNS)[key],
                code, level, text]
        for j, v in enumerate(vals, start=1):
            c = lw.cell(row=n + 1, column=j, value=v)
            c.font, c.border = Font(name=FONT), BOX
        ws[f"{col_letter(key)}{row}"].comment = Comment(f"{code}: {text}", "разметка")
    for col, w in zip("ABCDEFG", (5, 9, 10, 34, 12, 15, 62)):
        lw.column_dimensions[col].width = w

    add_norms_sheet(wb)
    wb.save(path)


# ------------------------------------------------------------- нормы ----
RULES = [
    ("R01", "ошибка", "Обязательное поле не заполнено", "—"),
    ("R02", "ошибка", "В числовом поле не число (текст, единицы, пробелы)", "—"),
    ("R03", "ошибка", "Отрицательное значение объёма/суммы/численности", "≥ 0"),
    ("R04", "ошибка", "Период: неверный формат, дубль или пропущенный месяц", "12 мес. подряд"),
    ("R05", "ошибка", "Переработка руды больше добычи сверх допуска (склад)",
     f"≤ {NORMS['переработка_к_добыче_макс']} × добыча"),
    ("R06", "ошибка", "Выход концентрата (концентрат / переработка) вне диапазона",
     f"{NORMS['выход_концентрата_мин']:.0%} – {NORMS['выход_концентрата_макс']:.0%}"),
    ("R07", "ошибка", "Реализация больше выпуска сверх допуска (склад)",
     f"≤ {NORMS['реализация_к_выпуску_макс']} × выпуск"),
    ("R08", "ошибка", "Рентабельность вне правдоподобного диапазона",
     f"{NORMS['рентабельность_мин']:.0%} – {NORMS['рентабельность_макс']:.0%}"),
    ("R09", "ошибка", "Удельный расход свежей воды выше норматива",
     f"≤ {NORMS['удельный_расход_воды_макс_м3_на_т']} м³/т"),
    ("R10", "ошибка", "Доля оборотной воды ниже минимума", f"≥ {NORMS['оборотная_вода_мин_доля']:.0%}"),
    ("R11", "ошибка", "ВСЦ > 100% (закупки КЗ больше всех закупок)", "≤ 100%"),
    ("R12", "предупреждение", "ВСЦ ниже целевого уровня", f"≥ {NORMS['всц_мин_доля']:.0%}"),
    ("R13", "ошибка", "Средняя зарплата ниже МЗП или неправдоподобно высокая",
     f"{NORMS['мзп_тенге']:,} – {NORMS['средняя_зп_макс_тенге']:,} ₸".replace(",", " ")),
    ("R14", "ошибка", "Цена реализации концентрата вне рыночного диапазона",
     f"{NORMS['цена_концентрата_мин_тенге_за_т']:,} – {NORMS['цена_концентрата_макс_тенге_за_т']:,} ₸/т".replace(",", " ")),
    ("R15", "предупреждение", "Отклонение от медианы за год (скачок, ошибка единиц)",
     f"≤ {NORMS['скачок_месяц_к_месяцу_макс']:.0%}"),
    ("R16", "ошибка", "Расчётный столбец не совпадает с пересчётом", f"допуск {NORMS['допуск_расчётов']:.0%}"),
    ("R17", "ошибка", "Итоговая строка не совпадает с суммой/средним месяцев", f"допуск {NORMS['допуск_расчётов']:.0%}"),
]


def add_norms_sheet(wb):
    ws = wb.create_sheet("Нормы")
    ws["A1"] = "Правила проверки (пороги — условные заглушки, см. normy.json; заменить на нормативы МПС РК)"
    ws["A1"].font = BOLD
    for j, h in enumerate(["Код", "Уровень", "Правило", "Порог"], start=1):
        c = ws.cell(row=2, column=j, value=h)
        c.font, c.fill, c.border = BOLD, HDR_FILL, BOX
    for i, rule in enumerate(RULES, start=3):
        for j, v in enumerate(rule, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font, c.border = Font(name=FONT), BOX
    for col, w in zip("ABCD", (7, 16, 62, 26)):
        ws.column_dimensions[col].width = w


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    rows = base_rows()
    build_good(rows, OUT / "orken_good.xlsx")
    build_bad(rows, OUT / "orken_bad.xlsx")
    print("Готово:", OUT / "orken_good.xlsx", OUT / "orken_bad.xlsx")
