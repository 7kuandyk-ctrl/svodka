"""Черновой анализатор таблицы «Обороты».

Запуск:
    python analyzer.py data/orken_bad.xlsx            # отчёт в консоль + *_отчёт.xlsx
    python analyzer.py data/orken_bad.xlsx --score    # сверить находки с листом «Разметка»

Сейчас читает Excel-файл. Позже сюда подключается загрузка с платформы
МПС по API-ключу (функция load_from_api) — правила проверки не меняются.
"""
import json
import re
import statistics
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from schema import (COLUMNS, FIRST_DATA_ROW, HEADERS, KEYS, NUMERIC_INPUT_KEYS,
                    N_MONTHS, SHEET, col_letter)

NORMS = json.loads((Path(__file__).parent / "normy.json").read_text(encoding="utf-8"))
TITLE = {k: h for k, h, _ in COLUMNS}
WARN_CODES = {"R12", "R15"}
MEDIAN_KEYS = ["ore_mined", "ore_proc", "conc_out", "revenue", "cost", "water", "payroll", "power"]


# ---------------------------------------------------------------- загрузка ----
def load_xlsx(path):
    """Возвращает (строки месяцев, итоговая строка). Значения формул — из кэша Excel."""
    wb_v = load_workbook(path, data_only=True)
    ws = wb_v[SHEET]
    rows, total = [], None
    r = FIRST_DATA_ROW
    while ws.cell(row=r, column=1).value not in (None, ""):
        rec = {"_row": r}
        for j, key in enumerate(KEYS, start=1):
            rec[key] = ws.cell(row=r, column=j).value
        if str(rec["period"]).lower().startswith("итого"):
            total = rec
            break
        rows.append(rec)
        r += 1
    return rows, total


def load_from_api(api_key, company_id, year):
    """Заглушка: здесь будет запрос к платформе МПС (формат API пока неизвестен)."""
    raise NotImplementedError("Подключение к API появится, когда будет документация платформы")


# ---------------------------------------------------------------- проверки ----
def to_num(v):
    if isinstance(v, bool):
        return None
    return v if isinstance(v, (int, float)) else None


def check(rows, total):
    N = NORMS
    found = []

    def add(rec, key, code, text):
        row = rec["_row"] if rec else None
        found.append({"cell": f"{col_letter(key)}{row}" if row else "—",
                      "period": rec.get("period") if rec else "—",
                      "key": key, "code": code,
                      "level": "предупреждение" if code in WARN_CODES else "ошибка",
                      "text": text})

    # --- R04: периоды
    seen = {}
    for rec in rows:
        p = str(rec["period"] or "")
        if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", p):
            add(rec, "period", "R04", f"Неверный формат периода «{p}»")
        elif p in seen:
            add(rec, "period", "R04", f"Период {p} повторяется (уже в строке {seen[p]})")
        else:
            seen[p] = rec["_row"]
    if len(rows) != N_MONTHS:
        add(None, "period", "R04", f"Ожидалось {N_MONTHS} месяцев, найдено {len(rows)}")

    # --- R01/R02/R03: заполненность и тип
    bad = set()
    for rec in rows:
        for key in NUMERIC_INPUT_KEYS:
            v = rec[key]
            if v is None or (isinstance(v, str) and not v.strip()):
                add(rec, key, "R01", f"Не заполнено: {TITLE[key]}")
                bad.add((rec["_row"], key))
            elif to_num(v) is None:
                add(rec, key, "R02", f"Не число: «{v}» в поле «{TITLE[key]}»")
                bad.add((rec["_row"], key))
            elif v < 0:
                add(rec, key, "R03", f"Отрицательное значение {v} в поле «{TITLE[key]}»")
                bad.add((rec["_row"], key))

    def g(rec, key):
        return None if (rec["_row"], key) in bad else to_num(rec[key])

    # --- построчные бизнес-правила
    for rec in rows:
        mined, proc, conc, sold = (g(rec, k) for k in ("ore_mined", "ore_proc", "conc_out", "conc_sold"))
        rev, cost, water, rec_share = (g(rec, k) for k in ("revenue", "cost", "water", "recycled"))
        purch, kz, staff, payroll = (g(rec, k) for k in ("purch", "purch_kz", "staff", "payroll"))

        if mined and proc and proc > mined * N["переработка_к_добыче_макс"]:
            add(rec, "ore_proc", "R05", f"Переработка {proc} > добычи {mined} × {N['переработка_к_добыче_макс']}")
        if proc and conc is not None:
            y = conc / proc
            if not N["выход_концентрата_мин"] <= y <= N["выход_концентрата_макс"]:
                add(rec, "conc_out", "R06", f"Выход концентрата {y:.0%}")
        if conc and sold and sold > conc * N["реализация_к_выпуску_макс"]:
            add(rec, "conc_sold", "R07", f"Реализация {sold} > выпуска {conc} × {N['реализация_к_выпуску_макс']}")
        if rev and cost is not None:
            m = (rev - cost) / rev
            if not N["рентабельность_мин"] <= m <= N["рентабельность_макс"]:
                add(rec, "cost", "R08", f"Рентабельность {m:.0%}")
        if proc and water is not None and water / proc > N["удельный_расход_воды_макс_м3_на_т"]:
            add(rec, "water", "R09", f"Удельный расход воды {water / proc:.2f} м³/т "
                                     f"(норма ≤ {N['удельный_расход_воды_макс_м3_на_т']})")
        if rec_share is not None and rec_share < N["оборотная_вода_мин_доля"]:
            add(rec, "recycled", "R10", f"Оборотная вода {rec_share:.0%}")
        if purch and kz is not None:
            vsc = kz / purch
            if vsc > 1:
                add(rec, "purch_kz", "R11", f"ВСЦ {vsc:.0%} — закупки КЗ больше общих")
            elif vsc < N["всц_мин_доля"]:
                add(rec, "purch_kz", "R12", f"ВСЦ {vsc:.0%} ниже цели {N['всц_мин_доля']:.0%}")
        if staff and payroll is not None:
            sal = payroll * 1e6 / staff
            if not N["мзп_тенге"] <= sal <= N["средняя_зп_макс_тенге"]:
                add(rec, "payroll", "R13", f"Средняя зарплата {sal:,.0f} ₸".replace(",", " "))
        if sold and rev:
            price = rev * 1e6 / (sold * 1000)
            if not N["цена_концентрата_мин_тенге_за_т"] <= price <= N["цена_концентрата_макс_тенге_за_т"]:
                add(rec, "revenue", "R14", f"Цена реализации {price:,.0f} ₸/т".replace(",", " "))

        # --- R16: расчётные столбцы
        expect = {}
        if rev is not None and cost is not None:
            expect["gross"] = rev - cost
            expect["margin"] = (rev - cost) / rev if rev else 0
        if proc and water is not None:
            expect["water_spec"] = water / proc
        if purch and kz is not None:
            expect["vsc"] = kz / purch
        if staff and payroll is not None:
            expect["avg_salary"] = payroll * 1000 / staff
        for key, e in expect.items():
            v = to_num(rec[key])
            if v is None or not close(v, e):
                add(rec, key, "R16", f"«{TITLE[key]}»: указано {v}, по расчёту {e:.4g}")

    # --- R15: отклонение от медианы за год
    for key in MEDIAN_KEYS:
        vals = [(rec, g(rec, key)) for rec in rows]
        nums = [v for _, v in vals if v is not None]
        if len(nums) < 3:
            continue
        med = statistics.median(nums)
        for rec, v in vals:
            if v is not None and med and abs(v / med - 1) > N["скачок_месяц_к_месяцу_макс"]:
                add(rec, key, "R15", f"«{TITLE[key]}» = {v} при медиане {med:.4g} "
                                     f"({v / med:.1f}× от обычного)")

    # --- R17: итоговая строка (только суммируемые поля)
    if total:
        for key in NUMERIC_INPUT_KEYS:
            if key in ("recycled", "staff"):
                continue
            nums = [to_num(r[key]) for r in rows]
            if any(n is None for n in nums):
                continue                       # сумму не проверить, ошибка уже показана
            t = to_num(total[key])
            if t is None or not close(t, sum(nums)):
                add(total, key, "R17", f"Итого «{TITLE[key]}»: указано {t}, сумма месяцев {sum(nums):.1f}")
    return found


def close(a, b):
    return abs(a - b) <= max(abs(b) * NORMS["допуск_расчётов"], 0.05)


# ------------------------------------------------------------------ вывод ----
def save_report(found, src):
    out = Path(src).with_name(Path(src).stem + "_отчёт.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Отчёт"
    head = ["Ячейка", "Период", "Показатель", "Код", "Уровень", "Описание"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True)
    red, yellow = PatternFill("solid", fgColor="F8CBAD"), PatternFill("solid", fgColor="FFF2CC")
    for f in found:
        ws.append([f["cell"], f["period"], TITLE[f["key"]], f["code"], f["level"], f["text"]])
        for c in ws[ws.max_row]:
            c.font = Font(name="Arial")
            c.fill = yellow if f["level"] == "предупреждение" else red
    for col, w in zip("ABCDEF", (9, 10, 34, 7, 15, 70)):
        ws.column_dimensions[col].width = w
    wb.save(out)
    return out


def score(found, path):
    """Сравнение с «правильными ответами» на листе «Разметка»."""
    wb = load_workbook(path, data_only=True)
    if "Разметка" not in wb.sheetnames:
        print("В файле нет листа «Разметка» — сверять не с чем.")
        return
    labels = {(r[1], r[4]) for r in wb["Разметка"].iter_rows(min_row=2, values_only=True) if r[0]}
    got = {(f["cell"], f["code"]) for f in found}
    hit, miss, extra = labels & got, labels - got, got - labels
    labelled_cells = {c for c, _ in labels}
    side = {e for e in extra if e[0] in labelled_cells}   # следствие уже размеченной ошибки
    extra -= side
    print(f"\nСверка с разметкой: найдено {len(hit)} из {len(labels)} заложенных ошибок")
    for m in sorted(miss):
        print("  ПРОПУЩЕНО:", *m)
    for s_ in sorted(side):
        print("  Сопутствующая находка в размеченной ячейке:", *s_)
    for e in sorted(extra):
        print("  Доп. находка (не размечена):", *e)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    path = sys.argv[1]
    rows, total = load_xlsx(path)
    found = check(rows, total)
    errors = sum(f["level"] == "ошибка" for f in found)
    print(f"Файл: {path}\nМесяцев: {len(rows)}; ошибок: {errors}; "
          f"предупреждений: {len(found) - errors}")
    print("ВЕРДИКТ:", "ТАБЛИЦА СООТВЕТСТВУЕТ НОРМАМ" if not errors else "ТАБЛИЦА НЕ ПРОХОДИТ ПРОВЕРКУ")
    for f in found:
        print(f"  [{f['code']}] {f['cell']:>6} {str(f['period']):>8}  {f['level']:<14} {f['text']}")
    print("Отчёт:", save_report(found, path))
    if "--score" in sys.argv:
        score(found, path)


if __name__ == "__main__":
    main()
