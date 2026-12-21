"""Структура таблицы «Обороты» производителя из реестра КТП (единая для генератора и анализатора).

Строка = месяц. Товар — бронежилет класса защиты Бр4 (поз. 400 прил. 5 к приказу МПС РК от 14.01.2026 № 10).
"""

# (ключ, заголовок, тип): "in" — данные предприятия / платформы МПС, "calc" — расчётный столбец
COLUMNS = [
    ("period",        "Период (ГГГГ-ММ)",                                   "in"),
    ("capacity",      "Заявленная мощность, шт./мес",                        "in"),
    ("prod_units",    "Выпуск бронежилетов Бр4, шт.",                        "in"),
    ("sold_units",    "Реализация, шт.",                                     "in"),
    ("revenue",       "Выручка, млн ₸",                                      "in"),
    ("cost",          "Себестоимость выпуска, млн ₸",                        "in"),
    ("gross",         "Валовая прибыль, млн ₸",                              "calc"),
    ("margin",        "Рентабельность, %",                                   "calc"),
    ("foreign_smk",   "Иностранные сырьё, материалы, комплектующие, млн ₸",  "in"),
    ("vsc_calc",      "ВСЦ расчётная, %",                                    "calc"),
    ("vsc_declared",  "ВСЦ заявленная в реестре, %",                         "in"),
    ("panels_in",     "Ввезено бронепанелей, шт.",                           "in"),
    ("panels_used",   "Израсходовано бронепанелей, шт.",                     "in"),
    ("ops_done",      "Выполнено операций из перечня (из 20)",               "in"),
    ("staff",         "Производственный персонал, чел.",                     "in"),
    ("payroll",       "ФОТ, млн ₸",                                          "in"),
    ("avg_salary",    "Средняя зарплата, тыс. ₸",                            "calc"),
    ("power",         "Электроэнергия, тыс. кВт·ч",                          "in"),
    ("power_unit",    "Электроэнергия на 1 изделие, кВт·ч",                  "calc"),
    ("water",         "Водопотребление, м³",                                 "in"),
    ("taxes",         "Налоги и платежи в бюджет, млн ₸",                    "in"),
]

KEYS = [c[0] for c in COLUMNS]
HEADERS = [c[1] for c in COLUMNS]
TITLE = {k: h for k, h, _ in COLUMNS}
KIND = {k: t for k, _, t in COLUMNS}
INPUT_KEYS = [c[0] for c in COLUMNS if c[2] == "in"]
NUMERIC_INPUT_KEYS = [k for k in INPUT_KEYS if k != "period"]
CALC_KEYS = [c[0] for c in COLUMNS if c[2] == "calc"]
# В строке «Итого» эти столбцы усредняются, остальные вводимые — суммируются
AVG_KEYS = {"capacity", "vsc_declared", "ops_done", "staff"}
SHEET = "Обороты"
FIRST_DATA_ROW = 5   # строки 1–3: шапка документа, 4: заголовки столбцов
N_MONTHS = 12


def col_letter(key):
    from openpyxl.utils import get_column_letter
    return get_column_letter(KEYS.index(key) + 1)
