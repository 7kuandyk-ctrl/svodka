"""Структура таблицы «Обороты» (единая для генератора и анализатора)."""

# (ключ, заголовок, тип): тип "in" — вводит предприятие, "calc" — расчётный столбец
COLUMNS = [
    ("period",      "Период (ГГГГ-ММ)",                           "in"),
    ("ore_mined",   "Добыча руды, тыс. т",                        "in"),
    ("ore_proc",    "Переработка руды, тыс. т",                   "in"),
    ("conc_out",    "Выпуск концентрата, тыс. т",                 "in"),
    ("conc_sold",   "Реализация концентрата, тыс. т",             "in"),
    ("revenue",     "Выручка, млн ₸",                             "in"),
    ("cost",        "Себестоимость, млн ₸",                       "in"),
    ("gross",       "Валовая прибыль, млн ₸",                     "calc"),
    ("margin",      "Рентабельность, %",                          "calc"),
    ("water",       "Забор свежей воды, тыс. м³",                 "in"),
    ("recycled",    "Доля оборотной воды, %",                     "in"),
    ("water_spec",  "Удельный расход воды, м³/т руды",            "calc"),
    ("water_cost",  "Затраты на воду, млн ₸",                     "in"),
    ("power",       "Электроэнергия, млн кВт·ч",                  "in"),
    ("purch",       "Закупки ТРУ всего, млн ₸",                   "in"),
    ("purch_kz",    "в т.ч. казахстанского происхождения, млн ₸", "in"),
    ("vsc",         "Внутристрановая ценность (ВСЦ), %",          "calc"),
    ("staff",       "Численность, чел.",                          "in"),
    ("payroll",     "ФОТ, млн ₸",                                 "in"),
    ("avg_salary",  "Средняя зарплата, тыс. ₸",                   "calc"),
    ("taxes",       "Налоги и платежи в бюджет, млн ₸",           "in"),
]

KEYS = [c[0] for c in COLUMNS]
HEADERS = [c[1] for c in COLUMNS]
INPUT_KEYS = [c[0] for c in COLUMNS if c[2] == "in"]
NUMERIC_INPUT_KEYS = [k for k in INPUT_KEYS if k != "period"]
SHEET = "Обороты"
FIRST_DATA_ROW = 5   # строки 1–3: шапка документа, 4: заголовки столбцов
N_MONTHS = 12


def col_letter(key):
    from openpyxl.utils import get_column_letter
    return get_column_letter(KEYS.index(key) + 1)
