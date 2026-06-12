# -*- coding: utf-8 -*-
"""
Генератор шаблона консолидации РСБУ из ОСВ.

Делает две вещи:
  1) Создаёт тестовые ОСВ по компаниям группы в data/osv_sample/*.csv
  2) Собирает книгу «Консолидация_РСБУ.xlsx» со всеми листами, справочниками,
     формулами и итоговыми формами, заполненную на сквозном примере.

Та же логика консолидации продублирована на VBA (папка vba/) для работы
прямо в Excel. Здесь логика выполняется на Python, чтобы численно проверить,
что после всех элиминаций консолидированный баланс сходится (Актив = Пассив).

Запуск:  python3 build/generate_template.py
"""

import csv
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OSV_DIR = os.path.join(ROOT, "data", "osv_sample")
XLSX = os.path.join(ROOT, "Консолидация_РСБУ.xlsx")

# Счета взаиморасчётов для автоэлиминации внутригрупповых расчётов (ВГО).
# 58 и 79 сюда НЕ входят: вложения в дочерние общества элиминируются
# отдельно (инвестиции против капитала + гудвилл + неконтролирующая доля).
SETTLEMENT_ACCOUNTS = ["60", "62", "66", "67", "76", "75"]
# Счета капитала для расчёта чистых активов дочек.
EQUITY_ACCOUNTS = ["80", "81", "82", "83", "84", "99"]
# Счёт вложений материнской компании в капитал дочек.
INVESTMENT_ACCOUNT = "58"

# ---------------------------------------------------------------------------
# 1. Справочник строк отчётности (лист «Свод» и формы ссылаются на коды)
#    code, наименование строки, форма (ББ/ОФР), раздел
# ---------------------------------------------------------------------------
LINES = [
    # --- Баланс. Актив ---
    ("1110", "Нематериальные активы",                "ББ", "I. Внеоборотные активы"),
    ("1120", "Деловая репутация (гудвилл)",           "ББ", "I. Внеоборотные активы"),
    ("1150", "Основные средства",                     "ББ", "I. Внеоборотные активы"),
    ("1170", "Финансовые вложения",                   "ББ", "I. Внеоборотные активы"),
    ("1210", "Запасы",                                "ББ", "II. Оборотные активы"),
    ("1220", "НДС по приобретённым ценностям",        "ББ", "II. Оборотные активы"),
    ("1230", "Дебиторская задолженность",             "ББ", "II. Оборотные активы"),
    ("1250", "Денежные средства",                     "ББ", "II. Оборотные активы"),
    # --- Баланс. Пассив ---
    ("1310", "Уставный капитал",                      "ББ", "III. Капитал и резервы"),
    ("1320", "Собственные акции, выкупленные у акционеров", "ББ", "III. Капитал и резервы"),
    ("1350", "Добавочный капитал",                    "ББ", "III. Капитал и резервы"),
    ("1360", "Резервный капитал",                     "ББ", "III. Капитал и резервы"),
    ("1370", "Нераспределённая прибыль",              "ББ", "III. Капитал и резервы"),
    ("1390", "Элиминация капитала дочерних обществ",  "ББ", "III. Капитал и резервы"),
    ("1395", "Неконтролирующая доля",                 "ББ", "III. Капитал и резервы"),
    ("1410", "Заёмные средства (долгосрочные)",       "ББ", "IV. Долгосрочные обязательства"),
    ("1420", "Отложенные налоговые обязательства",    "ББ", "IV. Долгосрочные обязательства"),
    ("1510", "Заёмные средства (краткосрочные)",      "ББ", "V. Краткосрочные обязательства"),
    ("1520", "Кредиторская задолженность",            "ББ", "V. Краткосрочные обязательства"),
    ("1530", "Доходы будущих периодов",               "ББ", "V. Краткосрочные обязательства"),
    # --- ОФР (форма 2) ---
    ("2110", "Выручка",                               "ОФР", "Финансовые результаты"),
    ("2120", "Себестоимость продаж",                  "ОФР", "Финансовые результаты"),
    ("2210", "Коммерческие расходы",                  "ОФР", "Финансовые результаты"),
    ("2220", "Управленческие расходы",                "ОФР", "Финансовые результаты"),
    ("2340", "Прочие доходы",                         "ОФР", "Финансовые результаты"),
    ("2350", "Прочие расходы",                        "ОФР", "Финансовые результаты"),
    ("2400", "Чистая прибыль (убыток)",               "ОФР", "Финансовые результаты"),
    ("2460", "в т.ч. неконтролирующая доля в прибыли", "ОФР", "Финансовые результаты"),
]
LINE_NAME = {c: n for c, n, f, s in LINES}
LINE_FORM = {c: f for c, n, f, s in LINES}
LINE_SECT = {c: s for c, n, f, s in LINES}

# ---------------------------------------------------------------------------
# 2. Маппинг: счёт(префикс) -> код строки, база, знак
#    база: СК=сальдо кон. нетто(Дт-Кт), ДС=сальдо кон. дебет, КС=сальдо кон. кредит,
#          ОД=оборот дебет, ОК=оборот кредит, ОБ=оборот нетто(Дт-Кт)
#    знак: + или -
#    Активно-пассивные счета (60,62,76,68,69,70,71,75) задаются ДВУМЯ правилами:
#    дебетовое сальдо -> дебиторка (1230), кредитовое -> кредиторка (1520).
# ---------------------------------------------------------------------------
MAPPING = [
    # account, code, base, sign
    ("04", "1110", "ДС", "+"), ("05", "1110", "КС", "-"),
    ("01", "1150", "ДС", "+"), ("02", "1150", "КС", "-"),
    ("58", "1170", "ДС", "+"),
    ("10", "1210", "ДС", "+"), ("41", "1210", "ДС", "+"), ("43", "1210", "ДС", "+"),
    ("20", "1210", "ДС", "+"), ("44", "1210", "ДС", "+"),
    ("19", "1220", "ДС", "+"),
    ("60", "1230", "ДС", "+"), ("62", "1230", "ДС", "+"), ("76", "1230", "ДС", "+"),
    ("68", "1230", "ДС", "+"), ("69", "1230", "ДС", "+"), ("71", "1230", "ДС", "+"),
    ("73", "1230", "ДС", "+"), ("75", "1230", "ДС", "+"),
    ("50", "1250", "ДС", "+"), ("51", "1250", "ДС", "+"), ("52", "1250", "ДС", "+"),
    ("55", "1250", "ДС", "+"), ("57", "1250", "ДС", "+"),
    ("80", "1310", "КС", "+"),
    ("81", "1320", "ДС", "-"),
    ("83", "1350", "КС", "+"),
    ("82", "1360", "КС", "+"),
    ("84", "1370", "КС", "+"), ("99", "1370", "КС", "+"),
    ("67", "1410", "КС", "+"),
    ("77", "1420", "КС", "+"),
    ("66", "1510", "КС", "+"),
    ("60", "1520", "КС", "+"), ("62", "1520", "КС", "+"), ("76", "1520", "КС", "+"),
    ("68", "1520", "КС", "+"), ("69", "1520", "КС", "+"), ("70", "1520", "КС", "+"),
    ("71", "1520", "КС", "+"), ("75", "1520", "КС", "+"),
    ("98", "1530", "КС", "+"),
    # ОФР — по оборотам субсчетов
    ("90.01", "2110", "ОК", "+"),
    ("90.02", "2120", "ОД", "-"),
    ("90.07", "2210", "ОД", "-"),
    ("90.08", "2220", "ОД", "-"),
    ("91.01", "2340", "ОК", "+"),
    ("91.02", "2350", "ОД", "-"),
]

# ---------------------------------------------------------------------------
# 3. Параметры группы: компания, ИНН, материнская, доля группы %
# ---------------------------------------------------------------------------
COMPANIES = [
    # name, inn, is_parent, group_share_pct
    ("ООО Альфа",  "7700000001", True,  100),
    ("ООО Бета",   "7700000002", False, 80),
    ("ООО Гамма",  "7700000003", False, 100),
]
PARENT = next(c[0] for c in COMPANIES if c[2])
GROUP_NAMES = {c[0] for c in COMPANIES}
SHARE = {c[0]: c[3] for c in COMPANIES}

# ---------------------------------------------------------------------------
# 4. Тестовые ОСВ. Строки: счёт, наименование, контрагент, СКД, СКК, ОД, ОК.
#    Сальдо на начало для примера = 0. Счёт 84 добавляется автоматически как
#    балансирующая величина, чтобы каждая ОСВ сходилась (Σ СКД = Σ СКК).
# ---------------------------------------------------------------------------
OSV = {
    "ООО Альфа": [
        ("01",    "Основные средства",                "",            600, 0,   0,   0),
        ("02",    "Амортизация ОС",                   "",            0,   100, 0,   0),
        ("10",    "Материалы",                        "",            50,  0,   0,   0),
        ("41",    "Товары",                           "",            120, 0,   0,   0),
        ("51",    "Расчётные счета",                  "",            200, 0,   0,   0),
        ("58.01", "Вложения в ООО Бета",              "ООО Бета",    320, 0,   0,   0),
        ("58.01", "Вложения в ООО Гамма",             "ООО Гамма",   470, 0,   0,   0),
        ("62.01", "Расчёты с покупателем (ООО Бета)", "ООО Бета",    300, 0,   0,   0),
        ("62.01", "Расчёты с покупателем (внешний)",  "ООО Покупатель", 180, 0, 0, 0),
        ("80",    "Уставный капитал",                 "",            0,   500, 0,   0),
        ("66",    "Заём от ООО Гамма",                "ООО Гамма",   0,   150, 0,   0),
        ("60.01", "Расчёты с поставщиком (внешний)",  "ООО Поставщик", 0, 220, 0,   0),
        # обороты для ОФР (сальдо кон. = 0, счёт закрыт)
        ("90.01", "Выручка (внутренняя, ООО Бета)",   "ООО Бета",    0,   0,   0,   300),
        ("90.01", "Выручка (внешняя)",                "",            0,   0,   0,   500),
        ("90.02", "Себестоимость продаж",             "",            0,   0,   600, 0),
        ("90.08", "Управленческие расходы",           "",            0,   0,   100, 0),
    ],
    "ООО Бета": [
        ("01",    "Основные средства",                "",            200, 0,   0,   0),
        ("41",    "Товары",                           "",            350, 0,   0,   0),
        ("51",    "Расчётные счета",                  "",            120, 0,   0,   0),
        ("62.01", "Расчёты с покупателем (внешний)",  "ООО Клиент",  40,  0,   0,   0),
        ("80",    "Уставный капитал",                 "",            0,   300, 0,   0),
        ("60.01", "Расчёты с ООО Альфа",              "ООО Альфа",   0,   300, 0,   0),
        ("60.01", "Расчёты с поставщиком (внешний)",  "ООО Вектор",  0,   60,  0,   0),
        ("90.01", "Выручка (внешняя)",                "",            0,   0,   0,   400),
        ("90.02", "Себестоимость продаж",             "",            0,   0,   330, 0),
    ],
    "ООО Гамма": [
        ("01",    "Основные средства",                "",            250, 0,   0,   0),
        ("10",    "Материалы",                        "",            40,  0,   0,   0),
        ("51",    "Расчётные счета",                  "",            110, 0,   0,   0),
        ("76.09", "Заём, выданный ООО Альфа",         "ООО Альфа",   150, 0,   0,   0),
        ("80",    "Уставный капитал",                 "",            0,   400, 0,   0),
        ("60.01", "Расчёты с поставщиком (внешний)",  "ООО Орион",   0,   90,  0,   0),
        ("90.01", "Выручка (внешняя)",                "",            0,   0,   0,   260),
        ("90.02", "Себестоимость продаж",             "",            0,   0,   200, 0),
    ],
}


def balance_osv(rows):
    """Добавляет строку 84 (нераспределённая прибыль) как балансирующую величину."""
    tot_dt = sum(r[3] for r in rows)
    tot_kt = sum(r[4] for r in rows)
    plug = tot_dt - tot_kt
    out = list(rows)
    if plug >= 0:
        out.append(("84", "Нераспределённая прибыль", "", 0, plug, 0, 0))
    else:
        out.append(("84", "Нераспределённая прибыль", "", -plug, 0, 0, 0))
    return out


# ---------------------------------------------------------------------------
# Логика консолидации (зеркало VBA)
# ---------------------------------------------------------------------------
def acc_matches(acc, rule):
    return acc == rule or acc.startswith(rule + ".")


def base_value(row, base):
    # row: (счёт, наим, контр, СКД, СКК, ОД, ОК)
    skd, skk, od, ok = row[3], row[4], row[5], row[6]
    return {
        "СК": skd - skk, "ДС": skd, "КС": skk,
        "ОД": od, "ОК": ok, "ОБ": od - ok,
    }[base]


def resolve_row(company, row):
    """Раскладывает строку ОСВ по строкам отчётности (правило -> код,значение)."""
    out = []
    for acc, code, base, sign in MAPPING:
        if acc_matches(row[0], acc):
            val = base_value(row, base) * (-1 if sign == "-" else 1)
            if val != 0:
                out.append((company, code, val))
    return out


def is_settlement(acc):
    return any(acc_matches(acc, s) for s in SETTLEMENT_ACCOUNTS)


def is_equity(acc):
    return any(acc_matches(acc, s) for s in EQUITY_ACCOUNTS)


def build():
    os.makedirs(OSV_DIR, exist_ok=True)

    # --- балансируем ОСВ и пишем тестовые файлы ---
    data_rows = []          # (компания, счёт, наим, контр, СКД, СКК, ОД, ОК)
    osv_balanced = {}
    for name, rows in OSV.items():
        rows_b = balance_osv(rows)
        osv_balanced[name] = rows_b
        base = name.replace(" ", "_")
        header = ["Счёт", "Наименование", "Контрагент",
                  "СальдоКонДт", "СальдоКонКт", "ОборотДт", "ОборотКт"]
        # CSV (для просмотра и Power Query)
        with open(os.path.join(OSV_DIR, base + ".csv"), "w", newline="",
                  encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(header)
            for r in rows_b:
                w.writerow([r[0], r[1], r[2], r[3], r[4], r[5], r[6]])
        # XLSX (для макроса VBA)
        wbo = Workbook(); so = wbo.active; so.title = "ОСВ"
        so.append(header)
        for r in rows_b:
            so.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6]])
        wbo.save(os.path.join(OSV_DIR, base + ".xlsx"))
        for r in rows_b:
            data_rows.append((name, r[0], r[1], r[2], r[3], r[4], r[5], r[6]))

    # --- Разметка: раскладка строк ОСВ по кодам отчётности ---
    razmetka = []           # (компания, код, значение)
    for name in OSV:
        for r in osv_balanced[name]:
            razmetka.extend(resolve_row(name, r))

    # --- Элиминации ---
    elim = []   # (№, тип, описание, код, форма, сумма, компания, контрагент)
    n = 0

    # (а) автоэлиминация внутригрупповых взаиморасчётов по контрагенту
    for name in OSV:
        for r in osv_balanced[name]:
            acc, _, contr = r[0], r[1], r[2]
            if is_settlement(acc) and contr in GROUP_NAMES and contr != name:
                for _, code, val in resolve_row(name, r):
                    n += 1
                    elim.append((n, "ВЗР",
                                 f"Внутригр. расчёты {name} ↔ {contr}, сч. {acc}",
                                 code, LINE_FORM[code], -val, name, contr))

    # (б) элиминация инвестиций против капитала дочек + гудвилл + НДоля
    minority = []  # (дочка, доля%, НДоля%, ЧА, НДоля в ЧА, ЧП, НДоля в прибыли)
    for cname, inn, is_parent, share in COMPANIES:
        if is_parent:
            continue
        # чистые активы дочки = Σ(СКК-СКД) по счетам капитала
        net_assets = 0
        for r in osv_balanced[cname]:
            if is_equity(r[0]):
                net_assets += r[4] - r[3]
        # инвестиции материнской в эту дочку (сч. 58, контрагент = дочка)
        invest = 0
        for r in osv_balanced[PARENT]:
            if acc_matches(r[0], INVESTMENT_ACCOUNT) and r[2] == cname:
                invest += r[3]
        nci_pct = 100 - share
        nci_amount = net_assets * nci_pct / 100.0
        goodwill = invest - net_assets * share / 100.0
        # чистая прибыль дочки (для НДоля в прибыли) = сумма строк ОФР
        profit = sum(v for (co, code, v) in razmetka
                     if co == cname and LINE_FORM.get(code) == "ОФР")
        nci_profit = profit * nci_pct / 100.0
        minority.append((cname, share, nci_pct, net_assets, nci_amount, profit, nci_profit))

        n += 1; elim.append((n, "ИНВ", f"Элиминация вложений в {cname}",
                             "1170", "ББ", -invest, PARENT, cname))
        if goodwill != 0:
            n += 1; elim.append((n, "ИНВ", f"Гудвилл по {cname}",
                                 "1120", "ББ", goodwill, PARENT, cname))
        n += 1; elim.append((n, "ИНВ", f"Списание капитала {cname}",
                             "1390", "ББ", -net_assets, cname, ""))
        if nci_amount != 0:
            n += 1; elim.append((n, "НДОЛЯ", f"Неконтролирующая доля в {cname}",
                                 "1395", "ББ", nci_amount, cname, ""))
        if nci_profit != 0:
            n += 1; elim.append((n, "НДОЛЯ", f"НДоля в прибыли {cname}",
                                 "2460", "ОФР", nci_profit, cname, ""))

    # (в) ручные элиминации-примеры: внутренняя реализация и нереализованная прибыль
    n += 1; elim.append((n, "РЕАЛ", "Внутригр. реализация Альфа→Бета (выручка)",
                         "2110", "ОФР", -300, PARENT, "ООО Бета"))
    n += 1; elim.append((n, "РЕАЛ", "Внутригр. реализация Альфа→Бета (себестоимость)",
                         "2120", "ОФР", 250, PARENT, "ООО Бета"))
    n += 1; elim.append((n, "ПРИБ", "Нереализованная прибыль в остатках товара у Беты",
                         "1210", "ББ", -50, "ООО Бета", ""))
    n += 1; elim.append((n, "ПРИБ", "Нереализованная прибыль (корр. финрезультата)",
                         "1370", "ББ", -50, "ООО Бета", ""))

    # --- Свод ---
    svod = []
    company_sum = {}
    elim_sum = {}
    for (_, code, v) in razmetka:
        company_sum[code] = company_sum.get(code, 0) + v
    for e in elim:
        elim_sum[e[3]] = elim_sum.get(e[3], 0) + e[5]
    for code, name, form, sect in LINES:
        e = company_sum.get(code, 0)
        f = elim_sum.get(code, 0)
        svod.append((code, name, form, sect, e, f, e + f))

    # --- проверка: консолидированный баланс сходится ---
    actив = sum(g for (code, nm, fm, se, e, f, g) in svod
                if fm == "ББ" and se.startswith(("I.", "II.")))
    passив = sum(g for (code, nm, fm, se, e, f, g) in svod
                 if fm == "ББ" and se.startswith(("III", "IV", "V")))
    print(f"Актив (конс.):  {actив:>12,.2f}")
    print(f"Пассив (конс.): {passив:>12,.2f}")
    print(f"Разница:        {actив - passив:>12,.2f}")
    assert abs(actив - passив) < 1e-6, "Консолидированный баланс НЕ сходится!"

    # покрытие маппинга
    mapped_acc = {m[0] for m in MAPPING}
    all_acc = {r[1] for r in data_rows}
    unmapped = sorted(a for a in all_acc
                      if not any(acc_matches(a, m) for m in mapped_acc))
    if unmapped:
        print("ВНИМАНИЕ, нет маппинга для счетов:", unmapped)
    else:
        print("Маппинг покрывает все счета тестовых ОСВ.")

    write_workbook(data_rows, razmetka, elim, minority, svod)
    print(f"\nГотово: {XLSX}")
    print(f"Тестовые ОСВ: {OSV_DIR}")


# ---------------------------------------------------------------------------
# Запись книги Excel
# ---------------------------------------------------------------------------
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="305496")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE = Font(bold=True, size=14)
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = "# ##0.00;-# ##0.00"


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEAD
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def auto_width(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_workbook(data_rows, razmetka, elim, minority, svod):
    wb = Workbook()

    # ---- Инструкция ----
    ws = wb.active
    ws.title = "Инструкция"
    ws["A1"] = "Консолидированная отчётность РСБУ на основе ОСВ"
    ws["A1"].font = TITLE
    steps = [
        "",
        "ПОРЯДОК РАБОТЫ:",
        "1. На листе «Параметры» укажите компании группы, доли владения и папку с файлами ОСВ.",
        "2. На листе «Маппинг» проверьте соответствие счетов строкам отчётности (правила можно дополнять).",
        "3. Запустите макрос «Консолидация_СобратьВсё» (Alt+F8) — он выполнит все шаги ниже,",
        "   либо используйте Power Query (запрос «Сбор_ОСВ») для безкодового сбора.",
        "",
        "ЧТО ДЕЛАЕТ МАКРОС:",
        "  • Собирает ОСВ всех компаний из папки на лист «Данные».",
        "  • Раскладывает счета по строкам отчётности на лист «Разметка» (по маппингу).",
        "  • Автоэлиминирует внутригрупповые взаиморасчёты по контрагенту (тип ВЗР).",
        "  • Считает чистые активы дочек, неконтролирующую долю и гудвилл (лист «НеконтрДоля»),",
        "    формирует элиминации инвестиций против капитала (тип ИНВ/НДОЛЯ).",
        "  • Собирает лист «Свод» и итоговые формы «Баланс», «ОФР», «Управленческий».",
        "",
        "РУЧНЫЕ ЭЛИМИНАЦИИ (лист «Элиминации», заполняются вручную):",
        "  • РЕАЛ  — внутригрупповая реализация (выручка/себестоимость).",
        "  • ПРИБ  — нереализованная прибыль в остатках запасов.",
        "  • ПРОЧ  — прочие корректировки.",
        "  Эти суммы из ОСВ автоматически не выводятся и требуют профессионального суждения.",
        "",
        "ЭТА КНИГА УЖЕ ЗАПОЛНЕНА СКВОЗНЫМ ПРИМЕРОМ (3 компании, доля в Бете 80%).",
        "Чтобы пересчитать на своих данных — очистите листы Данные/Разметка/Элиминации(авто) и",
        "запустите макрос заново.",
    ]
    for i, t in enumerate(steps, start=2):
        ws.cell(row=i, column=1, value=t)
        if t.endswith(":"):
            ws.cell(row=i, column=1).font = BOLD
    auto_width(ws, [110])

    # ---- Параметры ----
    ws = wb.create_sheet("Параметры")
    ws["A1"] = "Параметры консолидации"; ws["A1"].font = TITLE
    ws["A3"] = "Папка с файлами ОСВ:"; ws["A3"].font = BOLD
    ws["B3"] = r"C:\Консолидация\ОСВ"
    ws["A4"] = "Отчётная дата:"; ws["A4"].font = BOLD
    ws["B4"] = "31.12.2025"
    hdr = ["Компания", "ИНН", "Материнская", "Доля группы, %", "Файл ОСВ"]
    ws.append([])
    r0 = 6
    for j, h in enumerate(hdr, start=1):
        ws.cell(row=r0, column=j, value=h)
    style_header(ws, r0, len(hdr))
    for i, (name, inn, is_parent, share) in enumerate(COMPANIES, start=r0 + 1):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=inn)
        ws.cell(row=i, column=3, value="Да" if is_parent else "Нет")
        ws.cell(row=i, column=4, value=share)
        ws.cell(row=i, column=5, value=name.replace(" ", "_") + ".xlsx")
    auto_width(ws, [16, 14, 14, 16, 22])
    # именованная ячейка с папкой — используется в Power Query
    from openpyxl.workbook.defined_name import DefinedName
    wb.defined_names["ПапкаОСВ"] = DefinedName("ПапкаОСВ", attr_text="Параметры!$B$3")

    # ---- Маппинг ----
    ws = wb.create_sheet("Маппинг")
    hdr = ["Счёт", "Код строки", "Строка отчётности", "Форма", "База", "Знак"]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for acc, code, base, sign in MAPPING:
        ws.append([acc, code, LINE_NAME[code], LINE_FORM[code], base, sign])
    auto_width(ws, [10, 12, 42, 8, 8, 8])
    ws.freeze_panes = "A2"
    note = ws.cell(row=len(MAPPING) + 3, column=1,
                   value=("База: СК=сальдо кон.(Дт-Кт), ДС=сальдо деб., КС=сальдо кред., "
                          "ОД=оборот деб., ОК=оборот кред., ОБ=оборот(Дт-Кт). "
                          "Активно-пассивные счета задаются двумя строками (ДС→1230, КС→1520)."))
    note.font = Font(italic=True, color="808080")

    # ---- Данные ----
    ws = wb.create_sheet("Данные")
    hdr = ["Компания", "Счёт", "Наименование", "Контрагент",
           "СальдоКонДт", "СальдоКонКт", "ОборотДт", "ОборотКт"]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for row in data_rows:
        ws.append(list(row))
    for r in range(2, len(data_rows) + 2):
        for c in range(5, 9):
            ws.cell(row=r, column=c).number_format = MONEY
    auto_width(ws, [14, 10, 34, 18, 14, 14, 12, 12])
    ws.freeze_panes = "A2"

    # ---- Разметка ----
    ws = wb.create_sheet("Разметка")
    hdr = ["Компания", "Код строки", "Значение"]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for row in razmetka:
        ws.append([row[0], row[1], row[2]])
    for r in range(2, len(razmetka) + 2):
        ws.cell(row=r, column=3).number_format = MONEY
    auto_width(ws, [14, 12, 16])
    ws.freeze_panes = "A2"

    # ---- Элиминации ----
    ws = wb.create_sheet("Элиминации")
    hdr = ["№", "Тип", "Описание", "Код строки", "Форма", "Сумма", "Компания", "Контрагент"]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for row in elim:
        ws.append(list(row))
    for r in range(2, len(elim) + 2):
        ws.cell(row=r, column=6).number_format = MONEY
    auto_width(ws, [6, 8, 48, 12, 8, 14, 14, 16])
    ws.freeze_panes = "A2"

    # ---- НеконтрДоля ----
    ws = wb.create_sheet("НеконтрДоля")
    hdr = ["Дочернее общество", "Доля группы, %", "НДоля, %", "Чистые активы",
           "НДоля в чистых активах", "Чистая прибыль", "НДоля в прибыли"]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for row in minority:
        ws.append(list(row))
    for r in range(2, len(minority) + 2):
        for c in (4, 5, 6, 7):
            ws.cell(row=r, column=c).number_format = MONEY
    auto_width(ws, [20, 16, 12, 16, 20, 16, 16])

    # ---- Свод ---- (формулы тянут из Разметки и Элиминаций)
    ws = wb.create_sheet("Свод")
    hdr = ["Код", "Строка отчётности", "Форма", "Раздел",
           "Сумма по компаниям", "Элиминации", "Итого консолид."]
    ws.append(hdr); style_header(ws, 1, len(hdr))
    for i, (code, name, form, sect, e, f, g) in enumerate(svod, start=2):
        ws.cell(row=i, column=1, value=code)
        ws.cell(row=i, column=2, value=name)
        ws.cell(row=i, column=3, value=form)
        ws.cell(row=i, column=4, value=sect)
        ws.cell(row=i, column=5,
                value=f'=SUMIF(Разметка!$B:$B,$A{i},Разметка!$C:$C)')
        ws.cell(row=i, column=6,
                value=f'=SUMIF(Элиминации!$D:$D,$A{i},Элиминации!$F:$F)')
        ws.cell(row=i, column=7, value=f'=E{i}+F{i}')
        for c in (5, 6, 7):
            ws.cell(row=i, column=c).number_format = MONEY
    auto_width(ws, [8, 42, 8, 32, 18, 14, 16])
    ws.freeze_panes = "A2"
    svod_last = len(svod) + 1

    # ---- Форма: Баланс ----
    write_balance(wb, svod)
    # ---- Форма: ОФР ----
    write_pl(wb, svod)
    # ---- Управленческий ----
    write_mgmt(wb, svod)

    wb.save(XLSX)


def _sumif_svod(code):
    return f'=SUMIF(Свод!$A:$A,"{code}",Свод!$G:$G)'


def write_balance(wb, svod):
    ws = wb.create_sheet("Баланс")
    ws["A1"] = "Консолидированный бухгалтерский баланс (РСБУ)"
    ws["A1"].font = TITLE
    ws.append([]); ws.append(["Код", "Показатель", "На отчётную дату"])
    style_header(ws, 3, 3)
    order = ["I. Внеоборотные активы", "II. Оборотные активы",
             "III. Капитал и резервы", "IV. Долгосрочные обязательства",
             "V. Краткосрочные обязательства"]
    bb = [s for s in svod if s[2] == "ББ"]
    asset_rows, pass_rows = [], []
    for sect in order:
        ws.append([]); rsec = ws.max_row + 1
        ws.cell(row=rsec, column=2, value=sect).font = BOLD
        ws.cell(row=rsec, column=2).fill = SUB_FILL
        ws.cell(row=rsec, column=1).fill = SUB_FILL
        ws.cell(row=rsec, column=3).fill = SUB_FILL
        sec_first = ws.max_row + 1
        for code, name, form, s, e, f, g in bb:
            if s == sect:
                ws.append([code, "    " + name, _sumif_svod(code)])
                ws.cell(row=ws.max_row, column=3).number_format = MONEY
        sec_last = ws.max_row
        # подытог раздела
        ws.append(["", "Итого по разделу", ""])
        tot = ws.max_row
        ws.cell(row=tot, column=2).font = BOLD
        if sec_last >= sec_first:
            ws.cell(row=tot, column=3, value=f"=SUM(C{sec_first}:C{sec_last})")
        else:
            ws.cell(row=tot, column=3, value=0)
        ws.cell(row=tot, column=3).font = BOLD
        ws.cell(row=tot, column=3).number_format = MONEY
        if sect.startswith(("I.", "II.")):
            asset_rows.append(tot)
        else:
            pass_rows.append(tot)
    # БАЛАНС (актив / пассив)
    ws.append([])
    ws.append(["", "БАЛАНС (актив)", "=" + "+".join(f"C{r}" for r in asset_rows)])
    a = ws.max_row
    ws.append(["", "БАЛАНС (пассив)", "=" + "+".join(f"C{r}" for r in pass_rows)])
    p = ws.max_row
    ws.append(["", "Контроль (актив−пассив)", f"=C{a}-C{p}"])
    for rr in (a, p, ws.max_row):
        ws.cell(row=rr, column=2).font = BOLD
        ws.cell(row=rr, column=3).font = BOLD
        ws.cell(row=rr, column=3).number_format = MONEY
    auto_width(ws, [8, 46, 18])


def write_pl(wb, svod):
    ws = wb.create_sheet("ОФР")
    ws["A1"] = "Консолидированный отчёт о финансовых результатах (РСБУ)"
    ws["A1"].font = TITLE
    ws.append([]); ws.append(["Код", "Показатель", "За период"])
    style_header(ws, 3, 3)
    pl = [s for s in svod if s[2] == "ОФР"]
    first = ws.max_row + 1
    for code, name, form, s, e, f, g in pl:
        if code == "2400":
            continue  # чистая прибыль = сумма выше
        ws.append([code, name, _sumif_svod(code)])
        ws.cell(row=ws.max_row, column=3).number_format = MONEY
    last = ws.max_row
    ws.append(["2400", "Чистая прибыль (убыток)", f"=SUM(C{first}:C{last})"])
    for c in (1, 2, 3):
        ws.cell(row=ws.max_row, column=c).font = BOLD
    ws.cell(row=ws.max_row, column=3).number_format = MONEY
    auto_width(ws, [8, 46, 18])


def write_mgmt(wb, svod):
    ws = wb.create_sheet("Управленческий")
    ws["A1"] = "Управленческий консолидированный отчёт"
    ws["A1"].font = TITLE
    ws.append([]); ws.append(["Блок", "Показатель", "Сумма"])
    style_header(ws, 3, 3)
    blocks = [
        ("Активы", ["1150", "1110", "1120", "1170", "1210", "1230", "1250"]),
        ("Капитал", ["1310", "1370", "1390", "1395"]),
        ("Обязательства", ["1410", "1510", "1520"]),
        ("Финрезультат", ["2110", "2120", "2400"]),
    ]
    for block, codes in blocks:
        ws.append([]); rb = ws.max_row + 1
        ws.cell(row=rb, column=1, value=block).font = BOLD
        ws.cell(row=rb, column=1).fill = SUB_FILL
        for code in codes:
            ws.append(["", LINE_NAME.get(code, code), _sumif_svod(code)])
            ws.cell(row=ws.max_row, column=3).number_format = MONEY
    auto_width(ws, [16, 46, 18])


if __name__ == "__main__":
    build()
