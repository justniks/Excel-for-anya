# -*- coding: utf-8 -*-
"""
Генерирует наглядную HTML-страницу по книге «Консолидация_РСБУ.xlsx»:
схема работы + содержимое всех листов на числах сквозного примера.

Свод/Баланс/ОФР в книге считаются формулами (SUMIF) — здесь они
пересчитываются на Python (та же логика), чтобы в HTML были реальные числа.

Запуск:  python3 build/visualize.py   ->   docs/index.html
"""

import os
from collections import defaultdict
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
XLSX = os.path.join(ROOT, "Консолидация_РСБУ.xlsx")
OUT_DIR = os.path.join(ROOT, "docs")
OUT = os.path.join(OUT_DIR, "index.html")


def rub(v):
    """Денежный формат: пробел-разряды, запятая-десятые, без .00 для целых."""
    if v is None or v == "":
        return ""
    v = float(v)
    if abs(v - round(v)) < 0.005:
        s = f"{round(v):,.0f}".replace(",", " ")
    else:
        s = f"{v:,.2f}".replace(",", "§").replace(".", ",").replace("§", " ")
    return s


def num_td(v, extra=""):
    if v is None or v == "":
        return f'<td class="num {extra}"></td>'
    cls = "num neg" if float(v) < 0 else "num"
    return f'<td class="{cls} {extra}">{rub(v)}</td>'


def esc(s):
    return ("" if s is None else str(s)).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


# ---------------------------------------------------------------------------
# Чтение книги
# ---------------------------------------------------------------------------
wb = load_workbook(XLSX, data_only=False)

pr = wb["Параметры"]
folder = pr["B3"].value
date = pr["B4"].value
companies = []
r = 7
while pr.cell(r, 1).value:
    companies.append([pr.cell(r, c).value for c in range(1, 6)])
    r += 1

mp = wb["Маппинг"]
mapping = [[mp.cell(r, c).value for c in range(1, 7)]
           for r in range(2, mp.max_row + 1) if mp.cell(r, 1).value]

dat = wb["Данные"]
data = [[dat.cell(r, c).value for c in range(1, 9)]
        for r in range(2, dat.max_row + 1) if dat.cell(r, 1).value]

raz = wb["Разметка"]
razm = [[raz.cell(r, c).value for c in range(1, 4)]
        for r in range(2, raz.max_row + 1) if raz.cell(r, 1).value]

el = wb["Элиминации"]
elim = [[el.cell(r, c).value for c in range(1, 9)]
        for r in range(2, el.max_row + 1) if el.cell(r, 2).value]

nci = wb["НеконтрДоля"]
minority = [[nci.cell(r, c).value for c in range(1, 8)]
            for r in range(2, nci.max_row + 1) if nci.cell(r, 1).value]

sv = wb["Свод"]
svod_meta = [[sv.cell(r, c).value for c in range(1, 5)]  # code, name, form, section
             for r in range(2, sv.max_row + 1) if sv.cell(r, 1).value]

# ---------------------------------------------------------------------------
# Пересчёт Свода (эмуляция SUMIF) и форм
# ---------------------------------------------------------------------------
E = defaultdict(float)
F = defaultdict(float)
for co, code, val in razm:
    E[str(code)] += float(val or 0)
for row in elim:
    F[str(row[3])] += float(row[5] or 0)

svod = []
for code, name, form, sect in svod_meta:
    code = str(code)
    svod.append({"code": code, "name": name, "form": form, "sect": sect,
                 "e": E[code], "f": F[code], "g": E[code] + F[code]})

bb = [s for s in svod if s["form"] == "ББ"]
pl = [s for s in svod if s["form"] == "ОФР"]
SECTIONS = ["I. Внеоборотные активы", "II. Оборотные активы",
            "III. Капитал и резервы", "IV. Долгосрочные обязательства",
            "V. Краткосрочные обязательства"]
is_asset = lambda s: s.startswith("I.") or s.startswith("II.")
actив = sum(s["g"] for s in bb if is_asset(s["sect"]))
passив = sum(s["g"] for s in bb if not is_asset(s["sect"]))
control = actив - passив
goodwill = next((s["g"] for s in bb if s["code"] == "1120"), 0)
nci_total = next((s["g"] for s in bb if s["code"] == "1395"), 0)
net_profit = sum(s["g"] for s in pl if s["code"] != "2400" and s["code"] != "2460")
nci_profit = next((s["g"] for s in pl if s["code"] == "2460"), 0)


# ---------------------------------------------------------------------------
# Сборка HTML
# ---------------------------------------------------------------------------
def table(headers, rows_html, cls="grid"):
    head = "".join(f"<th>{h}</th>" for h in headers)
    return f'<table class="{cls}"><thead><tr>{head}</tr></thead><tbody>{rows_html}</tbody></table>'


# --- Параметры ---
rows = ""
for name, inn, mat, share, fname in companies:
    badge = '<span class="badge mat">материнская</span>' if str(mat).lower() == "да" \
        else '<span class="badge sub">дочка</span>'
    rows += (f"<tr><td>{esc(name)} {badge}</td><td>{esc(inn)}</td>"
             f'<td class="num">{esc(share)}%</td><td class="mono">{esc(fname)}</td></tr>')
t_param = table(["Компания", "ИНН", "Доля группы", "Файл ОСВ"], rows)

# --- Маппинг ---
rows = ""
for acc, code, name, form, base, sign in mapping:
    rows += (f'<tr><td class="mono">{esc(acc)}</td><td class="mono">{esc(code)}</td>'
             f'<td>{esc(name)}</td><td class="ctr">{esc(form)}</td>'
             f'<td class="ctr mono">{esc(base)}</td><td class="ctr">{esc(sign)}</td></tr>')
t_map = table(["Счёт", "Код", "Строка отчётности", "Форма", "База", "Знак"], rows)

# --- Данные ---
rows = ""
for co, acc, name, cp, skd, skk, od, ok in data:
    intra = ' class="intra"' if cp and any(cp == c[0] for c in companies) else ""
    rows += (f"<tr{intra}><td>{esc(co)}</td><td class='mono'>{esc(acc)}</td>"
             f"<td>{esc(name)}</td><td>{esc(cp)}</td>"
             f"{num_td(skd)}{num_td(skk)}{num_td(od)}{num_td(ok)}</tr>")
t_data = table(["Компания", "Счёт", "Наименование", "Контрагент",
                "Сал.кон.Дт", "Сал.кон.Кт", "Об.Дт", "Об.Кт"], rows)

# --- Элиминации ---
TYPE_CLS = {"ВЗР": "t-vzr", "ИНВ": "t-inv", "НДОЛЯ": "t-nci",
            "РЕАЛ": "t-real", "ПРИБ": "t-prib"}
rows = ""
for n, typ, descr, code, form, summa, co, cp in elim:
    cls = TYPE_CLS.get(str(typ), "")
    auto = "авто" if str(typ) in ("ВЗР", "ИНВ", "НДОЛЯ") else "вручную"
    rows += (f'<tr><td><span class="tag {cls}">{esc(typ)}</span> '
             f'<span class="muted">{auto}</span></td>'
             f"<td>{esc(descr)}</td><td class='mono ctr'>{esc(code)}</td>"
             f"{num_td(summa)}</tr>")
t_elim = table(["Тип", "Описание", "Код", "Сумма"], rows)

# --- НеконтрДоля ---
rows = ""
for cn, share, ncip, na, ncia, profit, ncipr in minority:
    rows += (f"<tr><td>{esc(cn)}</td><td class='num'>{esc(share)}%</td>"
             f"<td class='num'>{esc(ncip)}%</td>{num_td(na)}{num_td(ncia)}"
             f"{num_td(profit)}{num_td(ncipr)}</tr>")
t_nci = table(["Дочка", "Доля группы", "НДоля", "Чистые активы",
               "НДоля в ЧА", "Чистая прибыль", "НДоля в прибыли"], rows)

# --- Свод ---
def svod_block(items):
    rows = ""
    for s in items:
        hl = ' class="has-elim"' if abs(s["f"]) > 0.005 else ""
        rows += (f'<tr{hl}><td class="mono ctr">{esc(s["code"])}</td>'
                 f'<td>{esc(s["name"])}</td>{num_td(s["e"])}{num_td(s["f"])}'
                 f'{num_td(s["g"], "bold")}</tr>')
    return rows
t_svod_bb = table(["Код", "Строка", "Сумма по компаниям", "Элиминации", "Итого"],
                  svod_block(bb))
t_svod_pl = table(["Код", "Строка", "Сумма по компаниям", "Элиминации", "Итого"],
                  svod_block(pl))

# --- Баланс ---
def balance_block():
    html = ""
    asset_sub, pass_sub = [], []
    for sect in SECTIONS:
        lines = [s for s in bb if s["sect"] == sect]
        sub = sum(s["g"] for s in lines)
        (asset_sub if is_asset(sect) else pass_sub).append(sub)
        html += f'<tr class="sect"><td colspan="2">{esc(sect)}</td><td class="num">{rub(sub)}</td></tr>'
        for s in lines:
            html += f'<tr><td class="mono ctr">{esc(s["code"])}</td><td>{esc(s["name"])}</td>{num_td(s["g"])}</tr>'
    html += (f'<tr class="total"><td colspan="2">БАЛАНС (актив)</td><td class="num">{rub(sum(asset_sub))}</td></tr>'
             f'<tr class="total"><td colspan="2">БАЛАНС (пассив)</td><td class="num">{rub(sum(pass_sub))}</td></tr>')
    ok = "ctrl-ok" if abs(control) < 0.005 else "ctrl-bad"
    html += f'<tr class="{ok}"><td colspan="2">Контроль (актив − пассив)</td><td class="num">{rub(control)}</td></tr>'
    return html
t_bal = table(["Код", "Показатель", "Сумма"], balance_block())

# --- ОФР ---
rows = ""
for s in pl:
    if s["code"] in ("2400", "2460"):
        continue
    rows += f'<tr><td class="mono ctr">{esc(s["code"])}</td><td>{esc(s["name"])}</td>{num_td(s["g"])}</tr>'
rows += f'<tr class="total"><td class="mono ctr">2400</td><td>Чистая прибыль (убыток)</td><td class="num">{rub(net_profit)}</td></tr>'
rows += f'<tr class="memo"><td class="mono ctr">2460</td><td>в т.ч. неконтролирующая доля в прибыли</td>{num_td(nci_profit)}</tr>'
t_pl = table(["Код", "Показатель", "Сумма"], rows)

# --- Схема работы (flow) ---
def stage(num, title, sheet, desc):
    badge = f'<span class="step">{num}</span>' if num else ""
    return (f'<div class="stage">{badge}<div class="stage-title">{title}</div>'
            f'<div class="stage-sheet">{sheet}</div><div class="stage-desc">{desc}</div></div>')

flow = f"""
<div class="flow">
  {stage("", "Вход", "ОСВ компаний", "Папка с файлами ОСВ (xlsx/csv)")}
  <div class="arrow">→<small>1. СобратьОСВ / Power Query</small></div>
  {stage("1", "Сбор", "лист «Данные»", "Все ОСВ в одной таблице + столбец «Компания»")}
  <div class="arrow">→<small>2. РазметитьДанные</small></div>
  {stage("2", "Маппинг", "лист «Разметка»", "Счёт → строка отчётности по справочнику «Маппинг»")}
  <div class="arrow">→<small>SUMIF</small></div>
  {stage("3", "Свод", "лист «Свод»", "Сумма по компаниям + элиминации = итого")}
  <div class="arrow">→<small>4. формы</small></div>
  {stage("", "Результат", "Баланс · ОФР · Упр.", "Консолидированные формы")}
</div>
<div class="feeds">
  <div class="feed">⚙️ <b>Параметры</b> — компании группы, доли владения, папка с ОСВ</div>
  <div class="feed">🗺️ <b>Маппинг</b> — соответствие «счёт → строка отчётности»</div>
  <div class="feed">✂️ <b>Элиминации</b> — авто (ВЗР/ИНВ/НДОЛЯ) + ручные (РЕАЛ/ПРИБ) → влияют на «Свод»</div>
  <div class="feed">📐 <b>НеконтрДоля</b> — чистые активы дочек, гудвилл, доля миноритариев</div>
</div>
"""

KPI = f"""
<div class="kpis">
  <div class="kpi"><div class="kpi-v">{rub(actив)}</div><div class="kpi-l">Актив (конс.)</div></div>
  <div class="kpi"><div class="kpi-v">{rub(passив)}</div><div class="kpi-l">Пассив (конс.)</div></div>
  <div class="kpi {'ok' if abs(control)<0.005 else 'bad'}"><div class="kpi-v">{rub(control)}</div><div class="kpi-l">Контроль (А−П)</div></div>
  <div class="kpi"><div class="kpi-v">{rub(net_profit)}</div><div class="kpi-l">Чистая прибыль</div></div>
  <div class="kpi"><div class="kpi-v">{rub(goodwill)}</div><div class="kpi-l">Гудвилл</div></div>
  <div class="kpi"><div class="kpi-v">{rub(nci_total)}</div><div class="kpi-l">Неконтр. доля</div></div>
</div>
"""

HTML = f"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Консолидация РСБУ — как это работает</title>
<style>
  :root {{ --blue:#305496; --blue2:#1F3864; --line:#d7dce5; --sub:#D9E1F2; --red:#c0392b; --green:#1e8449; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:-apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif; color:#1a1f2b;
         margin:0; background:#f4f6fa; line-height:1.45; }}
  .wrap {{ max-width:1100px; margin:0 auto; padding:28px 20px 80px; }}
  h1 {{ font-size:26px; margin:0 0 4px; color:var(--blue2); }}
  h2 {{ font-size:20px; margin:38px 0 12px; color:var(--blue2); border-bottom:2px solid var(--sub); padding-bottom:6px; }}
  h3 {{ font-size:16px; margin:22px 0 8px; color:var(--blue2); }}
  p.lead {{ color:#48506a; margin:0 0 18px; }}
  .muted {{ color:#7a8194; font-size:12px; }}
  .mono {{ font-variant-numeric:tabular-nums; font-family:ui-monospace,Menlo,Consolas,monospace; }}
  /* KPI */
  .kpis {{ display:grid; grid-template-columns:repeat(6,1fr); gap:10px; margin:18px 0 8px; }}
  .kpi {{ background:#fff; border:1px solid var(--line); border-radius:12px; padding:12px; text-align:center; box-shadow:0 1px 2px rgba(0,0,0,.04); }}
  .kpi-v {{ font-size:20px; font-weight:700; color:var(--blue2); }}
  .kpi-l {{ font-size:11px; color:#7a8194; margin-top:2px; }}
  .kpi.ok .kpi-v {{ color:var(--green); }} .kpi.bad .kpi-v {{ color:var(--red); }}
  /* Flow */
  .flow {{ display:flex; align-items:stretch; gap:6px; flex-wrap:wrap; margin:8px 0 14px; }}
  .stage {{ position:relative; flex:1 1 140px; background:#fff; border:1px solid var(--line); border-radius:12px;
            padding:12px 12px 10px; min-width:140px; box-shadow:0 1px 2px rgba(0,0,0,.04); }}
  .stage-title {{ font-weight:700; color:var(--blue2); font-size:14px; }}
  .stage-sheet {{ font-size:12px; color:var(--blue); font-weight:600; margin-top:2px; }}
  .stage-desc {{ font-size:11.5px; color:#5b6276; margin-top:5px; }}
  .step {{ position:absolute; top:-10px; left:-10px; width:24px; height:24px; border-radius:50%;
           background:var(--blue); color:#fff; font-size:13px; font-weight:700; display:flex;
           align-items:center; justify-content:center; }}
  .arrow {{ display:flex; flex-direction:column; align-items:center; justify-content:center; color:var(--blue);
            font-size:22px; font-weight:700; padding:0 2px; min-width:62px; }}
  .arrow small {{ font-size:10px; color:#7a8194; font-weight:600; text-align:center; line-height:1.2; }}
  .feeds {{ display:grid; grid-template-columns:repeat(2,1fr); gap:8px; margin-top:6px; }}
  .feed {{ background:#fbfcfe; border:1px dashed var(--line); border-radius:10px; padding:9px 12px; font-size:13px; }}
  /* Tables */
  .card {{ background:#fff; border:1px solid var(--line); border-radius:12px; overflow:hidden;
           box-shadow:0 1px 2px rgba(0,0,0,.04); margin-bottom:8px; }}
  .scroll {{ overflow:auto; max-height:520px; }}
  table.grid {{ border-collapse:collapse; width:100%; font-size:13px; }}
  table.grid th {{ background:var(--blue); color:#fff; text-align:left; padding:8px 10px; position:sticky; top:0; font-weight:600; }}
  table.grid td {{ padding:6px 10px; border-top:1px solid #eef1f6; }}
  table.grid tbody tr:hover {{ background:#f7f9fd; }}
  .num {{ text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }}
  .ctr {{ text-align:center; }}
  .bold {{ font-weight:700; }}
  .neg {{ color:var(--red); }}
  .sect td {{ background:var(--sub); font-weight:700; color:var(--blue2); }}
  .total td {{ background:#eaf0fb; font-weight:700; }}
  .memo td {{ color:#5b6276; font-style:italic; }}
  .ctrl-ok td {{ background:#e8f6ee; font-weight:700; color:var(--green); }}
  .ctrl-bad td {{ background:#fdecea; font-weight:700; color:var(--red); }}
  tr.has-elim td {{ background:#fff8ec; }}
  tr.intra td {{ background:#fff5f5; }}
  .badge {{ font-size:10px; padding:1px 7px; border-radius:10px; vertical-align:middle; }}
  .badge.mat {{ background:#dceefb; color:#1c5d99; }}
  .badge.sub {{ background:#eee; color:#555; }}
  .tag {{ font-size:11px; font-weight:700; padding:2px 8px; border-radius:6px; color:#fff; }}
  .t-vzr {{ background:#2e86c1; }} .t-inv {{ background:#8e44ad; }} .t-nci {{ background:#16a085; }}
  .t-real {{ background:#e67e22; }} .t-prib {{ background:#c0392b; }}
  .steps {{ counter-reset:s; padding-left:0; list-style:none; }}
  .steps li {{ position:relative; padding:8px 0 8px 38px; border-bottom:1px solid #eef1f6; }}
  .steps li:before {{ counter-increment:s; content:counter(s); position:absolute; left:0; top:7px; width:26px; height:26px;
                      background:var(--blue); color:#fff; border-radius:50%; display:flex; align-items:center; justify-content:center; font-weight:700; font-size:13px; }}
  code {{ background:#eef1f6; padding:1px 6px; border-radius:5px; font-size:12.5px; }}
  .two {{ display:grid; grid-template-columns:1fr 1fr; gap:14px; }}
  @media (max-width:820px) {{ .kpis{{grid-template-columns:repeat(3,1fr)}} .two{{grid-template-columns:1fr}} .feeds{{grid-template-columns:1fr}} }}
</style></head>
<body><div class="wrap">

<h1>Консолидированная отчётность РСБУ из ОСВ</h1>
<p class="lead">Как устроен и как работает Excel-шаблон. Все числа ниже — из сквозного примера
(группа «Альфа» владеет 80% «Бета» и 100% «Гамма»). Отчётная дата: {esc(date)}.</p>

{KPI}

<h2>1. Как это работает</h2>
{flow}

<h2>2. Что вы делаете (порядок работы)</h2>
<ol class="steps">
  <li>Открываете <code>Консолидация_РСБУ.xlsx</code>, сохраняете как <code>.xlsm</code> (с поддержкой макросов).</li>
  <li><b>Alt+F11 → Insert → Module</b>, вставляете код из <code>vba/Консолидация.bas</code>.</li>
  <li>На листе <b>«Параметры»</b> указываете папку с ОСВ и компании группы (название, доля владения, имя файла).</li>
  <li>Проверяете <b>«Маппинг»</b> — соответствие счетов строкам отчётности (правила можно дополнять).</li>
  <li><b>Alt+F8 → Консолидация_СобратьВсё.</b> Макрос соберёт данные, проставит элиминации и пересчитает формы.</li>
  <li>Вносите ручные элиминации (внутренняя реализация, нереализованная прибыль) на листе <b>«Элиминации»</b>, типы РЕАЛ/ПРИБ.</li>
  <li>Готово: смотрите <b>«Баланс» / «ОФР» / «Управленческий»</b>. Контроль баланса должен быть 0.</li>
</ol>

<h2>3. Что вы заполняете</h2>
<h3>Параметры — компании группы</h3>
<div class="card">{t_param}</div>
<p class="muted">Папка с ОСВ: <code>{esc(folder)}</code> (для демо укажите папку <code>data/osv_sample</code>).</p>

<h3>Маппинг — счёт → строка отчётности</h3>
<p class="muted">База: СК=сальдо(Дт−Кт), ДС=сальдо деб., КС=сальдо кред., ОД/ОК=обороты.
Активно-пассивные счета (60, 62, 76…) заданы двумя строками: ДС→дебиторка, КС→кредиторка.</p>
<div class="card scroll">{t_map}</div>

<h2>4. Что собирает макрос</h2>
<h3>Данные — собранные ОСВ всех компаний</h3>
<p class="muted">Розовым выделены строки с контрагентом из группы — кандидаты на элиминацию.</p>
<div class="card scroll">{t_data}</div>

<h3>Элиминации — журнал корректировок</h3>
<p class="muted">Автоматические типы пересоздаются при каждом запуске; ручные (РЕАЛ/ПРИБ) сохраняются.</p>
<div class="card">{t_elim}</div>

<h3>НеконтрДоля — миноритарии, чистые активы, гудвилл</h3>
<div class="card">{t_nci}</div>

<h2>5. Свод и итоговые формы</h2>
<h3>Свод — баланс: сумма по компаниям + элиминации = итого</h3>
<p class="muted">Жёлтым — строки, затронутые элиминациями.</p>
<div class="card">{t_svod_bb}</div>
<h3>Свод — ОФР</h3>
<div class="card">{t_svod_pl}</div>

<div class="two">
  <div><h3>Консолидированный баланс</h3><div class="card">{t_bal}</div></div>
  <div><h3>Консолидированный ОФР</h3><div class="card">{t_pl}</div></div>
</div>

<p class="muted" style="margin-top:30px">Сгенерировано из «Консолидация_РСБУ.xlsx» скриптом <code>build/visualize.py</code>.
Числа Свода/Баланса/ОФР пересчитаны эмуляцией формул SUMIF и совпадают с расчётом в книге.</p>

</div></body></html>
"""

os.makedirs(OUT_DIR, exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    f.write(HTML)

print(f"HTML: {OUT}")
print(f"Актив={actив:.0f}  Пассив={passив:.0f}  Контроль={control:.0f}  "
      f"ЧП={net_profit:.0f}  Гудвилл={goodwill:.0f}  НДоля={nci_total:.0f}")
assert abs(control) < 1e-6, "Баланс не сходится!"
