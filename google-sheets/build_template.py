"""
Собирает шаблон таблицы для Google Sheets (Cashflow_Reconciliation_Template.xlsx).

Листы-данные заполняются из data/, листы-результаты скрипта — из output/
(их же пересобирает Apps Script из меню «Сверка ДДС»).
Листы «Контрольный_блок», «Check_по_счетам», «Отчёт_ДДС» — только формулы
(SUMIFS / EOMONTH / IF), поэтому пересчитываются сами при изменении данных.

Запуск из корня:  python google-sheets/build_template.py
Загрузка в Google: Диск → Создать → Загрузить файл → открыть как Google Таблицу,
затем Расширения → Apps Script → вставить apps-script/Code.gs и Logic.gs.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT = ROOT / "data", ROOT / "output"
DEST = ROOT / "google-sheets" / "Cashflow_Reconciliation_Template.xlsx"

FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=14, bold=True)
F_NOTE = Font(name=FONT, size=9, italic=True, color="666666")
F_LINK = Font(name=FONT, size=10, color="008000")
FILL_HEAD = PatternFill("solid", fgColor="1F3A5F")
FILL_EXPL = PatternFill("solid", fgColor="E8F1E4")
FILL_REVIEW = PatternFill("solid", fgColor="FBE9D0")
FILL_TOTAL = PatternFill("solid", fgColor="EDEDED")
FILL_SCRIPT = PatternFill("solid", fgColor="FFF7CC")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

NUM = '#,##0.00;[Red]-#,##0.00;"-"'
DATE = "dd.mm.yyyy"
MONTH = "mm.yyyy"

HEADERS = {  # тот же словарь, что в apps-script/Code.gs
    "voucher": "Ваучер", "request_no": "№ заявки", "payment_date": "Дата платежа", "status": "Статус",
    "account": "Счёт", "direction": "Направление", "counterparty": "Контрагент",
    "purpose": "Назначение платежа", "currency": "Валюта", "amount_cur": "Сумма в валюте", "rate": "Курс",
    "amount_kzt": "Сумма, ₸", "budget_code": "Статья бюджета", "doc_1c": "Документ 1С",
    "posting_date": "Дата проводки", "gl_account": "Счёт 1С", "corr_account": "Корр. счёт",
    "erp_request_ref": "№ заявки из ERP", "month": "Месяц", "closing_cur": "Остаток в валюте",
    "closing_kzt": "Остаток, ₸", "exported_on": "Дата выгрузки", "rate_month_end": "Курс на конец месяца",
    "fx_gain_6250": "Доход 6250", "fx_loss_7430": "Расход 7430", "opening_cur": "Остаток на начало в валюте",
    "opening_kzt": "Остаток на начало, ₸", "dds_article": "Статья ДДС", "dds_section": "Раздел ДДС",
    "date": "Дата", "bank": "Банк", "bank_doc_no": "№ документа банка", "debit_in": "Поступление",
    "credit_out": "Списание", "priority": "Приоритет", "rule_id": "Правило", "field": "Поле",
    "pattern": "Шаблон (regex)", "comment": "Комментарий", "category": "Причина",
    "effect_on_check_kzt": "Влияние на Check, ₸", "erp_voucher": "Ваучер ERP", "erp_date": "Дата ERP",
    "date_1c": "Дата 1С", "amount": "Сумма", "action": "Что сделать", "issue": "Проблема",
}
DATE_COLS = {"payment_date", "posting_date", "date", "erp_date", "date_1c", "exported_on"}
MONTH_COLS = {"month"}
NUM_COLS = {"amount_cur", "amount_kzt", "closing_cur", "closing_kzt", "fx_gain_6250", "fx_loss_7430",
            "opening_cur", "opening_kzt", "debit_in", "credit_out", "effect_on_check_kzt", "amount"}

EXPLAINED = [
    "Перевод между своими счетами в разных месяцах",
    "Перенос между месяцами (разные даты в ERP и 1С)",
    "Банковская комиссия отсутствует в ERP",
    "Дубль платежа в ERP",
    "Курсовая разница: неверный курс в ERP",
    "Округление",
    "Переоценка валютного счёта в 1С (6250 − 7430)",
    "Устаревший остаток 1С (правка задним числом)",
]
REVIEW = [
    "Есть только в ERP — требует разбора",
    "Есть только в 1С — требует разбора",
    "Расхождение суммы — требует разбора",
]
ACTIONS = {
    EXPLAINED[0]: "Ошибки нет: части перевода в разных месяцах. Проверить зеркало в следующем месяце.",
    EXPLAINED[1]: "Уточнить дату у бухгалтерии; если дата в 1С неверная — исправить проводку.",
    EXPLAINED[2]: "Внести комиссию в ERP.",
    EXPLAINED[3]: "Сторнировать дубль в ERP.",
    EXPLAINED[4]: "Пересчитать платёж в ERP по курсу на дату платежа.",
    EXPLAINED[5]: "Несущественно; поправить сумму в ERP.",
    EXPLAINED[6]: "Ошибки нет: ERP не переоценивает валютные счета.",
    EXPLAINED[7]: "Перевыгрузить ОСВ 1С за месяц и обновить остаток в отчёте.",
    REVIEW[0]: "Найти документ: проверить карточку счёта 1С за ±5 дней, запросить бухгалтерию.",
    REVIEW[1]: "Найти документ в ERP; если его нет — внести.",
    REVIEW[2]: "Сравнить первичный документ и обе проводки.",
}

wb = Workbook()
wb.remove(wb.active)


def to_value(col, v):
    if pd.isna(v) or v == "":
        return None
    if col in DATE_COLS:
        return dt.date.fromisoformat(str(v)[:10])
    if col in MONTH_COLS:
        return dt.date.fromisoformat(str(v)[:7] + "-01")
    return v


def header_row(ws, row, labels, fills=None):
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font, c.fill, c.border = F_HEAD, (fills or {}).get(i, FILL_HEAD), BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def data_sheet(name, df, cols, note, extra=None, widths=None, script_cols=()):
    """Лист с данными. extra = [(заголовок, шаблон формулы с {r})]."""
    ws = wb.create_sheet(name)
    labels = [HEADERS.get(c, c) for c in cols] + [h for h, _ in (extra or [])]
    header_row(ws, 1, labels)
    for i, rec in enumerate(df[cols].itertuples(index=False), start=2):
        for j, (col, v) in enumerate(zip(cols, rec), start=1):
            cell = ws.cell(row=i, column=j, value=to_value(col, v))
            cell.font = F_BASE
            if col in DATE_COLS:
                cell.number_format = DATE
            elif col in MONTH_COLS:
                cell.number_format = MONTH
            elif col in NUM_COLS:
                cell.number_format = NUM
            if col in script_cols:
                cell.fill = FILL_SCRIPT
        for k, (_, f) in enumerate(extra or [], start=len(cols) + 1):
            cell = ws.cell(row=i, column=k, value=f.format(r=i))
            cell.font, cell.number_format = F_BASE, NUM
    for j in range(1, len(labels) + 1):
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(j, 16)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(labels))}{max(2, len(df) + 1)}"
    ws.sheet_properties.tabColor = "9DB4CF" if not script_cols else "F2C94C"
    ws.cell(row=1, column=len(labels) + 2, value=note).font = F_NOTE
    return ws


def read(path, **kw):
    return pd.read_csv(path, keep_default_na=False, **kw)


# ---------------------------------------------------------------- листы-данные
erp = read(DATA / "erp_payments.csv")
c1 = read(DATA / "ledger_1c_bank.csv", dtype={"gl_account": str, "corr_account": str})
stc = read(OUT / "statement_classified.csv")
rules = read(DATA / "dds_rules.csv")
rules["field"] = rules["field"].map({"purpose": "Назначение платежа", "counterparty": "Контрагент"})

sheets_data = [
    ("ERP_платежи", erp, ["voucher", "request_no", "payment_date", "status", "account", "direction",
                          "counterparty", "purpose", "currency", "amount_cur", "rate", "amount_kzt",
                          "budget_code"],
     "Выгрузка ERP: журнал платежей и поступлений. В сверку идут только строки со статусом «Оплачена».",
     [("Сумма со знаком, ₸", '=IF(F{r}="IN",L{r},-L{r})')], {7: 30, 8: 50}),
    ("1С_банк", c1, ["doc_1c", "posting_date", "gl_account", "account", "direction", "counterparty",
                     "purpose", "corr_account", "currency", "amount_cur", "rate", "amount_kzt",
                     "erp_request_ref"],
     "Движения по счетам 1030/1050/1080 в 1С. «№ заявки из ERP» заполнен не всегда.",
     None, {6: 30, 7: 50}),
    ("ОСВ_закрытие", read(DATA / "osv_1c_at_close.csv"),
     ["month", "gl_account", "account", "currency", "closing_cur", "closing_kzt", "exported_on"],
     "Остатки 1С, выгруженные в момент закрытия месяца. Именно они стоят в отчёте.", None, None),
    ("ОСВ_текущая", read(DATA / "osv_1c_current.csv"),
     ["month", "gl_account", "account", "currency", "closing_cur", "closing_kzt"],
     "Свежая выгрузка ОСВ 1С. Отличие от «ОСВ_закрытие» = правки задним числом.", None, None),
    ("Переоценка_1С", read(DATA / "fx_revaluation_1c.csv"),
     ["month", "gl_account", "account", "currency", "rate_month_end", "fx_gain_6250", "fx_loss_7430"],
     "Переоценка валютного счёта в 1С на конец месяца (6250 — доход, 7430 — расход).", None, None),
    ("Остатки_начало", read(DATA / "opening_balances.csv"),
     ["account", "currency", "opening_cur", "opening_kzt"],
     "Остатки на 01.01.2026 — одинаковые в ERP и 1С (точка, где Check = 0).", None, None),
    ("Справочник_статей", read(DATA / "budget_code_mapping.csv"),
     ["budget_code", "dds_article", "dds_section"],
     "Статья бюджета ERP -> статья ДДС.", None, {2: 40}),
    ("Правила_ДДС", rules, ["priority", "rule_id", "field", "pattern", "direction", "dds_article", "comment"],
     "Правила разноски. Срабатывает первое подходящее по приоритету. Новое правило — новая строка.",
     None, {4: 40, 6: 36, 7: 70}),
]
for name, df, cols, note, extra, widths in sheets_data:
    data_sheet(name, df, cols, note, extra, widths)

data_sheet("Выписка", stc, ["date", "bank", "account", "bank_doc_no", "counterparty", "purpose",
                            "currency", "debit_in", "credit_out", "rate", "amount_kzt", "dds_article",
                            "rule_id"],
           "Банковская выписка. Жёлтые столбцы заполняет скрипт (меню «Сверка ДДС» → 1).",
           [("Сумма со знаком, ₸", '=IF(H{r}>0,K{r},-K{r})')], {5: 30, 6: 50, 12: 36},
           script_cols=("dds_article", "rule_id"))

# ---------------------------------------------------------------- результаты скрипта
reg = read(OUT / "discrepancy_register.csv")
data_sheet("Реестр_расхождений", reg, ["month", "account", "category", "effect_on_check_kzt", "erp_voucher",
                                       "erp_date", "doc_1c", "date_1c", "counterparty", "amount", "action"],
           "Пересобирается скриптом (меню «Сверка ДДС» → 2). Одна строка = одна причина и её вклад в Check.",
           None, {3: 46, 9: 28, 11: 70}, script_cols=("category",))
data_sheet("Сдвиги_дат", read(OUT / "date_shifts.csv"),
           ["month", "account", "category", "erp_voucher", "erp_date", "doc_1c", "date_1c", "counterparty", "amount"],
           "Пары с разной датой внутри одного месяца: на Check за месяц не влияют, видны в сверке по дням.",
           None, {3: 30, 8: 28}, script_cols=("category",))
data_sheet("Качество_данных", read(OUT / "data_quality.csv"),
           ["issue", "voucher", "payment_date", "account", "counterparty", "amount_kzt", "budget_code"],
           "Строки ERP без статьи бюджета или со статьёй, которой нет в справочнике.", None, {1: 34, 5: 28},
           script_cols=("issue",))

# ---------------------------------------------------------------- Контрольный блок
months = [dt.date(2026, m, 1) for m in range(1, 7)]
ws = wb.create_sheet("Контрольный_блок", 0)
ws["A1"] = "Контрольный блок сверки денежных средств ERP ↔ 1С"
ws["A1"].font = F_TITLE
ws["A2"] = ("Check = остаток ERP − остаток 1С в отчёте. Каждый месяц ΔCheck раскладывается на причины из "
            "«Реестр_расхождений». Месяц закрыт («OK»), когда необъяснённый остаток = 0 и ничего не требует разбора. "
            "Подгонки нет: каждая сумма — из конкретных документов.")
ws["A2"].font = F_NOTE
ws["A2"].alignment = Alignment(wrap_text=True)
ws.merge_cells("A2:N2")
ws.row_dimensions[2].height = 30

base = ["Месяц", "Остаток ERP на начало", "Поступления ERP", "Выплаты ERP", "Остаток ERP на конец",
        "Остаток 1С в отчёте (ОСВ на дату закрытия)", "Остаток 1С текущий (ОСВ сейчас)",
        "Check накопительно (ERP − 1С)", "ΔCheck за месяц"]
tail = ["Итого объяснено", "Требует разбора", "Необъяснённый остаток", "Статус"]
labels = base + EXPLAINED + REVIEW + tail
c_expl0 = len(base) + 1
c_rev0 = c_expl0 + len(EXPLAINED)
c_tot = c_rev0 + len(REVIEW)
L = get_column_letter
fills = {i: FILL_HEAD for i in range(1, len(labels) + 1)}
HR = 4
header_row(ws, HR, labels)
for i in range(c_expl0, c_rev0):
    ws.cell(row=HR, column=i).fill = PatternFill("solid", fgColor="3D7A4A")
for i in range(c_rev0, c_tot):
    ws.cell(row=HR, column=i).fill = PatternFill("solid", fgColor="B5651D")
ws.row_dimensions[HR].height = 75

E, O_C, O_N, REG = "'ERP_платежи'", "'ОСВ_закрытие'", "'ОСВ_текущая'", "'Реестр_расхождений'"
first = HR + 1
last = HR + len(months)
for k, m in enumerate(months):
    r = first + k
    ws.cell(row=r, column=1, value=m).number_format = MONTH
    ws.cell(row=r, column=2, value="=SUM('Остатки_начало'!$D$2:$D$50)" if k == 0 else f"=E{r - 1}")
    for col, sign in ((3, '">0"'), (4, '"<0"')):
        ws.cell(row=r, column=col, value=(
            f"=SUMIFS({E}!$N:$N,{E}!$D:$D,\"Оплачена\",{E}!$C:$C,\">=\"&$A{r},"
            f"{E}!$C:$C,\"<=\"&EOMONTH($A{r},0),{E}!$N:$N,{sign})"))
    ws.cell(row=r, column=5, value=f"=B{r}+C{r}+D{r}")
    ws.cell(row=r, column=6, value=f"=SUMIFS({O_C}!$F:$F,{O_C}!$A:$A,$A{r})")
    ws.cell(row=r, column=7, value=f"=SUMIFS({O_N}!$F:$F,{O_N}!$A:$A,$A{r})")
    ws.cell(row=r, column=8, value=f"=E{r}-F{r}")
    ws.cell(row=r, column=9, value=f"=H{r}" if k == 0 else f"=H{r}-H{r - 1}")
    for c in range(c_expl0, c_tot):
        h = f"{L(c)}${HR}"
        ws.cell(row=r, column=c, value=f"=SUMIFS({REG}!$D:$D,{REG}!$A:$A,$A{r},{REG}!$C:$C,{h})")
    ws.cell(row=r, column=c_tot, value=f"=SUM({L(c_expl0)}{r}:{L(c_rev0 - 1)}{r})")
    ws.cell(row=r, column=c_tot + 1, value=f"=SUM({L(c_rev0)}{r}:{L(c_tot - 1)}{r})")
    ws.cell(row=r, column=c_tot + 2, value=f"=ROUND(I{r}-{L(c_tot)}{r}-{L(c_tot + 1)}{r},2)")
    ws.cell(row=r, column=c_tot + 3,
            value=f'=IF(AND(ABS({L(c_tot + 2)}{r})<0.01,ABS({L(c_tot + 1)}{r})<0.01),"OK","РАЗОБРАТЬ")')
    for c in range(1, len(labels) + 1):
        cell = ws.cell(row=r, column=c)
        cell.font, cell.border = F_BASE, BOX
        if 2 <= c < c_tot + 3:
            cell.number_format = NUM
        if c_expl0 <= c < c_rev0:
            cell.fill = FILL_EXPL
        elif c_rev0 <= c < c_tot:
            cell.fill = FILL_REVIEW
    ws.cell(row=r, column=c_tot + 3).alignment = Alignment(horizontal="center")

tr = last + 1
ws.cell(row=tr, column=1, value="Итого за период")
for c in [3, 4, 9] + list(range(c_expl0, c_tot + 3)):
    ws.cell(row=tr, column=c, value=f"=SUM({L(c)}{first}:{L(c)}{last})")
ws.cell(row=tr, column=c_tot + 3,
        value=f'=IF(COUNTIF({L(c_tot + 3)}{first}:{L(c_tot + 3)}{last},"OK")={len(months)},"Все месяцы OK","Есть месяцы к разбору")')
for c in range(1, len(labels) + 1):
    cell = ws.cell(row=tr, column=c)
    cell.font, cell.fill, cell.border, cell.number_format = F_BOLD, FILL_TOTAL, BOX, NUM

st_col = L(c_tot + 3)
ws.conditional_formatting.add(f"{st_col}{first}:{st_col}{last}",
                              CellIsRule(operator="equal", formula=['"OK"'],
                                         fill=PatternFill("solid", fgColor="C6EFCE"),
                                         font=Font(name=FONT, color="006100", bold=True)))
ws.conditional_formatting.add(f"{st_col}{first}:{st_col}{last}",
                              CellIsRule(operator="equal", formula=['"РАЗОБРАТЬ"'],
                                         fill=PatternFill("solid", fgColor="FFC7CE"),
                                         font=Font(name=FONT, color="9C0006", bold=True)))

# Таблица открытых расхождений на конец периода
r0 = tr + 3
ws.cell(row=r0 - 1, column=1, value="Открытые расхождения на конец периода — что исправить в системах").font = F_BOLD
for i, lab in enumerate(["Причина", "", "", "Остаток, ₸", "Что сделать"], start=1):
    c = ws.cell(row=r0, column=i, value=lab or None)
    c.font, c.fill, c.border = F_HEAD, FILL_HEAD, BOX
ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=3)
for k, cat in enumerate(EXPLAINED + REVIEW):
    r = r0 + 1 + k
    ws.cell(row=r, column=1, value=cat).font = F_BASE
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    v = ws.cell(row=r, column=4, value=f"=SUMIFS({REG}!$D:$D,{REG}!$C:$C,A{r})")
    v.number_format, v.font = NUM, F_BASE
    ws.cell(row=r, column=5, value=ACTIONS[cat]).font = F_BASE
    for c in range(1, 6):
        ws.cell(row=r, column=c).border = BOX
ws.conditional_formatting.add(f"A{r0 + 1}:E{r0 + len(EXPLAINED + REVIEW)}",
                              FormulaRule(formula=[f"ABS($D{r0 + 1})<0.005"], font=Font(name=FONT, color="A6A6A6")))

ws.column_dimensions["A"].width = 12
for c in range(2, len(labels) + 1):
    ws.column_dimensions[L(c)].width = 17
ws.column_dimensions["E"].width = 17
ws.freeze_panes = ws.cell(row=first, column=2)
ws.sheet_properties.tabColor = "2E7D32"

# ---------------------------------------------------------------- Check по счетам
wa = wb.create_sheet("Check_по_счетам", 1)
wa["A1"] = "Check по счетам: остаток ERP − остаток 1С в отчёте (накопительно)"
wa["A1"].font = F_TITLE
wa["A2"] = "Показывает, на каком счёте сидит расхождение. С этого начинается разбор, если месяц не закрылся."
wa["A2"].font = F_NOTE
accounts = ["ALPHA-KZT", "BETA-KZT", "ALPHA-USD", "ALPHA-CARD"]
header_row(wa, 4, ["Месяц"] + accounts + ["Итого"])
for k, m in enumerate(months):
    r = 5 + k
    wa.cell(row=r, column=1, value=m).number_format = MONTH
    for j, acc in enumerate(accounts, start=2):
        h = f"{L(j)}$4"
        wa.cell(row=r, column=j, value=(
            f"=SUMIFS('Остатки_начало'!$D:$D,'Остатки_начало'!$A:$A,{h})"
            f"+SUMIFS({E}!$N:$N,{E}!$E:$E,{h},{E}!$D:$D,\"Оплачена\",{E}!$C:$C,\"<=\"&EOMONTH($A{r},0))"
            f"-SUMIFS({O_C}!$F:$F,{O_C}!$C:$C,{h},{O_C}!$A:$A,$A{r})"))
    wa.cell(row=r, column=len(accounts) + 2, value=f"=SUM(B{r}:{L(len(accounts) + 1)}{r})")
    for c in range(1, len(accounts) + 3):
        cell = wa.cell(row=r, column=c)
        cell.font, cell.border = F_BASE, BOX
        if c > 1:
            cell.number_format = NUM
wa.cell(row=12, column=1, value="Сверка с контрольным блоком: Итого по последнему месяцу должно равняться Check накопительно.").font = F_NOTE
chk = wa.cell(row=13, column=1, value=f"=IF(ABS({L(len(accounts) + 2)}10-'Контрольный_блок'!H{last})<0.01,\"Совпадает\",\"НЕ совпадает\")")
chk.font = F_BOLD
for c in range(1, len(accounts) + 3):
    wa.column_dimensions[L(c)].width = 18
wa.sheet_properties.tabColor = "2E7D32"

# ---------------------------------------------------------------- Отчёт ДДС
wd = wb.create_sheet("Отчёт_ДДС", 2)
wd["A1"] = "Отчёт о движении денежных средств по выписке (модуль C), ₸"
wd["A1"].font = F_TITLE
wd["A2"] = "Считается формулами из листа «Выписка» по статьям, которые проставил скрипт. «НЕ РАЗНЕСЕНО» ≠ 0 — есть строки на ручное решение."
wd["A2"].font = F_NOTE
header_row(wd, 4, ["Раздел", "Статья ДДС"] + [None] * len(months) + ["Итого"])
for j, m in enumerate(months, start=3):
    c = wd.cell(row=4, column=j, value=m)
    c.number_format = MONTH
IN_ART = ["Поступления от покупателей (эквайринг)", "Поступления от маркетплейсов",
          "Возвраты от поставщиков", "Внутренние переводы"]
OUT_ART = ["Оплата поставщикам товара", "Аренда", "Коммунальные услуги", "Заработная плата",
           "Налоги и платежи в бюджет", "Реклама и маркетинг", "Логистика", "Банковские комиссии",
           "Отработка возвратов", "Внутренние переводы", "НЕ РАЗНЕСЕНО"]
V = "'Выписка'"
nm = len(months)
tot_col = 3 + nm
row = 5
blocks = {}
for section, arts, sign in (("Поступления", IN_ART, '">0"'), ("Выплаты", OUT_ART, '"<0"')):
    start = row
    for a in arts:
        wd.cell(row=row, column=1, value=section)
        wd.cell(row=row, column=2, value=a)
        for j in range(3, 3 + nm):
            h = f"{L(j)}$4"
            wd.cell(row=row, column=j, value=(
                f"=SUMIFS({V}!$N:$N,{V}!$L:$L,$B{row},{V}!$N:$N,{sign},"
                f"{V}!$A:$A,\">=\"&{h},{V}!$A:$A,\"<=\"&EOMONTH({h},0))"))
        wd.cell(row=row, column=tot_col, value=f"=SUM(C{row}:{L(tot_col - 1)}{row})")
        for c in range(1, tot_col + 1):
            cell = wd.cell(row=row, column=c)
            cell.font, cell.border = F_BASE, BOX
            if c > 2:
                cell.number_format = NUM
        if a == "НЕ РАЗНЕСЕНО":
            for c in range(1, tot_col + 1):
                wd.cell(row=row, column=c).fill = FILL_REVIEW
        row += 1
    wd.cell(row=row, column=2, value=f"Итого {section.lower()}")
    for j in range(3, tot_col + 1):
        wd.cell(row=row, column=j, value=f"=SUM({L(j)}{start}:{L(j)}{row - 1})")
    for c in range(1, tot_col + 1):
        cell = wd.cell(row=row, column=c)
        cell.font, cell.fill, cell.border, cell.number_format = F_BOLD, FILL_TOTAL, BOX, NUM
    blocks[section] = row
    row += 2

net = row
wd.cell(row=net, column=2, value="Чистый денежный поток")
wd.cell(row=net + 1, column=2, value="Движение по выписке (контроль)")
wd.cell(row=net + 2, column=2, value="Разница — должна быть 0")
for j in range(3, tot_col + 1):
    col = L(j)
    wd.cell(row=net, column=j, value=f"={col}{blocks['Поступления']}+{col}{blocks['Выплаты']}")
    if j < tot_col:
        h = f"{col}$4"
        wd.cell(row=net + 1, column=j, value=f"=SUMIFS({V}!$N:$N,{V}!$A:$A,\">=\"&{h},{V}!$A:$A,\"<=\"&EOMONTH({h},0))")
    else:
        wd.cell(row=net + 1, column=j, value=f"=SUM(C{net + 1}:{L(tot_col - 1)}{net + 1})")
    wd.cell(row=net + 2, column=j, value=f"={col}{net}-{col}{net + 1}")
for r in range(net, net + 3):
    for c in range(1, tot_col + 1):
        cell = wd.cell(row=r, column=c)
        cell.font, cell.border, cell.number_format = F_BOLD, BOX, NUM
wd.column_dimensions["A"].width = 13
wd.column_dimensions["B"].width = 40
for j in range(3, tot_col + 1):
    wd.column_dimensions[L(j)].width = 17
wd.freeze_panes = "C5"
wd.sheet_properties.tabColor = "2E7D32"

# ---------------------------------------------------------------- О проекте
wi = wb.create_sheet("О_проекте", 0)
lines = [
    ("Сверка денежных потоков ERP ↔ 1С и разноска выписки по статьям ДДС", F_TITLE),
    ("Демо-проект на вымышленных данных: ТОО «Нордвинд Ритейл», январь–июнь 2026. Все названия и суммы выдуманы.", F_NOTE),
    ("", F_BASE),
    ("Как устроена таблица", F_BOLD),
    ("Зелёные вкладки — отчёты на формулах: Контрольный_блок, Check_по_счетам, Отчёт_ДДС.", F_BASE),
    ("Синие вкладки — исходные данные (выгрузки ERP, 1С, банка, справочники, правила).", F_BASE),
    ("Жёлтые вкладки и жёлтые столбцы — результат скрипта Apps Script (меню «Сверка ДДС»).", F_BASE),
    ("", F_BASE),
    ("Порядок работы за месяц", F_BOLD),
    ("1. Вставить новые выгрузки на синие вкладки (под те же заголовки).", F_BASE),
    ("2. Меню «Сверка ДДС» → «1. Разнести выписку». Проверить строки «НЕ РАЗНЕСЕНО» в Отчёт_ДДС; при необходимости добавить правило.", F_BASE),
    ("3. Меню «Сверка ДДС» → «2. Сверить ERP ↔ 1С». Открыть Контрольный_блок: все месяцы должны быть «OK».", F_BASE),
    ("4. Если «РАЗОБРАТЬ»: Check_по_счетам → на каком счёте; Реестр_расхождений → какие документы; Сдвиги_дат → даты.", F_BASE),
    ("5. Таблица «Открытые расхождения» внизу Контрольного_блока — список исправлений для ERP/1С.", F_BASE),
    ("", F_BASE),
    ("Ключевые правила", F_BOLD),
    ("• Check = остаток ERP − остаток 1С. Сравниваем одно и то же: деньги на банковских счетах, в тенге.", F_BASE),
    ("• В сверку идут только оплаченные заявки ERP; отменённые и ожидающие отсекаются.", F_BASE),
    ("• Пара ищется сначала по номеру заявки, потом по счёту + сумме (±1) + дате (±5 дней).", F_BASE),
    ("• Перед поиском документов — сверить остаток 1С в отчёте со свежей ОСВ: правки задним числом дают «зеркальные» расхождения.", F_BASE),
    ("• В контрольный блок попадает только расхождение, подтверждённое документом. Подгонки под ноль нет.", F_BASE),
]
for i, (t, f) in enumerate(lines, start=1):
    c = wi.cell(row=i, column=1, value=t)
    c.font = f
wi.column_dimensions["A"].width = 140
wi.sheet_properties.tabColor = "1F3A5F"

for s in wb.worksheets:
    s.sheet_view.zoomScale = 90
wb.active = 1
wb.save(DEST)
print(f"Сохранено: {DEST}")
