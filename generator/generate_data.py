"""
Генератор синтетических данных для проекта «Сверка денежных потоков ERP ↔ 1С».

Компания, банки, контрагенты, суммы, курсы и номера документов — вымышленные.
Генерация детерминирована (seed), поэтому результат воспроизводим.

Логика:
1. Создаётся «истина» — реальные движения по банковским счетам за янв–июн 2026.
2. Из истины строятся три взгляда на одни и те же деньги:
   - банковская выписка (то, что видит банк)             -> модуль C (разноска)
   - журнал платежей ERP (управленческая система)        -> модуль A (сверка)
   - журнал банка в 1С + ОСВ + переоценка (бухгалтерия)  -> модуль A (сверка)
3. В ERP и 1С специально закладываются расхождения известных типов.
   Их список сохраняется в data/truth/anomalies_truth.csv, чтобы проверить,
   что сверка находит всё и правильно классифицирует.

Запуск:  python generator/generate_data.py
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
TRUTH = DATA / "truth"

START = dt.date(2026, 1, 1)
END = dt.date(2026, 6, 30)

COMPANY = "ТОО «Нордвинд Ритейл» (Nordwind Retail LLP)"

# Банковские счета компании: код, банк, валюта, счёт 1С
ACCOUNTS = {
    "ALPHA-KZT": {"bank": "Alpha Bank", "currency": "KZT", "gl": "1030"},
    "BETA-KZT": {"bank": "Beta Bank", "currency": "KZT", "gl": "1030"},
    "ALPHA-USD": {"bank": "Alpha Bank", "currency": "USD", "gl": "1050"},
    "ALPHA-CARD": {"bank": "Alpha Bank", "currency": "KZT", "gl": "1080"},
}

OPENING = {  # остатки на 01.01.2026 в валюте счёта
    "ALPHA-KZT": 150_000_000.00,
    "BETA-KZT": 40_000_000.00,
    "ALPHA-USD": 200_000.00,
    "ALPHA-CARD": 500_000.00,
}

# Справочник: статья бюджета ERP -> статья ДДС, корр. счёт 1С
BUDGET_CODES = [
    ("B-001", "Поступления от покупателей (эквайринг)", "Операционная", "1250"),
    ("B-002", "Поступления от маркетплейсов", "Операционная", "1210"),
    ("B-003", "Возвраты от поставщиков", "Операционная", "3310"),
    ("B-101", "Оплата поставщикам товара", "Операционная", "3310"),
    ("B-110", "Аренда", "Операционная", "3310"),
    ("B-111", "Коммунальные услуги", "Операционная", "3310"),
    ("B-120", "Заработная плата", "Операционная", "3350"),
    ("B-130", "Налоги и платежи в бюджет", "Операционная", "3110"),
    ("B-140", "Реклама и маркетинг", "Операционная", "3310"),
    ("B-150", "Логистика", "Операционная", "3310"),
    ("B-160", "Банковские комиссии", "Операционная", "7210"),
    ("B-170", "Отработка возвратов", "Операционная", "3510"),
    ("B-180", "Прочие услуги", "Операционная", "3310"),
    ("B-200", "Внутренние переводы", "Внутренние", "1030"),
]
ARTICLE_BY_CODE = {c: a for c, a, _, _ in BUDGET_CODES}
CORR_BY_CODE = {c: g for c, _, _, g in BUDGET_CODES}

rng = np.random.default_rng(SEED)


def money(x: float) -> float:
    return float(round(x, 2))


def days(start: dt.date, end: dt.date):
    d = start
    while d <= end:
        yield d
        d += dt.timedelta(days=1)


def month_end(d: dt.date) -> dt.date:
    nxt = (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    return nxt - dt.timedelta(days=1)


# ---------------------------------------------------------------- курсы USD
RATES: dict[dt.date, float] = {}
r = 505.0
for d in days(START - dt.timedelta(days=1), END):
    r = r + rng.normal(0, 1.3)
    RATES[d] = round(r, 2)


# ---------------------------------------------------------------- «истина»
tx: list[dict] = []


def add(date, account, direction, counterparty, purpose, amount, code):
    """Одно реальное движение денег по счёту. amount — в валюте счёта, > 0."""
    cur = ACCOUNTS[account]["currency"]
    rate = RATES[date] if cur == "USD" else 1.0
    tx.append(
        dict(
            tx_id=f"T{len(tx) + 1:05d}",
            date=date,
            account=account,
            direction=direction,  # IN / OUT
            counterparty=counterparty,
            purpose=purpose,
            currency=cur,
            amount_cur=money(amount),
            rate=rate,
            amount_kzt=money(amount * rate),
            budget_code=code,
            dds_article=ARTICLE_BY_CODE[code],
        )
    )
    return tx[-1]


SUPPLIERS = [
    ("Steppe Toys LLP", "оплата за товар (игрушки) по договору поставки"),
    ("Aurora Books LLP", "оплата за книжную продукцию"),
    ("Kite Electronics LLP", "оплата за электронику и аксессуары"),
    ("Saryarka Stationery LLP", "оплата за канцелярские товары"),
]
USD_SUPPLIERS = [
    ("Bright Harbor Trading Co.", "payment for goods, invoice"),
    ("Lotus Craft Industries Ltd.", "payment for goods under contract"),
]

for d in days(START, END):
    wd = d.weekday()
    # Эквайринг: зачисления каждый день, кроме воскресенья
    if wd != 6:
        add(d, "ALPHA-KZT", "IN", "Alpha Bank (эквайринг)",
            "зачисление по операциям с платёжными картами POS",
            rng.uniform(6.0e6, 11.0e6), "B-001")
    # Маркетплейс: выплаты по вторникам
    if wd == 1:
        add(d, "BETA-KZT", "IN", "Marketly LLP",
            "перечисление денег за реализованный товар по агентскому договору",
            rng.uniform(7e6, 14e6), "B-002")
    if wd < 5:
        # Поставщики товара: 0–2 платежа в рабочий день
        for _ in range(rng.integers(0, 3)):
            name, purp = SUPPLIERS[rng.integers(0, len(SUPPLIERS))]
            acc = "ALPHA-KZT" if rng.random() < 0.7 else "BETA-KZT"
            add(d, acc, "OUT", name, purp + f", счёт № {rng.integers(100, 999)}",
                rng.uniform(1.5e6, 9e6), "B-101")
        # Логистика
        if rng.random() < 0.25:
            add(d, "ALPHA-KZT", "OUT", "Swift Cargo LLP",
                "оплата транспортно-экспедиторских услуг", rng.uniform(2e5, 9e5), "B-150")
        # Возвраты покупателям (отработка возвратов)
        if rng.random() < 0.3:
            add(d, "ALPHA-KZT", "OUT", "Физическое лицо",
                "возврат денег покупателю за возвращённый товар",
                rng.uniform(5e3, 9e4), "B-170")

    # Ежемесячные операции
    if d.day == 5:
        add(d, "ALPHA-KZT", "OUT", "Orion Mall LLP", "арендная плата за торговое помещение",
            8_400_000, "B-110")
        add(d, "BETA-KZT", "OUT", "Nomad Plaza LLP",
            "аренда и коммунальные услуги за торговое помещение", 3_150_000 + rng.uniform(0, 2e5), "B-110")
        add(d, "ALPHA-KZT", "OUT", "CityBoard LLP",
            "аренда рекламной конструкции (билборд)", 450_000, "B-140")
    if d.day == 10:
        add(d, "ALPHA-KZT", "OUT", "City Energy LLP", "оплата за электроэнергию",
            rng.uniform(9e5, 1.4e6), "B-111")
        add(d, "ALPHA-KZT", "OUT", "Aqua Service LLP", "оплата за водоснабжение и водоотведение",
            rng.uniform(1.2e5, 2.2e5), "B-111")
    if d.day == 15:
        add(d, "ALPHA-KZT", "OUT", "Alpha Bank (зарплатный проект)",
            "перечисление заработной платы по реестру", rng.uniform(38e6, 42e6), "B-120")
    if d.day == 24:
        add(d, "ALPHA-KZT", "OUT", "Государственные доходы (бюджет)",
            "уплата налогов и обязательных платежей", rng.uniform(9e6, 14e6), "B-130")
    if d.day == 3:
        # Пополнение бизнес-карты и конвертация KZT -> USD (внутренние переводы)
        add(d, "ALPHA-KZT", "OUT", COMPANY, "перевод собственных средств на карточный счёт",
            250_000, "B-200")
        add(d, "ALPHA-CARD", "IN", COMPANY, "перевод собственных средств на карточный счёт",
            250_000, "B-200")
        usd = 70_000.0
        add(d, "ALPHA-KZT", "OUT", COMPANY, "покупка иностранной валюты (конвертация)",
            usd * RATES[d], "B-200")
        add(d, "ALPHA-USD", "IN", COMPANY, "покупка иностранной валюты (конвертация)",
            usd, "B-200")
    if d.day in (8, 22) and d.weekday() < 5 or d.day in (9, 23) and d.weekday() == 0:
        name, purp = USD_SUPPLIERS[int(d.day > 15)]
        add(d, "ALPHA-USD", "OUT", name, purp, rng.uniform(25_000, 55_000), "B-101")
    # Реклама с бизнес-карты
    if d.day in (12, 26):
        add(d, "ALPHA-CARD", "OUT", "Pixel Ads LLP", "оплата онлайн-рекламы картой",
            rng.uniform(4e4, 1.2e5), "B-140")
    # Комиссия за обслуживание бизнес-карты — 25-го числа
    if d.day == 25:
        add(d, "ALPHA-CARD", "OUT", "Alpha Bank", "комиссия за обслуживание бизнес-карты",
            240, "B-160")

# Возврат денег от поставщика (редкое поступление)
add(dt.date(2026, 3, 18), "ALPHA-KZT", "IN", "Aurora Books LLP",
    "возврат излишне перечисленной оплаты", 1_120_000, "B-003")
# Внутренний перевод между своими счетами в конце марта (для аномалии A1)
transfer_out = add(dt.date(2026, 3, 31), "ALPHA-KZT", "OUT", COMPANY,
                   "перевод собственных средств между счетами", 25_000_000, "B-200")
transfer_in = add(dt.date(2026, 3, 31), "BETA-KZT", "IN", COMPANY,
                  "перевод собственных средств между счетами", 25_000_000, "B-200")
# Два платежа с непонятным назначением — их правила не разнесут (модуль C)
add(dt.date(2026, 2, 19), "ALPHA-KZT", "OUT", "Green Leaf Services LLP",
    "оплата по счёту № 17 от 12.02.2026", 685_000, "B-180")
add(dt.date(2026, 5, 21), "BETA-KZT", "OUT", "Delta Consult LLP",
    "оплата согласно договору", 1_450_000, "B-180")

tx_df = pd.DataFrame(tx).sort_values(["date", "tx_id"]).reset_index(drop=True)

# ---------------------------------------------------------------- выписка банка
statement = tx_df.copy()
statement["bank_doc_no"] = [f"{a[:2]}-{i:06d}" for i, a in enumerate(statement["account"], start=310001)]
statement["bank"] = statement["account"].map(lambda a: ACCOUNTS[a]["bank"])
statement["debit_in"] = np.where(statement["direction"] == "IN", statement["amount_cur"], 0.0)
statement["credit_out"] = np.where(statement["direction"] == "OUT", statement["amount_cur"], 0.0)
bank_statement = statement[
    ["date", "bank", "account", "bank_doc_no", "counterparty", "purpose",
     "currency", "debit_in", "credit_out", "rate", "amount_kzt"]
]
# «Правильная» статья для каждой строки выписки — для проверки модуля C
statement_truth = statement[["bank_doc_no", "dds_article"]]

anomalies: list[dict] = []


def anomaly(aid, atype, month, account, effect_kzt, note):
    anomalies.append(dict(anomaly_id=aid, type=atype, month=month, account=account,
                          effect_on_check_kzt=money(effect_kzt), description=note))


# ---------------------------------------------------------------- журнал 1С
c1 = tx_df.copy()
c1["doc_1c"] = [f"ВП-{n:06d}" for n in range(1, len(c1) + 1)]
c1["gl_account"] = c1["account"].map(lambda a: ACCOUNTS[a]["gl"])
c1["corr_account"] = c1["budget_code"].map(CORR_BY_CODE)
c1["date_1c"] = c1["date"]

# Аномалия A5 (перенос между месяцами): платёж поставщику от 30.01 бухгалтер провёл 02.02
cand = c1[(c1["date"] == dt.date(2026, 1, 30)) & (c1["budget_code"] == "B-101")]
timing_tx = cand.index[0]
c1.loc[timing_tx, "date_1c"] = dt.date(2026, 2, 2)

ledger_1c = c1.rename(columns={"date_1c": "date_1c_posting"})

# ---------------------------------------------------------------- журнал ERP
erp = tx_df.copy()
erp["status"] = "Оплачена"
erp["erp_date"] = erp["date"]
erp["request_no"] = [f"PR-26-{n:05d}" for n in range(1, len(erp) + 1)]
erp.loc[erp["direction"] == "IN", "request_no"] = ""
erp["voucher"] = [f"VCH-{n:06d}" for n in range(500001, 500001 + len(erp))]

# Аномалия A1: перевод между своими счетами — в ERP приход на второй счёт 01.04, а не 31.03
erp.loc[erp["tx_id"] == transfer_in["tx_id"], "erp_date"] = dt.date(2026, 4, 1)
anomaly("A1", "Перевод между своими счетами в разных месяцах", "2026-03", "BETA-KZT",
        -25_000_000, "ERP: списание 31.03, зачисление 01.04; 1С и банк: обе части 31.03. "
                     "В марте Check −25 млн, в апреле +25 млн (зеркало).")
anomaly("A1", "Перевод между своими счетами в разных месяцах", "2026-04", "BETA-KZT",
        25_000_000, "Зеркальная часть аномалии A1.")

# Аномалия A2: комиссия по бизнес-карте 25-го не внесена в ERP (февраль, май)
for m in (2, 5):
    idx = erp[(erp["budget_code"] == "B-160") & (erp["date"] == dt.date(2026, m, 25))].index
    erp = erp.drop(idx)
    anomaly(f"A2-{m:02d}", "Банковская комиссия отсутствует в ERP", f"2026-{m:02d}", "ALPHA-CARD",
            240, f"Комиссия 240 ₸ от 25.{m:02d} есть в банке и 1С, в ERP не внесена.")
# Аномалия A3: в апреле комиссия внесена в ERP 28-м числом (внутри месяца — на Check не влияет)
idx = erp[(erp["budget_code"] == "B-160") & (erp["date"] == dt.date(2026, 4, 25))].index
erp.loc[idx, "erp_date"] = dt.date(2026, 4, 28)
anomaly("A3", "Сдвиг даты внутри месяца", "2026-04", "ALPHA-CARD", 0,
        "Комиссия 25.04 в ERP проведена 28.04. За месяц гасится, видно только в сверке по дням.")

# Аномалия A5: вторая часть — описание (сам сдвиг сделан в 1С выше)
t = tx_df.loc[timing_tx]
anomaly("A5", "Перенос между месяцами (разные даты в ERP и 1С)", "2026-01", t["account"],
        -t["amount_kzt"], f"Платёж {t['counterparty']} 30.01 в 1С проведён 02.02. "
                         f"Январь: Check −{t['amount_kzt']:,.2f}; февраль: зеркально.")
anomaly("A5", "Перенос между месяцами (разные даты в ERP и 1С)", "2026-02", t["account"],
        t["amount_kzt"], "Зеркальная часть аномалии A5.")

# Аномалия A6: дубль платежа поставщику в ERP (апрель)
dup_src = erp[(erp["budget_code"] == "B-101") & (erp["erp_date"].map(lambda x: x.month) == 4)
              & (erp["account"] == "ALPHA-KZT")].iloc[3]
dup = dup_src.copy()
dup["voucher"] = "VCH-599001"
dup["request_no"] = "PR-26-09001"
dup["tx_id"] = dup_src["tx_id"] + "-DUP"
erp = pd.concat([erp, dup.to_frame().T], ignore_index=True)
anomaly("A6", "Дубль платежа в ERP", "2026-04", "ALPHA-KZT", -dup["amount_kzt"],
        f"Платёж {dup['counterparty']} от {dup['erp_date']:%d.%m} внесён в ERP дважды. "
        "Ошибка учёта — нужна сторнирующая запись в ERP.")

# Аномалия A7: курс в ERP — платёж в USD в июне учтён по курсу предыдущего дня
usd_jun = erp[(erp["account"] == "ALPHA-USD") & (erp["direction"] == "OUT")
              & (erp["erp_date"].map(lambda x: x.month) == 6)].index[0]
row = erp.loc[usd_jun]
wrong_rate = RATES[row["date"] - dt.timedelta(days=1)]
new_kzt = money(row["amount_cur"] * wrong_rate)
anomaly("A7", "Курсовая разница: неверный курс в ERP", "2026-06", "ALPHA-USD",
        -(new_kzt - row["amount_kzt"]),
        f"Платёж {row['amount_cur']:,.2f} USD от {row['date']:%d.%m} в ERP пересчитан по курсу "
        f"{wrong_rate} вместо {row['rate']}.")
erp.loc[usd_jun, "rate"] = wrong_rate
erp.loc[usd_jun, "amount_kzt"] = new_kzt

# Аномалия A8: округление — сумма в ERP отличается на 0,40 ₸
rnd = erp[(erp["budget_code"] == "B-150") & (erp["erp_date"].map(lambda x: x.month) == 5)].index[0]
erp.loc[rnd, "amount_cur"] = money(erp.loc[rnd, "amount_cur"] + 0.40)
erp.loc[rnd, "amount_kzt"] = erp.loc[rnd, "amount_cur"]
anomaly("A8", "Округление", "2026-05", "ALPHA-KZT", -0.40,
        "Сумма платежа в ERP больше на 0,40 ₸ (ручной ввод с округлением).")

# Качество данных ERP: пустая статья и статья, которой нет в справочнике
q1 = erp[(erp["budget_code"] == "B-150")].index[2]
erp.loc[q1, "budget_code"] = ""
q2 = erp[(erp["budget_code"] == "B-180")].index[0]
erp.loc[q2, "budget_code"] = "B-999"
anomaly("Q1", "Качество данных: пустая статья бюджета", str(erp.loc[q1, "erp_date"])[:7],
        erp.loc[q1, "account"], 0, "Строка ERP без статьи бюджета — не попадёт в отчёт ДДС по статьям.")
anomaly("Q2", "Качество данных: статья не найдена в справочнике", str(erp.loc[q2, "erp_date"])[:7],
        erp.loc[q2, "account"], 0, "Код B-999 отсутствует в справочнике статей.")

# Отменённые и неоплаченные заявки — должны отфильтровываться, это не аномалии
extra = []
for i, (d, st) in enumerate([(dt.date(2026, 2, 11), "Отменена"), (dt.date(2026, 4, 7), "Отменена"),
                             (dt.date(2026, 6, 29), "Ожидает оплаты"), (dt.date(2026, 6, 30), "Ожидает оплаты")]):
    name, purp = SUPPLIERS[i % len(SUPPLIERS)]
    extra.append(dict(tx_id=f"X{i}", date=d, erp_date=d, account="ALPHA-KZT", direction="OUT",
                      counterparty=name, purpose=purp, currency="KZT",
                      amount_cur=money(rng.uniform(1e6, 5e6)), rate=1.0, budget_code="B-101",
                      dds_article="", status=st, request_no=f"PR-26-0{9100 + i}",
                      voucher=f"VCH-59{9100 + i}"))
extra_df = pd.DataFrame(extra)
extra_df["amount_kzt"] = extra_df["amount_cur"]
erp = pd.concat([erp, extra_df], ignore_index=True)

# В 1С поле «№ заявки из ERP» заполнено не всегда (~70% платежей), у поступлений — пусто
req_by_tx = erp.drop_duplicates("tx_id").set_index("tx_id")["request_no"]
ledger_1c["erp_request_ref"] = ledger_1c["tx_id"].map(req_by_tx).fillna("")
mask_blank = rng.random(len(ledger_1c)) < 0.30
ledger_1c.loc[mask_blank, "erp_request_ref"] = ""

# ---------------------------------------------------------------- переоценка и ОСВ 1С
months = pd.period_range("2026-01", "2026-06", freq="M")
reval_rows, osv_rows = [], []
bal_cur = dict(OPENING)
bal_kzt = {a: (OPENING[a] * RATES[START - dt.timedelta(days=1)] if ACCOUNTS[a]["currency"] == "USD"
               else OPENING[a]) for a in ACCOUNTS}
bal_kzt = {a: money(v) for a, v in bal_kzt.items()}
opening_kzt = dict(bal_kzt)
ledger_1c["month_1c"] = ledger_1c["date_1c_posting"].map(lambda x: f"{x:%Y-%m}")
for p in months:
    m = str(p)
    rows = ledger_1c[ledger_1c["month_1c"] == m]
    for a in ACCOUNTS:
        ra = rows[rows["account"] == a]
        sign = np.where(ra["direction"] == "IN", 1, -1)
        bal_cur[a] = money(bal_cur[a] + float((ra["amount_cur"] * sign).sum()))
        bal_kzt[a] = money(bal_kzt[a] + float((ra["amount_kzt"] * sign).sum()))
        gain = loss = 0.0
        if ACCOUNTS[a]["currency"] == "USD":
            me = month_end(p.to_timestamp().date())
            target = money(bal_cur[a] * RATES[me])
            diff = money(target - bal_kzt[a])
            gain, loss = (diff, 0.0) if diff > 0 else (0.0, -diff)
            bal_kzt[a] = target
            reval_rows.append(dict(month=m, gl_account="1050", account=a, currency="USD",
                                   rate_month_end=RATES[me], fx_gain_6250=gain, fx_loss_7430=loss))
        osv_rows.append(dict(month=m, gl_account=ACCOUNTS[a]["gl"], account=a,
                             currency=ACCOUNTS[a]["currency"], closing_cur=bal_cur[a],
                             closing_kzt=bal_kzt[a]))
osv_current = pd.DataFrame(osv_rows)
fx_reval = pd.DataFrame(reval_rows)

# Аномалия A4: устаревший остаток 1С. В ОСВ, выгруженной при закрытии февраля, был ошибочный
# дубль оплаты за электроэнергию (84 300 ₸), который бухгалтерия удалила 10.03 задним числом.
osv_at_close = osv_current.copy()
osv_at_close["exported_on"] = osv_at_close["month"].map(
    lambda m: f"{(pd.Period(m) + 1).to_timestamp().date() + dt.timedelta(days=4)}")
mask = (osv_at_close["month"] == "2026-02") & (osv_at_close["account"] == "ALPHA-KZT")
osv_at_close.loc[mask, "closing_cur"] -= 84_300
osv_at_close.loc[mask, "closing_kzt"] -= 84_300
anomaly("A4", "Устаревший остаток 1С (правка задним числом)", "2026-02", "ALPHA-KZT", 84_300,
        "ОСВ на дату закрытия февраля содержала дубль 84 300 ₸, позже удалённый в 1С. "
        "Февраль: Check +84 300; март: зеркально −84 300.")
anomaly("A4", "Устаревший остаток 1С (правка задним числом)", "2026-03", "ALPHA-KZT", -84_300,
        "Зеркальная часть аномалии A4.")

# ---------------------------------------------------------------- сохранение
DATA.mkdir(exist_ok=True)
TRUTH.mkdir(exist_ok=True)


def save(df: pd.DataFrame, name: str, folder: Path = DATA):
    out = df.copy()
    for c in out.columns:
        if out[c].dtype == object and len(out) and isinstance(out[c].iloc[0], dt.date):
            out[c] = out[c].map(lambda x: x.isoformat())
    out.to_csv(folder / name, index=False, encoding="utf-8")
    print(f"{name:32s} {len(out):5d} строк")


erp_out = erp.rename(columns={"erp_date": "payment_date"})[
    ["voucher", "request_no", "payment_date", "status", "account", "direction", "counterparty",
     "purpose", "currency", "amount_cur", "rate", "amount_kzt", "budget_code"]
].sort_values(["payment_date", "voucher"])
save(erp_out, "erp_payments.csv")

save(pd.DataFrame([dict(budget_code=c, dds_article=a, dds_section=s) for c, a, s, _ in BUDGET_CODES]),
     "budget_code_mapping.csv")

save(ledger_1c.rename(columns={"date_1c_posting": "posting_date"})[
    ["doc_1c", "posting_date", "gl_account", "account", "direction", "counterparty", "purpose",
     "corr_account", "currency", "amount_cur", "rate", "amount_kzt", "erp_request_ref"]
], "ledger_1c_bank.csv")
save(osv_current, "osv_1c_current.csv")
save(osv_at_close, "osv_1c_at_close.csv")
save(fx_reval, "fx_revaluation_1c.csv")
save(pd.DataFrame([dict(account=a, currency=ACCOUNTS[a]["currency"], opening_cur=OPENING[a],
                        opening_kzt=opening_kzt[a]) for a in ACCOUNTS]), "opening_balances.csv")
save(bank_statement, "bank_statement.csv")

save(statement_truth, "statement_truth.csv", TRUTH)
save(pd.DataFrame(anomalies), "anomalies_truth.csv", TRUTH)
