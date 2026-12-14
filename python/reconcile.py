"""
Модуль A. Сверка денежных потоков ERP ↔ 1С.

Вход (папка data/):
  erp_payments.csv        — журнал платежей и поступлений ERP
  ledger_1c_bank.csv      — движения по банковским счетам в 1С (1030/1050/1080)
  osv_1c_at_close.csv     — остатки 1С, выгруженные в момент закрытия месяца (их видит отчёт)
  osv_1c_current.csv      — остатки 1С, выгруженные сейчас (после правок задним числом)
  fx_revaluation_1c.csv   — переоценка валютного счёта в 1С (6250 доход / 7430 расход)
  opening_balances.csv    — остатки на начало периода
  budget_code_mapping.csv — справочник статей бюджета ERP -> статьи ДДС

Шаги:
  0. Качество данных: берём только «Оплачена», проверяем статьи бюджета.
  1. Построчное сопоставление ERP ↔ 1С:
       проход 1 — по номеру заявки (поле в 1С заполнено не всегда), сумма ±1;
       проход 2 — счёт + направление + сумма ±1 + дата ±5 дней (ближайшая).
  2. Для каждой пары и каждой строки без пары — вклад в Check по месяцам и причина.
  3. Контрольный блок по месяцам: ΔCheck = сумма объяснённых причин + «требует разбора»;
     необъяснённый остаток должен быть 0. Подгонки нет: каждая сумма — из конкретных строк.
  4. Сверка по дням (аналог «СВОД»): в какие дни ERP и 1С расходятся.
  5. Демо-проверка: нашли ли мы все заложенные в данные расхождения.

Знак: Check = остаток ERP − остаток 1С (в тенге).

Запуск:  python python/reconcile.py
"""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT = ROOT / "data", ROOT / "output"
AMOUNT_TOL = 1.00     # допуск по сумме, ₸ / ед. валюты
DATE_TOL_DAYS = 5     # окно поиска пары по дате
EPS = 0.005

CAT = {
    "transfer": "Перевод между своими счетами в разных месяцах",
    "timing": "Перенос между месяцами (разные даты в ERP и 1С)",
    "fee": "Банковская комиссия отсутствует в ERP",
    "dup": "Дубль платежа в ERP",
    "rate": "Курсовая разница: неверный курс в ERP",
    "round": "Округление",
    "reval": "Переоценка валютного счёта в 1С (6250 − 7430)",
    "stale": "Устаревший остаток 1С (правка задним числом)",
    "shift": "Сдвиг даты внутри месяца",
    "erp_only": "Есть только в ERP — требует разбора",
    "c1_only": "Есть только в 1С — требует разбора",
    "amount": "Расхождение суммы — требует разбора",
}
ACTION = {
    CAT["transfer"]: "Ошибки нет: части перевода в разных месяцах. Проверить зеркало в следующем месяце.",
    CAT["timing"]: "Уточнить дату у бухгалтерии; если дата в 1С неверная — исправить проводку.",
    CAT["fee"]: "Внести комиссию в ERP.",
    CAT["dup"]: "Сторнировать дубль в ERP.",
    CAT["rate"]: "Пересчитать платёж в ERP по курсу на дату платежа.",
    CAT["round"]: "Несущественно; поправить сумму в ERP.",
    CAT["reval"]: "Ошибки нет: ERP не переоценивает валютные счета.",
    CAT["stale"]: "Перевыгрузить ОСВ 1С за месяц и обновить остаток в отчёте.",
    CAT["erp_only"]: "Найти документ: проверить карточку счёта 1С за ±5 дней, запросить бухгалтерию.",
    CAT["c1_only"]: "Найти документ в ERP; если его нет — внести.",
    CAT["amount"]: "Сравнить первичный документ и обе проводки.",
}
NEEDS_REVIEW = {CAT["erp_only"], CAT["c1_only"], CAT["amount"]}


def signed(df: pd.DataFrame, col: str) -> pd.Series:
    return df[col].where(df["direction"] == "IN", -df[col])


def load():
    erp_all = pd.read_csv(DATA / "erp_payments.csv", parse_dates=["payment_date"],
                          dtype={"request_no": str, "budget_code": str}, keep_default_na=False)
    c1 = pd.read_csv(DATA / "ledger_1c_bank.csv", parse_dates=["posting_date"],
                     dtype={"erp_request_ref": str, "gl_account": str, "corr_account": str},
                     keep_default_na=False)
    osv_close = pd.read_csv(DATA / "osv_1c_at_close.csv")
    osv_now = pd.read_csv(DATA / "osv_1c_current.csv")
    reval = pd.read_csv(DATA / "fx_revaluation_1c.csv")
    opening = pd.read_csv(DATA / "opening_balances.csv")
    mapping = pd.read_csv(DATA / "budget_code_mapping.csv")
    return erp_all, c1, osv_close, osv_now, reval, opening, mapping


# ------------------------------------------------------------------ 0. качество данных
def data_quality(erp_all: pd.DataFrame, mapping: pd.DataFrame):
    excluded = erp_all[erp_all["status"] != "Оплачена"]
    erp = erp_all[erp_all["status"] == "Оплачена"].copy()
    known = set(mapping["budget_code"])
    empty = erp[erp["budget_code"].str.strip() == ""]
    unknown = erp[(erp["budget_code"].str.strip() != "") & ~erp["budget_code"].isin(known)]
    dq = pd.concat([
        empty.assign(issue="Пустая статья бюджета"),
        unknown.assign(issue="Статья не найдена в справочнике"),
    ])[["issue", "voucher", "payment_date", "account", "counterparty", "amount_kzt", "budget_code"]]
    return erp, excluded, dq


# ------------------------------------------------------------------ 1. сопоставление
def match(erp: pd.DataFrame, c1: pd.DataFrame) -> pd.DataFrame:
    erp = erp.reset_index(drop=True).copy()
    c1 = c1.reset_index(drop=True).copy()
    erp["e_id"], c1["c_id"] = erp.index, c1.index
    pairs: list[tuple[int, int, str]] = []
    used_e, used_c = set(), set()

    # Проход 1: номер заявки
    k = erp[erp["request_no"] != ""].merge(
        c1[c1["erp_request_ref"] != ""], left_on=["request_no", "account"],
        right_on=["erp_request_ref", "account"], suffixes=("_e", "_c"))
    k = k[(k["amount_cur_e"] - k["amount_cur_c"]).abs() <= AMOUNT_TOL]
    for e, c in zip(k["e_id"], k["c_id"]):
        if e not in used_e and c not in used_c:
            pairs.append((e, c, "по номеру заявки"))
            used_e.add(e)
            used_c.add(c)

    # Проход 2: счёт + направление + сумма ±1 + ближайшая дата в окне
    c_free = c1[~c1["c_id"].isin(used_c)]
    by_key = {key: g for key, g in c_free.groupby(["account", "direction"])}
    for r in erp[~erp["e_id"].isin(used_e)].itertuples():
        g = by_key.get((r.account, r.direction))
        if g is None:
            continue
        g = g[~g["c_id"].isin(used_c)]
        amt = (g["amount_cur"] - r.amount_cur).abs()
        days = (g["posting_date"] - r.payment_date).dt.days.abs()
        cand = g[(amt <= AMOUNT_TOL) & (days <= DATE_TOL_DAYS)]
        if cand.empty:
            continue
        best = cand.assign(_a=amt, _d=days).sort_values(["_a", "_d"]).iloc[0]
        pairs.append((r.e_id, int(best["c_id"]), "счёт + сумма + дата"))
        used_e.add(r.e_id)
        used_c.add(int(best["c_id"]))

    p = pd.DataFrame(pairs, columns=["e_id", "c_id", "match_method"])
    full = (p.merge(erp, on="e_id", how="outer")
              .merge(c1, on="c_id", how="outer", suffixes=("_erp", "_1c")))
    return full


# ------------------------------------------------------------------ 2. причины
def explain(full: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    reg, shifts = [], []

    def add(month, account, cat, effect, r, amount):
        reg.append(dict(
            month=month, account=account, category=cat, effect_on_check_kzt=round(effect, 2),
            erp_voucher=r.get("voucher", ""), erp_date=r.get("payment_date"),
            doc_1c=r.get("doc_1c", ""), date_1c=r.get("posting_date"),
            counterparty=r.get("counterparty_erp") if pd.notna(r.get("counterparty_erp")) else r.get("counterparty_1c"),
            amount=amount, action=ACTION.get(cat, "")))

    matched = full[full["e_id"].notna() & full["c_id"].notna()]
    erp_only = full[full["c_id"].isna()]
    c1_only = full[full["e_id"].isna()]

    for _, r in matched.iterrows():
        r = r.to_dict()
        acc = r["account_erp"]
        e_m, c_m = r["payment_date"].strftime("%Y-%m"), r["posting_date"].strftime("%Y-%m")
        e_sig = r["amount_kzt_erp"] * (1 if r["direction_erp"] == "IN" else -1)
        c_sig = r["amount_kzt_1c"] * (1 if r["direction_1c"] == "IN" else -1)
        if e_m != c_m:
            own = "собственных средств" in str(r["purpose_erp"]) or r["budget_code"] == "B-200"
            cat = CAT["transfer"] if own else CAT["timing"]
            add(e_m, acc, cat, e_sig, r, r["amount_cur_erp"])
            add(c_m, acc, cat, -c_sig, r, r["amount_cur_1c"])
            continue
        diff = e_sig - c_sig
        if abs(diff) > EPS:
            same_cur_amount = abs(r["amount_cur_erp"] - r["amount_cur_1c"]) <= EPS
            if r["currency_erp"] != "KZT" and same_cur_amount:
                cat = CAT["rate"]
            elif abs(diff) <= AMOUNT_TOL:
                cat = CAT["round"]
            else:
                cat = CAT["amount"]
            add(e_m, acc, cat, diff, r, r["amount_cur_erp"])
        if r["payment_date"] != r["posting_date"]:
            shifts.append(dict(month=e_m, account=acc, category=CAT["shift"],
                               erp_voucher=r["voucher"], erp_date=r["payment_date"],
                               doc_1c=r["doc_1c"], date_1c=r["posting_date"],
                               counterparty=r["counterparty_erp"], amount=r["amount_cur_erp"]))

    for _, r in erp_only.iterrows():
        r = r.to_dict()
        e_sig = r["amount_kzt_erp"] * (1 if r["direction_erp"] == "IN" else -1)
        twin = matched[(matched["account_erp"] == r["account_erp"]) &
                       (matched["counterparty_erp"] == r["counterparty_erp"]) &
                       ((matched["amount_cur_erp"] - r["amount_cur_erp"]).abs() <= EPS) &
                       ((matched["payment_date"] - r["payment_date"]).dt.days.abs() <= DATE_TOL_DAYS)]
        cat = CAT["dup"] if len(twin) else CAT["erp_only"]
        add(r["payment_date"].strftime("%Y-%m"), r["account_erp"], cat, e_sig, r, r["amount_cur_erp"])

    for _, r in c1_only.iterrows():
        r = r.to_dict()
        c_sig = r["amount_kzt_1c"] * (1 if r["direction_1c"] == "IN" else -1)
        cat = CAT["fee"] if "комисси" in str(r["purpose_1c"]).lower() else CAT["c1_only"]
        add(r["posting_date"].strftime("%Y-%m"), r["account_1c"], cat, -c_sig, r, r["amount_cur_1c"])

    return pd.DataFrame(reg), pd.DataFrame(shifts)


def balance_effects(osv_close, osv_now, reval):
    rows = []
    for _, r in reval.iterrows():
        eff = -(r["fx_gain_6250"] - r["fx_loss_7430"])  # переоценка увеличивает остаток 1С -> Check падает
        rows.append(dict(month=r["month"], account=r["account"], category=CAT["reval"],
                         effect_on_check_kzt=round(eff, 2), action=ACTION[CAT["reval"]]))
    m = osv_now.merge(osv_close, on=["month", "account"], suffixes=("_now", "_close"))
    m["stale"] = m["closing_kzt_now"] - m["closing_kzt_close"]   # вклад в накопительный Check
    m = m.sort_values(["account", "month"])
    m["d_stale"] = m.groupby("account")["stale"].diff().fillna(m["stale"])
    for _, r in m[m["d_stale"].abs() > EPS].iterrows():
        rows.append(dict(month=r["month"], account=r["account"], category=CAT["stale"],
                         effect_on_check_kzt=round(r["d_stale"], 2), action=ACTION[CAT["stale"]],
                         amount=r["stale"]))
    return pd.DataFrame(rows)


# ------------------------------------------------------------------ 3. контрольный блок
def control_block(erp, opening, osv_close, osv_now, register):
    months = sorted(osv_now["month"].unique())
    e = erp.assign(month=erp["payment_date"].dt.strftime("%Y-%m"), s=signed(erp, "amount_kzt"))
    inflow = e[e["s"] > 0].groupby("month")["s"].sum()
    outflow = e[e["s"] < 0].groupby("month")["s"].sum()
    rep_1c = osv_close.groupby("month")["closing_kzt"].sum()
    now_1c = osv_now.groupby("month")["closing_kzt"].sum()

    cats = [c for c in CAT.values() if c != CAT["shift"]]
    by_cat = register.pivot_table(index="month", columns="category",
                                  values="effect_on_check_kzt", aggfunc="sum")
    rows, bal, prev_check = [], opening["opening_kzt"].sum(), 0.0
    for m in months:
        start = bal
        bal = start + inflow.get(m, 0) + outflow.get(m, 0)
        check = bal - rep_1c[m]
        d_check = check - prev_check
        row = {"Месяц": m, "Остаток ERP на начало": start, "Поступления ERP": inflow.get(m, 0),
               "Выплаты ERP": outflow.get(m, 0), "Остаток ERP на конец": bal,
               "Остаток 1С в отчёте (ОСВ на дату закрытия)": rep_1c[m],
               "Остаток 1С текущий (ОСВ сейчас)": now_1c[m],
               "Check накопительно (ERP − 1С)": check, "ΔCheck за месяц": d_check}
        explained = review = 0.0
        for c in cats:
            v = by_cat.at[m, c] if (m in by_cat.index and c in by_cat.columns and pd.notna(by_cat.at[m, c])) else 0.0
            row[c] = v
            if c in NEEDS_REVIEW:
                review += v
            else:
                explained += v
        row["Итого объяснено"] = explained
        row["Требует разбора"] = review
        row["Необъяснённый остаток"] = d_check - explained - review
        row["Статус"] = "OK" if abs(row["Необъяснённый остаток"]) < 0.01 and abs(review) < 0.01 else "РАЗОБРАТЬ"
        rows.append(row)
        prev_check = check
    cb = pd.DataFrame(rows).round(2)
    # Убираем пустые категории, чтобы блок читался
    keep = [c for c in cb.columns if not (c in cats and (cb[c].abs() < EPS).all())]
    return cb[keep]


def check_by_account(erp, opening, osv_close):
    e = erp.assign(month=erp["payment_date"].dt.strftime("%Y-%m"), s=signed(erp, "amount_kzt"))
    flows = e.pivot_table(index="month", columns="account", values="s", aggfunc="sum", fill_value=0)
    erp_bal = flows.cumsum() + opening.set_index("account")["opening_kzt"]
    c_bal = osv_close.pivot(index="month", columns="account", values="closing_kzt")
    return (erp_bal - c_bal).round(2)


# ------------------------------------------------------------------ 4. по дням
def daily(erp, c1):
    e = erp.assign(date=erp["payment_date"], s=signed(erp, "amount_kzt")).groupby(["account", "date"])["s"].sum()
    c = c1.assign(date=c1["posting_date"], s=signed(c1, "amount_kzt")).groupby(["account", "date"])["s"].sum()
    d = pd.concat([e.rename("erp_net_kzt"), c.rename("c1_net_kzt")], axis=1).fillna(0)
    d["diff_kzt"] = (d["erp_net_kzt"] - d["c1_net_kzt"]).round(2)
    return d[d["diff_kzt"].abs() > EPS].reset_index()


# ------------------------------------------------------------------ 5. демо-проверка
def evaluate(register, shifts, dq):
    truth_path = DATA / "truth" / "anomalies_truth.csv"
    if not truth_path.exists():
        return "Эталон не найден — пропускаю проверку."
    truth = pd.read_csv(truth_path)
    got = register.groupby(["type", "month"])["effect_on_check_kzt"].sum() if "type" in register else \
        register.groupby(["category", "month"])["effect_on_check_kzt"].sum()
    lines, ok_ids, all_ids = [], set(), set(truth["anomaly_id"])
    for aid, g in truth.groupby("anomaly_id", sort=False):
        t = g.iloc[0]["type"]
        if t.startswith("Качество данных"):
            issue = "Пустая статья бюджета" if "пустая" in t else "Статья не найдена в справочнике"
            hit = (dq["issue"] == issue).any()
        elif t == CAT["shift"]:
            hit = ((shifts["month"] == g.iloc[0]["month"]) & (shifts["account"] == g.iloc[0]["account"])).any()
        else:
            hit = all(abs(got.get((t, r["month"]), np.nan) - r["effect_on_check_kzt"]) < 0.01
                      for _, r in g.iterrows())
        lines.append(f"  {'✔' if hit else '✘'} {aid:6s} {t}")
        if hit:
            ok_ids.add(aid)
    head = f"Найдено заложенных расхождений: {len(ok_ids)} из {len(all_ids)}"
    return "\n".join([head] + lines)


def main() -> None:
    OUT.mkdir(exist_ok=True)
    erp_all, c1, osv_close, osv_now, reval, opening, mapping = load()
    erp, excluded, dq = data_quality(erp_all, mapping)

    full = match(erp, c1)
    lines_reg, shifts = explain(full)
    register = pd.concat([lines_reg, balance_effects(osv_close, osv_now, reval)], ignore_index=True)
    register = register.sort_values(["month", "account", "category"]).reset_index(drop=True)

    cb = control_block(erp, opening, osv_close, osv_now, register)
    by_acc = check_by_account(erp, opening, osv_close)
    dly = daily(erp, c1)

    # Самопроверка математики: ERP − 1С(текущий) должно равняться сумме всех построчных причин
    e_end = opening["opening_kzt"].sum() + signed(erp, "amount_kzt").sum()
    identity = e_end - osv_close[osv_close["month"] == osv_close["month"].max()]["closing_kzt"].sum() \
        - register["effect_on_check_kzt"].sum()

    # Открытые расхождения на конец периода — что нужно исправить в системах
    open_items = (register.groupby("category")["effect_on_check_kzt"].sum().round(2)
                  .loc[lambda s: s.abs() > EPS].rename("Остаток на 30.06, ₸").to_frame())
    open_items["Действие"] = open_items.index.map(ACTION)

    fmt = dict(index=False, date_format="%Y-%m-%d")
    register.to_csv(OUT / "discrepancy_register.csv", **fmt)
    shifts.to_csv(OUT / "date_shifts.csv", **fmt)
    cb.to_csv(OUT / "control_block.csv", index=False)
    by_acc.to_csv(OUT / "check_by_account.csv")
    dly.to_csv(OUT / "daily_diff.csv", **fmt)
    dq.to_csv(OUT / "data_quality.csv", **fmt)
    open_items.to_csv(OUT / "open_items.csv")

    n_pairs = full["e_id"].notna() & full["c_id"].notna()
    summary = [
        f"ERP: {len(erp_all)} строк, в сверку взято «Оплачена»: {len(erp)}, исключено по статусу: {len(excluded)}",
        f"1С: {len(c1)} строк. Сопоставлено пар: {n_pairs.sum()} "
        f"({(full['match_method'] == 'по номеру заявки').sum()} по номеру заявки, "
        f"{(full['match_method'] == 'счёт + сумма + дата').sum()} по счёту+сумме+дате)",
        f"Только в ERP: {full['c_id'].isna().sum()}, только в 1С: {full['e_id'].isna().sum()}",
        f"Проблемы качества данных ERP: {len(dq)}",
        f"Самопроверка (ERP − 1С − Σ причин) = {identity:.2f} ₸ -> {'OK' if abs(identity) < 0.01 else 'ОШИБКА'}",
        "",
        "Контрольный блок:",
        cb[["Месяц", "ΔCheck за месяц", "Итого объяснено", "Требует разбора",
            "Необъяснённый остаток", "Статус"]].to_string(index=False),
        "",
        "Открытые расхождения на конец периода:",
        open_items.to_string(),
        "",
        evaluate(register, shifts, dq),
    ]
    text = "\n".join(summary)
    (OUT / "reconciliation_summary.txt").write_text(text, encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
