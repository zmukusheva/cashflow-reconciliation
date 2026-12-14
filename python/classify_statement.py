"""
Модуль C. Разноска банковской выписки по статьям ДДС по таблице правил.

Вход:
  data/bank_statement.csv  — выписка по всем счетам
  data/dds_rules.csv       — правила: приоритет, поле, шаблон (regex), направление, статья
Выход (папка output/):
  statement_classified.csv — выписка + статья ДДС + номер сработавшего правила
  unclassified.csv         — строки, которые не разнеслись (нужно решение аналитика)
  dds_report.csv           — отчёт ДДС: статья × месяц, в тенге
  classification_check.txt — проверка полноты и (для демо) точности против эталона

Правило: первое подходящее по приоритету. Если не подошло ни одно — «НЕ РАЗНЕСЕНО»,
строка уходит в список на ручное решение, а не в «Прочие» — так ничего не теряется молча.

Запуск:  python python/classify_statement.py
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT = ROOT / "data", ROOT / "output"
UNCLASSIFIED = "НЕ РАЗНЕСЕНО"


def load_rules(path: Path) -> list[dict]:
    rules = pd.read_csv(path).sort_values("priority")
    out = []
    for r in rules.to_dict("records"):
        r["regex"] = re.compile(str(r["pattern"]), re.IGNORECASE)
        out.append(r)
    return out


def classify_row(row: pd.Series, rules: list[dict]) -> tuple[str, str]:
    direction = "IN" if row["debit_in"] > 0 else "OUT"
    for r in rules:
        if r["direction"] not in ("ANY", direction):
            continue
        if r["regex"].search(str(row[r["field"]])):
            return r["dds_article"], r["rule_id"]
    return UNCLASSIFIED, ""


def main() -> None:
    OUT.mkdir(exist_ok=True)
    st = pd.read_csv(DATA / "bank_statement.csv", parse_dates=["date"])
    rules = load_rules(DATA / "dds_rules.csv")

    res = st.apply(lambda r: classify_row(r, rules), axis=1, result_type="expand")
    st["dds_article"], st["rule_id"] = res[0], res[1]
    st["direction"] = st["debit_in"].gt(0).map({True: "IN", False: "OUT"})
    st["month"] = st["date"].dt.strftime("%Y-%m")
    st["signed_kzt"] = st["amount_kzt"].where(st["direction"] == "IN", -st["amount_kzt"])

    st.to_csv(OUT / "statement_classified.csv", index=False, date_format="%Y-%m-%d")
    unc = st[st["dds_article"] == UNCLASSIFIED]
    unc.to_csv(OUT / "unclassified.csv", index=False, date_format="%Y-%m-%d")

    report = st.pivot_table(index=["direction", "dds_article"], columns="month",
                            values="signed_kzt", aggfunc="sum", fill_value=0).round(2)
    report["Итого"] = report.sum(axis=1).round(2)
    report.to_csv(OUT / "dds_report.csv")

    # Проверка полноты: всё, что прошло по выписке, попало в отчёт (вкл. «НЕ РАЗНЕСЕНО»)
    lines = []
    total_statement = st.groupby("month")["signed_kzt"].sum().round(2)
    total_report = report.drop(columns="Итого").sum().round(2)
    diff = (total_statement - total_report).abs().max()
    lines.append(f"Строк в выписке: {len(st)}; разнесено правилами: {len(st) - len(unc)}; "
                 f"на ручное решение: {len(unc)}")
    lines.append(f"Полнота: макс. разница «выписка − отчёт ДДС» по месяцам = {diff:.2f} ₸ "
                 f"-> {'OK' if diff < 0.01 else 'ОШИБКА'}")
    used = st["rule_id"].value_counts()
    unused = [r["rule_id"] for r in rules if r["rule_id"] not in used.index]
    lines.append(f"Неиспользованные правила: {unused or 'нет'}")

    # Демо-проверка против эталона (в реальной работе эталона нет)
    truth_path = DATA / "truth" / "statement_truth.csv"
    if truth_path.exists():
        truth = pd.read_csv(truth_path).rename(columns={"dds_article": "true_article"})
        chk = st.merge(truth, on="bank_doc_no")
        done = chk[chk["dds_article"] != UNCLASSIFIED]
        wrong = done[done["dds_article"] != done["true_article"]]
        lines.append(f"Точность на разнесённых строках: {1 - len(wrong) / len(done):.1%} "
                     f"({len(done) - len(wrong)} из {len(done)})")
        if len(wrong):
            lines.append(wrong[["bank_doc_no", "purpose", "dds_article", "true_article"]].to_string())
    lines.append("\nСтроки на ручное решение:")
    lines.append(unc[["date", "account", "counterparty", "purpose", "credit_out"]]
                 .to_string(index=False) if len(unc) else "нет")

    text = "\n".join(lines)
    (OUT / "classification_check.txt").write_text(text, encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
