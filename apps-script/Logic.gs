/**
 * Logic.gs — чистая логика сверки и разноски, без обращений к таблице.
 * Та же логика, что в python/reconcile.py и python/classify_statement.py.
 * Отделена от Code.gs, чтобы её можно было протестировать вне Google Sheets
 * (см. apps-script/test_logic.js — прогон на Node.js и сравнение с Python).
 *
 * Все даты внутри — строки 'yyyy-MM-dd' (перевод из Date делает Code.gs
 * в часовом поясе таблицы, чтобы не съехать на день).
 */

var AMOUNT_TOL = 1.0;     // допуск по сумме
var DATE_TOL_DAYS = 5;    // окно поиска пары по дате
var EPS = 0.005;
var UNCLASSIFIED = 'НЕ РАЗНЕСЕНО';

var CAT = {
  transfer: 'Перевод между своими счетами в разных месяцах',
  timing: 'Перенос между месяцами (разные даты в ERP и 1С)',
  fee: 'Банковская комиссия отсутствует в ERP',
  dup: 'Дубль платежа в ERP',
  rate: 'Курсовая разница: неверный курс в ERP',
  round: 'Округление',
  reval: 'Переоценка валютного счёта в 1С (6250 − 7430)',
  stale: 'Устаревший остаток 1С (правка задним числом)',
  shift: 'Сдвиг даты внутри месяца',
  erpOnly: 'Есть только в ERP — требует разбора',
  c1Only: 'Есть только в 1С — требует разбора',
  amount: 'Расхождение суммы — требует разбора'
};

var ACTION = {};
ACTION[CAT.transfer] = 'Ошибки нет: части перевода в разных месяцах. Проверить зеркало в следующем месяце.';
ACTION[CAT.timing] = 'Уточнить дату у бухгалтерии; если дата в 1С неверная — исправить проводку.';
ACTION[CAT.fee] = 'Внести комиссию в ERP.';
ACTION[CAT.dup] = 'Сторнировать дубль в ERP.';
ACTION[CAT.rate] = 'Пересчитать платёж в ERP по курсу на дату платежа.';
ACTION[CAT.round] = 'Несущественно; поправить сумму в ERP.';
ACTION[CAT.reval] = 'Ошибки нет: ERP не переоценивает валютные счета.';
ACTION[CAT.stale] = 'Перевыгрузить ОСВ 1С за месяц и обновить остаток в отчёте.';
ACTION[CAT.erpOnly] = 'Найти документ: проверить карточку счёта 1С за ±5 дней, запросить бухгалтерию.';
ACTION[CAT.c1Only] = 'Найти документ в ERP; если его нет — внести.';
ACTION[CAT.amount] = 'Сравнить первичный документ и обе проводки.';

function r2(x) { return Math.round(x * 100) / 100; }
function ym(iso) { return String(iso).slice(0, 7); }
function dayNum(iso) { return Math.round(Date.parse(iso + 'T00:00:00Z') / 86400000); }
function sgn(direction) { return direction === 'IN' ? 1 : -1; }

/* ------------------------------------------------------------------ Модуль C */

/**
 * Разноска выписки по правилам.
 * @param {Object[]} statement строки выписки: {counterparty, purpose, debit_in, credit_out}
 * @param {Object[]} rules {priority, rule_id, field, pattern, direction, dds_article}
 * @return {Object[]} [{dds_article, rule_id}] в том же порядке
 */
function classifyStatement(statement, rules) {
  var sorted = rules.slice().sort(function (a, b) { return Number(a.priority) - Number(b.priority); })
    .map(function (r) {
      return { rule_id: r.rule_id, field: r.field, direction: r.direction,
               article: r.dds_article, re: new RegExp(r.pattern, 'i') };
    });
  return statement.map(function (row) {
    var dir = Number(row.debit_in) > 0 ? 'IN' : 'OUT';
    for (var i = 0; i < sorted.length; i++) {
      var r = sorted[i];
      if (r.direction !== 'ANY' && r.direction !== dir) continue;
      if (r.re.test(String(row[r.field]))) return { dds_article: r.article, rule_id: r.rule_id };
    }
    return { dds_article: UNCLASSIFIED, rule_id: '' };
  });
}

/* ------------------------------------------------------------------ Модуль A */

/** Шаг 0. Качество данных ERP: только «Оплачена», проверка статей бюджета. */
function dataQuality(erpAll, mapping) {
  var known = {};
  mapping.forEach(function (m) { known[m.budget_code] = true; });
  var paid = erpAll.filter(function (r) { return r.status === 'Оплачена'; });
  var dq = [];
  paid.forEach(function (r) {
    var code = String(r.budget_code || '').trim();
    if (code === '') dq.push(dqRow('Пустая статья бюджета', r));
    else if (!known[code]) dq.push(dqRow('Статья не найдена в справочнике', r));
  });
  return { paid: paid, excluded: erpAll.length - paid.length, dq: dq };
}
function dqRow(issue, r) {
  return { issue: issue, voucher: r.voucher, payment_date: r.payment_date, account: r.account,
           counterparty: r.counterparty, amount_kzt: Number(r.amount_kzt), budget_code: r.budget_code };
}

/** Шаг 1. Сопоставление строк ERP и 1С. Возвращает пары и строки без пары. */
function matchRows(erp, c1) {
  var usedE = {}, usedC = {}, pairs = [];

  // Проход 1: номер заявки + счёт + сумма ±1
  var byRef = {};
  c1.forEach(function (c, j) {
    if (c.erp_request_ref) (byRef[c.erp_request_ref + '|' + c.account] = byRef[c.erp_request_ref + '|' + c.account] || []).push(j);
  });
  erp.forEach(function (e, i) {
    if (!e.request_no) return;
    var cands = byRef[e.request_no + '|' + e.account] || [];
    for (var k = 0; k < cands.length; k++) {
      var j = cands[k];
      if (!usedC[j] && Math.abs(Number(e.amount_cur) - Number(c1[j].amount_cur)) <= AMOUNT_TOL) {
        pairs.push({ e: i, c: j, method: 'по номеру заявки' });
        usedE[i] = true; usedC[j] = true;
        break;
      }
    }
  });

  // Проход 2: счёт + направление + сумма ±1 + ближайшая дата в окне
  var byKey = {};
  c1.forEach(function (c, j) {
    if (!usedC[j]) (byKey[c.account + '|' + c.direction] = byKey[c.account + '|' + c.direction] || []).push(j);
  });
  erp.forEach(function (e, i) {
    if (usedE[i]) return;
    var cands = byKey[e.account + '|' + e.direction] || [];
    var best = -1, bestA = Infinity, bestD = Infinity;
    cands.forEach(function (j) {
      if (usedC[j]) return;
      var a = Math.abs(Number(c1[j].amount_cur) - Number(e.amount_cur));
      var d = Math.abs(dayNum(c1[j].posting_date) - dayNum(e.payment_date));
      if (a <= AMOUNT_TOL && d <= DATE_TOL_DAYS && (a < bestA || (a === bestA && d < bestD))) {
        best = j; bestA = a; bestD = d;
      }
    });
    if (best >= 0) {
      pairs.push({ e: i, c: best, method: 'счёт + сумма + дата' });
      usedE[i] = true; usedC[best] = true;
    }
  });

  return {
    pairs: pairs,
    erpOnly: erp.map(function (_, i) { return i; }).filter(function (i) { return !usedE[i]; }),
    c1Only: c1.map(function (_, j) { return j; }).filter(function (j) { return !usedC[j]; })
  };
}

/** Шаг 2. Причины расхождений и вклад каждой в Check (= ERP − 1С) по месяцам. */
function explainDifferences(erp, c1, m) {
  var reg = [], shifts = [];
  function add(month, account, cat, effect, e, c, amount) {
    reg.push({ month: month, account: account, category: cat, effect_on_check_kzt: r2(effect),
               erp_voucher: e ? e.voucher : '', erp_date: e ? e.payment_date : '',
               doc_1c: c ? c.doc_1c : '', date_1c: c ? c.posting_date : '',
               counterparty: e ? e.counterparty : c.counterparty, amount: amount,
               action: ACTION[cat] || '' });
  }

  m.pairs.forEach(function (p) {
    var e = erp[p.e], c = c1[p.c];
    var eM = ym(e.payment_date), cM = ym(c.posting_date);
    var eS = sgn(e.direction) * Number(e.amount_kzt), cS = sgn(c.direction) * Number(c.amount_kzt);
    if (eM !== cM) {
      var own = /собственных средств/.test(e.purpose) || e.budget_code === 'B-200';
      var cat = own ? CAT.transfer : CAT.timing;
      add(eM, e.account, cat, eS, e, c, Number(e.amount_cur));
      add(cM, e.account, cat, -cS, e, c, Number(c.amount_cur));
      return;
    }
    var diff = eS - cS;
    if (Math.abs(diff) > EPS) {
      var sameCur = Math.abs(Number(e.amount_cur) - Number(c.amount_cur)) <= EPS;
      var cat2 = (e.currency !== 'KZT' && sameCur) ? CAT.rate
        : (Math.abs(diff) <= AMOUNT_TOL ? CAT.round : CAT.amount);
      add(eM, e.account, cat2, diff, e, c, Number(e.amount_cur));
    }
    if (e.payment_date !== c.posting_date) {
      shifts.push({ month: eM, account: e.account, category: CAT.shift, erp_voucher: e.voucher,
                    erp_date: e.payment_date, doc_1c: c.doc_1c, date_1c: c.posting_date,
                    counterparty: e.counterparty, amount: Number(e.amount_cur) });
    }
  });

  m.erpOnly.forEach(function (i) {
    var e = erp[i];
    var twin = m.pairs.some(function (p) {
      var t = erp[p.e];
      return t.account === e.account && t.counterparty === e.counterparty &&
        Math.abs(Number(t.amount_cur) - Number(e.amount_cur)) <= EPS &&
        Math.abs(dayNum(t.payment_date) - dayNum(e.payment_date)) <= DATE_TOL_DAYS;
    });
    add(ym(e.payment_date), e.account, twin ? CAT.dup : CAT.erpOnly,
        sgn(e.direction) * Number(e.amount_kzt), e, null, Number(e.amount_cur));
  });

  m.c1Only.forEach(function (j) {
    var c = c1[j];
    var cat = /комисси/i.test(c.purpose) ? CAT.fee : CAT.c1Only;
    add(ym(c.posting_date), c.account, cat, -sgn(c.direction) * Number(c.amount_kzt), null, c,
        Number(c.amount_cur));
  });

  return { register: reg, shifts: shifts };
}

/** Переоценка валюты в 1С и устаревшие остатки — расхождения на уровне остатков. */
function balanceEffects(osvClose, osvNow, reval) {
  var rows = [];
  reval.forEach(function (r) {
    var eff = -(Number(r.fx_gain_6250) - Number(r.fx_loss_7430));
    rows.push({ month: ym(r.month), account: r.account, category: CAT.reval,
                effect_on_check_kzt: r2(eff), action: ACTION[CAT.reval] });
  });
  var closeMap = {};
  osvClose.forEach(function (r) { closeMap[ym(r.month) + '|' + r.account] = Number(r.closing_kzt); });
  var prev = {};
  osvNow.slice().sort(function (a, b) { return ym(a.month) < ym(b.month) ? -1 : 1; })
    .forEach(function (r) {
      var key = ym(r.month) + '|' + r.account;
      var stale = Number(r.closing_kzt) - closeMap[key];
      var d = stale - (prev[r.account] || 0);
      prev[r.account] = stale;
      if (Math.abs(d) > EPS) {
        rows.push({ month: ym(r.month), account: r.account, category: CAT.stale,
                    effect_on_check_kzt: r2(d), amount: r2(stale), action: ACTION[CAT.stale] });
      }
    });
  return rows;
}

/** Полный прогон модуля A. */
function runReconciliation(erpAll, c1, osvClose, osvNow, reval, mapping) {
  var q = dataQuality(erpAll, mapping);
  var m = matchRows(q.paid, c1);
  var ex = explainDifferences(q.paid, c1, m);
  var register = ex.register.concat(balanceEffects(osvClose, osvNow, reval));
  register.sort(function (a, b) {
    return (a.month + a.account + a.category).localeCompare(b.month + b.account + b.category);
  });
  return {
    register: register, shifts: ex.shifts, dq: q.dq,
    stats: { erpRows: erpAll.length, paid: q.paid.length, excluded: q.excluded, c1Rows: c1.length,
             pairs: m.pairs.length, erpOnly: m.erpOnly.length, c1Only: m.c1Only.length }
  };
}

// Экспорт для теста в Node.js (в Apps Script переменной module нет — строка игнорируется)
if (typeof module !== 'undefined') {
  module.exports = { classifyStatement: classifyStatement, runReconciliation: runReconciliation, CAT: CAT };
}
