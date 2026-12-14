/**
 * Проверка Logic.gs вне Google Sheets: прогон на CSV из data/ и сравнение
 * с результатом Python (output/). Запуск из корня репозитория:
 *   python python/classify_statement.py && python python/reconcile.py
 *   node apps-script/test_logic.js
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const root = path.resolve(__dirname, '..');
const sandbox = { module: {} };
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(path.join(__dirname, 'Logic.gs'), 'utf8'), sandbox);
const L = sandbox.module.exports;

function parseCsv(file) {
  const text = fs.readFileSync(file, 'utf8').replace(/^﻿/, '');
  const rows = [];
  let row = [], field = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') q = false;
      else field += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (ch !== '\r') field += ch;
  }
  if (field || row.length) { row.push(field); rows.push(row); }
  const [head, ...body] = rows;
  return body.filter(r => r.length === head.length).map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
}
const d = f => parseCsv(path.join(root, 'data', f));
const o = f => parseCsv(path.join(root, 'output', f));

let fails = 0;
function check(name, cond) { console.log(`${cond ? '✔' : '✘'} ${name}`); if (!cond) fails++; }

// Модуль C
const st = d('bank_statement.csv');
const cls = L.classifyStatement(st, d('dds_rules.csv'));
const py = o('statement_classified.csv');
check('Разноска совпадает с Python построчно',
  cls.every((c, i) => c.dds_article === py[i].dds_article && c.rule_id === py[i].rule_id));

// Модуль A
const res = L.runReconciliation(d('erp_payments.csv'), d('ledger_1c_bank.csv'), d('osv_1c_at_close.csv'),
  d('osv_1c_current.csv'), d('fx_revaluation_1c.csv'), d('budget_code_mapping.csv'));
const pyReg = o('discrepancy_register.csv');
const sum = (rows, key) => rows.reduce((m, r) => {
  const k = key(r); m[k] = Math.round(((m[k] || 0) + Number(r.effect_on_check_kzt)) * 100) / 100; return m;
}, {});
const a = sum(res.register, r => `${r.month}|${r.account}|${r.category}`);
const b = sum(pyReg, r => `${r.month}|${r.account}|${r.category}`);
const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
check(`Реестр расхождений совпадает с Python (${keys.size} групп)`,
  [...keys].every(k => Math.abs((a[k] || 0) - (b[k] || 0)) < 0.01));
check(`Сдвиги дат: ${res.shifts.length} = ${o('date_shifts.csv').length}`, res.shifts.length === o('date_shifts.csv').length);
check(`Качество данных: ${res.dq.length} = ${o('data_quality.csv').length}`, res.dq.length === o('data_quality.csv').length);
console.log('Статистика:', JSON.stringify(res.stats));
process.exit(fails ? 1 : 0);
