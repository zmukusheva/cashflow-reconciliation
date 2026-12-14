/**
 * Code.gs — связка логики (Logic.gs) с Google Таблицей.
 *
 * Меню «Сверка ДДС» появляется при открытии таблицы:
 *   1. Разнести выписку по статьям ДДС  -> заполняет столбцы «Статья ДДС» и «Правило» на листе «Выписка»
 *   2. Сверить ERP ↔ 1С                 -> пересобирает листы «Реестр_расхождений», «Сдвиги_дат», «Качество_данных»
 *   3. Выполнить всё
 * Лист «Контрольный_блок» и «Отчёт_ДДС» считаются формулами и обновляются сами.
 *
 * Установка: Расширения → Apps Script → создать файлы Code.gs и Logic.gs, вставить код, сохранить,
 * обновить таблицу. При первом запуске Google попросит разрешение на доступ к этой таблице.
 */

var SHEETS = {
  erp: 'ERP_платежи', c1: '1С_банк', osvClose: 'ОСВ_закрытие', osvNow: 'ОСВ_текущая',
  reval: 'Переоценка_1С', mapping: 'Справочник_статей', statement: 'Выписка', rules: 'Правила_ДДС',
  register: 'Реестр_расхождений', shifts: 'Сдвиги_дат', dq: 'Качество_данных', log: 'Журнал_запусков'
};

/** Русские заголовки столбцов <-> ключи, которыми пользуется Logic.gs. */
var HEADERS = {
  voucher: 'Ваучер', request_no: '№ заявки', payment_date: 'Дата платежа', status: 'Статус',
  account: 'Счёт', direction: 'Направление', counterparty: 'Контрагент', purpose: 'Назначение платежа',
  currency: 'Валюта', amount_cur: 'Сумма в валюте', rate: 'Курс', amount_kzt: 'Сумма, ₸',
  budget_code: 'Статья бюджета', doc_1c: 'Документ 1С', posting_date: 'Дата проводки',
  gl_account: 'Счёт 1С', corr_account: 'Корр. счёт', erp_request_ref: '№ заявки из ERP',
  month: 'Месяц', closing_cur: 'Остаток в валюте', closing_kzt: 'Остаток, ₸', exported_on: 'Дата выгрузки',
  rate_month_end: 'Курс на конец месяца', fx_gain_6250: 'Доход 6250', fx_loss_7430: 'Расход 7430',
  opening_cur: 'Остаток на начало в валюте', opening_kzt: 'Остаток на начало, ₸',
  dds_article: 'Статья ДДС', dds_section: 'Раздел ДДС', date: 'Дата', bank: 'Банк',
  bank_doc_no: '№ документа банка', debit_in: 'Поступление', credit_out: 'Списание',
  priority: 'Приоритет', rule_id: 'Правило', field: 'Поле', pattern: 'Шаблон (regex)',
  comment: 'Комментарий', category: 'Причина', effect_on_check_kzt: 'Влияние на Check, ₸',
  erp_voucher: 'Ваучер ERP', erp_date: 'Дата ERP', date_1c: 'Дата 1С', amount: 'Сумма',
  action: 'Что сделать', issue: 'Проблема'
};
var KEY_BY_HEADER = {};
Object.keys(HEADERS).forEach(function (k) { KEY_BY_HEADER[HEADERS[k]] = k; });

/** Значения поля «Поле» в правилах — по-русски в таблице, ключи в логике. */
var RULE_FIELDS = { 'Контрагент': 'counterparty', 'Назначение платежа': 'purpose' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Сверка ДДС')
    .addItem('1. Разнести выписку по статьям ДДС', 'menuClassify')
    .addItem('2. Сверить ERP ↔ 1С', 'menuReconcile')
    .addSeparator()
    .addItem('Выполнить всё', 'menuRunAll')
    .addToUi();
}

function menuClassify() { var n = classifyStatementSheet(); toast_('Разнесено строк: ' + n.done + ', на ручное решение: ' + n.left); }
function menuReconcile() { var s = reconcileSheets(); toast_('Пар: ' + s.pairs + '; только в ERP: ' + s.erpOnly + '; только в 1С: ' + s.c1Only); }
function menuRunAll() { menuClassify(); menuReconcile(); }

/* ------------------------------------------------------------------ чтение / запись */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function toast_(msg) { ss_().toast(msg, 'Сверка ДДС', 8); }

function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Нет листа «' + name + '»');
  return sh;
}

/** Лист -> массив объектов. Даты переводятся в 'yyyy-MM-dd' в часовом поясе таблицы. */
function readSheet_(name) {
  var values = sheet_(name).getDataRange().getValues();
  var tz = ss_().getSpreadsheetTimeZone();
  var keys = values[0].map(function (h) { return KEY_BY_HEADER[h] || h; });
  return values.slice(1)
    .filter(function (row) { return row.some(function (v) { return v !== ''; }); })
    .map(function (row) {
      var o = {};
      keys.forEach(function (k, i) {
        var v = row[i];
        o[k] = (v instanceof Date) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v;
      });
      return o;
    });
}

/** Массив объектов -> лист (лист очищается). Даты-строки и месяцы пишутся как даты. */
function writeSheet_(name, keys, rows) {
  var sh = ss_().getSheetByName(name) || ss_().insertSheet(name);
  sh.clearContents();
  var out = [keys.map(function (k) { return HEADERS[k] || k; })];
  rows.forEach(function (r) {
    out.push(keys.map(function (k) {
      var v = r[k];
      if (v === undefined || v === null) return '';
      if (typeof v === 'string' && /^\d{4}-\d{2}(-\d{2})?$/.test(v)) {
        var p = v.split('-');
        return new Date(Number(p[0]), Number(p[1]) - 1, p[2] ? Number(p[2]) : 1);
      }
      return v;
    }));
  });
  sh.getRange(1, 1, out.length, keys.length).setValues(out);
  sh.setFrozenRows(1);
  return sh;
}

/* ------------------------------------------------------------------ модуль C */

function classifyStatementSheet() {
  var sh = sheet_(SHEETS.statement);
  var statement = readSheet_(SHEETS.statement);
  var rules = readSheet_(SHEETS.rules).map(function (r) {
    r.field = RULE_FIELDS[r.field] || r.field;
    return r;
  });
  var res = classifyStatement(statement, rules);

  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var colArticle = head.indexOf(HEADERS.dds_article) + 1;
  var colRule = head.indexOf(HEADERS.rule_id) + 1;
  if (!colArticle || !colRule) throw new Error('На листе «Выписка» нет столбцов «Статья ДДС» / «Правило»');
  sh.getRange(2, colArticle, res.length, 1).setValues(res.map(function (r) { return [r.dds_article]; }));
  sh.getRange(2, colRule, res.length, 1).setValues(res.map(function (r) { return [r.rule_id]; }));

  var left = res.filter(function (r) { return r.dds_article === UNCLASSIFIED; }).length;
  log_('Разноска', 'строк ' + res.length + ', не разнесено ' + left);
  return { done: res.length - left, left: left };
}

/* ------------------------------------------------------------------ модуль A */

function reconcileSheets() {
  var res = runReconciliation(
    readSheet_(SHEETS.erp), readSheet_(SHEETS.c1), readSheet_(SHEETS.osvClose),
    readSheet_(SHEETS.osvNow), readSheet_(SHEETS.reval), readSheet_(SHEETS.mapping));

  writeSheet_(SHEETS.register, ['month', 'account', 'category', 'effect_on_check_kzt', 'erp_voucher',
    'erp_date', 'doc_1c', 'date_1c', 'counterparty', 'amount', 'action'], res.register);
  writeSheet_(SHEETS.shifts, ['month', 'account', 'category', 'erp_voucher', 'erp_date', 'doc_1c',
    'date_1c', 'counterparty', 'amount'], res.shifts);
  writeSheet_(SHEETS.dq, ['issue', 'voucher', 'payment_date', 'account', 'counterparty', 'amount_kzt',
    'budget_code'], res.dq);

  log_('Сверка', JSON.stringify(res.stats));
  return res.stats;
}

function log_(step, text) {
  var sh = ss_().getSheetByName(SHEETS.log) || ss_().insertSheet(SHEETS.log);
  if (sh.getLastRow() === 0) sh.appendRow(['Время', 'Шаг', 'Результат']);
  sh.appendRow([new Date(), step, text]);
}
