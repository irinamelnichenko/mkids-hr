#!/usr/bin/env node
// Тести бекенду перед деплоєм (v7.530). Запуск: node _backend/tests/run.js [шлях до crm_script.js]
// Беруть ЧИСТІ функції прямо з crm_script.js (без Google-сервісів) і проганяють реальні випадки 02.11.2026:
//   рахунки — перевірка перед розсилкою (_invPrecheckItems; борги — спільні функції груп «Банк», v7.606),
//   знижка відпустки — _vacCellPlan. Будь-яка розбіжність → код виходу 1, і predeploy.sh не копіює бекенд у буфер.
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const SRC = process.argv[2] || path.join(__dirname, '..', 'crm_script.js');
const src = fs.readFileSync(SRC, 'utf8');
const FX = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures_invoices.json'), 'utf8'));

function fn(name){
  const i = src.indexOf('\nfunction ' + name + '(');
  if (i < 0) throw new Error('функцію ' + name + ' не знайдено в ' + SRC);
  let d = 0;
  for (let k = src.indexOf('{', i); k < src.length; k++){
    if (src[k] === '{') d++;
    else if (src[k] === '}' && --d === 0) return src.slice(i, k + 1);
  }
  throw new Error('не вдалося виділити ' + name);
}
function varBlock(name){   // багаторядкове оголошення var NAME = {...};
  const i = src.indexOf('\nvar ' + name + ' ');
  if (i < 0) throw new Error('змінну ' + name + ' не знайдено');
  const j = src.indexOf(';\n', i);
  return src.slice(i + 1, j + 1);
}
// v7.749: тести бота «Кадри» — з окремого проєкту _hrbot/Code.js
const HSRC_PATH = path.join(__dirname, '..', '..', '_hrbot', 'Code.js');
if (typeof SpreadsheetApp === 'undefined') globalThis.SpreadsheetApp = {flush() {}};
globalThis._hrJ = () => {};   // журнал дій — окремий тест нижче; решта сценаріїв його не пише
globalThis._hrUnsent = () => [];
globalThis._hrIsReq = () => false;
globalThis._nameFold = globalThis._nameFold || ((x) => String(x || '').toLowerCase().trim()); globalThis._hrRegPut = () => ''; globalThis._hrPibKeep = () => {}; globalThis._hrReplClose = () => []; globalThis._hrEmpFind = () => null; globalThis._hrReread = () => null; globalThis._hrLegalWarn = () => ''; globalThis._hrLegalFromApp = () => false; globalThis.HRB_VER = 't';   // v1.34: мають свої тести
globalThis._hrFireWhat = (t) => String(t).replace(/^Звільнення · /, ''); globalThis._hrFireSame = (rows, st) => rows.filter((r) => r.from === st.from);
const HSRC = fs.existsSync(HSRC_PATH) ? fs.readFileSync(HSRC_PATH, 'utf8') : '';
function fnFrom(text){ return function(name){
  const i = text.indexOf('\nfunction ' + name + '(');
  if (i < 0) throw new Error('функцію ' + name + ' не знайдено в _hrbot/Code.js');
  let d = 0;
  for (let k = text.indexOf('{', i); k < text.length; k++){ if (text[k] === '{') d++; else if (text[k] === '}' && --d === 0) return text.slice(i, k + 1); }
  throw new Error('не вдалося виділити ' + name);
}; }
globalThis._hrLegalOpen = new Function(fnFrom(HSRC)('_hrLegalOpen') + '\nreturn _hrLegalOpen;')(); globalThis._hrLegalFix = () => {}; globalThis._hrRereadEnd = (c, n, r) => r;
globalThis._hrOtherLegal = new Function(fnFrom(HSRC)('_hrOtherLegal') + '\nreturn _hrOtherLegal;')();
function varBlockFrom(text){ return function(name){ const i = text.indexOf('\nvar ' + name + ' '); if (i < 0) throw new Error('змінну ' + name + ' не знайдено'); return text.slice(i + 1, text.indexOf(';\n', i) + 1); }; }
function varLineFrom(text){ return function(name){ const m = new RegExp('\\nvar ' + name + '\\s*=\\s*([^\\n]*);').exec(text); if (!m) throw new Error('змінну ' + name + ' не знайдено'); return 'var ' + name + ' = ' + m[1] + ';'; }; }
globalThis._hrCtx = () => ''; globalThis._hrPTon = () => false; globalThis._hrRejPend = () => null; globalThis._hrVacWarn = (st, c) => c.warns; globalThis._hrPtIn = () => {}; globalThis._hrThX = () => ''; globalThis._hrPay = (m, p) => p; globalThis._hrRejDrop = () => null; globalThis._hrMove = () => false; globalThis._hrHomeDoc = () => false; globalThis._HR_MANY = null; globalThis._HR_MV = 0; globalThis._hrPtHome = () => {}; globalThis._hrTakes = (st, k) => (k === 'hire' ? /^(hstart|loc|pib|pos|legal|hdate|salary)$/ : /^(loc|emp|patr|confirm|fdoc)$/).test(st.step); globalThis._hrReadOnce = (m, c, t, f) => f(); globalThis._hrStDrop = () => {}; globalThis._hrOrg = () => ({}); globalThis.HR_APP_WORDS = []; globalThis._hrNoBtn = () => false; globalThis._hrStale = () => false; globalThis._hrStopRead = () => {}; globalThis._hrHeadDat = () => ''; globalThis._hrOtherHire = () => false; globalThis._hrRaw = () => ''; globalThis._HR_RAW = null; globalThis._hrHireOk = () => 1; globalThis._hrHasName = () => true; globalThis._hrReading = () => false; globalThis._hrPlain = () => null; globalThis._hrWords = () => false; globalThis.HR_HIRE_EARLY = /^(hstart|loc|pib|pos|legal|hdate|salary)$/; globalThis._hrPosMiss = () => false; globalThis._hrPosFull = (x) => x; globalThis.HR_ORG_COMMON = /^(приватн|заклад)/; globalThis.HR_VAC_BTN = new Function(varLineFrom(HSRC)('HR_VAC_BTN') + ';return HR_VAC_BTN;')();   // v1.21: гілки вимкнено — діалог як був
function varLine(name){
  const m = new RegExp('\\nvar ' + name + '\\s*=\\s*([^\\n]*);').exec(src);
  if (!m) throw new Error('змінну ' + name + ' не знайдено');
  return 'var ' + name + ' = ' + m[1] + ';';
}

// ── мінімальне оточення Apps Script ──
let JOURNAL = [['loc','kind','name','year','month','last_written_sum','last_written_at']];
const env = {
  trim: (x) => String(x == null ? '' : x).trim(),
  _journalNormName: (x) => String(x == null ? '' : x).replace(/[\s ]+/g, '').replace(/[’ʼ`']/g, "'").toLowerCase(),
  _yearlyDepartedIdx: () => -1, _isYearlyDeparted: () => false,
  Logger: {log(){}},
  _getExportJournalSheet: () => ({getDataRange: () => ({getValues: () => JOURNAL})}),
  Utilities: {DigestAlgorithm: {MD5: 'md5'}, Charset: {UTF_8: 'utf8'},
    computeDigest: (_a, s) => Array.from(crypto.createHash('md5').update(String(s), 'utf8').digest()).map((b) => (b > 127 ? b - 256 : b))},
};
const code = [varLine('MONTHS_CAL'), varLine('PROMO_FORMULA_RE'),
  ...['_invR2','_prevYM','_invCellErr','_invPrecheckBlock','_invPrecheckItems','_invPrecheckHash','_vacCellPlan']
     .concat(src.indexOf('\nfunction _dopSubPlan(') >= 0 ? ['_dopSubPlan'] : []).map(fn)
     .concat(src.indexOf('\nfunction _predGroupAllowed(') >= 0
       ? [varLine('PRED_GROUP_TYPES'), varBlock('_GT_TRANSLIT'), varLine('_GT_BABY')]
           .concat(['_groupLetters','_predGroupKey','_canonGroupType','_normalizeGroupType','_predGroupAllowed'].map(fn)) : []),
  'return {_invPrecheckItems, _invPrecheckHash, _vacCellPlan,' +
  ' _dopSubPlan: (typeof _dopSubPlan === "function" ? _dopSubPlan : null),' +
  ' _predGroupAllowed: (typeof _predGroupAllowed === "function" ? _predGroupAllowed : null),' +
  ' _normalizeGroupType: (typeof _normalizeGroupType === "function" ? _normalizeGroupType : null)};'].join('\n');
const F = new Function(...Object.keys(env), code)(...Object.values(env));

let pass = 0, fail = 0;
function check(id, title, got, exp){
  const bad = Object.keys(exp).filter((k) => JSON.stringify(got[k]) !== JSON.stringify(exp[k]));
  if (bad.length){ fail++; console.log('✗ ' + id + ' — ' + title); bad.forEach((k) => console.log('    ' + k + ': очікували ' + JSON.stringify(exp[k]) + ', вийшло ' + JSON.stringify(got[k]))); }
  else { pass++; console.log('✓ ' + id); }
}

// v7.606: перевірка перед розсилкою — лише спільна логіка груп «Банк» (борг поточного місяця, вступний, «потрібно звірити») і ⛔.
//   Тести старої логіки v7.528 (_invPrevBalances / _invSplit, «незакриті місяці», «коригування») прибрано разом із нею.
{
  const base = {group: 'G', studyBudget: 24000, paymentSum: 24000, extrasPayment: 3000, extrasBreakdownSum: 3000, extrasOnlySum: 3000};
  const kid = (name, x) => Object.assign({name: name}, base, x || {});
  const all = [kid('Чиста Дитина'), kid('Боржник Навч', {debt: {navch: {debt: 3800}, dop: null}}), kid('Вступ Частинами', {entryDue: {fee: 25500, paid: 5500, debt: 20000}}),
               kid('Звірити Переплату', {suspect: [{kind: 'навч.', prepaid: 24000, debt: 24000}]}), kid('Не Та Сума', {verify: 'допи: рахунок 3950 ≠ Payment 4300'})];
  const it = F._invPrecheckItems(all), by = {}; it.forEach((x) => { by[x.name] = x; });
  check('рахунки v7.606: перевірка перед розсилкою', 'чиста дитина — не в списку; борг / вступний / «потрібно звірити» — ⚠; сума ≠ Payment — ⛔ «🔍 Потрібно звірити»; до сплати = бюджет',
    {names: it.map((x) => x.name), debt: by['Боржник Навч'].study.debt, due: by['Боржник Навч'].study.due, entry: by['Вступ Частинами'].entry, sus: !!by['Звірити Переплату'].suspect, bl: by['Не Та Сума'].block, noMonths: it.every((x) => !('months' in x.study) && !('change' in x.study))},
    {names: ['Боржник Навч', 'Вступ Частинами', 'Звірити Переплату', 'Не Та Сума'], debt: 3800, due: 24000, entry: {fee: 25500, paid: 5500, debt: 20000}, sus: true,
     bl: ['🔍 Потрібно звірити: допи: рахунок 3950 ≠ Payment 4300'], noMonths: true});
  const h1 = F._invPrecheckHash(it), it2 = JSON.parse(JSON.stringify(it)); it2[0].study.due += 1;
  check('перевірка: хеш', 'хеш стабільний і змінюється від суми', {same: F._invPrecheckHash(F._invPrecheckItems(all)) === h1, changed: F._invPrecheckHash(it2) !== h1}, {same: true, changed: true});
}

FX.vacation.forEach((v) => {
  const r = F._vacCellPlan.apply(null, v.args), got = {};
  Object.keys(v.expect).forEach((k) => { got[k] = r[k]; });
  check(v.id, v.title, got, v.expect);
});

// v7.531: абонемент для батьків — ціну місяця несе перша відмітка дитини, решта 0 (реальні відмітки Нац.Гвардії, жовтень 2026)
if (FX.subscription){
  if (!F._dopSubPlan){ fail++; console.log('✗ _dopSubPlan відсутній у ' + SRC); }
  else FX.subscription.cases.forEach((c) => {
    const sp = {}; Object.keys(FX.subscription.price).forEach((k) => { sp[Number(k)] = FX.subscription.price[k]; });
    const r = F._dopSubPlan(c.marks.map((m, i) => Object.assign({row: i + 2}, m)), sp);
    const groups = r.groups.map((g) => ({child: g.child, ym: g.ym, marks: g.marks, before: g.before, after: g.after}));
    check(c.id + ' / групи', c.title, {groups}, {groups: c.expectGroups});
    check(c.id + ' / зміни', c.title, {changes: r.changes.length}, {changes: c.expectChanges});
    if (c.untouchedIds) check(c.id + ' / інші заняття', 'не чіпаємо', {touched: r.changes.filter((x) => c.untouchedIds.indexOf(x.id) >= 0).length}, {touched: 0});
    if (c.expectFirstTo){ const hit = r.changes.find((x) => x.id === c.expectFirstTo.id); check(c.id + ' / перенесення ціни', c.title, {to: hit ? hit.to : null}, {to: c.expectFirstTo.to}); }
    const total = c.marks.filter((m) => sp.hasOwnProperty(m.actId)).reduce((a, m) => { const ch = r.changes.find((x) => x.id === m.id); return a + (ch ? ch.to : m.price); }, 0);
    check(c.id + ' / сума', 'після нормалізації сума = ціна × абонементів', {total}, {total: c.expectGroups.reduce((a, g) => a + g.after, 0)});
  });
}

// v7.532: предметники — позиція каталогу лише для певних груп (Осокорки, «Підготовка до школи» → Preschool)
if (FX.predGroups){
  if (!F._predGroupAllowed){ fail++; console.log('✗ _predGroupAllowed відсутній у ' + SRC); }
  else FX.predGroups.cases.forEach((c) => {
    const got = {}; Object.keys(c.expect).forEach((g) => { got[g] = F._predGroupAllowed(c.allowed, g, F._normalizeGroupType(g)); });
    check(c.id, 'дозволені групи: ' + (c.allowed.join(', ') || 'усі'), got, c.expect);
  });
}

// v7.533: запобіжник Salary-рядка — ім'я співробітника не робить рядок чужим (Школа Осокорки, Бєлобровець ↔ картка «Ольга Павленко»)
if (src.indexOf('\nfunction _salaryRowGuard(') >= 0){
  const G = new Function(['_salaryRowTokens','_normEmpNm','_lat2cyr','_levSalary','_surnameSim','_salaryRowGuard'].map(fn).join('\n') +
                         '\nreturn _salaryRowGuard;')();
  const row = {raw: 'Директорка  Ольга Бєлобровець'};
  const pavl = {rowNum: 712, last: 'Ольга', first: 'Павленко'}, shk = {rowNum: 692, last: 'Шкіньова', first: 'Ольга'};
  const bel = {rowNum: 693, last: 'Бєлобровець', first: 'Ольга'}, belOld = {rowNum: 693, last: 'Белобровец', first: 'Ольга'};
  const pick = (g) => ({ok: g.ok, why: g.why});
  check('guard: Бєлобровець — свій рядок', 'прізвище з банку', pick(G(row, bel, [bel, pavl, shk], true)), {ok: true, why: 'own'});
  check('guard: Белобровец (старе написання) — не «чужий»', 'картка last=«Ольга» не власник', pick(G(row, belOld, [belOld, pavl, shk], true)), {ok: true, why: 'anon'});
  check('guard: Павленко Вікторія — чужий рядок', 'запобіжник лишається', pick(G({raw: 'Вчитель Павленко Вікторія'}, shk, [shk, {rowNum: 714, last: 'Павленко', first: 'Вікторія'}], true)), {ok: false, why: 'foreign'});
}

// v7.534: бот рахунків — (1) зіставлення заявок з випискою (реальні заявки й платежі 28.10–10.11.2026),
//   (2) «оплачено» бота не чіпає виписку / журнал розпису, (3) «✅ Оплачено» лише в банківські дні о 09:00.
if (src.indexOf('\nfunction _invMatchCore(') >= 0){
  const FXM = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures_invmatch.json'), 'utf8'));
  const kyiv = (d) => { const o = {}; new Intl.DateTimeFormat('en-GB', {timeZone: 'Europe/Kiev', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', weekday: 'short', hourCycle: 'h23'})
    .formatToParts(d).forEach((p) => { o[p.type] = p.value; }); return o; };
  const U = {
    formatDate: (d, tz, f) => { const o = kyiv(d); const wd = {Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7}[o.weekday];
      return f === 'u' ? String(wd) : f === 'H' ? String(Number(o.hour)) : f === 'yyyy-MM-dd' ? o.year + '-' + o.month + '-' + o.day : ''; },
    parseDate: (str, tz, f) => { const m = /^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/.exec(str);
      const guess = Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5]); const o = kyiv(new Date(guess));
      const off = Date.UTC(+o.year, o.month - 1, +o.day, +o.hour, +o.minute) - guess; return new Date(guess - off); }
  };
  const vars = ['INV_AMOUNT_EPS','INV_DAYS_BEFORE','INV_DAYS_AFTER','INV_DATE_PLAUSIBLE','INV_CREATED_BEFORE','INV_CREATED_AFTER','INV_VAT_RATE','INV_DUP_DAYS','INV_QUIET_UNTIL_HOUR'].map(varLine);
  const fns = ['_invDateMs','_invNumKey','_invPurposeHasNumber','_invEdrMatch','_invEdr7','_invPurposeHasNumberX','_invPurposeInvNumbers',
               '_invPurposeOtherNumber','_invAmtEq','_invNumsCompatible','_invWindowOk','_invIsDup','_invMatchCore','_invRefBase','_invBankDayKyiv','_invNextFlushAt'].map(fn);
  const B = new Function('Utilities', vars.concat(fns).join('\n') + '\nreturn {_invMatchCore, _invRefBase, _invBankDayKyiv, _invNextFlushAt};')(U);
  const dms = (s) => { const m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})/.exec(s || ''); return m ? new Date(+m[3], m[2] - 1, +m[1]).getTime() : 0; };
  const mk = (x) => Object.assign({}, x, {invDateMs: dms(x.invDate), createdMs: dms(x.created)});
  FXM.cases.forEach((c) => {
    const r = B._invMatchCore(c.open.map(mk), c.pays, c.paid.map(mk), {});
    const got = {};
    Object.keys(c.expect).forEach((id) => {
      const g = r.good.find((x) => x.invs.some((i) => i.id === id));
      got[id] = g ? g.kind : (r.partial.some((q) => q.inv.id === id) ? 'partial' : null);
    });
    check('рахунки: ' + c.id, c.title, got, c.expect);
  });
  // (2) запис «оплачено» — лише лист заявок; журнал розпису виписки й OPEX/Salary бот не пише
  const body = fn('matchInvoicesToPayments') + fn('_invAutoMatch') + fn('_bankNightly__impl');
  check('рахунки: бот не розписує виписку', 'у записі «оплачено» немає OPEX / Salary / журналу виписки',
        {touches: /opexAddExpenses|salaryAddExtrasPayments|OPEX_EXP_LOG_SHEET|reconcileApply|_getReconcileLogSheet/.test(body)}, {touches: false});
  check('рахунки: «розписано» — з журналу виписки', 'частини платежу (-split-N, -salsplit-N) — той самий платіж',
        {a: B._invRefBase('JBKLQB6OF4KBZN.1-split-2'), b: B._invRefBase('JBKLQB6OF4KBZN.1-salsplit-0'), c: B._invRefBase('JBKLQB6OF4KELE.1')},
        {a: 'JBKLQB6OF4KBZN.1', b: 'JBKLQB6OF4KBZN.1', c: 'JBKLQB6OF4KELE.1'});
  // (3) банківські дні: субота/неділя — ні; черга «✅ Оплачено» з суботи → понеділок 09:00 (Київ)
  const iso = (d) => U.formatDate(d, 'Europe/Kiev', 'yyyy-MM-dd') + ' ' + U.formatDate(d, 'Europe/Kiev', 'H') + 'h';
  check('рахунки: банківський день', 'пт так, сб/нд ні, пн так',
        {fri: B._invBankDayKyiv(new Date('2026-11-06T10:00:00Z')), sat: B._invBankDayKyiv(new Date('2026-11-07T10:00:00Z')),
         sun: B._invBankDayKyiv(new Date('2026-11-08T10:00:00Z')), mon: B._invBankDayKyiv(new Date('2026-11-09T10:00:00Z'))},
        {fri: true, sat: false, sun: false, mon: true});
  check('рахунки: «✅ Оплачено» після вихідних', 'збіг у суботу 05:00 → понеділок 09:00; пт 05:00 → пт 09:00',
        {sat: iso(B._invNextFlushAt(new Date('2026-11-07T03:00:00Z'))), fri: iso(B._invNextFlushAt(new Date('2026-11-06T03:00:00Z'))),
         sun: iso(B._invNextFlushAt(new Date('2026-11-08T12:00:00Z')))},
        {sat: '2026-11-09 9h', fri: '2026-11-06 9h', sun: '2026-11-09 9h'});
}

// v7.535: особистий звіт CFO «оплачено, ще не розписано» — лише в особистий чат, у групу директорів нічого
if (src.indexOf('\nfunction _invCfoReportTexts(') >= 0){
  const C = new Function([varLine('INV_TG_MAX')].concat(['_htmlEsc','_invMoneyUa','_invCfoReportTexts','_invCfoTarget'].map(fn)).join('\n') +
                         '\nreturn {_invCfoReportTexts, _invCfoTarget};')();
  const GROUP = '-5142518705';
  check('звіт CFO: адресат', 'лише особистий чат; група директорів / будь-яка група / порожньо — ні',
        {priv: C._invCfoTarget('123456789', GROUP), group: C._invCfoTarget(GROUP, GROUP), other: C._invCfoTarget('-100200300', GROUP), none: C._invCfoTarget('', GROUP)},
        {priv: '123456789', group: '', other: '', none: ''});
  check('звіт CFO: порожній список', 'не надсилати', {n: C._invCfoReportTexts([], '11.11.2026').length}, {n: 0});
  const items = [{payDate: '10.11.2026', loc: 'Кругла', supplier: 'TJOB', amount: 4275, ids: ['230']},
                 {payDate: '06.11.2026', loc: 'Пуща', supplier: 'ТОВ "ШЕРИФ БІЗНЕС"', amount: 945, ids: ['213', '212']},
                 {payDate: '10.11.2026', loc: 'Бігова', supplier: 'ФОП Грень І. С.', amount: 2000, ids: ['269']}];
  const t = C._invCfoReportTexts(items, '11.11.2026');
  check('звіт CFO: рядки й разом', 'дата · локація · постачальник · сума · №, за датою; «Разом» унизу',
        {parts: t.length, first: t[0].split('\n')[1], dup: /#213, #212/.test(t[0]), total: t[0].trim().split('\n').pop()},
        {parts: 1, first: '06.11 · Пуща · ТОВ &quot;ШЕРИФ БІЗНЕС&quot; · <b>945,00 ₴</b> · #213, #212'.replace('&quot;', '"').replace('&quot;', '"'), dup: true, total: '<b>Разом: 7 220,00 ₴</b>'});
  const many = Array.from({length: 120}, (_, i) => ({payDate: '10.11.2026', loc: 'Локація ' + i, supplier: 'Постачальник з довгою назвою ' + i, amount: 100, ids: [String(i)]}));
  const tm = C._invCfoReportTexts(many, '');
  check('звіт CFO: довгий список', 'частини ≤ ліміту Telegram, «Разом» лише в останній',
        {ok: tm.length > 1 && tm.every((x) => x.length <= 4096), totalOnce: tm.filter((x) => /Разом:/.test(x)).length, last: /Разом: 12 000,00/.test(tm[tm.length - 1])},
        {ok: true, totalOnce: 1, last: true});
  // у групу (заявки, черга 09:00, повтор) бот пише лише «✅ Оплачено …» — «розписано» туди не потрапляє
  const sends = [];
  const re = /_invSend\(([^,]+),\s*([^;]*?)\)/g; let m;
  while ((m = re.exec(src))){
    const fstart = src.lastIndexOf('\nfunction ', m.index), fname = /function (\w+)/.exec(src.slice(fstart, fstart + 80))[1];
    sends.push({fname, to: m[1].trim(), text: m[2]});
  }
  const cfoFns = ['_invCfoReport__impl', '_invCfoLinkFromMessage'];
  const leak = sends.filter((x) => cfoFns.indexOf(x.fname) < 0 && /розпис|texts|_invCfo/.test(x.text));
  const cfoTo = sends.filter((x) => cfoFns.indexOf(x.fname) >= 0).every((x) => x.to === 'to' || x.to === 'id');
  const queueOnly = (src.match(/(?<!function )_invQueuePaid\([^;]*\)/g) || []).every((x) => /✅ Оплачено|_invPaidText(Full)?\(/.test(x));   // v7.569: текст через _invPaidText
  check('звіт CFO: група директорів', 'у групу — лише «✅ Оплачено», звіт іде тільки на адресата з _invCfoTarget',
        {leak: leak.length, cfoTo: cfoTo, queueOnly: queueOnly, privateHook: /chat\.type === 'private'\) return _invCfoLinkFromMessage/.test(src)},
        {leak: 0, cfoTo: true, queueOnly: true, privateHook: true});
}

// v7.536: групи «Банк — <локація>» — ізоляція, боржники (Крошкін, Абраменко), вступний частинами, заявка понад бюджет
if (src.indexOf('\nfunction _bankChatFor(') >= 0){
  const Bv = ['_APOSTROPHES','INV_TG_MAX','BANK_DEBT_MIN','BANK_DEBT_DAYS','BANK_GROUPS_PROP'].concat(src.indexOf('\nvar BANK_NAME_MAX') >= 0 ? ['BANK_NAME_MAX'] : []).concat(src.indexOf('\nvar BANK_INV_SUSPECT_X') >= 0 ? ['BANK_INV_SUSPECT_X','BANK_INV_DUP_DAYS'] : []).concat(src.indexOf('\nvar BANK_DEBT_LIST_MIN') >= 0 ? ['BANK_DEBT_LIST_MIN'] : []).concat(src.indexOf('\nvar BANK_SHARED') >= 0 ? ['BANK_SHARED','BANK_LOC_TITLE'] : []).map(varLine)
    .concat([varBlock('BANK_INV_CAT_RULES')]).concat(src.indexOf('\nvar BANK_CAT_SHORT ') >= 0 ? [varBlock('BANK_CAT_SHORT')] : []);
  const Bf = ['_lat2cyr','_nameFold','_nameFoldTight','_journalNormName','_bankWords','_dopAnKid','_levSalary','_surnameSim','_htmlEsc','_invMoneyUa','_bankGroupsParse',...(src.indexOf('\nfunction _bankOwnersOk(') >= 0 ? ['_bankSharedSet','_bankOwnersOk','_bankOwners','_bankLocsOfChat','_bankTopicOwner','_bankLocTitle'] : []),'_bankChatFor','_bankLocOfChat','_bankMoney',
              '_bankNormCat','_bankInvCat','_bankDebtDayFor','_bankDebtorsCalc','_bankEntryCalc','_bankOpexCalc','_bankInvOver','_bankOverNew','_bankChunks',
              ...(src.indexOf('\nfunction _bankInt(') >= 0 ? ['_bankInt','_bankPadR','_bankPadL','_bankCode','_bankKids','_bankShortCat','_bankDebtGroups','_bankCarried'].concat(src.indexOf('\nfunction _bankDebtParts(') >= 0 ? ['_bankDebtParts'] : []) : []),
              ...(src.indexOf('\nfunction _bankShortName(') >= 0 ? ['_bankShortName'] : []),
              '_bankPaidTexts','_bankDebtorsTexts','_bankOpexTexts','_bankInvOverText','_bankOverTexts','_bankCommentTarget','_bankSuspectDebts','_bankHoldFilter',
              ...(src.indexOf('\nfunction _bankInvCheck(') >= 0 ? ['_bankPrepaidFilter','_bankDmy','_bankInvIso','_bankSupKey','_bankInvCheck','_bankCleanChild'] : [])].map(fn);
  const K = new Function(Bv.concat(Bf).join('\n') + '\nreturn {' + ['_bankChatFor','_bankLocOfChat','_bankInvCat','_bankDebtDayFor','_bankDebtorsCalc','_bankEntryCalc',
    '_bankOpexCalc','_bankInvOver','_bankOverNew','_bankPaidTexts','_bankDebtorsTexts','_bankOpexTexts','_bankInvOverText','_bankCommentTarget','_dopAnKid','_bankSuspectDebts','_bankHoldFilter'].concat(src.indexOf('\nfunction _bankInvCheck(') >= 0 ? ['_bankPrepaidFilter','_bankInvCheck','_bankSupKey','_bankCleanChild'] : []).concat(src.indexOf('\nfunction _bankOwnersOk(') >= 0 ? ['_bankLocsOfChat','_bankTopicOwner','_bankLocTitle'] : []).join(',') + '};')();
  const INVG = '-5142518705', CFOC = '123456789';
  {
    const pk = K._dopAnKid('Пархоменко Єва'), fx = {}; fx[pk] = {name: 'Пархоменко Єва', months: [0, 0, 0, 0, 0, 0, 0, 0, 0, 3000, 0, 0]};
    const cards = [{name: 'Пархоменко Єва', fee: 25500, contract: '2026-09-30'}], adj = {}; adj[pk] = -3000;
    check('банк: поправка CFO до вступного (Пархоменко, еталон 18.11)', '3 000 у «Факт вступ» жовтня — оплата навчання: без поправки борг 22 500, з поправкою −3 000 — 25 500; Payment не змінюється',
          {before: K._bankEntryCalc(cards, fx, 2026, '2026-11-18').map((x) => x.fee - x.paid), after: K._bankEntryCalc(cards, fx, 2026, '2026-11-18', adj).map((x) => x.fee - x.paid),
           held: K._bankHoldFilter(K._bankEntryCalc(cards, fx, 2026, '2026-11-18', adj), ['Пархоменко Єва']).length},
          {before: [22500], after: [25500], held: 0});
  }
  if (K._bankLocsOfChat){
    const SG = {"Кар'єрна": '-1001', "Школа Кар'єрна": '-1001', 'Позняки': '-1002', 'Тичини': '-1003', 'Пуща': '-1003'};
    check('банк: спільна група Кар\'єрної', 'садок і школа — одна група, обидві отримують; теми спільні (ключ — садок); заголовки «Кар\'єрна, садок / школа»; інші пари — ні',
          {kar: K._bankChatFor(SG, "Кар'єрна", INVG, CFOC), sch: K._bankChatFor(SG, "Школа Кар'єрна", INVG, CFOC), loc: K._bankLocOfChat(SG, '-1001'), locs: K._bankLocsOfChat(SG, '-1001'),
           topic: K._bankTopicOwner(SG, "Школа Кар'єрна"), title: [K._bankLocTitle("Кар'єрна"), K._bankLocTitle("Школа Кар'єрна"), K._bankLocTitle('Позняки')],
           other: [K._bankChatFor(SG, 'Тичини', INVG, CFOC), K._bankLocOfChat(SG, '-1003')], pozn: K._bankChatFor(SG, 'Позняки', INVG, CFOC)},
          {kar: '-1001', sch: '-1001', loc: "Кар'єрна", locs: ["Кар'єрна", "Школа Кар'єрна"], topic: "Кар'єрна", title: ["Кар'єрна, садок", "Кар'єрна, школа", 'Позняки'],
           other: ['', ''], pozn: '-1002'});
  }
  // ізоляція: чат належить рівно одній локації; група рахунків / особистий чат / спільний чат двох локацій — ні
  const G = {'Позняки': '-1001', 'Пуща': '-1002'};
  check('банк: ізоляція — свій чат', 'Позняки → свій, Пуща → свій, чужої локації немає',
        {p: K._bankChatFor(G, 'Позняки', INVG, CFOC), u: K._bankChatFor(G, 'Пуща', INVG, CFOC), x: K._bankChatFor(G, 'Оранж', INVG, CFOC),
         byChat: K._bankLocOfChat(G, '-1002')}, {p: '-1001', u: '-1002', x: '', byChat: 'Пуща'});
  check('банк: ізоляція — спільний чат', 'одна група на дві локації → нікому не пишемо',
        {p: K._bankChatFor({'Позняки': '-1001', 'Пуща': '-1001'}, 'Позняки', INVG, CFOC), u: K._bankChatFor({'Позняки': '-1001', 'Пуща': '-1001'}, 'Пуща', INVG, CFOC),
         byChat: K._bankLocOfChat({'Позняки': '-1001', 'Пуща': '-1001'}, '-1001')}, {p: '', u: '', byChat: ''});
  check('банк: ізоляція — група рахунків / CFO', 'не можуть бути групою «Банк»',
        {inv: K._bankChatFor({'Позняки': INVG}, 'Позняки', INVG, CFOC), cfo: K._bankChatFor({'Позняки': CFOC}, 'Позняки', INVG, CFOC)}, {inv: '', cfo: ''});
  // боржники
  const pick = (r) => r.map((x) => ({name: x.name, navch: x.navch, dop: x.dop}));
  check('банк: Крошкін (Позняки) листопад', 'бюджет 0 → боргу немає',
        {list: pick(K._bankDebtorsCalc([{name: 'Крошкін Олексій', bs: 0, fs: 0, be: 0, fe: 0, net: 10750, marks: 4370}], {}))}, {list: []});
  check('банк: Абраменко (Позняки) листопад', 'навч. 27 500, з них перенесено 6 000; допи 10 940, з них перенесено 4 340',
        {list: pick(K._bankDebtorsCalc([{name: 'Абраменко Тимофій', bs: 27500, fs: 0, be: 10940, fe: 0, net: 21500, marks: 6600}], {}))},
        {list: [{name: 'Абраменко Тимофій', navch: {debt: 27500, carried: 6000}, dop: {debt: 10940, carried: 4340}}]});
  check('банк: Абраменко — навчання оплачено', 'хто оплатив — зникає (факт навч 27 500 на 11.11)',
        {list: pick(K._bankDebtorsCalc([{name: 'Абраменко Тимофій', bs: 27500, fs: 27500, be: 10940, fe: 0, net: 21500, marks: 6600}], {}))},
        {list: [{name: 'Абраменко Тимофій', navch: null, dop: {debt: 10940, carried: 4340}}]});
  const dt = K._bankDebtorsTexts('Позняки', 'листопад', K._bankDebtorsCalc([{name: 'Абраменко Тимофій', bs: 27500, fs: 0, be: 10940, fe: 0, net: 21500, marks: 6600}],
        {[K._dopAnKid('Абраменко Тимофій')]: 'обіцяли до 15-го — Ірина (11.11)'}), [])[0];
  check('банк: текст боржника з коментарем', 'v7.742: стовпчиком — «N. ПІБ  сума», під ним ненульові позиції, моноширинний; 💬 під дитиною',
        {line: dt.split('\n').filter((l) => /^<code>/.test(l)), cmt: /💬 <i>обіцяли до 15-го/.test(dt)},
        {line: ['<code>1. Абраменко Тимофій  38 440</code>', '<code>   навчання           27 500</code>', '<code>   допи               10 940</code>'], cmt: true});
  // v7.740: один список за сумою (реальні Осокорки 16.11 — форма)
  const dg = K._bankDebtorsTexts('Осокорки', 'листопад', [
      {name: 'Боднік Віка', navch: {debt: 25500, carried: 25500}, dop: null, total: 25500},
      {name: 'Шевчук Саша', navch: {debt: 4200, carried: 0}, dop: {debt: 3810, carried: 1000}, total: 8010},
      {name: 'Іванова Марія', navch: null, dop: {debt: 7, carried: 0}, total: 7},
      {name: 'Курінний Михайло', navch: {debt: 31000, carried: 6000}, dop: null, total: 31000}],
    [{name: 'Боднік Віка', paid: 15000, fee: 19500}, {name: 'Драгунов Іван', paid: 20500, fee: 35500}], '16.11', 'жовтень')[0].split('\n');
  check('банк: боржники одним списком', 'v7.742: за сумою від більшої; стовпчиком; лише ненульові позиції; суми праворуч; без «(навчання X + …)»; разом + reply',
        {rows: dg.filter((l) => /^<code>/.test(l)), paren: dg.some((l) => /\(навчання|₴ \(/.test(l)), sub: dg[1], tot: dg.find((l) => /Разом боргу/.test(l)), reply: dg.some((l) => /Дайте відповідь на це повідомлення/.test(l))},
        {rows: ['<code>1. Курінний Михайло  31 000</code>', '<code>   навчання          31 000</code>',
                '<code>2. Боднік Віка       30 000</code>', '<code>   навчання          25 500</code>', '<code>   вступний           4 500</code>',
                '<code>3. Драгунов Іван     15 000</code>', '<code>   вступний          15 000</code>',
                '<code>4. Шевчук Саша        8 010</code>', '<code>   навчання           4 200</code>', '<code>   допи               3 810</code>',
                '<code>5. Іванова Марія          7</code>', '<code>   допи                   7</code>'],
         paren: false, sub: '<i>на 16.11 · оплата до 5-го</i>', tot: '<b>Разом боргу: 84 017 ₴ · 5 дітей</b>', reply: true});
  const ox = K._bankOpexTexts('Осокорки', 'листопад', K._bankOpexCalc([{name: 'КАНЦТОВАРИ', budget: 2000, spent: 1998}, {name: 'РЕМОНТ', budget: 4000, spent: 3000},
      {name: 'НЕЗАПЛАНОВАНІ ВИТРАТИ', budget: 3000, spent: 900}, {name: 'СНІДАНКИ', budget: 15000, spent: 6000}, {name: 'ІГРАШКИ', budget: 1500, spent: 0}, {name: 'Вода', budget: 800, spent: 0}],
      {'РЕМОНТ': 2200, '': 6362.51}), '16.11', 53.3)[0].split('\n');
  check('банк: OPEX новий вигляд', 'v7.627: витрачено = лише факт файлу; неоплачені рахунки — окремим рядком «⏳ очікує оплати»; 🟡 > 80%, 🟢 за % спадно; ⚪ одним рядком',
        {rows: ox.filter((l) => /^<code>/.test(l)), none: ox.find((l) => /Без витрат/.test(l)), sub: ox[1], tot: ox.find((l) => /Разом/.test(l)), nc: ox[ox.length - 1]},
        {rows: ['<code>Канцтовари  1 998 /  2 000  100%</code>', '<code>Ремонт      3 000 /  4 000   75%</code>', '<code>Сніданки    6 000 / 15 000   40%</code>', '<code>Незаплан.     900 /  3 000   30%</code>'],
         none: '⚪ <b>Без витрат:</b> Іграшки, Вода', sub: '<i>на 16.11 · минуло 53% місяця</i>', tot: '<b>Разом: витрачено 11 898 з 26 300 · вільно 14 402 ₴</b>', nc: '⏳ очікує оплати: 8 563 ₴ (з них без статті 6 363)'});
  check('банк: дні списку боржників', 'до 5-го — ні; 6, 8 (вихідні після 6-го) → 6; 31 → 30', {d5: K._bankDebtDayFor(5), d6: K._bankDebtDayFor(6), d8: K._bankDebtDayFor(8), d31: K._bankDebtDayFor(31)},
        {d5: 0, d6: 6, d8: 6, d31: 30});
  check('банк: 1–5 числа — без списку боржників', 'щоденний прогін — лише в дні 6, 9 … (день 1–5 → 0); ручні розсилки (перевірка списку, прев\'ю тем) теж не шлють до 6-го без force',
        {days: [1, 2, 3, 4, 5].map((d) => K._bankDebtDayFor(d)), daily: /opts\.debtDaily && day >= BANK_DEBT_FROM_DAY && String\(st\.debtSent/.test(fn('_bankDaily__impl')),   // v7.663: щодня з 6-го
         check: /_bankDebtDayFor\([\s\S]{0,120}force !== true/.test(fn('bankDebtCheckSend')), topics: /_bankDebtDayFor\([\s\S]{0,120}force !== true/.test(fn('bankTopicsCheck'))},
        {days: [0, 0, 0, 0, 0], daily: true, check: true, topics: true});
  // вступний частинами (реальні «Факт вступ» Позняків 2026)
  const F = {}; [['Шагурі Єва', [0,0,0,10150,10250,100,0,0,0,0,0,0]], ['Драгунов Іван', [0,0,0,0,0,15000,0,0,20500,0,0,0]], ['Дністянський Миколай', [0,0,0,0,0,0,0,0,15000,0,0,0]]].forEach((x) => { F[K._dopAnKid(x[0])] = {name: x[0], months: x[1]}; });
  check('банк: вступний частинами', 'v7.627: Σ «Факт вступ» за весь рік (оплата до дати договору теж — Драгунов 15 000 у червні); інше написання прізвища',
        {list: K._bankEntryCalc([{name: 'Шагурі Єва', fee: 20500, contract: '2026-04-01'}, {name: 'Шагурі Єва', fee: 25000, contract: '2026-04-01'},
          {name: 'Драгунов Іван', fee: 20500, contract: '2026-08-31'}, {name: 'Драгунов Іван', fee: 35500, contract: '2026-08-31'},
          {name: 'Дністранський Миколай', fee: 15000, contract: '2026-09-28'}], F, 2026, '2026-11-11')},
        {list: [{name: 'Шагурі Єва', paid: 20500, fee: 25000, contract: '01.04.2026'}]});
  check('банк: вступний до дати договору (Коломійченко, Кар\'єрна 30.11)', 'договір у картці 29.11, вступний 15 500 сплачено в жовтні, ще 10 000 у листопаді — боргу немає',
        {list: K._bankEntryCalc([{name: 'Коломійченко Данило', fee: 15500, contract: '2026-11-29'}], {[K._dopAnKid('Коломійченко Данило')]: {name: 'Коломійченко Данило', months: [0,0,0,0,0,0,0,0,0,15500,10000,0]}}, 2026, '2026-11-30')},
        {list: []});
  // заявка понад бюджет: ХОЗ.ТОВАРИ Позняків листопад — бюджет 5 720, витрачено 5 412; нова заявка 1 055,20
  check('банк: заявка понад бюджет', 'витрачено + черга + заявка − бюджет; текст попередження',
        {over: K._bankInvOver(5720, 5412, 0, 1055.2), under: K._bankInvOver(5720, 0, 640, 1000), text: K._bankInvOverText('290', 'ХОЗ.ТОВАРИ', 747.2, 5720),
         cat: [K._bankInvCat('госп.товари', ['ХОЗ.ТОВАРИ', 'ПРАЛЬНЯ']), K._bankInvCat('Пральня 760 +', ['ХОЗ.ТОВАРИ', 'ПРАЛЬНЯ']), K._bankInvCat('Вітаю', ['ХОЗ.ТОВАРИ'])]},
        {over: 747.2, under: 0, text: '☝️ Рахунок № 290, ХОЗ.ТОВАРИ: після оплати вийдемо за бюджет на <b>747,20 ₴</b> (бюджет 5 720 ₴). Потрібне погодження CFO.', cat: ['ХОЗ.ТОВАРИ', 'ПРАЛЬНЯ', '']});
  const sweep = fn('_bankBudgetSweep'), bsend = fn('_bankSend');
  check('банк: попередження лише в групу «Банк»', 'тік заявок пише тільки через _bankSend, а той — лише в чат локації з _bankChatFor',
        {viaBank: /_bankSend\(loc, _bankInvOverText/.test(sweep), noInvGroup: !/_invSend\(|INVOICE_CHAT_ID|_invChatId\(\)\s*,\s*'/.test(sweep), guarded: /_bankChatFor\(_bankGroups\(\), loc,/.test(bsend)},
        {viaBank: true, noInvGroup: true, guarded: true});
  check('банк: перевищення статті', 'нове або глибше — повідомляємо; те саме — ні',
        {first: K._bankOverNew([{name: 'ХОЗ.ТОВАРИ', budget: 5720, spent: 6467}], {}, '2026-11').items.length,
         same: K._bankOverNew([{name: 'ХОЗ.ТОВАРИ', budget: 5720, spent: 6467}], {'2026-11|ХОЗ.ТОВАРИ': 747}, '2026-11').items.length,
         deeper: K._bankOverNew([{name: 'ХОЗ.ТОВАРИ', budget: 5720, spent: 7000}], {'2026-11|ХОЗ.ТОВАРИ': 747}, '2026-11').items.length}, {first: 1, same: 0, deeper: 1});
  check('банк: коментар до боргу', 'прізвище в reply → дитина; один у списку — він; незрозуміло — ні',
        {two: K._bankCommentTarget(['Абраменко Тимофій', 'Шагурі Єва'], 'Абраменко: обіцяли до 15-го'), one: K._bankCommentTarget(['Шагурі Єва'], 'обіцяли до 15-го'),
         none: K._bankCommentTarget(['Абраменко Тимофій', 'Шагурі Єва'], 'обіцяли до 15-го')},
        {two: {child: 'Абраменко Тимофій', text: 'обіцяли до 15-го'}, one: {child: 'Шагурі Єва', text: 'обіцяли до 15-го'}, none: null});
  check('банк: можливо вигаданий борг', 'Капітонов (Осокорки): вересень сплачено 25 500 при бюджеті 0, листопад 25 500 не сплачено → у списку; без переплати — ні',
        {list: K._bankSuspectDebts([{name: 'Капітонов Ян', bs: 25500, fs: 0, be: 0, fe: 0, overN: 25500, overD: 0, overMonths: {n: ['вересень +25 500'], d: []}},
                                    {name: 'Звичайний', bs: 25500, fs: 0, be: 0, fe: 0, overN: 0, overD: 0}]).map((x) => x.name + ':' + x.items.map((i) => i.kind + ' ' + i.prepaid).join(','))},
        {list: ['Капітонов Ян:навч. 25500']});
  const sendSrc = fn('_bankSend'), dailySrc = fn('_bankDaily__impl'), sweepSrc = fn('_bankBudgetSweep'), linkSrc = fn('_bankLinkFromMessage');
  check('банк: вимикач до перегляду', 'не ввімкнена група — нічого не надсилаємо (відправка, 16:00, ⚠️, підтвердження підключення)',
        {send: /if \(!_bankLive\(loc\)\) return/.test(sendSrc), daily: /_bankLive\(l\)/.test(dailySrc), sweep: /!_bankLive\(loc\)/.test(sweepSrc), link: /if \(_bankLive\(loc\)\) _invSend/.test(linkSrc)},
        {send: true, daily: true, sweep: true, link: true});
  check('банк: відкладений боржник', 'Капітонов (Осокорки) — не в списку до рішення CFO; інші лишаються',
        {list: K._bankHoldFilter([{name: 'Капітонов Ян'}, {name: 'Шевчук Саша'}], ['Капітонов  Ян']).map((x) => x.name)}, {list: ['Шевчук Саша']});
  check('банк: оплатили', 'порожньо — не пишемо; разом унизу',
        {empty: K._bankPaidTexts('Позняки', [], '11.11').length,
         last: K._bankPaidTexts('Позняки', [{child: 'Хмельницький Іван', amount: 21500, kind: 'навчання', date: '10.11.2026'}, {child: 'Драгунов Іван', amount: 2250, kind: 'допи', date: '10.11.2026'}], '11.11')[0].split('\n').pop()},
        {empty: 0, last: '<b>Разом: 23 750 ₴</b>'});
  if (K._bankInvCheck){
    const ctx = {total: 445221, ym: '2026-11', prevYm: '2026-10', today: '2026-11-30', others: [
      {id: '262', amount: 35600, sup: 'e2490422967', num: '', createdMs: Date.UTC(2026, 10, 10)},
      {id: '457', amount: 35600, sup: 'e2490422967', num: '', createdMs: Date.UTC(2026, 10, 25)},
      {id: '394', amount: 44718.76, sup: 'e1643710686', num: 'ДН-0275', createdMs: Date.UTC(2026, 10, 18)},
      {id: '395', amount: 44718.76, sup: 'e2615224220', num: 'ДН-0477/26', createdMs: Date.UTC(2026, 10, 18)},
      {id: '500', amount: 15000, sup: 'e11111111', num: '12', createdMs: Date.UTC(2026, 10, 1)},
      {id: '501', amount: 15000, sup: 'e11111111', num: '13', createdMs: Date.UTC(2026, 10, 28)}]};
    const ck = (inv) => { const r = K._bankInvCheck(inv, ctx); return r.kind + (r.reasons.length ? ': ' + r.reasons.join('; ') : ''); };
    check('банк: підозрілі рахунки (аудит 30.11)', 'сума > 3× бюджету / дата не поточний-минулий місяць або в майбутньому / дубль (контрагент + сума за 30 днів) — CFO; минулий місяць — не проти бюджету поточного',
          {b274: ck({id: '274', amount: 1199736.67, budget: 239654, dateISO: '2028-11-10', createdISO: '2026-11-10', sup: 'e33212226', num: '197', createdMs: Date.UTC(2026, 10, 10)}),
           b225: ck({id: '225', amount: 6294910.63, budget: null, dateISO: '2026-11-06', createdISO: '2026-11-06', sup: 'e4500665265', num: '', createdMs: Date.UTC(2026, 10, 6)}),
           b394: ck({id: '394', amount: 44718.76, budget: 250000, dateISO: '2023-08-01', sup: 'e1643710686', num: 'ДН-0275', createdMs: Date.UTC(2026, 10, 18)}),
           b395: ck({id: '395', amount: 44718.76, budget: 250000, dateISO: '2026-11-01', sup: 'e2615224220', num: 'ДН-0477/26', createdMs: Date.UTC(2026, 10, 18)}),
           b457: ck({id: '457', amount: 35600, budget: 0, dateISO: '', createdISO: '2026-11-25', sup: 'e2490422967', num: '', createdMs: Date.UTC(2026, 10, 25)}),
           b262: ck({id: '262', amount: 35600, budget: null, dateISO: '', createdISO: '2026-11-10', sup: 'e2490422967', num: '', createdMs: Date.UTC(2026, 10, 10)}),
           rent: ck({id: '501', amount: 15000, budget: 15000, dateISO: '2026-11-28', sup: 'e11111111', num: '13', createdMs: Date.UTC(2026, 10, 28)}),
           oct: ck({id: '396', amount: 21000, budget: 218481, dateISO: '2026-10-31', sup: 'e45006657', num: '13', createdMs: Date.UTC(2026, 10, 18)}),
           sup: [K._bankSupKey('', 'Покупець'), K._bankSupKey('', 'ФОП Рогова Н.М.'), K._bankSupKey('02490422', '')]},
          {b274: 'suspect: дата в майбутньому (10.11.2028); сума 1 199 737 ₴ — понад 3× бюджету статті (239 654)',
           b225: 'suspect: сума 6 294 911 ₴ — понад 3× бюджету OPEX (445 221)',
           b394: 'suspect: дата 01.08.2023 — не поточний і не минулий місяць', b395: 'ok',
           b457: 'suspect: дубль #262 (той самий контрагент і сума)', b262: 'ok', rent: 'ok', oct: 'prev',
           sup: ['', 'sрогова н м', 'e02490422']});
    check('банк: OPEX без черги у витраченому', 'стаття в мінусі лише за фактом; черга не з\'їдає «вільно»',
          {calc: (() => { const c = K._bankOpexCalc([{name: 'ОРЕНДА', budget: 239654, spent: 239684}, {name: 'СНІДАНКИ', budget: 16650, spent: 18119}], {'СНІДАНКИ': 1488, '': 21636}); return {free: c.total.free, wait: c.total.wait, over: c.lines.map((l) => l.over)}; })()},
          {calc: {free: -1499, wait: 23124, over: [true, true]}});
  }
  if (K._bankPrepaidFilter){
    const kids = [{name: 'Капітонов Ян', overN: 25500, overD: 0}, {name: 'Шевчук Саша', overN: 1000, overD: 3810}];
    const deb = [{name: 'Капітонов Ян', navch: {debt: 25500, carried: 0}, dop: null, total: 25500}, {name: 'Шевчук Саша', navch: {debt: 4200, carried: 0}, dop: {debt: 3810, carried: 0}, total: 8010},
                 {name: 'Звичайний', navch: {debt: 100, carried: 0}, dop: null, total: 100}];
    check('банк: переплата покриває борг (Капітонов, Осокорки)', 'переплата вересня 25 500 ≥ борг листопада — не в списку; часткова (1 000 < 4 200) — борг лишається; допи покриті — лише навчання',
          {list: K._bankPrepaidFilter(deb, kids).map((x) => x.name + ':' + x.total)}, {list: ['Шевчук Саша:4200', 'Звичайний:100']});
  }
  if (K._bankCleanChild){
    check('банк: ім\'я в «Оплатили»', 'без «(група) · р.N» і «(група)»',
          {a: K._bankCleanChild('Тіхонова Еліза (Findi-Ki) · р.115'), b: K._bankCleanChild('Володенкова Мілана (Preschool)'), c: K._bankCleanChild("Дем'янчук Домінік"), d: K._bankCleanChild('Зимуха-Романов Ян (Study-ki) · р.66')},
          {a: 'Тіхонова Еліза', b: 'Володенкова Мілана', c: "Дем'янчук Домінік", d: 'Зимуха-Романов Ян'});
    check('банк: «Оплатили» — дати в банку', 'заголовок — період оплат у банку, не день надсилання',
          {many: K._bankPaidTexts('Осокорки', [{child: 'А', amount: 1, kind: 'навчання', date: '29.11.2026'}, {child: 'Б', amount: 2, kind: 'навчання', date: '27.11.2026'}], '30.11')[0].split('\n')[0],
           one: K._bankPaidTexts('Пуща', [{child: 'А', amount: 1, kind: 'навчання', date: '27.11.2026'}], '30.11')[0].split('\n')[0]},
          {many: '💰 <b>Оплатили: Осокорки, з 27.11 по 29.11</b>', one: '💰 <b>Оплатили: Пуща, 27.11</b>'});
  }
}

// v7.629: рахунки — залишок минулого місяця, «борг» лише справжній, перевірка перед розсилкою (імена вигадані)
if (src.indexOf('\nfunction _invCarryCalc(') >= 0){
  const W = new Function(['_invR2','_fmtUahSrv'].concat(src.indexOf('\nfunction _invFormulaAddends(') >= 0 ? ['_invFormulaAddends'] : []).concat(['_invCarryCalc','_invStudyLines']).map(fn).join('\n') +
    '\nreturn {_invCarryCalc, _invStudyLines, _invFormulaAddends: (typeof _invFormulaAddends === "function" ? _invFormulaAddends : null)};')();
  if (W._invFormulaAddends){
    const kid = {bs: 21500, fs: 0, be: 370, fe: 0, overN: 0, overD: 0};
    check('рахунки v7.630: без задвоєння', 'борг уже доданком у формулі бюджету — не додаємо; переплата «=18750-18750» — не додаємо; місяць закрито (бюджет = факт) — 0; строк оплати не минув — борг не додаємо, переплату — так',
      {adds: [W._invFormulaAddends('=21500+6000'), W._invFormulaAddends('=18750-18750'), W._invFormulaAddends('=3*340+7*330'), W._invFormulaAddends('21500'), W._invFormulaAddends('=24000-2400+2400')],
       inFormula: W._invCarryCalc(kid, false, {terms: {n: [21500], d: [370]}}), tail: W._invCarryCalc({bs: 6000, fs: 0, be: 0, fe: 0}, false, {terms: {n: [4000, 2000]}}),
       over: W._invCarryCalc({bs: 18750, fs: 37500, be: 0, fe: 0}, false, {terms: {n: [-18750]}}), closed: W._invCarryCalc({bs: 23800, fs: 23800, be: 5000, fe: 5000, overN: 9000}, false, {}),
       notDue: W._invCarryCalc({bs: 18750, fs: 0, be: 0, fe: 400}, false, {debtDue: false}), plain: W._invCarryCalc(kid, false, {terms: {n: [], d: []}, debtDue: true})},
      {adds: [[6000], [-18750], [], [], [-2400, 2400]], inFormula: {n: 0, d: 0}, tail: {n: 0, d: 0}, over: {n: 0, d: 0}, closed: {n: 0, d: 0}, notDue: {n: 0, d: -400}, plain: {n: 21500, d: 370}});
    const IB = new Function(fn('_invCarryInBudget') + '\nreturn _invCarryInBudget;')();
    check('рахунки v7.630: залишок уже в бюджеті (числом)', 'бюджет 27 500 = ціна 21 500 + борг 6 000 — не додаємо; бюджет 0 = ціна 18 750 − переплата 18 750 — не додаємо; звичайний бюджет — додаємо',
      {debtIn: IB(6000, 27500, [21500]), overIn: IB(-18750, 0, [18750]), normal: IB(-18750, 18750, [18750]), none: IB(0, 18750, [18750])},
      {debtIn: true, overIn: true, normal: false, none: false});
    const TL = new Function(fn('_invTermsLessDisc') + '\nreturn _invTermsLessDisc;')(), gk = {bs: 19050, fs: 25000, be: 0, fe: 0};
    check('рахунки v7.816: знижка у формулі бюджету', '«=23800-5950» з відпусткою 5 950 — переплату 5 950 віднімаємо; переплата окремим доданком («-5950-5950») — уже врахована; дві знижки одним доданком; без знижок — як було',
      [W._invCarryCalc(gk, false, {terms: {n: TL([-5950], [{amount: 5950}])}}).n, W._invCarryCalc(gk, false, {terms: {n: TL([-5950, -5950], [{amount: 5950}])}}).n, TL([-3000], [{amount: 1000}, {amount: 2000}]), TL([-5950], []), W._invCarryCalc(gk, false, {terms: {n: TL([-5950], [])}}).n], [-5950, 0, [], [-5950], 0]);
    const G = fn('generateInvoicePDF');
    check('рахунки v7.816: Viber/PDF = список', 'онлайн-сума, бюджет минулого місяця й «без SUMIFS» — в обох шляхах',
      [/_onlI\) sum = _onlineBudCalc\(sum, _onlI\.sum, _onlI\.fee\)/.test(G), /_onlI\) _stI = \{fee:_onlI\.sum, net:_onlI\.sum, disc:\[\], discSum:0, fs:null\}/.test(G), /_stI\.net, _cyS\.prev\], _stI\.net/.test(G), /!tk\.sm/.test(fn('_invCarryFor')), /!_tk0\.sm/.test(fn('getInvoiceListData')), /_cr\.prev = /.test(fn('_invCarryFor'))], [true, true, true, true, true, true]);
    check('рахунки v7.816: переплата = розміру знижки', 'бюджет 17 850 = договір 23 800 − відпустка 5 950: переплата 5 950 у нього не входить; без знижки бюджет 17 850 — входить; борг у бюджеті зі знижкою — входить',
      [IB(-5950, 17850, [23800, 17850, 17850], 17850), IB(-5950, 17850, [23800, 23800], 23800), IB(6000, 23850, [23800, 17850], 17850), IB(-5950, 17850, [23800], null)], [false, true, true, true]);
  }
  check('рахунки v7.629: залишок минулого місяця', 'сплатили грудень у листопаді → −сума; не сплатили листопад → борг; переплата раніших місяців — так, старий борг — ні; відкладені CFO — 0',
    {prepaid: W._invCarryCalc({bs: 18750, fs: 37500, be: 350, fe: 350, overN: 0, overD: 0}), debt: W._invCarryCalc({bs: 21500, fs: 0, be: 370, fe: 0, overN: 0, overD: 0}),
     oldOver: W._invCarryCalc({bs: 25500, fs: 0, be: 0, fe: 0, overN: 25500, overD: 0}), oldDebt: W._invCarryCalc({bs: 20000, fs: 20000, be: 0, fe: 0, overN: -5000, overD: -300}),
     held: W._invCarryCalc({bs: 20000, fs: 0, be: 0, fe: 0}, true), none: W._invCarryCalc(null)},
    {prepaid: {n: -18750, d: 0}, debt: {n: 21500, d: 370}, oldOver: {n: 0, d: 0}, oldDebt: {n: 0, d: 0}, held: {n: 0, d: 0}, none: {n: 0, d: 0}});
  const L = (r) => r.lines.map((x) => x.name + ' ' + x.sum).concat(['= ' + r.due]);
  check('рахунки v7.629: рядки навчання', 'ціна вища за договір у картці — не «борг»; переплата листопада → 0 до сплати; борг листопада окремим рядком; бюджет нижчий без знижки — коригування; знижка реєстру',
    {price: L(W._invStudyLines(14400, [], 18000, 0, 'листопад', 'грудень')), prepaid: L(W._invStudyLines(18750, [], 18750, -18750, 'листопад', 'грудень')),
     debt: L(W._invStudyLines(21500, [], 21500, 21500, 'листопад', 'грудень')), corr: L(W._invStudyLines(18000, [], 13500, 0, 'листопад', 'грудень')),
     disc: L(W._invStudyLines(12950, [{name: 'Знижка: брат/сестра', amount: 648}], 20852, 0, 'листопад', 'грудень')),
     part: (() => { const r = W._invStudyLines(18000, [], 18000, -25000, 'листопад', 'грудень'); return [r.due, r.overpayLeft]; })(),
     noDebtLabel: !/Борг попереднього/.test(JSON.stringify(W._invStudyLines(15500, [], 20500, 0, 'листопад', 'грудень').lines))},
    {price: ['Оплата за навчання 18000', '= 18000'], prepaid: ['Оплата за навчання 18750', 'Переплата попередніх місяців -18750', '= 0'],
     debt: ['Оплата за навчання 21500', 'Борг за листопад 21500', '= 43000'], corr: ['Оплата за навчання 18000', 'Коригування суми за грудень (Payment) -4500', '= 13500'],
     disc: ['Оплата за навчання 21500', 'Знижка: брат/сестра -648', '= 20852'], part: [0, 7000], noDebtLabel: true});
}

// v7.631: ліди — @username автора не в коментар і не в телефон; формат телефону з «00»
if (src.indexOf('\nfunction _leadStripMentions(') >= 0){
  const P = new Function(['_fmtPhone','_leadStripMentions'].map(fn).join('\n') + '\nreturn {_fmtPhone, _leadStripMentions};')();
  check('ліди v7.631: телефон і @username', '«@User_Name0 0672947475» → +380672947475 і без @ у тексті; «00…», «80…», «380…» → +380…; email не чіпаємо',
    {strip: P._leadStripMentions('@User_Name0 0672947475 Локація').replace(/\s+/g, ' ').trim(), phones: ['00672947475', '0672947475', '80672947475', '00380672947475', '380672947475', '672947475'].map(P._fmtPhone),
     mail: P._leadStripMentions('пишіть на a@b.com')},
    {strip: '0672947475 Локація', phones: Array(6).fill('+380672947475'), mail: 'пишіть на a@b.com'});
}

// v7.632: лід-бот — Start в особистому чаті записується в «Бот_Старт» і отримує відповідь; отримувачів — за @username
if (src.indexOf('\nfunction _tgStartLog(') >= 0){
  const core = fn('_tgWebhookCore'), iStart = core.indexOf("msg.chat.type === 'private'"), iChat = core.indexOf("ignored:'chat'");
  check('лід-бот v7.632: Start в особистому', 'обробляється до фільтра «не наша група»; запис у «Бот_Старт»; відповідь «Працюємо в групі m.kids Leads» (v7.833); ескалація й звіт беруть user_id за @username',
    {before: iStart > 0 && iStart < iChat, log: /_tgStartLog\(msg\.from/.test(core), reply: /Працюємо в групі m\.kids Leads/.test(core),
     esc: /_tgStartIdByUsername\(v\[r\]\[1\]\)/.test(fn('_tgEscRecipients')), rep: /_tgStartIdByUsername\(uid\)/.test(fn('_reportRecipients'))},
    {before: true, log: true, reply: true, esc: true, rep: true});
}

// v7.633: ескалації й тижневий звіт по лідах — у групу лідів, особисті вимкнено
{
  const sor = fn('sendOwnerReport'), te = fn('tgEscalationTest'), od = fn('ownerReportDraft');
  check('ліди v7.633: група замість особистих', 'тижневий звіт — у LEADS_CHAT_ID, не «Звіт_Отримувачі»; тестова ескалація — у групу; чернетка не шле особисто',
    {report: /_leadsChatId\(\)/.test(sor) && !/_reportRecipients\(\)/.test(sor), test: /_leadsChatId\(\)/.test(te) && !/_tgSend\(x\.user_id/.test(te), draft: !/_tgSend\(/.test(od)},
    {report: true, test: true, draft: true});
}

// v7.636: закрита локація; залишок < 10 ₴ — 0; рахунки без підтверджень CFO і без повідомлень «бюджет 0» (імена вигадані)
if (src.indexOf('\nvar CLOSED_LOCS') >= 0){
  const Z = new Function([varLine('CLOSED_LOCS')].concat(['_locClosed','_invR2'].concat(src.indexOf('\nfunction _invFormulaAddends(') >= 0 ? ['_invFormulaAddends'] : []).concat(['_invCarryCalc']).map(fn)).join('\n') +
    '\nreturn {_locClosed, _invCarryCalc};')();
  check('рахунки v7.636: закрита локація, дрібний залишок, без підтверджень і «бюджет 0»', 'Борщагівка закрита; залишок 1 ₴ — 0; перевірка не тримає рахунки на підтвердження, не пише CFO і не пише директорці «бюджет 0»',
    {closed: [Z._locClosed('Борщагівка'), Z._locClosed('Позняки')], tiny: Z._invCarryCalc({bs: 4000, fs: 3999, be: 0, fe: 0}, false, {debtDue: true}),
     noReview: !/PRECHECK_REVIEW|_invReviewNotify|_invPrecheckMarkPending\(pc/.test(src.replace(/function _invPrecheckMarkPending[\s\S]*?\n\}/, '')), noBudget0: !/_invBudget0|уточніть суму/.test(src)},
    {closed: [true, false], tiny: {n: 0, d: 0}, noReview: true, noBudget0: true});
}

// v7.547: тестовий режим групи «Банк» і зведення відгуків
if (src.indexOf('\nfunction _bankTestText(') >= 0){
  const T = new Function(['INV_TG_MAX','BANK_TEST_LINE','BANK_TEST_TYPES'].map(varLine).concat(['_htmlEsc','_bankChunks','_bankTestText','_bankFeedbackTexts'].map(fn)).join('\n') +
    '\nreturn {_bankTestText, _bankFeedbackTexts};')();
  check('банк: тестовий режим', 'оплатили, боржники, ліміти й фонд ЗП — БЕЗ шапки «🧪 Тестовий режим» (v7.679); перевищення, ⚠️, питання про статтю — не надсилаємо; повний режим без змін',
        {paid: T._bankTestText('test', 'paid', '💰 x').split('\n')[0], debt: /^🧪/.test(T._bankTestText('test', 'debt', 'y')),
         blocked: ['over', 'invOver', 'catQ'].map((k) => T._bankTestText('test', k, 'z')), full: T._bankTestText('full', 'opex', 'z'),
         weekly: ['opex', 'salary'].map((k) => /^🧪/.test(T._bankTestText('test', k, 'z')))},
        {paid: '💰 x', debt: false, blocked: [null, null, null], full: 'z', weekly: [false, false]});
  const fb = T._bankFeedbackTexts([{loc: 'Позняки', child: 'Абраменко Тимофій', who: 'Олена Директор', text: 'оплатили готівкою 12.11', kind: '🔴 Боржники'},
    {loc: 'Позняки', child: '', who: 'Олена Директор', text: 'список ок', kind: '💰 Оплатили'}, {loc: 'Пуща', child: '', who: 'Ірина', text: '<немає Шевчук>', kind: '🔴 Боржники'}], '16.11');
  check('банк: зведення відгуків о 18:00', 'по локаціях; дитина — якщо вказано; автор; текст екрановано; порожньо — нічого',
        {head: fb[0].split('\n')[0], lines: fb[0].split('\n').slice(1), empty: T._bankFeedbackTexts([], '16.11').length},
        {head: '📝 <b>Відгуки груп «Банк»</b> — 16.11 · 3', lines: ['', '<b>Позняки</b> · 2', '• <b>Абраменко Тимофій</b> · Олена Директор <i>(🔴 Боржники)</i>: оплатили готівкою 12.11',
          '• Олена Директор <i>(💰 Оплатили)</i>: список ок', '', '<b>Пуща</b> · 1', '• Ірина <i>(🔴 Боржники)</i>: &lt;немає Шевчук&gt;'], empty: 0});
}

// v7.548: теми (Topics) у групах «Банк» і понеділковий «💼 Фонд ЗП»
if (src.indexOf('\nfunction _bankTopicFor(') >= 0){
  const P = new Function(['INV_TG_MAX','BANK_TOPICS','BANK_TOPIC_OF'].map(varLine).concat(['_htmlEsc','_bankChunks','_bankInt','_bankPadR','_bankPadL','_bankCode',
    '_bankTopicFor','_bankTopicMissing','_bankTopicIcon','_bankRealReply','_bankThreadOf','_bankReplyExtra','_bankThreadOk',
    '_salaryIsSkippedRow','_salaryIsSubtotalRow','_classifyAllSalaryRows','_bankSalaryCalc','_bankSalaryTexts'].map(fn)).join('\n') +
    '\nreturn {BANK_TOPICS, _bankTopicIcon, _bankTopicFor, _bankTopicMissing, _bankRealReply, _bankReplyExtra, _bankThreadOk, _bankSalaryCalc, _bankSalaryTexts};')();
  const tp = {chat: '-1003', paid: 11, debt: 12, opex: 13, salary: 14};
  check('банк: тема для типу', 'оплатили → Оплати; боржники → Боржники; OPEX, ⚠️, 🔴, питання статті → Ліміти; ЗП → Salary; без тем / невідомий тип — загальний чат (0)',
        {by: ['paid', 'debt', 'opex', 'invOver', 'over', 'catQ', 'salary', 'other'].map((k) => P._bankTopicFor(tp, k)), none: P._bankTopicFor(null, 'paid')},
        {by: [11, 12, 13, 13, 13, 13, 14, 0], none: 0});
  check('банк: чого бракує для тем', 'теми вимкнені; бот без права «Керування темами»; теми вже створені — право не потрібне; власник групи — можна',
        {off: /теми/.test(P._bankTopicMissing({is_forum: false}, null, true)),
         noRight: /Керування темами/.test(P._bankTopicMissing({is_forum: true}, {status: 'administrator', can_manage_topics: false}, true)),
         member: /Керування темами/.test(P._bankTopicMissing({is_forum: true}, {status: 'member'}, true)),
         haveAll: P._bankTopicMissing({is_forum: true}, {status: 'member'}, false),
         ok: P._bankTopicMissing({is_forum: true}, {status: 'administrator', can_manage_topics: true}, true)},
        {off: true, noRight: true, member: true, haveAll: '', ok: ''});
  const stk = [{emoji: '💵', custom_emoji_id: '501'}, {emoji: '💰', custom_emoji_id: '502'}, {emoji: '❗️', custom_emoji_id: '503'}, {emoji: '📈', custom_emoji_id: '504'}];
  check('банк: назви й іконки тем', 'назви без емодзі; іконка — стікер з найближчим емодзі (💰 раніше 💵; ❗ з варіаційним селектором; 📊 немає → 📈); підходящого немає → \'\' (лише колір)',
        {names: P.BANK_TOPICS.map((x) => x[1]), icons: P.BANK_TOPICS.map((x) => P._bankTopicIcon(stk, x[2])), colors: P.BANK_TOPICS.every((x) => [7322096, 16766590, 13338331, 9367192, 16749490, 16478047].includes(x[3]))},
        {names: ['Оплати', 'Боржники', 'Ліміти', 'Salary'], icons: ['502', '503', '504', ''], colors: true});
  const root = {message_id: 12, from: {is_bot: true}, forum_topic_created: {name: '🔴 Боржники'}};
  const botMsg = {message_id: 500, from: {is_bot: true}};
  check('банк: відповідь у темі', 'звичайне повідомлення в темі — не reply (формально відповідає на початок теми); справжній reply — так; відповідь бота — у ту саму тему',
        {plain: P._bankRealReply({message_id: 600, is_topic_message: true, message_thread_id: 12, reply_to_message: root}),
         plain2: P._bankRealReply({message_id: 601, is_topic_message: true, message_thread_id: 12, reply_to_message: {message_id: 12, from: {is_bot: true}}}),
         real: P._bankRealReply({message_id: 602, is_topic_message: true, message_thread_id: 12, reply_to_message: botMsg}).message_id,
         general: P._bankRealReply({message_id: 603, reply_to_message: botMsg}).message_id,
         extra: P._bankReplyExtra({message_id: 602, is_topic_message: true, message_thread_id: 12}), extraGen: P._bankReplyExtra({message_id: 603})},
        {plain: null, plain2: null, real: 500, general: 500, extra: {reply_to_message_id: 602, message_thread_id: 12}, extraGen: {reply_to_message_id: 603}});
  check('банк: коментарі лише в «Боржниках»', 'з темами — коментар у Боржниках так, в Оплатах / Лімітах / Загальній — ні; група без тем — як раніше',
        {debt: P._bankThreadOk(tp, 12, ['debt']), paid: P._bankThreadOk(tp, 11, ['debt']), opex: P._bankThreadOk(tp, 13, ['debt']), general: P._bankThreadOk(tp, 0, ['debt']),
         test: P._bankThreadOk(tp, 11, ['paid', 'debt']), noTopics: P._bankThreadOk(null, 0, ['debt'])},
        {debt: true, paid: false, opex: false, general: false, test: true, noTopics: true});
  const sal = [
    {row: 4, name: 'Зарплата', fact: 0, budget: 0, mf: 0, mb: 0},
    {row: 5, name: 'Директор', fact: 300000, budget: 300000, mf: 30000, mb: 30000},
    {row: 6, name: 'Find-iki', fact: 0, budget: 0, mf: 0, mb: 0},
    {row: 7, name: 'Вихователь Find-iki', fact: 250000, budget: 250000, mf: 12000, mb: 25000},
    {row: 8, name: 'Англійська мова 280', fact: 80000, budget: 80000, mf: 0, mb: 8000},
    {row: 9, name: 'Логопед 300', fact: 60000, budget: 60000, mf: 3000, mb: 6000},
    {row: 10, name: 'Додаткові заняття', fact: 0, budget: 0, mf: 0, mb: 0},
    {row: 11, name: 'Хореографія', fact: 40000, budget: 40000, mf: 4500, mb: 4000}];
  const S = P._bankSalaryCalc(sal), ST = P._bankSalaryTexts('Осокорки сад', 'листопад', S, '16.11');
  check('банк: фонд ЗП по розділах', 'основні / предметники (ставка в назві) / додаткові (після «Додаткові заняття»); заголовки груп і розділів не рахуються',
        {S}, {S: {main: {plan: 55000, paid: 42000}, subjects: {plan: 14000, paid: 3000}, extras: {plan: 4000, paid: 4500}}});
  check('банк: «💼 Фонд ЗП» — вигляд', 'шапка й «на ДД.ММ»; колонки в <code> без копійок; залишок може бути з мінусом; внизу «Разом: залишок»; без імен співробітників',
        {lines: ST[0].split('\n'), names: /Директор|Вихователь|Хореограф/.test(ST[0]), empty: P._bankSalaryTexts('X', 'листопад', {main: {plan: 0, paid: 0}}, '16.11').length},
        {lines: ['💼 <b>Фонд зарплати: Осокорки сад, листопад</b>', '<i>на 16.11</i>', '',
          '<code>Розділ         План  Виплачено  Залишок</code>',
          '<code>Основні      55 000     42 000   13 000</code>',
          '<code>Предметники  14 000      3 000   11 000</code>',
          '<code>Додаткові     4 000      4 500     −500</code>', '', '<b>Разом: залишок 23 500 ₴</b>'], names: false, empty: 0});
}

// v7.559: еталон боргів CFO (Осокорки, 18.11) — цілісність файлу; звірка з живим списком — node _backend/tests/bank_etalon.js
{
  const EOS = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures_bank_etalon_osokorky.json'), 'utf8'));
  check('банк: еталон боржників Осокорків 18.11', '23 дитини, разом 233 110',
        {n: EOS.kids.length, total: EOS.kids.reduce((a, k) => a + (k.navch || 0) + (k.dop || 0) + (k.entry || 0), 0)}, {n: 23, total: 233110});
}

// v7.538: сума й стаття заявки — підпис директора головний (#196, #101, #288 Осокорки), комунальні — «До сплати»
if (src.indexOf('\nfunction _invPickAmount(') >= 0){
  const Cv = ['INV_CAP_DIFF','INV_AMOUNT_EPS','INV_DAYS_BEFORE','INV_DAYS_AFTER','INV_DATE_PLAUSIBLE','INV_CREATED_BEFORE','INV_CREATED_AFTER','INV_VAT_RATE','INV_DUP_DAYS'].map(varLine)
    .concat([varLine('INV_UTIL_RE'), varBlock('INV_CAT_KEYWORDS'), varLine('INV_CAP_NOISE_RE'), varLine('INV_CAP_PLACE_RE')]);
  const C = new Function(Cv.concat(['trim','_invNum','_invSplitNum','_invPickAmount','_invCaptionClean','_invCaptionAmount','_invCaptionNums','_invAmountDecide','_invCaptionCategory',
    '_invDateMs','_invNumKey','_invPurposeHasNumber','_invEdrMatch','_invEdr7','_invPurposeHasNumberX','_invPurposeInvNumbers','_invPurposeOtherNumber',
    '_invAmtEq','_invNumsCompatible','_invWindowOk','_invIsDup','_invMatchCore'].map(fn)).join('\n') +
    '\nreturn {_invPickAmount, _invCaptionAmount, _invCaptionNums, _invAmountDecide, _invCaptionCategory, _invMatchCore};')();
  const yasno = 'ТОВ «ЯСНО+» ЄДРПОУ 45179093\nФактичний рахунок № Y100001749331 за вересень 2026\nОсобовий рахунок 77765531012\n' +
                'Спожито електроенергії 2 136 кВт·год\nЗаборгованість на початок періоду: 202 630,09\nНараховано за період: 9 852,94\nДо сплати: 9 852,94 грн';
  check('заявки: комунальний — «До сплати»', 'ЯСНО: не найбільше число (202 630,09), а «До сплати» 9 852,94; без «до сплати» — 0',
        {a: C._invPickAmount(yasno).amount, b: C._invPickAmount('Рахунок за електроенергію\nСпожито 2 136 кВт·год\nЗаборгованість 202 630,09').amount},
        {a: 9852.94, b: 0});
  check('заявки: звичайний рахунок', '«Всього до сплати» має пріоритет над «Всього» (без ПДВ)',
        {a: C._invPickAmount('Рахунок № 188851\nВсього: 1 664,83\nПДВ: 332,97\nВсього до сплати: 1 997,80').amount}, {a: 1997.8});
  check('заявки: сума з підпису', '«КАнцелярія 1998 грн» → 1998; «796грн + 260грн» → 1056; без суми → 0',
        {a: C._invCaptionAmount('Осокорки, садочок\nПапір А4 та конверти\nКАнцелярія 1998 грн', []),
         b: C._invCaptionAmount('Школа Осокорки\nГосптовари 796грн + канцтовари 260грн', []),
         c: C._invCaptionAmount('Осокорки, садочок\nЕлектроенергія, жовтень', [])}, {a: 1998, b: 1056, c: 0});
  check('заявки: підпис головний', '#196: 1998 vs OCR 31 450 → 1998 і питання; 1056 vs 1055,20 → точна OCR; без підпису → OCR',
        {a: C._invAmountDecide(1998, 31450), b: C._invAmountDecide(1056, 1055.2), c: C._invAmountDecide(0, 9852.94), d: C._invAmountDecide(1000, 1040)},
        {a: {amount: 1998, ask: true, src: 'підпис'}, b: {amount: 1055.2, ask: false, src: 'ocr≈підпис'}, c: {amount: 9852.94, ask: false, src: 'ocr'}, d: {amount: 1000, ask: false, src: 'підпис'}});
  const YS = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures_yasno.json'), 'utf8'));
  check('заявки: справжні PDF ЯСНО', '«До сплати по договору» → прописом → рядок «сума · ПДВ · разом»; не склеєні дати «2026 30.09»',
        {a: C._invPickAmount(YS.yasno101).amount, b: C._invPickAmount(YS.yasno288).amount}, {a: 9852.94, b: 16215.45});
  const LL = ['Школа 228', 'Осокорки', 'Школа Осокорки', 'Теремки', 'Тичини'];
  check('заявки: хибні суми підпису (аудит з 01.10)', 'локація «228», «Теремки2», дата «20.10» — не сума; «8 088, 65 грн» → 8088.65',
        {a: C._invCaptionAmount('Їдальня 228', [{name: 'Їдальня', amount: 228}], LL), b: C._invCaptionAmount('Теремки2 / Господарські', [], LL),
         c: C._invCaptionAmount('Осокорки, садочок / Театр / Вистава відбулася 20.10', [{name: 'Вистава відбулася', amount: 20.1}], LL),
         d: C._invCaptionAmount('Осокорки, садочок\nГосподарські товари 8 088, 65 грн', [], LL)}, {a: 0, b: 0, c: 0, d: 8088.65});
  check('заявки: число в підписі = OCR', '«Ашан. 2697 (Сніданки 2046, …)»: розбивка неповна, але 2697 = OCR 2697,01 → без питання',
        {a: C._invAmountDecide(2557, 2697.01, C._invCaptionNums('Ашан. 2697 (Сніданки 2046, персонал 245, незапл.витр. 266). Тичини.', LL))},
        {a: {amount: 2697.01, ask: false, src: 'ocr=підпис'}});
  check('заявки: Кругла #198 і довгі номери', 'Σ «120 000 + 6350 грн» = OCR 126 350 → без питання; номер рахунку з «грн» — не сума',
        {a: C._invAmountDecide(6350, 126350, C._invCaptionNums('Львів Кругла / оренда 120 000 за жовтень / комунальні 6350 грн за вересень', LL)),
         b: C._invCaptionAmount('рахунки за жовтень 2026!! Утримання UA807020100000051800 грн', [], LL)},
        {a: {amount: 126350, ask: false, src: 'ocr=підпис'}, b: 0});
  const OS = ['ОРЕНДА','КОМУНАЛЬНІ ПОСЛУГИ','СНІДАНКИ','КУХНЯ','Вода','КАНЦТОВАРИ','ІГРАШКИ','ХОЗ.ТОВАРИ','ПРАЛЬНЯ','РЕМОНТ'], LOCS = ['Осокорки','Школа Осокорки','Позняки'];
  check('заявки: стаття з підпису', '«Добрий день!», локація, «садочок» — ігнор; електроенергія → КОМУНАЛЬНІ ПОСЛУГИ; папір → КАНЦТОВАРИ',
        {a: C._invCaptionCategory('Добрий день!\nОсокорки, садочок\nЕлектроенергія', OS, LOCS), b: C._invCaptionCategory('Осокорки, садочок\nЕлектроенергія, жовтень', OS, LOCS),
         c: C._invCaptionCategory('Осокорки, садочок\nПапір А4 та конверти\nКАнцелярія 1998 грн', OS, LOCS), d: C._invCaptionCategory('Доброго ранку!\nОсокорки', OS, LOCS)},
        {a: 'КОМУНАЛЬНІ ПОСЛУГИ', b: 'КОМУНАЛЬНІ ПОСЛУГИ', c: 'КАНЦТОВАРИ', d: ''});
  const r196 = C._invMatchCore([{id: '196', amount: 1998, edrpou: '36265773', number: '188851', loc: 'Осокорки', invDateMs: new Date(2026, 10, 5).getTime(), createdMs: new Date(2026, 10, 5).getTime()}],
    [{date: '06.11.2026', amount: 1997.8, edrpou: '36265773', purpose: 'ОПЛАТА ЗА ТОВАР ЗГІДНО РАХ. № 188851 від 05.11.2026 р. Р. У сумі 1664.83 грн., ПДВ - 20 % 332.97 грн.', ref: 'JBKLQB6OF4KBEP.1'}], [], {});
  const rNo = C._invMatchCore([{id: 'x', amount: 1998, edrpou: '36265773', number: '188999', invDateMs: new Date(2026, 10, 5).getTime(), createdMs: new Date(2026, 10, 5).getTime()}],
    [{date: '06.11.2026', amount: 1997.8, edrpou: '36265773', purpose: 'ОПЛАТА ЗА ТОВАР', ref: 'R2'}], [], {});
  check('заявки: округлена сума з підпису', '#196: 1998 ↔ платіж 1 997,80 з № 188851 → оплачено; без № у призначенні — ні',
        {a: r196.good.length, b: rNo.good.length}, {a: 1, b: 0});
}

// v7.542: «🔎 Звірка надходжень» у звіті CFO — виписка vs Payment, платник ≠ підписант, не та колонка, зайве
if (src.indexOf('\nfunction _recDayCheck(') >= 0){
  const R = new Function(['_APOSTROPHES','INV_TG_MAX'].map(varLine).concat(['trim','_lat2cyr','_nameFold','_nameFoldTight','_journalNormName','_dopAnKid','_levSalary','_surnameSim',
    '_htmlEsc','_invMoneyUa','_bankMoney','_bankWords','_recIsTransit','_recNotClient','_recPayerName','_recSamePerson','_recSurnameStem','_recSameFamily','_recPurposeKids','_recDayCheck','_recDayText'].map(fn)).join('\n') +
    '\nreturn {_recPayerName, _recSamePerson, _recDayCheck, _recDayText, _recNotClient, _recSameFamily};')();
  const IB = 'UA813052990000026006016208600', L = {[IB]: 'Осокорки'};
  // реальні платежі 09.11 (Осокорки): Боднік Віка 19 500 і 5 000 «за навчання», транзитний рахунок еквайрингу
  const p1 = {iban: IB, date: '09.11.2026', amount: 19500, ref: 'D3K4QB9AADHJ7E.P', purpose: 'Оплата за навчання, дог.№ 75-32-74, Осокорки садочок, Боднік Сергій Віталійович'};
  const p2 = {iban: IB, date: '09.11.2026', amount: 5000, ref: 'D3P6QB9AADI1EC.P', purpose: 'Оплата за навчання, дог.№ 75-32-74, Осокорки садочок, Боднік Сергій Віталійович'};
  [p1, p2].forEach((p) => { p.payer = R._recPayerName({counterparty: 'K3_транз.рахунок платежi BP 3504039', purpose: p.purpose}); });
  check('звірка: платник з транзитного платежу', 'з кінця призначення', {payer: p1.payer}, {payer: 'Боднік Сергій Віталійович'});
  const bod = (ref, amt) => ({iban: IB, loc: 'Осокорки', date: '09.11.2026', ref: ref, child: 'Боднік Віка', amount: amt, kind: 'навчання', budNavch: 26300, budDop: 350,
                              signer: 'Боднік Ірен Сергіївна', entryFee: 19500, entryPaid: 15000, contract: 24300});
  const rB = R._recDayCheck([p1, p2], [bod(p1.ref, 19500), bod(p2.ref, 5000)], L)[0];
  check('звірка: Боднік Віка — вступний у навчанні', '19 500 = вступному з картки; 5 000 — вступний не доплачено (15 000 з 19 500)',
        {col: rB.column.map((c) => c.amount + ':' + (/= вступному/.test(c.why) ? 'вступний' : /можливо вступний/.test(c.why) ? 'можливо' : '?'))}, {col: ['19500:вступний', '5000:можливо']});
  check('звірка: платник з родини — не ⚠️', 'платив тато (Боднік Сергій), підписант — мама (Боднік Ірен): прізвище те саме', {n: rB.payer.length}, {n: 0});
  check('звірка: суми зійшлися', 'виписка = Payment, нічого не бракує', {s: rB.stmtSum, l: rB.logSum, miss: rB.missing.length, extra: rB.extra.length}, {s: 24500, l: 24500, miss: 0, extra: 0});
  const sig = R._recSamePerson('Новак Вероніка Василівна', 'Новак Вероніка'), sig2 = R._recSamePerson('Іваненко О.', 'Іваненко Ольга Петрівна');
  check('звірка: той самий платник', 'прізвище + ім\'я (або ініціал) — ок', {a: sig, b: sig2}, {a: true, b: true});
  // не та колонка: сума = бюджету навчання, а внесено в допи; немає в Payment; зайве; двічі
  const pA = {iban: IB, date: '10.11.2026', amount: 25500, ref: 'A1', payer: 'Курінна Олена', purpose: 'за навчання'};
  const pB = {iban: IB, date: '10.11.2026', amount: 5500, ref: 'B1', payer: 'Іванова Марія', purpose: 'гуртки'};
  const pC = {iban: IB, date: '10.11.2026', amount: 3000, ref: 'C1', payer: 'Пархоменко Ольга', purpose: 'за навчання'};
  const eA = {iban: IB, loc: 'Осокорки', date: '10.11.2026', ref: 'A1', child: 'Курінний Михайло', amount: 25500, kind: 'допи', budNavch: 25500, budDop: 3810, signer: 'Курінна Олена', entryFee: 0};
  const eC1 = {iban: IB, loc: 'Осокорки', date: '10.11.2026', ref: 'C1', child: 'Пархоменко Єва', amount: 3000, kind: 'навчання', budNavch: 25500, budDop: 0, signer: 'Пархоменко Ольга', entryFee: 0};
  const eX = {iban: IB, loc: 'Осокорки', date: '10.11.2026', ref: 'ZZ', child: 'Шевчук Саша', amount: 21200, kind: 'навчання', budNavch: 21200, budDop: 0, signer: '', entryFee: 0};
  const r2 = R._recDayCheck([pA, pB, pC], [eA, eC1, Object.assign({}, eC1), eX], L)[0];
  check('звірка: не та колонка', '25 500 = бюджету навчання, внесено в допи', {col: r2.column.map((c) => c.child)}, {col: ['Курінний Михайло']});
  check('звірка: немає в Payment', 'платіж Іванової 5 500 не рознесено', {miss: r2.missing.map((m) => m.payer + ' ' + m.amount)}, {miss: ['Іванова Марія 5500']});
  check('звірка: зайве і двічі', 'референсу ZZ немає у виписці; C1 рознесено двічі (6 000 з 3 000)',
        {extra: r2.extra.map((x) => x.child + ' ' + x.amount).sort()}, {extra: ['Пархоменко Єва 3000', 'Шевчук Саша 21200']});
  const pK = {iban: IB, date: '10.11.2026', amount: 31000, ref: 'K1', payer: 'Акименко Віра', purpose: 'за навчання'};
  const eK = {iban: IB, loc: 'Школа Осокорки', date: '10.11.2026', ref: 'K1', child: 'Акименко Віра', amount: 31000, kind: 'навчання', budNavch: 31000, budDop: 0, signer: 'Акименко Катерина', entryFee: 0};
  check('звірка: платник = дитина', 'ім\'я дитини з призначення — не «платник ≠ підписант»; повернення від постачальника — не клієнт',
        {payer: R._recDayCheck([pK], [eK], L)[0].payer.length, refund: R._recNotClient({purpose: 'Повернення надлишк. коштів за товар згід.листа б/н від 10.11.2026р.'})}, {payer: 0, refund: true});
  const fam = (payer, signer, child) => R._recDayCheck([{iban: IB, date: '10.11.2026', amount: 100, ref: 'F', payer: payer, purpose: ''}],
    [{iban: IB, loc: 'Кругла', date: '10.11.2026', ref: 'F', child: child, amount: 100, kind: 'навчання', budNavch: 0, budDop: 0, signer: signer, entryFee: 0}], L)[0].payer.length;
  check('звірка: прізвище платника (реальні 10.11)', 'Тітов/Тітова, Нагачевський/Нагачевська, Мельничук, Сук (як у дитини) — без ⚠️; Курко ↔ Цьома, Гусєв ↔ Біканасова — ⚠️',
        {titov: fam('Тітов Денис Олександрович', 'Тітова Марина', 'Тітов Кирило'), nag: fam('Нагачевський Євген Богданович', 'Нагачевська Галина Іванівна', 'Нагачевська Софія (Preschool)'),
         mel: fam('Мельничук Вікторія Романівна', 'Мельничук Леся Сергіївна', 'Мельничук Дарина'), suk: fam('Сук Святослав Анатолійович', 'Венедиктова Ольга', 'Сук Лера'),
         kurko: fam('Курко Галина Андріївна', 'Цьома Андріана Станіславівна', 'Цьома Захар (Findi-Ki)'), gus: fam('ГУСЄВ НІКІТА ВАЛЕРІЙОВИЧ', 'Біканасова Жанна', 'Біканасова Аріна (4 клас)')},
        {titov: 0, nag: 0, mel: 0, suk: 0, kurko: 1, gus: 1});
  // v7.543: дитина в призначенні ↔ дитина, на яку рознесено; без дитини — платник ↔ підписант / прізвище дитини
  const KIDS = ['Тітов Кирило', 'Русанов Олександр', 'Боднік Віка', 'Боднік Кирил', 'Цьома Захар', 'Сук Лера', 'Комаренко Саша', 'Комаренко Єгор'];
  const chk = (purpose, payer, child, signer) => R._recDayCheck([{iban: IB, date: '11.11.2026', amount: 100, ref: 'W', payer: payer, purpose: purpose}],
    [{iban: IB, loc: 'Кар\'єрна', date: '11.11.2026', ref: 'W', child: child, amount: 100, kind: 'навчання', budNavch: 0, budDop: 0, signer: signer, entryFee: 0, kids: KIDS}], L)[0];
  const w1 = chk('Оплата за навчання, 61-04-09, Тітов Кирило Денисович, листопад 2026', 'Тітов Денис', 'Тітов Кирило', 'Тітова Марина');
  const w2 = chk('Оплата за навчання, 61-04-09, Тітов Кирило Денисович, листопад 2026', 'Тітов Денис', 'Русанов Олександр', 'Русанова Ірина');
  const w3 = chk('Оплата за організацію додаткових занять (гуртків) Боднік Віка, жовтень 2026', 'Курко Галина', 'Боднік Віка', 'Боднік Ірен');
  const w4 = chk('Комаренко Єгор', 'Комаренко Антоніна', 'Комаренко Саша', 'Комаренко Антоніна');
  const w5 = chk('Оплата за навчання', 'Курко Галина Андріївна', 'Цьома Захар (Findi-Ki)', 'Цьома Андріана Станіславівна');
  const w6 = chk('Оплата за навчання', 'Нагачевський Євген', 'Нагачевська Софія (Preschool)', 'Нагачевська Галина');
  const w7 = chk('Оплата за навчання Цьома Захар', 'Курко Галина', 'Цьома Захар (Findi-Ki)', 'Цьома Андріана');
  check('звірка: дитина в призначенні', 'збіг — ок і платника не перевіряємо; інша дитина (у т.ч. брат/сестра) — ⚠️ «не на ту дитину»',
        {ok: w1.wrongKid.length + w1.payer.length, wrong: w2.wrongKid.map((x) => x.named), payerSkipped: w3.payer.length + w3.wrongKid.length, sibling: w4.wrongKid.map((x) => x.named), paren: w7.wrongKid.length},
        {ok: 0, wrong: ['Тітов Кирило'], payerSkipped: 0, sibling: ['Комаренко Єгор'], paren: 0});
  check('звірка: дитини в призначенні немає', 'платник з іншим прізвищем — ⚠️ «платник не підписант»; Нагачевський/Нагачевська — ні',
        {kurko: w5.payer.length, nag: w6.payer.length, text: /платник не підписант/.test(R._recDayText([w5], '11.11'))}, {kurko: 1, nag: 0, text: true});
  const ok = R._recDayCheck([pC], [eC1], L);
  check('звірка: усе зійшлося', 'один рядок ✅', {t: R._recDayText(ok, '10.11')}, {t: '✅ Надходження за 10.11 зійшлися'});
}

// v7.544: розумна стаття OPEX — правило → історія ≥ 80% → ШІ → питання
if (src.indexOf('\nfunction _catDecide(') >= 0){
  const K = new Function(['OPEX_SKIP_CAT','CAT_HIST_SHARE','CAT_HIST_MIN_N','CAT_CONF_MIN','CAT_LLM_TEXT_MAX','CAT_OTHER','INV_TG_MAX','INV_CAT_SALARY','CAT_SALARY_RE'].map(varLine).concat(
    ['trim','_htmlEsc','_invMoneyUa','_bankMoney','_invEdrMatch','_catNorm','_catInList','_catItemKey','_catItemsFromCell','_catHistIndex','_catHistPick','_catRulePick',
     '_catLlmPayload','_catLlmParse','_catDecide','_catQuestionText','_catAnswerParse'].map(fn)).join('\n') +
    '\nreturn {_catItemKey, _catHistIndex, _catHistPick, _catRulePick, _catLlmPayload, _catLlmParse, _catDecide, _catQuestionText, _catAnswerParse};')();
  const OS = ['ОРЕНДА','КОМУНАЛЬНІ ПОСЛУГИ','СНІДАНКИ','КУХНЯ','Вода','КАНЦТОВАРИ','ІГРАШКИ','ХОЗ.ТОВАРИ','ПРАЛЬНЯ','РЕМОНТ'];
  const H = ['Локація','IBAN','Дата платежу','Референс','ЄДРПОУ','Сума','Категорія','Місяць','Коли','Ким','Статус','Причина'];
  const lg = (loc, edr, cat, st, ref) => [loc, 'UA', '01.11.2026', ref || 'R', edr, 100, cat, 11, '', 'cfo', st || 'внесено', ''];
  const IDX = K._catHistIndex([H,
    lg('Осокорки', '36265773', 'КАНЦТОВАРИ'), lg('Осокорки', '36265773', 'КАНЦТОВАРИ'), lg('Осокорки', '36265773', 'КАНЦТОВАРИ'), lg('Осокорки', '36265773', 'ІГРАШКИ'),
    lg('Осокорки', '32490244', 'ХОЗ.ТОВАРИ'), lg('Осокорки', '32490244', 'ХОЗ.ТОВАРИ'), lg('Позняки', '32490244', 'РЕМОНТ'), lg('Осокорки', '32490244', 'РЕМОНТ'),
    lg('Позняки', '41981829', 'Комунальні послуги'), lg('Позняки', '41981829', 'КОМУНАЛЬНІ ПОСЛУГИ'), lg('Тичини', '41981829', 'КОМУНАЛЬНІ ПОСЛУГИ'),
    lg('Осокорки', '11111111', '→Salary: Іваненко'), lg('Осокорки', '11111111', 'КУХНЯ', 'пропущено'), lg('Осокорки', '22222222', 'ВОДА', '', 'ONE')]);
  const hK = K._catHistPick(IDX, '36265773', 'Осокорки', OS), hE = K._catHistPick(IDX, '32490244', 'Осокорки', OS), hY = K._catHistPick(IDX, '419818226543', 'Осокорки', OS);
  check('стаття: історія виписки', 'канцтовари 3 з 4 = 75% — мало; змішаний (Епіцентр у локації 2/3) — без статті, але з підказкою; ЯСНО — мережа 3/3 (ІПН ↔ ЄДРПОУ)',
        {k: hK.cat + ' ' + hK.share, e: hE.cat + '|' + hE.top.map((t) => t.cat + t.n).join(','), y: hY.cat + ' ' + hY.scope + ' ' + hY.n},
        {k: ' 0.75', e: '|ХОЗ.ТОВАРИ2,РЕМОНТ1', y: 'КОМУНАЛЬНІ ПОСЛУГИ мережа 3'});
  const IDX2 = K._catHistIndex([H, lg('Осокорки', '36265773', 'КАНЦТОВАРИ'), lg('Осокорки', '36265773', 'КАНЦТОВАРИ', '', 'SELF'), lg('Осокорки', '36265773', 'Канцтовари')]);
  check('стаття: ≥ 80% і без підглядання', '3/3 → КАНЦТОВАРИ; мінус платіж самої заявки → 2/2 ще так; 1 платіж — замало; Salary і пропущені — не історія',
        {a: K._catHistPick(IDX2, '36265773', 'Осокорки', OS).cat, b: K._catHistPick(IDX2, '36265773', 'Осокорки', OS, [{loc: 'Осокорки', cat: 'КАНЦТОВАРИ'}]).cat,
         c: K._catHistPick(IDX, '22222222', 'Осокорки', OS).cat, d: K._catHistPick(IDX, '11111111', 'Осокорки', OS)}, {a: 'КАНЦТОВАРИ', b: 'КАНЦТОВАРИ', c: '', d: null});
  const RULES = [{type: 'постачальник', key: '32490244', loc: '', cat: 'ХОЗ.ТОВАРИ', src: 'контрагенти'},
                 {type: 'позиція', key: K._catItemKey('Фарба інтер\'єрна біла 10 л'), loc: 'Осокорки', cat: 'РЕМОНТ', src: 'CFO'},
                 {type: 'постачальник', key: '32490244', loc: 'Осокорки', cat: 'ХОЗ.ТОВАРИ', src: 'CFO'}];
  check('стаття: правило людини', 'позиція «фарба» → РЕМОНТ важливіша за постачальника; інші позиції — правило постачальника; стаття не з цієї локації — не правило',
        {item: K._catRulePick(RULES, '32490244', 'Осокорки', ['Фарба інтерʼєрна біла, 10л'], OS).cat, sup: K._catRulePick(RULES, '32490244', 'Осокорки', ['Пакети для сміття 120 л'], OS).src,
         none: K._catRulePick([{type: 'постачальник', key: '36265773', loc: '', cat: 'Розвиток', src: ''}], '36265773', 'Осокорки', [], OS), key: K._catItemKey('Папір А4 офісний 500 арк.')},
        {item: 'РЕМОНТ', sup: 'правило: постачальник (CFO)', none: null, key: 'папір офісний'});
  const pl = K._catLlmPayload('claude-haiku-5-5', OS, {loc: 'Осокорки', caption: 'Осокорки, садочок / Папір', supplier: 'ТОВ «Буквоїд»', edrpou: '36265773', text: 'Папір А4 — 5 пач.', hint: 'КАНЦТОВАРИ ×1'});
  const plDoc = K._catLlmPayload('claude-haiku-5-5', OS, {loc: 'Осокорки', doc: {type: 'document'}});
  check('стаття: запит до ШІ', 'Haiku, статті — enum, текст рахунку в промпті; без тексту — сам PDF вкладенням',
        {m: pl.model, en: pl.output_config.format.schema.properties.category.enum.length, txt: /Папір А4/.test(pl.messages[0].content) && /КАНЦТОВАРИ ×1/.test(pl.messages[0].content),
         doc: Array.isArray(plDoc.messages[0].content) && plDoc.messages[0].content[0].type}, {m: 'claude-haiku-5-5', en: 10, txt: true, doc: 'document'});
  const resp = (o) => ({content: [{type: 'text', text: JSON.stringify(o)}], usage: {input_tokens: 900, output_tokens: 40}});
  const L1 = K._catLlmParse(resp({category: 'канцтовари', alternative: 'ІГРАШКИ', confidence: 0.92, items: ['Папір А4', 'Конверти']}), OS);
  const L2 = K._catLlmParse(resp({category: 'ХОЗ.ТОВАРИ', alternative: 'РЕМОНТ', confidence: 0.55, items: ['Фарба біла', 'Валик']}), OS);
  check('стаття: відповідь ШІ', 'назва статті — як у файлі; поза списком / відмова — помилка (без статті)',
        {a: L1.cat + ' ' + L1.conf, bad: K._catLlmParse(resp({category: 'Розвиток', alternative: '', confidence: 1, items: []}), OS).ok, ref: K._catLlmParse({stop_reason: 'refusal', content: []}, OS).error},
        {a: 'КАНЦТОВАРИ 0.92', bad: false, ref: 'ШІ відмовив'});
  const dQ = K._catDecide(null, null, L2, ''), dE = K._catDecide(null, null, {ok: false, error: 'нема ANTHROPIC_API_KEY'}, 'КАНЦТОВАРИ');
  check('стаття: рішення', 'правило → історія → ШІ ≥ 0,75; 0,55 — питання «X чи Y»; без ШІ — з підпису',
        {r: K._catDecide({cat: 'РЕМОНТ', src: 'правило: позиція'}, {cat: 'ХОЗ.ТОВАРИ', share: 1, n: 5, scope: 'локація'}, L1, '').cat,
         h: K._catDecide(null, {cat: 'ХОЗ.ТОВАРИ', share: 0.83, n: 6, scope: 'локація'}, null, '').src, l: K._catDecide(null, null, L1, '').cat,
         q: dQ.cat + '|' + dQ.ask.join(' / '), e: dE.cat + ' · ' + dE.src},
        {r: 'РЕМОНТ', h: 'історія 83% з 6 (локація)', l: 'КАНЦТОВАРИ', q: '|ХОЗ.ТОВАРИ / РЕМОНТ', e: 'КАНЦТОВАРИ · підпис (нема ANTHROPIC_API_KEY)'});
  check('стаття: питання в групі «Банк»', 'текст «[позиції] — X чи Y?»; відповідь «2», «ремонт», «канц», «так» на одну статтю; незрозуміле — порожньо',
        {t: K._catQuestionText('301', 'ТОВ «Епіцентр К»', 2450, L2.items, dQ.ask).split('\n')[1],
         a2: K._catAnswerParse('2', dQ.ask, OS), ar: K._catAnswerParse('Ремонт.', dQ.ask, OS), ak: K._catAnswerParse('канц', dQ.ask, OS),
         y: K._catAnswerParse('так', ['КАНЦТОВАРИ'], OS), y2: K._catAnswerParse('так', dQ.ask, OS), x: K._catAnswerParse('не знаю', dQ.ask, OS)},
        {t: 'Підкажіть, будь ласка, до якої статті віднести <b>Фарба біла, Валик</b>: ХОЗ.ТОВАРИ чи РЕМОНТ?', a2: 'РЕМОНТ', ar: 'РЕМОНТ', ak: 'КАНЦТОВАРИ', y: 'КАНЦТОВАРИ', y2: '', x: ''});
}

// ── v7.563: експорт допів під локом + перерахунок після видалення (Голосієво, дубль Лего 28.10, +340 у трьох дітей) ──
{
  // v7.594: взаємовиключення експортів — прапорець DOP_EXP_BUSY у ScriptProperties (ScriptLock — лише на мить), зайнято → черга
  const st = {waits: 0, flushed: 0}, PR = {};
  const LS = {getScriptLock: () => ({tryLock(){ st.waits++; return true; }, releaseLock(){}})};
  const PS = {getScriptProperties: () => ({getProperty: (k) => (k in PR ? PR[k] : null), setProperty: (k, v) => { PR[k] = String(v); }, deleteProperty: (k) => { delete PR[k]; }})};
  const SA = {flush(){ st.flushed++; }};
  const W = new Function('LockService', 'SpreadsheetApp', 'PropertiesService', 'Utilities', 'ScriptApp', 'Logger',
    ['var _DOP_EXP_LOCKED = false; function _ownerNew(){ return false; }', src.match(/\nvar DOP_EXP_MUTEX_KEY[^\n]*\n/)[0], fn('_dopMutexTry'), fn('_dopMutexRelease'), fn('_dopQueueAdd'), fn('_dopQueueEnsureTrigger'), fn('_dopExpLocked'), fn('_dopRecalcTargets')].join('\n') +
    '\nreturn {_dopExpLocked, _dopRecalcTargets};')(LS, SA, PS, {sleep(){}}, {getProjectTriggers: () => [{getHandlerFunction: () => 'dopExportQueueRun'}]}, {log(){}});
  const busy = () => !!PR.DOP_EXP_BUSY;
  // модель експорту: клітинка = (клітинка − журнал) + сума відміток; журнал = сума. Читання й запис — усередині core.
  const world = {cell: 2810 + 340, journal: 2810 + 340, marks: 2810};   // стан, коли дубль уже знято, а клітинка/журнал бачили його
  const core = (p) => { const held = busy(), base = world.cell - world.journal;
    if (!p.dryRun){ world.cell = base + world.marks; world.journal = world.marks; }
    if (p.nested) W._dopExpLocked({}, (q) => ({ok: true, held: busy()}));
    return {ok: true, held: held}; };
  const r1 = W._dopExpLocked({loc: 'Голосієво'}, core);
  const waits1 = st.waits;
  const rN = W._dopExpLocked({nested: true}, core);
  const waitsN = st.waits;
  const rD = W._dopExpLocked({dryRun: true}, core);
  PR.DOP_EXP_BUSY = String(Date.now()); const rT = W._dopExpLocked({loc: 'Голосієво', year: 2026, month: 10, _waitMs: 0}, core); delete PR.DOP_EXP_BUSY;
  check('допи: експорт під прапорцем', 'прогін — під DOP_EXP_BUSY (вкладений Payment+Salary не бере вдруге), dryRun без прапорця, зайнято — у черзі (не LOCK_TIMEOUT); після прогону клітинка = сума відміток',
        {held: r1.held, waits: waits1, nestedWaits: waitsN - waits1, dryHeld: rD.held, busy: rT.code, inQ: 'DOPQ|Голосієво|2026|10' in PR, released: busy(), cell: world.cell},
        {held: true, waits: 1, nestedWaits: 1, dryHeld: false, busy: 'QUEUED', inQ: true, released: false, cell: 2810});
  const snaps = [{loc: 'Голосієво', date: '2026-10-28', child: 'Бучковський Лука'}, {loc: 'Голосієво', date: '2026-10-28', child: 'Благовісна Аліса'},
                 {loc: 'Голосієво', date: '2026-10-28', child: 'Ковальчук Соломія'}, {loc: 'Голосієво', date: '2026-11-02'}, {loc: 'Позняки', date: '2026-10-30'}, {loc: '', date: '2026-10-01'}];
  check('допи: що перерахувати після видалення', 'локація × місяць відмітки, без повторів (три видалені Лего 28.10 — один перерахунок жовтня)',
        {t: W._dopRecalcTargets(snaps).map((x) => x.loc + ' ' + x.year + '-' + x.month)},
        {t: ['Голосієво 2026-10', 'Голосієво 2026-11', 'Позняки 2026-10']});
}

// ── v7.564: дубль відмітки допів — той самий ключ попри регістр, пробіли, апострофи й формат дати ──
{
  const D = new Function([varLine('_APOSTROPHES'), fn('_nameFold'), fn('_nameFoldTight'), fn('_journalNormName'), fn('_attDateFast'), fn('_attDateISO'), fn('_attDupKey')].join('\n') +
    '\nreturn {_attDupKey};')();
  const k = (d, c, a, l) => D._attDupKey(d, c, a, 'Europe/Kiev', l);
  const base = k('2026-10-28', 'Ковальчук Соломія', 1, 'Голосієво');
  check('допи: ключ дубля відмітки', 'дата + локація + дитина + заняття; «Сук  Лера» / «сук лера» / нерозривний пробіл / Кар’єрна — те саме; інший доп, дата чи садок — ні',
        {same: [k('2026-10-28', ' ковальчук  Соломія ', 1, 'Голосієво'), k('2026-10-28', 'Ковальчук Соломія', '1', 'Голосієво')].every((x) => x === base),
         suk: k('2026-07-07', 'Сук  Лера', 7, "Кар'єрна") === k('2026-07-07', 'сук лера', 7, 'Кар’єрна'),
         otherAct: k('2026-10-28', 'Ковальчук Соломія', 2, 'Голосієво') === base,
         otherDate: k('2026-10-21', 'Ковальчук Соломія', 1, 'Голосієво') === base,
         otherLoc: k('2026-10-28', 'Ковальчук Соломія', 1, 'Позняки') === base},
        {same: true, suk: true, otherAct: false, otherDate: false, otherLoc: false});
}

// ── v7.565: унікальні № відміток, видалення з перевіркою, заморожені червень–вересень 2026 ──
{
  const R = new Function([varLine('_APOSTROPHES'), fn('_nameFold'), fn('_nameFoldTight'), fn('_journalNormName'), fn('_attDateFast'), fn('_attDateISO'),
    fn('_attNextIdFrom'), fn('_attRenumberPlan'), fn('_attDelMismatch')].join('\n') + '\nreturn {_attNextIdFrom, _attRenumberPlan, _attDelMismatch};')();
  // реальні повтори: №165 у трьох дітей Борщагівки, №166 у двох; останній рядок аркуша — старий №2 (звідси й повтори)
  const col = [[1], [2], [165], [165], [165], [166], [166], [500], [''], [2]];
  const plan = R._attRenumberPlan(col, 0);
  check('відмітки: перенумерація повторів', 'перший рядок лишає №, решта — max+1…; порожній № теж; новий № = max колонки, а не № останнього рядка + 1',
        {plan: plan.map((q) => q.from + '→' + q.to), next: R._attNextIdFrom(col, 0), hwm: R._attNextIdFrom(col, 900)},
        {plan: ['165→501', '165→502', '166→503', '0→504', '2→505'], next: 501, hwm: 901});
  const row = [19525, '2026-10-28', 'Голосієво', 'Preschool', 'Бучковський Лука', 1, 'Лего', 340, 'vyhovatel', ''];
  const tz = 'Europe/Kiev';
  check('відмітки: видалення лише № + перевірка', 'збіг дитини, дати й заняття — видаляємо; інша дитина / дата / заняття чи без перевірки — ні',
        {ok: R._attDelMismatch(row, {child: 'бучковський  лука', date: '2026-10-28', activityId: 1}, tz),
         kid: /дитина «Бучковський Лука», а не «Благовісна Аліса»/.test(R._attDelMismatch(row, {child: 'Благовісна Аліса', date: '2026-10-28', activityId: 1}, tz)),
         date: /дата 2026-10-28, а не 2026-10-21/.test(R._attDelMismatch(row, {child: 'Бучковський Лука', date: '2026-10-21', activityId: 1}, tz)),
         act: /заняття «Лего» \(#1\), а не #7/.test(R._attDelMismatch(row, {child: 'Бучковський Лука', date: '2026-10-28', activityId: 7}, tz)),
         none: /оновіть сторінку/.test(R._attDelMismatch(row, {}, tz))},
        {ok: '', kid: true, date: true, act: true, none: true});
  const C = new Function('SpreadsheetApp', ['var _CLOSED_SET_MEMO = null;', varBlock('FROZEN_MONTHS'), fn('_isFrozenMonth'), fn('_closedMonthsSet'), fn('_isMonthClosed'),
    fn('_closedMonthError'), 'function _getClosedMonthsSheet(){ return null; }'].join('\n') + '\nreturn {_isMonthClosed, _closedMonthError};')({});
  check('заморожені місяці', 'червень–вересень 2026 закриті завжди (навіть без рядка в «Закриті_Місяці»), травень і жовтень — ні; помилка FROZEN_MONTH',
        {m: [5, 6, 7, 8, 9, 10].map((m) => C._isMonthClosed(2026, m)), y27: C._isMonthClosed(2027, 6), code: C._closedMonthError(2026, 9).code},
        {m: [false, true, true, true, true, false], y27: false, code: 'FROZEN_MONTH'});
}

// ── v7.566: звірка, «вже внесено» — на кого внесено (Школа 228, К3_транз.рахунок, листопад) ──
{
  const Ut = {formatDate: (d) => '19.11.2026 08:13'};
  const Z = new Function('Utilities', 'trim', [fn('_rcLazyAt'), fn('_rcAppliedByRef'), fn('_rcColKind')].concat(src.indexOf('\nfunction _rcSplitBase(') >= 0 ? [varLine('RC_SPLIT_COL'), fn('_rcSplitBase')] : []).join('\n') + '\nreturn {_rcAppliedByRef, _rcColKind};')(Ut, (x) => String(x == null ? '' : x).trim());
  const H = ['Коли','Ким','Локація','IBAN','Дата платежу','Референс','Платник','Дитина','Рядок','Місяць','Колонка','Сума','Було','Стало','Ключ дедупу'];
  const L = (ref, child, row, col, amt, key) => [new Date(), 'Мельніченко Ірина (CFO)', 'Школа 228', 'UA72…925', '02.11.2026', ref, 'K3_транз.рахунок платежі BP 3500306', child, row, 11, col, amt, 0, amt, key === undefined ? 'REF|' + ref : key];
  const A = Z._rcAppliedByRef([H,
    L('D3K1QB2A9Y1E3B.P', 'Сухина Міна (2 клас)', 120, 'BA', 17000),            // кандидатів за платником 0 — раніше просто «вже внесено»
    L('D3K5QB3A9ZYZFC.P', 'Шихов Ігор', 88, 'BA', 2100),                        // двоє Шихових у кандидатах
    L('SPLIT1', 'Терещук Максим', 90, 'BA', 9000), L('SPLIT1', 'Терещук Лука', 91, 'BA', 8000),   // один платіж на двох дітей
    L('NOKID', '', 0, '', 500)]);
  check('звірка: на кого вже внесено', 'дитина, рядок, місяць, колонка з «Звірки_Платежів» за референсом; кілька дітей — усі; без дитини видно; колонка → навч / вступ / доп',
        {suh: A['D3K1QB2A9Y1E3B.P'].map((e) => e.child + ' р.' + e.row + ' міс.' + e.month + ' ' + e.col),
         split: A['SPLIT1'].map((e) => e.child + ' ' + e.amount), nokid: A['NOKID'].length + ':' + A['NOKID'][0].child,
         kinds: [Z._rcColKind(52, 52), Z._rcColKind(53, 52), Z._rcColKind(54, 52), Z._rcColKind(55, 52), Z._rcColKind(10, -1)]},
        {suh: ['Сухина Міна (2 клас) р.120 міс.11 BA'], split: ['Терещук Максим 9000', 'Терещук Лука 8000'], nokid: '1:',
         kinds: ['навч', 'вступ', 'доп', '', '']});
}

// ── v7.567: примітки-розшифровки (Payment / OPEX / Salary) ──
{
  const N = new Function([varLine('NOTE_TAG'), varLine('NOTE_USER_SEP'), fn('_noteRound'), fn('_noteMoney'), fn('_noteDay'), fn('_noteCompose'),
    fn('_noteMerge'), varLine('NOTE_ENTRY_HDR'), fn('_noteParts'), fn('_noteBuild'), fn('_noteDopLines'), fn('_noteIban4'), fn('_noteJoin'), fn('_recParseDate'), fn('_kyivYear'), fn('_opYear'), fn('_rcTargetYear'), fn('_notesDirtyKeys')].join('\n') +
    '\nreturn {_noteMoney, _noteDay, _noteCompose, _noteMerge, _noteDopLines, _noteIban4, _noteJoin, _notesDirtyKeys};')();
  // Ткаченко Вікторія (Позняки): «Бюджет доп» листопада = відмітки жовтня 6 030
  const tk = [['Арт', 370, '2026-10-01'], ['Логопед', 650, '2026-10-02'], ['Логопед', 650, '2026-10-06'], ['Лего', 370, '2026-10-08'], ['Театр', 500, '2026-10-19'],
    ['Гончарство', 400, '2026-10-20'], ['Логопед', 650, '2026-10-20'], ['Логопед', 650, '2026-10-22'], ['Лего', 370, '2026-10-22'], ['Логопед', 650, '2026-10-27'],
    ['Гончарство', 400, '2026-10-27'], ['Лего', 370, '2026-10-29']].map((x) => ({activityName: x[0], price: x[1], date: x[2]}));
  const dl = N._noteDopLines(tk);
  const ok = N._noteCompose('Ткаченко Вікторія, бюджет допів, листопад', dl, 6030);
  const man = N._noteCompose('Ткаченко Вікторія, бюджет допів, листопад', dl, 5380);
  check('примітки: бюджет допів', 'заняття × ціна з датами; сума сходиться — без «вручну», не сходиться — останній рядок «− вручну 650»',
        {head: ok.split('\n')[0], lego: dl.find((l) => /^Лего/.test(l.text)).text, logo: dl.find((l) => /^Логопед/.test(l.text)).text,
         okLast: ok.split('\n').slice(-1)[0], manLast: man.split('\n').slice(-1)[0]},
        {head: 'ⓘ Ткаченко Вікторія, бюджет допів, листопад: 6 030', lego: 'Лего: 3 × 370 = 1 110 (08, 22, 29.10)', logo: 'Логопед: 5 × 650 = 3 250 (02, 06, 20, 22, 27.10)',
         okLast: 'Гончарство: 2 × 400 = 800 (20, 27.10)', manLast: '− вручну 650'});
  const pay = N._noteCompose('Бучковський Лука, оплата допів, листопад', [{text: N._noteJoin([N._noteDay('02.11.2026'), N._noteMoney(2810), 'Бучковський Георгій Валерійович', N._noteIban4('UA72 3052 9900 0002 6000 0462 0592 5')]), amount: 2810}], 2810);
  const sal = N._noteCompose('Іванова Олена, нараховано, листопад', [{text: 'ставка за карткою: 18000', amount: 0, noSum: true}, {text: 'допи: 8 занять, 40 відміток → 4 000', amount: 4000},
    {text: 'Виплачено:', noSum: true, tail: true}, {text: '  05.11 · 10 000 · карта …1234 · відомість №7', amount: 10000, noSum: true, tail: true}], 22000);
  check('примітки: оплата, Salary, нуль', 'оплата — дата · сума · платник · рахунок; Salary — «вручну» перед блоком «Виплачено»; порожня клітинка без рядків — без примітки',
        {pay: pay.split('\n')[1], sal: sal.split('\n'), empty: N._noteCompose('x', [], 0), plus: N._noteCompose('x', [{text: 'a', amount: 100}], 150.5).split('\n').pop()},
        {pay: '02.11 · 2 810 · Бучковський Георгій Валерійович · рах. …5925', empty: '', plus: '+ вручну 50,50',
         sal: ['ⓘ Іванова Олена, нараховано, листопад: 22 000', 'ставка за карткою: 18000', 'допи: 8 занять, 40 відміток → 4 000', '+ вручну 18 000', 'Виплачено:', '  05.11 · 10 000 · карта …1234 · відомість №7']});
  const ours1 = 'ⓘ Лего, листопад: 340', ours2 = 'ⓘ Лего, листопад: 680';
  check('примітки: ручна примітка не губиться', 'наша частина першою, ручна — після «✎»; оновлення міняє лише нашу; прибрали нашу — лишається ручна',
        {first: N._noteMerge('домовились з мамою', ours1), upd: N._noteMerge(N._noteMerge('домовились з мамою', ours1), ours2), del: N._noteMerge(ours1 + '\n\n✎ домовились з мамою', ''), plain: N._noteMerge(ours1, ours2)},
        {first: 'ⓘ Лего, листопад: 340\n\n✎ домовились з мамою', upd: 'ⓘ Лего, листопад: 680\n\n✎ домовились з мамою', del: 'домовились з мамою', plain: ours2});
  check('примітки: що оновити після запису', 'звірка → Payment місяця платежу; експорт допів → Payment і Salary наступного місяця; OPEX — по рядках; dryRun і помилка — нічого',
        {rec: N._notesDirtyKeys('reconcileApply', {items: [{date: '02.11.2026'}, {month: 10}]}, {ok: true, loc: 'Позняки'}),
         exp: N._notesDirtyKeys('exportAttendance', {loc: 'Голосієво', month: 11, year: 2026}, {ok: true}),
         opex: N._notesDirtyKeys('opexAddExpenses', {loc: 'Тичини', month: 11, year: 2026, items: [{category: 'КАНЦТОВАРИ'}, {skip: true}, {loc: 'Оранж', month: 10}]}, {ok: true}),
         dry: N._notesDirtyKeys('addLocPaymentDop', {loc: 'Позняки', month: 11, dryRun: true}, {ok: true}).length, bad: N._notesDirtyKeys('cashAdd', {}, {ok: false}).length},
        {rec: ['payment|Позняки|2026|11', 'payment|Позняки|2026|10'], exp: ['payment|Голосієво|2026|12', 'salary|Голосієво|2026|12'],
         opex: ['opex|Тичини|2026|11', 'opex|Оранж|2026|10'], dry: 0, bad: 0});
}

// ── v7.569: бот рахунків — супергрупа, гілки, «✅ Оплачено ДД.ММ — сума» ──
{
  const I = new Function([fn('_invChatResolve'), fn('_invPaidText'), fn('_invPaidParams'), fn('_invTopicLocOf')].join('\n') +
    '\nreturn {_invChatResolve, _invPaidText, _invPaidParams, _invTopicLocOf};')();
  const LOCS = ['Тичини', 'Осокорки', 'Позняки', "Кар'єрна", 'Голосієво', 'Пуща', 'Оранж', 'Борщагівка', 'Бровари', 'Кругла', 'Бігова',
    "Школа Кар'єрна", 'Школа Осокорки', 'Школа 228', 'Житомир', 'Манхетен (Благо)', 'Нац.Гвардії (Благо)', 'Хіміків (Благо)'];
  const L = (n) => I._invTopicLocOf(n, LOCS);
  check('рахунки: стара група → супергрупа', 'заявки зі старим chat_id (-5142518705) ідуть у нову групу; відповідь у гілку, на повідомлення з рахунком, зникло — без відповіді',
        {chat: I._invChatResolve('-5142518705', {'-5142518705': '-1004472189929'}), same: I._invChatResolve('-1004472189929', {'-5142518705': '-1004472189929'}),
         p: I._invPaidParams('377', '12'), g: I._invPaidParams(120, '')},
        {chat: '-1004472189929', same: '-1004472189929',
         p: {reply_parameters: {message_id: 377, allow_sending_without_reply: true}, message_thread_id: 12}, g: {reply_parameters: {message_id: 120, allow_sending_without_reply: true}}});
  check('рахунки: текст «оплачено»', '«✅ Оплачено ДД.ММ — сума»: ціле без копійок, копійки через кому',
        {a: I._invPaidText('18.11.2026', 5500), b: I._invPaidText('19.11.2026', 11595.83), c: I._invPaidText('17.11.2026', 481), z: I._invPaidText('17.11.2026', 0)},
        {a: '✅ Оплачено 18.11 — 5 500', b: '✅ Оплачено 19.11 — 11 595,83', c: '✅ Оплачено 17.11 — 481', z: '✅ Оплачено 17.11'});
  check('рахунки: гілка → локація', 'однозначна назва → локація; «Школа Осокорки» не плутається з «Осокорки»; неоднозначне чи незнайоме — без локації',
        {t: L('Тичини').loc, s: L('Школа Осокорки').loc, o: L('Осокорки').loc, k: L("Кар'єрна садок").loc, m: L('Манхетен').loc,
         amb: L('Осокорки сад і школа').loc, gen: L('Загальна').loc, ofc: L('Офіс').why},
        {t: 'Тичини', s: 'Школа Осокорки', o: 'Осокорки', k: "Кар'єрна", m: 'Манхетен (Благо)', amb: '', gen: '', ofc: 'не знайдено локації'});
}

// ── v7.570: «оплачено» — повний текст і гілка локації ──
{
  const Q = new Function([fn('_invPaidTextFull'), fn('_invLocThreads'), fn('_invPaidRoute')].join('\n') + '\nreturn {_invPaidTextFull, _invLocThreads, _invPaidRoute};')();
  const full = Q._invPaidTextFull({dmy: '18.11.2026', loc: 'Тичини', supplier: 'ТОВ «Епіцентр К»', amount: 5500, caption: 'Тичини\nканцтовари  для групи', number: '301'});
  const map = {'2': {name: 'Осокорки сад', loc: 'Осокорки', why: 'назва містить локацію'}, '4': {name: 'Тичини', loc: 'Тичини', why: 'назва = локація'},
    '5': {name: 'Карʼєрна', loc: "Кар'єрна", why: 'назва = локація'}, '14': {name: 'Кухня Карʼєрна', loc: "Кар'єрна", why: 'назва містить локацію'}, '12': {name: 'Осокорки школа', loc: '', why: 'неоднозначно'}};
  const lt = Q._invLocThreads(map);
  check('рахунки: повне «оплачено»', '«✅ Оплачено ДД.ММ — Локація — Контрагент — сума ₴ — опис / № рахунку»; без опису й номера — видно, чого бракує',
        {full: full, bare: Q._invPaidTextFull({dmy: '17.11.2026', amount: 481.5})},
        {full: '✅ Оплачено 18.11 · Тичини · ТОВ «Епіцентр К» · 5 500 ₴ · Тичини канцтовари для групи, рахунок № 301',
         bare: '✅ Оплачено 17.11 · локація ? · контрагент ? · 481,50 ₴ · без опису'});
  check('рахунки: куди писати «оплачено»', 'у гілці — відповіддю в ній; із загальної (до гілок) — у гілку локації без відповіді; Кар\'єрна — основна гілка, не «Кухня»; без гілки локації — загальна відповіддю',
        {lt: lt, inThread: Q._invPaidRoute({messageId: 160, threadId: '4', loc: 'Тичини'}, lt), general: Q._invPaidRoute({messageId: 596, threadId: '', loc: 'Осокорки'}, lt),
         kar: Q._invPaidRoute({messageId: 601, threadId: '', loc: "Кар'єрна"}, lt), none: Q._invPaidRoute({messageId: 794, threadId: '', loc: 'Школа 228'}, lt)},
        {lt: {'Осокорки': '2', 'Тичини': '4', "Кар'єрна": '5'}, inThread: {thread: 4, reply: 160}, general: {thread: 2, reply: 0},
         kar: {thread: 5, reply: 0}, none: {thread: 0, reply: 794}});
}

// ── v7.571: «оплачено» — локація (гілка → відправник → рахунок оплати) і контрагент із виписки ──
{
  const W = new Function([fn('_invSenderLocs'), fn('_invPickLoc'), fn('_invSupplierFromRefs'), fn('_invTopicLocFromMap'), fn('_invSupGeneric')].join('\n') +
    '\nreturn {_invSenderLocs, _invPickLoc, _invSupplierFromRefs, _invTopicLocFromMap, _invSupGeneric};')();
  const H = ['invoice_id', 'від кого', 'локація'];
  const v = [H, [1, '@mkidsBrovary', 'Бровари'], [2, '@mkidsBrovary', 'Бровари'], [3, '@mkidsBrovary', ''], [4, '@Ira_Melnichenk0', 'Тичини'], [5, '@Ira_Melnichenk0', 'Пуща'],
    [6, 'm.Kids Пуща-Водиця', 'Пуща'], [7, 'Ольга', 'Позняки'], [8, 'Ольга', 'Позняки'], [9, 'Ольга', 'Кухня Карʼєрна (не локація)']];
  const SL = W._invSenderLocs(v, H);
  const IB = {'UA093052990000026000010124708': ['Бровари'], 'UA723052990000026000046205925': ['Школа 228'], 'UA111': ['Осокорки', 'Школа Осокорки']};
  const P = (x) => W._invPickLoc(x, SL, IB);
  check('рахунки: локація для «оплачено»', 'гілка → відправник (усі його заявки — одна локація, ≥ 2) → рахунок оплати (IBAN однієї локації); CFO і спільний рахунок — «?»',
        {sl: SL, th: P({threadLoc: 'Тичини', sender: '@mkidsBrovary'}), snd: P({sender: '@mkidsBrovary', iban: 'UA723052990000026000046205925'}),
         iban: P({sender: '@Ira_Melnichenk0', iban: 'UA72 3052 9900 0002 6000 0462 0592 5'}), shared: P({sender: '@Ira_Melnichenk0', iban: 'UA111'}), one: P({sender: 'm.Kids Пуща-Водиця'})},
        {sl: {'@mkidsBrovary': 'Бровари', 'Ольга': 'Позняки'}, th: {loc: 'Тичини', src: 'гілка'}, snd: {loc: 'Бровари', src: 'відправник'},
         iban: {loc: 'Школа 228', src: 'рахунок оплати'}, shared: {loc: '', src: ''}, one: {loc: '', src: ''}});
  const BP = {'JBKLQBJOF7VNX2.1': {name: 'ФОП  Ковальчук   Ігор'}, 'B2': {name: ''}};
  check('рахунки: контрагент із виписки', 'отримувач за matched_ref; кілька референсів — перший відомий; гілка кухні лишається міткою кухні',
        {one: W._invSupplierFromRefs('JBKLQBJOF7VNX2.1', BP), multi: W._invSupplierFromRefs('B2+JBKLQBJOF7VNX2.1', BP), none: W._invSupplierFromRefs('', BP),
         kitchen: W._invTopicLocFromMap({'14': {loc: 'Кухня Карʼєрна (не локація)'}}, '14.0')},
        {one: 'ФОП Ковальчук Ігор', multi: 'ФОП Ковальчук Ігор', none: '', kitchen: 'Кухня Карʼєрна (не локація)'});
  check('рахунки: загальне слово замість контрагента', '«Замовник», «Одержувач», голе «ФІЗИЧНА ОСОБА ПІДПРИЕМЕЦЬ» / «Товариство з обмеженою відповідальністю» — беремо отримувача з виписки; справжня назва лишається',
        {g: ['Замовник', 'Одержувач', 'ФІЗИЧНА ОСОБА ПІДПРИЕМЕЦЬ', 'Товариство з обмеженою відповідальністю', ''].map(W._invSupGeneric),
         real: ['ФОП Чаус Я.О.', 'ТОВ "Броварський ЗБК"', 'Назва ФОП Мельник Діана Олегівна'].map(W._invSupGeneric)},
        {g: [true, true, true, true, true], real: [false, false, false]});
}

// ── v7.572: примітки OPEX — читабельний формат ──
{
  const vv = (n) => /var [A-Z_]+ *=[\s\S]*?;\n/.exec(src.slice(src.indexOf('var ' + n + ' ')))[0];
  const W = new Function(['NOTE_TAG', 'NOTE_CYR', 'NOTE_LET', 'NOTE_LOC_SRC'].map(vv).join('\n') +
    ['_noteRound', '_noteDay', '_noteUah', '_noteWordRe', '_noteTitleWord', '_noteShortParty', '_notePartyOk', '_noteCleanCaption', '_noteComposeOpex', '_noteSortKey'].map(fn).join('\n') +
    '\nreturn {_noteShortParty, _notePartyOk, _noteCleanCaption, _noteComposeOpex};')();
  check('OPEX примітка: отримувач коротко', 'без ТОВ/ФОП/лапок/п/р/IBAN; ФОП-особа → Прізвище І.Б.; уламок OCR — не отримувач',
        {a: W._noteShortParty('ТОВ "Сервіс Про"'), b: W._noteShortParty('ФОП Григоришина Світлана Олександрівна'),
         c: W._noteShortParty('ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ "СЕРВІС ПРО"'), d: W._noteShortParty('Товариство з обмеженою відповідальністю "Гал Еко Трейд" п/р UA273006140000026000000000001'),
         e: W._noteShortParty('Фізична особа-підприємець Златова Ірина Володимирівна'), f: W._noteShortParty('ТОВ «СНС КЕЙТЕРИНГ»'),
         g: W._notePartyOk(W._noteShortParty('а, самовивозом, за наявності')), h: W._notePartyOk('Замовник')},
        {a: 'Сервіс Про', b: 'Григоришина С.О.', c: 'Сервіс Про', d: 'Гал Еко Трейд', e: 'Златова І.В.', f: 'СНС Кейтеринг', g: false, h: false});
  check('OPEX примітка: опис директора', 'без локації, @згадок, привітань, «прошу оплатити», назв файлів',
        {a: W._noteCleanCaption('Добрий день \nЖурнали брокеражу \nПуща \nДякую', 'Пуща'),
         b: W._noteCleanCaption('Дуже прошу оплатити цей рахунок @Ira_Melnichenk0 \nПослуга надана 20.10.', 'Тичини'),
         c: W._noteCleanCaption("Аптечка для укриття, Кар'єрна. З непередбачуваних", "Кар'єрна"),
         d: W._noteCleanCaption('Рахунок ТО_вікон_2a9fd8ed-686d-4197-b6f3-c0f7f015a9c4.pdf', 'Оранж'),
         e: W._noteCleanCaption('Сніданки 228', 'Школа 228'), f: W._noteCleanCaption('', 'Оранж'), g: W._noteCleanCaption('Осокорки, садочок\nСніданки\n@vldawq', 'Осокорки')},
        {a: 'Журнали брокеражу', b: 'Послуга надана 20.10', c: 'Аптечка для укриття, З непередбачуваних', d: '', e: 'Сніданки', f: '', g: 'Сніданки'});
  check('OPEX примітка: формат', 'СТАТТЯ · місяць · сума ₴; витрата — два рядки; цілі гривні; без опису — один рядок; «+ вручну» лише коли не сходиться',
        W._noteComposeOpex('Господарські товари', 'листопад', [
          {day: '12.11', sort: '1112', who: 'Сервіс Про', amount: 3200.4, desc: 'Госп. товари'},
          {day: '03.11', sort: '1103', who: 'Григоришина С.О.', amount: 1250.55, desc: ''}], 5450.95),
        'ⓘ ГОСПОДАРСЬКІ ТОВАРИ · листопад · 5 451 ₴\n\n03.11  Григоришина С.О. — 1 251 ₴\n12.11  Сервіс Про — 3 200 ₴\n       Госп. товари\n\n+ вручну 1 000 ₴');
  check('OPEX примітка: суми сходяться', 'різниця в копійках — без «вручну»; порожня стаття з нулем — без примітки',
        {a: W._noteComposeOpex('Вода', 'жовтень', [{day: '01.10', sort: '1001', who: 'Діана', amount: 700.2}], 700.2), b: W._noteComposeOpex('Вода', 'жовтень', [], 0)},
        {a: 'ⓘ ВОДА · жовтень · 700 ₴\n\n01.10  Діана — 700 ₴', b: ''});
}

// ── v7.573: назва з виписки «ФОРМА, НАЗВА» ──
{
  const vv = (n) => /var [A-Z_]+ *=[\s\S]*?;\n/.exec(src.slice(src.indexOf('var ' + n + ' ')))[0];
  const W = new Function(['NOTE_CYR', 'NOTE_LET'].map(vv).join('\n') + ['_noteWordRe', '_noteTitleWord', '_noteShortParty', '_notePartyOk'].map(fn).join('\n') +
    '\nreturn {_noteShortParty, _notePartyOk};')();
  check('OPEX примітка: форма власності перед комою', '«ОВВ, …» не дає «Овв»; «ТОВ, " БРОВАРСЬКИЙ ЗБК "» не дає порожньо → ЄДРПОУ',
        {a: W._noteShortParty('ОВВ, ГОЛОВНЕ УПРАВЛІННЯ ДЕРЖАВНОІ КАЗНАЧЕЙСЬКОІ СЛУЖБИ'), b: W._noteShortParty('ТОВ, " БРОВАРСЬКИЙ ЗБК "'),
         c: W._noteShortParty('ПРАТ, ФАРЛЕП-ІНВЕСТ'), d: W._noteShortParty('ТОВ, "КОМПАНІЯ ІННОВАЦІЙНИХ РІШЕНЬ"'), e: W._noteShortParty('Прокуда Н. Г. ФОП'), f: W._noteShortParty("ТОВ  'НОВА ПОШТА'"), g: W._noteShortParty("ТОВ 'УПРАВЛЯЮЧА КОМПАНІЯ 'КРІСТАЛ АВЕНЮ'"), h: W._notePartyOk(W._noteShortParty('ТОВ СТ')), i: W._noteShortParty("ФОП Кар'єрна Ірина")},
        {a: 'Головне Управління Державноі Казначейськоі Служби', b: 'Броварський ЗБК', c: 'Фарлеп-Інвест', d: 'Компанія Інноваційних Рішень', e: 'Прокуда Н. Г.', f: 'Нова Пошта', g: 'Управляюча Компанія Крістал Авеню', h: true, i: "Кар'єрна Ірина"});
}

// ── v7.575: податки до основного платежу ──
{ // v7.828: сторінка зарплати — податки й відомості
  const Z = new Function(['_pbIbanOk', '_pbPayBody', '_zpTaxBad', '_zpTaxState', '_zpPath'].map(fn).join('\n') + '\nreturn {bad:_zpTaxBad, st:_zpTaxState, path:_zpPath};')();
  const ib = (t) => 'UA' + String(98n - BigInt(t + '301000') % 97n).padStart(2, '0') + t, T = ib('8999980333139000000000001'), P = ib('3052990000026000000000001'), P2 = ib('3052990000026000000000002');
  const x = {payerAccount: P, recipientAccount: T, recipientCode: '12345678', recipientName: 'К', amount: '100.50', purpose: 'Сплата ПДФО за січень 2027', docNumber: 'Z270105A1'};
  check('v7.828 податки із зарплати: лише бюджет', 'не бюджет, чужий номер, велика сума — відмова', [Z.bad(x), Z.bad({...x, recipientAccount: P2}), Z.bad({...x, docNumber: 'R1'}), Z.bad({...x, amount: '300000.01'})].map(Boolean), [false, true, true, true]);
  check('v7.828 податки із зарплати: стан', 'той самий номер — уже набрано; інший — двійник; без відповіді — невідомо', [Z.st({ok: true}, 'A'), Z.st({state: 'дубль', was: '{"doc":"A","state":"збережено"}'}, 'A'), Z.st({state: 'дубль', was: '{"doc":"A","state":"надсилається"}'}, 'A'), Z.st({state: 'дубль', was: '{"doc":"B","state":"збережено"}'}, 'A'), Z.st({state: 'відмова'}, 'A'), Z.st({error: 'x'}, 'A')].map((r) => r.state), ['збережено', 'збережено', 'невідомо', 'двійник', 'відмова', 'відмова']);
  const d = ['Зарплата', '2027', '01 січень', 'Школа - Сад'];
  check('v7.828 відомості: куди класти', 'лише «Зарплата» → рік → місяць → локація', [Z.path({dir: d, name: 'а'}), Z.path({dir: ['Інше', ...d.slice(1)], name: 'а'}), Z.path({dir: d.slice(1), name: 'а'}), Z.path({dir: [...d.slice(0, 3), 'a/b'], name: 'а'}), Z.path({dir: d, name: ''})].map(Boolean), [true, false, false, false, false]);
}
if (src.indexOf('\nfunction _invSoonDue(') >= 0){ // v7.830: відповідь під рахунком за 1–2 хв
  const S = new Function('var INV_BATCH = 5;' + /\nvar INV_SOON_MS[^\n]*/.exec(src)[0] + '\n' + ['_invSoonDue', '_invRunFree', '_invMore', '_payLocLate'].map(fn).join('\n') + ';return {_invSoonDue, _invRunFree, _invMore, _payLocLate};')(), now = 1e12;
  check('v7.830 швидка відповідь: коли запускати', 'лише замовлене й коли настав час; два проходи одночасно — ні; обірваний прохід не блокує назавжди',
    [S._invSoonDue(null, now, now), S._invSoonDue(String(now + 1), now, now), S._invSoonDue(String(now - 5), now, now), S._invSoonDue(String(now - 5), now, now - 90000), S._invRunFree(null, now), S._invRunFree(String(now - 60000), now), S._invRunFree(String(now - 400000), now)], [false, false, true, false, true, false, true]);
  check('v7.830 швидка відповідь: продовження', 'повна пачка, невдале читання або недороблені платежі — ще прохід; вхолосту — ні',
    [S._invMore(null, null), S._invMore({processed: 1, items: [{ok: true}]}, {done: 1, left: 0}), S._invMore({processed: 5}, null), S._invMore({processed: 1, more: true}, null), S._invMore({processed: 1, items: [{ok: false}]}, null), S._invMore(null, {done: 3, left: 2}), S._invMore(null, {done: 0, left: 2})], [false, false, true, true, true, true, false]);
  const w = {st: 'стоїть', why: 'не ясно, з якого рахунку «ТОВ Приклад» платити: не вказано локацію'};
  check('v7.830 локацію дописали пізніше', 'перевіряємо знову лише такий рахунок', [S._payLocLate(w, 'Пуща'), S._payLocLate(w, ''), S._payLocLate({st: 'стоїть', why: 'інше'}, 'Пуща'), S._payLocLate({st: 'збережено', why: w.why}, 'Пуща'), S._payLocLate(null, 'Пуща')], [true, false, false, false, false]);
  { const src = ['_nameFold', '_nameFoldTight', '_journalNormName', '_dopAnKid', '_kidLoose', '_kidSurname', '_levSalary', '_numberedKid', '_numberedKidTwin'].map(fn).join('\n');
    const N = new Function(varLine('_APOSTROPHES') + '\n' + varLine('_INV_HOMOGLYPH') + '\n' + src + '\nreturn {k:_numberedKid, t:_numberedKidTwin};')();
    check('v7.835 імʼя з номером', 'картку заводимо для «Прізвище Імʼя 727»; не для «Саврасні 2», одного слова, дужок чи двох прізвищ; схожа картка — не дублюємо; рідні брати — різні діти',
      {ok: N.k('Тестова Злата 727'), sur: !!N.k('Бронська Анна 727'), bad: ['Саврасні 2', 'Саврасні 721', 'Тестова Еліна 712(713)', 'Перша/Друга Анна 700', 'Тестова Злата', 'Тестова Анна 2', 'Знижка Працівникам 202', 'Фонд Розвитку 2026', 'денна група 701'].map(N.k),
       plain: N.t('Тестова Злата', ['Тестова Злата 727']), plain0: N.t('Тестова Злата', ['Тестова Зоя 727', 'Тестова Злата Марія']), two: N.t('Гнатюк Захар 726', ['Гнатюк Захра']), order: N.t('Гнатюк Захар 726', ['Захар Гнатюк']),
       num: N.t('Гнатюк Захар 726', ['Гнатюк Захар 621']), typo: N.t('Коровенко Ян 724', ['Коорвенко Ян 724']), one: N.t('Коровенко Ян 724', ['Корвенко Ян']), tail: N.t('Гнатюк Марко 701', ['Гнатюк Марко(Леонов)']),
       sib: N.t('Гнатюк Макар 701', ['Гнатюк Захар 702', 'Гнатюк Анна 703']), same: N.t('Тестова Софія 717', ['Інший Максим 717']), none: N.t('Тестова Злата 727', [])},
      {ok: {base: 'Тестова Злата', num: '727'}, sur: true, bad: [null, null, null, null, null, null, null, null, null], plain: 'Тестова Злата 727', plain0: '', two: 'Гнатюк Захра', order: 'Захар Гнатюк', num: 'Гнатюк Захар 621', typo: 'Коорвенко Ян 724', one: 'Корвенко Ян', tail: 'Гнатюк Марко(Леонов)', sib: '', same: '', none: ''}); }
  { const G = new Function('var GUARD_SEEN_MAX_H = 120;\n' + fn('_guardSeenState') + '\n' + fn('_guardSeenSeed') + '\nreturn {st:_guardSeenState, seed:_guardSeenSeed};')(), h = 3600000, n = 1000 * h;
    check('v7.834 нічна перевірка: сигнал', 'три ночі на коло — не тривога; понад 5 діб — тривога; без позначок рахуємо від старту; нова локація — від сьогодні, закрита прибирається',
      [G.st({A: n - 70 * h, B: n - 5 * h}, ['A', 'B'], n, 0), G.st({A: n - 130 * h, B: n}, ['A', 'B'], n, 0).stuck, G.st({}, ['A'], n, n - 130 * h).stuck, G.st({}, ['A'], n, n - 2 * h).stuck, G.seed({A: 5, X: 1}, ['A', 'C'], 9)],
      [{stuck: false, oldest: 'A', hours: 70}, true, true, false, {A: 5, C: 9}]); }
  { const H = new Function(fn('_payHuman') + '\nreturn _payHuman;')();
    check('v7.833 причина людськими словами', 'IBAN не плутається з номером документа; довгі коди й рахунки приховано; прохання ввічливе',
      [H('у рахунку не видно: IBAN'), /\d{8}/.test(H('код отримувача 1234567890 не проходить контрольну цифру')), H('банк відмовив, наберіть вручну'), H('')],
      ['У рахунку не видно: IBAN (номер банківського рахунку)', false, 'Банк відмовив, наберіть, будь ласка, вручну', '']); }
  check('v7.830 не рахунок', 'бот відповідає, а не мовчить; причина без локації — та сама, яку шукаємо', [/ss = x\.skip \? 'стоїть' : 'витяг'/.test(fn('_payAutoSweep')), /': не вказано локацію'/.test(fn('_payDecide')), /sh\.appendRow\(row\);[\s\S]*_invSoon\(\)/.test(fn('tgInvoiceWebhook')), /finally \{ P\.deleteProperty\('INV_RUN'\)/.test(fn('_invoiceQueueTick__impl'))], [true, true, true, true]);
}
{ // v7.826: оренда у фізособи — ПДФО і військовий збір окремими платежами
  const R = new Function(['_pbIbanOk', '_payTreasuryPick', '_payRentTax', '_payKop', '_payTaxDue'].map(fn).join('\n') + '\nreturn {pick:_payTreasuryPick, tax:_payRentTax, due:_payTaxDue};')();
  const ib = (t) => 'UA' + String(98n - BigInt(t + '301000') % 97n).padStart(2, '0') + t, A1 = ib('8999980333139000000000001'), A2 = ib('8999980313121000000000002'), A3 = ib('8999980333139000000000003');
  const t = (o, a, d, x) => Object.assign({OSND: o, AUT_CNTR_ACC: a, AUT_CNTR_CRF: '12345678', AUT_CNTR_NAM: 'К', DAT_OD: d, TRANTYPE: 'D'}, x);
  const tre = R.pick([t('ПДФО за жовтень', A3, '20.12.2026'), t('ПДФО за оренду САВКА', A1, '10.12.2026'), t('ВЗ. за оренду', A2, '10.12.2026'), t('ПДФО оренда', A3, '21.12.2026', {TRANTYPE: 'C'})]);
  const rent = {gross: 4968750, net: 4471876, what: 'Оренда приміщення за січень 2027 року', doc: 'рах. № 7'}, r = R.tax(rent, {payerAccount: 'P'}, 'САВКА МАРТА ІВАНІВНА', tre, 900);
  check('v7.826 податки з оренди: рахунки Казначейства', 'з останнього такого самого платежу; зарплатний податок і надходження — ні', [tre.p.acc === A1, tre.v.acc === A2], [true, true]);
  check('v7.826 податки з оренди: два платежі', 'разом із сумою людині — рівно повна оренда', r.pays.map((x) => [x.docNumber, x.amount, x.recipientAccount === (x.docNumber === 'R900P' ? A1 : A2), x.purpose]), [['R900P', '2484.37', true, 'ПДФО. Оренда приміщення за січень 2027 року, рах. № 7. САВКА МАРТА ІВАНІВНА'], ['R900V', '2484.37', true, 'Військовий збір. Оренда приміщення за січень 2027 року, рах. № 7. САВКА МАРТА ІВАНІВНА']]);
  check('v7.826 податки з оренди: зупинки', 'інша ставка, не оренда, немає зразка — лише людина', [R.tax(Object.assign({}, rent, {net: 3825938}), {}, 'С', tre, 1), R.tax(Object.assign({}, rent, {what: 'Послуги'}), {}, 'С', tre, 1), R.tax(rent, {}, 'С', {p: tre.p}, 1), R.tax(rent, {}, 'С', R.pick([t('ПДФО оренда', A1, '10.12.2026'), t('ПДФО оренда', A3, '11.12.2026'), t('ВЗ оренда', A2, '10.12.2026')]), 1)].map((x) => !!x.hold), [true, true, true, true]);
  const st = (o, w) => ({PBPAYI_1: JSON.stringify(Object.assign({st: 'збережено'}, o)), PBPAYS_1: JSON.stringify(Object.assign({code: '1234567890', kop: 10000}, w)), PBPAY_R1: '{"state":"збережено","sum":"90.00"}'});
  check('v7.826 податки з оренди: кому набирати', 'лише фізособі після податків і лише раз', [R.due(st(), 1), R.due(st({tx: 'ok'}), 1), R.due(st({}, {kop: 9000}), 1), R.due(st({}, {code: '12345678'}), 1), R.due({}, 1), R.due(st(), 1, true), R.due(st({}, {rent: 1}), 1, true)], [true, false, false, false, false, false, true]);
}

{
  const vv = (n) => /var [A-Z_]+ *=[\s\S]*?;\n/.exec(src.slice(src.indexOf('var ' + n + ' ')))[0];
  const names = ['_opexTaxFold', '_opexTaxDayNum', '_opexTaxInfo', '_opexTaxLinks', '_opexTaxInfoBase', '_opexTaxBaseCat', '_opexTaxLabel'];
  const W = new Function(['OPEX_TAX_RATES', 'OPEX_TAX_MONTHS'].map(vv).join('\n') + names.map(fn).join('\n') + '\nreturn {' + names.join(',') + '};')();
  const T = 'ОВВ, ГОЛОВНЕ УПРАВЛІННЯ ДЕРЖАВНОІ КАЗНАЧЕЙСЬКОІ СЛУЖБИ';
  const pays = [
    {ref: 'm1', date: '05.10.2026', amount: 11550, purpose: 'Оплата за оренду приміщення за жовтень', counterparty: 'Андрєєва Ірина Анатоліївна', edrpou: '2911111111'},
    {ref: 't1', date: '05.10.2026', amount: 2700, purpose: '101 ПОДАТОК З ДОХОДІВ ІНШИХ НІЖ ЗАРОБІТНА ПЛАТА. ОРЕНДА', counterparty: T, edrpou: '37993783'},
    {ref: 't2', date: '05.10.2026', amount: 750, purpose: '101 ВІЙСЬКОВИЙ ЗБІР З ОРЕНДИ', counterparty: T, edrpou: '37993783'},
    {ref: 's1', date: '22.10.2026', amount: 5783.9, purpose: '101 ПДФО за першу половину жовтня 2026р.', counterparty: T, edrpou: '37993783'},
    {ref: 's2', date: '06.11.2026', amount: 3802.51, purpose: 'Сплата ПДФО за жовтень 2026', counterparty: T, edrpou: '37993783'},
    {ref: 'o1', date: '14.10.2026', amount: 27559.2, purpose: '101 ЄДИНИЙ ПОДАТОК З ФІЗИЧНИХ ОСІБ ЗА ВЕРЕСЕНЬ  2026Р.', counterparty: T, edrpou: '37993783'},
    {ref: 'c1', date: '04.11.2026', amount: 6046.04, purpose: 'Компенсація вартості освітніх послуг за серпень 2026р', counterparty: 'КЛАКОВ ПАВЛО АНДРІЙОВИЧ', edrpou: '3470711820'},
    {ref: 'c2', date: '04.11.2026', amount: 6046.04, purpose: 'Компенсація вартості освітніх послуг за серпень 2026р', counterparty: 'ФІЗОР ВІТАЛІНА СЕРГІЇВНА', edrpou: '3458912000'},
    {ref: 'c3', date: '04.11.2026', amount: 6046.04, purpose: 'Компенсація вартості освітніх послуг за вересень 2026р', counterparty: 'ФІЗОР ВІТАЛІНА СЕРГІЇВНА', edrpou: '3458912000'},
    {ref: 'ct1', date: '04.11.2026', amount: 1413.36, purpose: 'ПДФО з доходів по відшкодуванню компенсації вартості освітніх послуг за Кучанська Роксолана Олександрівна 3470711820.', counterparty: T, edrpou: '37993783'},
    {ref: 'ct2', date: '04.11.2026', amount: 1413.36, purpose: 'ПДФО з доходів по відшкодуванню компенсації вартості освітніх послуг за Фізор Віталіна Сергіївна 3458912000.', counterparty: T, edrpou: '37993783'},
    {ref: 'ct3', date: '04.11.2026', amount: 1413.36, purpose: 'ПДФО з доходів по відшкодуванню компенсації вартості освітніх послуг за Фізор Віталіна Сергіївна 3458912000.', counterparty: T, edrpou: '37993783'},
    {ref: 'u1', date: '04.11.2026', amount: 392.6, purpose: 'ВІЙСЬКОВИЙ ЗБІР з доходів по відшкодуванню компенсації вартості освітніх послуг за Тонченко Сергій Анатолійович 3203915810', counterparty: T, edrpou: '37993783'},
    {ref: 'm2', date: '10.11.2026', amount: 7700, purpose: 'Послуги згідно акту', counterparty: 'Петренко Олег Іванович', edrpou: '3011111111'},
    {ref: 'b1', date: '11.11.2026', amount: 1800, purpose: '101 ПДФО', counterparty: T, edrpou: '37993783'},
    {ref: 'b2', date: '11.11.2026', amount: 500, purpose: '101 Військовий збір', counterparty: T, edrpou: '37993783'}];
  const r = W._opexTaxLinks(pays), L = r.links;
  check('OPEX податки: звʼязок з основним платежем', 'оренда за призначенням; компенсація за ІПН (навіть якщо отримувач з іншим прізвищем); два однакові платежі особі — по одному податку; без опису — фізособа ±1 день і ставка; ЗП / єдиний — не чіпаємо; не знайдено — у списку',
        {t1: L.t1 && L.t1.mainRef, t2: L.t2 && L.t2.mainRef, s: [!!L.s1, !!L.s2, !!L.o1], ct1: L.ct1 && L.ct1.mainRef, ct23: [L.ct2 && L.ct2.mainRef, L.ct3 && L.ct3.mainRef].sort(),
         b: [L.b1 && L.b1.mainRef, L.b2 && L.b2.mainRef], unl: r.unlinked, lbl: W._opexTaxLabel(['ВЗ', 'ПДФО'], 'оренда'), cat: W._opexTaxBaseCat('оренда')},
        {t1: 'm1', t2: 'm1', s: [false, false, false], ct1: 'c1', ct23: ['c2', 'c3'], b: ['m2', 'm2'], unl: ['u1'], lbl: 'ПДФО + ВЗ з оренди', cat: 'ОРЕНДА'});
  // той самий код у звірці (reconcile.html)
  const hp = path.join(__dirname, '..', '..', 'reconcile.html');
  if (fs.existsSync(hp)){
    const h = fs.readFileSync(hp, 'utf8');
    const hf = (name) => { const i = h.indexOf('function ' + name + '('); let d = 0;
      for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(i, k + 1); } };
    check('OPEX податки: звірка = бекенд', 'функції звʼязку податку в reconcile.html і crm_script.js однакові',
          names.filter((n) => hf(n) !== fn(n)), []);
  }
  // примітка: податок рядком під основним
  const N = new Function(['NOTE_TAG'].map(vv).join('\n') + ['_noteRound', '_noteUah', '_noteComposeOpex', '_opexTaxLabel'].map(fn).join('\n') + '\nreturn {_noteComposeOpex};')();
  check('OPEX примітка: податок під основним платежем', 'сума статті = основний + податок; «вручну» не зʼявляється',
        N._noteComposeOpex('Оренда', 'жовтень', [{day: '05.10', sort: '1005', who: 'Андрєєва І.А.', amount: 11550, tax: {kinds: ['ПДФО', 'ВЗ'], base: 'оренда', amount: 3450}}], 15000),
        'ⓘ ОРЕНДА · жовтень · 15 000 ₴\n\n05.10  Андрєєва І.А. — 11 550 ₴\n       ПДФО + ВЗ з оренди — 3 450 ₴');
}

// ── v7.578: формула з доданків ──
{
  const names = ['_fxR2', '_fxNum', '_fxCents', '_fxParseArith', '_fxNorm', '_fxCompose', '_fxCellPlan', '_fxAppendFormula', '_fxDopParts'];
  const X = new Function(names.map(fn).join('\n') + '\nreturn {' + names.join(',') + '};')();
  const P = (a) => a.map((v) => ({val: v}));
  const ck = (id, t, g, e) => check(id, t, {r: g}, {r: e});
  const pl = (parts, f, v, o) => { const r = X._fxCellPlan(parts, {formula: f, value: v}, o); return r ? r.formula : null; };
  ck('fx: OPEX число → доданки', 'сума витрат = значення клітинки', pl(P([4558, 1155, 527]), '', 6240), '=4558+1155+527');
  ck('fx: податок окремим доданком', 'основний, потім податок', pl(P([39451, 4383, 13150, 1461]), '', 58445), '=39451+4383+13150+1461');
  ck('fx: ручне число більше', 'різниця +500 окремим доданком', pl(P([770, 770]), '', 2040), '=770+770+500');
  ck('fx: ручне число менше', 'різниця −300', pl(P([770, 770]), '', 1240), '=770+770-300');
  ck('fx: ручна формула зберігає свої доданки', '=770+200+300 і новий платіж 770 → 200 і 300 лишаються',
        pl(P([770, 770]), '=770+200+300+770', 2040), '=770+770+200+300');
  ck('fx: уже правильно — не пишемо', 'та сама формула (десяткова кома)', pl(P([1155.5, 527]), '=1155,5+527', 1682.5), null);
  ck('fx: посилання не чіпаємо', 'SUM / A1', [pl(P([100, 200]), '=SUM(B5:B7)', 300), pl(P([100, 200]), '=B4+200', 300)], [null, null]);
  ck('fx: текст / нуль / без журналу', 'не чіпаємо', [pl(P([100]), '', 'текст'), pl(P([100, 50]), '', 0), pl([], '', 500), pl(P([500]), '', 500)], [null, null, null, null]);
  ck('fx: копійки', '1155.5 → крапка в англ. формулі', pl(P([1155.5, 0.25]), '', 1155.75), '=1155.5+0.25');
  ck('fx: значення з дробом < копійки', 'не чіпаємо', pl(P([100, 200]), '', 300.004), null);
  ck('fx: допи кількість × ціна', '4 заняття по 340 і одне 430',
        X._fxDopParts([{activityName: 'Лего', price: 340}, {activityName: 'Лего', price: 340}, {activityName: 'Лего', price: 340}, {activityName: 'Лего', price: 340}, {activityName: 'Шахи', price: 430}]),
        [{txt: '4*340', val: 1360}, {txt: '430', val: 430}]);
  ck('fx: бюджет допів формула', '=4*340+430', pl(X._fxDopParts([1, 2, 3, 4].map(() => ({activityName: 'Лего', price: 340})).concat([{activityName: 'Шахи', price: 430}])), '', 1790), '=4*340+430');
  ck('fx: нарахування ЗП — база першою', 'залишок (ставка) + допи + предметники', pl(P([1360, 2400]), '', 18760, {manualFirst: true}), '=15000+1360+2400');
  ck('fx: нарахування — мінус у кінці', '=6500-2500 лишається', pl(P([6500]), '=-2500+6500', 4000, {manualFirst: true}), '=6500-2500');
  ck('fx: бюджет навч =договір−знижка', 'ручна різниця окремо', [pl(P([21000, -5250]), '', 15750), pl(P([21000, -5250]), '', 16250)], ['=21000-5250', '=21000-5250+500']);
  ck('fx: власні доданки лишаються', 'Кар\'єрна AC4: =167228,48-11200 → доданки системи −11200 як був + лише нова різниця',
     pl(P([3614.52, 2112, 18750.96, 142350]), '=167228,48-11200', 156028.48), '=3614.52+2112+18750.96+142350-11200+401');
  ck('fx: власні доданки без нової різниці', '=30500-5000 і платежі 5000+25500', pl(P([5000, 25500]), '=30500-5000', 25500), '=5000+25500-5000');
  ck('fx: відновлення з версії', 'поточне =…-10799, у версії до переведення =167228.48-11200',
     X._fxCellPlan(P([3614.52, 2112, 18750.96, 142350]), {formula: '=3614,52+2112+18750,96+142350-10799', value: 156028.48}, {old: X._fxParseArith('=167228.48-11200')}).formula,
     '=3614.52+2112+18750.96+142350-11200+401');
  ck('fx: повторна перебудова не змінює', 'стабільно', pl(P([3614.52, 2112, 18750.96, 142350]), '=3614,52+2112+18750,96+142350-11200+401', 156028.48), null);
  ck('fx: розбір формули', 'множення, мінус, кома', X._fxParseArith('=4*340+430,5-100'), [{txt: '4*340', val: 1360}, {txt: '430.5', val: 430.5}, {txt: '100', val: -100}]);
  ck('fx: дописування', 'число → =число+сума; формула → +сума; кома в укр. локалі; порожньо; текст',
        [X._fxAppendFormula('', 1000, 250.5, ';'), X._fxAppendFormula('=770+770', 1540, 770, ','), X._fxAppendFormula('', '', 500, ';'), X._fxAppendFormula('', 'абв', 5, ';'), X._fxAppendFormula('', 1000, -300, ',')],
        ['=1000+250,5', '=770+770+770', '=500', null, '=1000-300']);
  // значення ніколи не змінюється: випадкова перевірка
  let bad = 0;
  for (let i = 0; i < 500; i++){
    const parts = Array.from({length: 1 + (i % 5)}, (_, k) => ({val: Math.round(((i * 37 + k * 101) % 9000) * 100 + (k % 3) * 25) / 100}));
    const v = Math.round((parts.reduce((s, p) => s + p.val, 0) + ((i % 4) - 1.5) * 123.45) * 100) / 100;
    const f = pl(parts, '', v); if (!f) continue;
    const ev = Function('return ' + f.slice(1))();
    if (Math.abs(ev - v) > 0.001) bad++;
  }
  ck('fx: значення формули = значення клітинки', '500 випадкових клітинок', bad, 0);
}

// ── v7.583: Польща — розноска виписки PKO ──
{
  const vv = (n) => /var [A-Z0-9_]+ *=[\s\S]*?;\n/.exec(src.slice(src.indexOf('var ' + n + ' ')))[0];
  const names = ['_plFold', '_plTokens', '_plLev1', '_plTokHit', '_plRowName', '_plRowNames', '_plRowHit', '_plJoined', '_plMerchant', '_plTitle', '_plRoute', '_plZusPass',
    '_plRedir', '_plRedirMap', '_plFixedRow', '_plCatsOf', '_plCatNorm', '_plCatsOfRow', '_plGuessCat', '_plNewRowPlan', '_plNewRowOk', '_plIsReimb', '_plUniqRows', '_plKidFallback', '_plSplit', '_plBankEnds', '_plCfOpenPlan', '_plColNum', '_plPayerName', '_plCfRow', '_plBalFix', '_plParseF', '_plPlanCells', '_plNoteMerge', '_plEvalPlus',
    '_plNum', '_plColL', '_plIsRef', '_plTab', '_plMonOf', '_plWritable', '_plLayout', '_plOpKey', '_plPartyKey', '_plDm', '_plNote', '_plBuild', '_plRowLabel', '_plRowOptions', '_plCellParts', '_plJournalRows', '_plCompare', '_plMoney2', '_plIsHold', '_plIsCardOp', '_plDayN', '_plCardOf', '_plMerchKey', '_plExecDate', '_plHoldRec', '_plHoldMatch'];
  const X = new Function(['PL_ACC4', 'PL_STOP', 'PL_AWZ_PEER', 'PL_FEDIR_RE', 'PL_PERSPICIO_RE', 'PL_REDIRECT', 'PL_FIXED', 'PL_LOC4', 'PL_MONS', 'PL_WRITE_FROM', 'PL_CMP_CF', 'PL_NEWROW_FROM', 'PL_FILES_26'].map(vv).join('\n') + names.map(fn).join('\n') + '\nreturn {' + names.join(',') + '};')();
  const ck = (id, t, g, e) => check(id, t, {r: g}, {r: e});
  const L = {payment: [{r: 5, a: 'Miroslava Vinichenko', block: 'Misie'}, {r: 23, a: 'Daryna Rakitina', block: 'Tygryski'}, {r: 24, a: 'Myron Rakitin', block: 'Tygryski'}, {r: 19, a: 'Tygryski', block: ''},
      {r: 30, a: 'Szymkowiak Piotr', block: ''}, {r: 160, a: 'MAKOUSKI JAN / MAKOUSKI WLADIMIR', block: 'ZUS'}, {r: 46, a: 'Makouski Jan', block: ''},
      {r: 228, a: 'EWELINA SIENNICKA', block: 'ZUS Return'}],
    dotRow: 108, salary: [{r: 5, a: 'KOLADA MAŁGORZATA'}, {r: 6, a: 'ZAJĄC ALEKSANDRA (zlecenia spanish)'}],
    opex: [{r: 36, a: 'PGE OBRÓT S.A.'}, {r: 44, a: 'ZUS'}, {r: 66, a: 'PROW.OD NIEWYK.CZĘŚCI KREDYTU'}, {r: 56, a: 'Opłata za Powiadomienia SMS/OPŁATA MIESIĘCZNA ZA KART'}],
    zusOpexRow: 44, feeRow: 56, mkidsRow: 29};
  const R = (o) => { const r = X._plRoute(o, L); return r.kind + ':' + (r.row || ''); };
  ck('pl: дитина за призначенням', 'платник інший, ім\'я в Tytuł', R({type: 'Przelew na konto', amount: 870, from: 'BOHDAN RAKITIN', desc: 'Tytuł : PŁATNOŚĆ PAŹDZIERNIK 2026 RAKITIN MYRON'}), 'payment:24');
  ck('pl: розірване банком слово', 'AUTOPAY «Szymkow iak Piotr»', R({type: 'Przelew na konto', amount: 2275, from: 'AUTOPAY SPÓŁKA AKCYJNA', desc: 'Tytuł : /OPF/X///// MT_2610160UJ68C Szymkow iak Piotr, 10.2026, Rozliczenia'}), 'payment:30');
  ck('pl: назва групи — не дитина', '«grupa-Tygryski» без імені', R({type: 'Przelew na konto', amount: 870, from: 'X Y', desc: 'Tytuł : grupa-Tygryski'}), 'decide:');
  ck('pl: dotacja', 'URZĄD MIASTA', R({type: 'Przelew na konto', amount: 87550.56, from: 'URZĄD MIASTA LUBLIN WYDATKI', desc: 'Tytuł : transza dotacji'}), 'payment:108');
  ck('pl: ZUS AwZ → блок ZUS', 'не в рядок навчання', R({type: 'Przelew na konto', amount: 1500, from: 'ZUS Centrum Obsługi Świadczeń dla R odzi', desc: 'Tytuł : Świadczenie ZUS 0100 AwZ MAKOUSKI JAN 36132/Z'}), 'payment:160');
  ck('pl: повернення ZUS', 'переказ особі з блоку ZUS Return', R({type: 'Przelew z rachunku', amount: -1500, to: 'EWELINA SIENNICKA', desc: 'Tytuł : ZWROT'}), 'payment:228');
  ck('pl: власний переказ → MKIDS (v7.586)', 'зі знаком + рахунок-партнер для CF; позика Федора — MKIDS зі знаком',
     [R({type: 'Przelew na konto', amount: 18400, from: 'M KIDS SPÓŁKA Z OGRANICZONĄ ODPOWIE DZIA', from_acc: '61102010970000710208931380', desc: 'Tytuł : OWN TRANSFER'}),
      X._plRoute({type: 'Przelew na konto', amount: 18400, from: 'M KIDS SPÓŁKA', from_acc: '61102010970000710208931380', desc: 'Tytuł : OWN TRANSFER'}, L).interco,
      X._plRoute({type: 'Przelew na konto', amount: 3200, from: 'FEDIR KORNIIENKO', desc: 'Tytuł : LOAN TO THE COMPANY'}, L).signed], ['opex:29', 'OVERHEAD', true]);
  ck('pl: ZUS → OPEX', 'як у файлах (CF рахує з OPEX)', R({type: 'Przelew do ZUS', amount: -11271.82, to: 'ZAKŁAD UBEZPIECZEŃ SPOŁECZNYCH', desc: 'Tytuł : ZUS'}), 'opex:44');
  ck('pl: контрагент OPEX / Salary', 'PGE; KOLADA', [R({type: 'Przelew z rachunku', amount: -211.99, to: 'PGE OBRÓT S.A.', desc: 'Tytuł : FA'}), R({type: 'Przelew z rachunku', amount: -6069.92, to: 'KOLADA MAŁGORZATA', desc: 'Tytuł : WYNAGRODZENIE'})], ['opex:36', 'salary:5']);
  ck('pl: банк за описом', 'PROW.OD NIEWYK. — свій рядок, решта — комісії', [R({type: 'Opłata', amount: -24.8, desc: 'PROW.OD NIEWYK.CZĘŚCI KREDYTU'}), R({type: 'Opłata za użytkowanie karty', amount: -10, desc: 'OPŁATA MIESIĘCZNA'})], ['opex:66', 'opex:56']);
  const K = Object.assign({}, L, {peer: {loc: 'KONSTANCIN', payment: [{r: 60, a: 'CHRZĄSZCZ NATALIA /  CHRZĄSZCZ PAULINA', block: 'ZUS KONSTANCIN'}]}});
  const rk = X._plRoute({type: 'Przelew na konto', amount: 1500, from: 'ZUS Centrum Obsługi Świadczeń dla R odzi', desc: 'Tytuł : Świadczenie ZUS AwZ CHRZĄSZCZ NATALIA 36132'}, K);
  ck('pl: ZUS дитини KONSTANCIN на PRUZSKOW', 'у блок ZUS файлу KONSTANCIN', [rk.loc, rk.row, rk.awzPeer], ['KONSTANCIN', 60, true]);
  ck('pl: транзит ZUS PRUZSKOW → KONSTANCIN', 'переказ на суму надходжень — транзит, інший — ні',
     X._plZusPass([{date: '2026-12-03', amount: 1500}, {date: '2026-12-04', amount: 1500}], [{date: '2026-12-02', amount: -700}, {date: '2026-12-05', amount: -3000}]), [1]);
  const lw = (o) => { const r = X._plRoute(o, L); return r.kind + ':' + (r.loan || r.why.slice(0, 30)); };
  ck('pl: позики Федора', 'позика / повернення / незрозуміле',
     [lw({type: 'Przelew na konto', amount: 3200, from: 'FEDIR KORNIIENKO', desc: 'Tytuł : LOAN TO THE COMPANY'}), lw({type: 'Przelew z rachunku', amount: -2000, to: 'FEDIR KORNIIENKO', desc: 'Tytuł : LOAN RETURN'}),
      lw({type: 'Przelew z rachunku', amount: -5000, to: 'SOMEONE ELSE', desc: 'Tytuł : LOAN'}).split(':')[0], lw({type: 'Przelew na konto', amount: 500, from: 'FEDIR KORNIIENKO', desc: 'Tytuł : PRZELEW'}).split(':')[0]],
     ['opex:позика Федора', 'opex:повернення Федору', 'decide', 'decide']);
  const L2 = Object.assign({}, L, {opex: [{r: 47, a: 'Action нужды в магазине'}, {r: 48, a: 'Biedronka  магазин'}], payment: [{r: 119, a: 'KASIANOVA OLENA/EVHENIIA', block: 'ZUS'}, {r: 163, a: 'VASYLCHENKO YEVHENIIA / VASYLCHENKO IRYNA', block: 'ZUS'}]});
  ck('pl: примітки в назві рядка', '«Action нужды в магазине»; «OLENA/EVHENIIA» не збігається з YEVHENIIA',
     [X._plRoute({type: 'Płatność kartą', amount: -331.65, desc: 'Tytuł : 1 | Lokalizacja : Adres : Action A065 Miasto : P'}, L2).row,
      X._plRoute({type: 'Przelew na konto', amount: 1500, from: 'ZUS Centrum Obsługi Świadczeń', desc: 'Tytuł : Świadczenie ZUS AwZ VASYLCHENKO YEVHENIIA 36132'}, L2).row], [47, 163]);
  // v7.585
  const pj = (o, LL) => { const r = X._plRoute(o, LL || L); return [r.kind, r.journal || '', r.loan || '']; };
  ck('pl: PERSPICIO — окремий журнал', 'LUBLIN → рахунок 1006 «LOAN RETURN»; PRIMROSE отримує від M KIDS з LOAN; зовнішній PERSPICIO',
     [pj({type: 'Przelew z rachunku', amount: -5000, to: 'PERSPICIO SPÓŁKA Z OGRANICZONĄ ODPO WIEDZIALNOŚCIĄ', to_acc: '42102010970000730208971006', desc: 'Tytuł : LOAN RETURN'}),
      pj({type: 'Przelew na konto', amount: 5000, from: 'M KIDS SPÓŁKA Z OGRANICZONĄ', from_acc: '96102010970000760208391767', desc: 'Tytuł : LOAN RETURN'}, Object.assign({}, L, {loc: 'PRIMROSE'})),
      pj({type: 'Przelew na konto', amount: 5880, from: 'PERSPICIO SP. Z O.O. al. 3 MAJA', from_acc: '50156000132334344210000001', desc: 'Tytuł : Przelew środków'}, Object.assign({}, L, {loc: 'PRIMROSE'}))],
     [['cf', 'PERSPICIO', 'до PERSPICIO'], ['cf', 'PERSPICIO', 'від LUBLIN (PERSPICIO)'], ['cf', 'PERSPICIO', 'від PERSPICIO']]);
  const LD = Object.assign({}, L, {loc: 'LUBLIN', salary: [{r: 5, a: 'KOLADA MAŁGORZATA'}, {r: 51, a: 'KOLADA MAŁGORZATA'}, {r: 50, a: 'FEDIR KORNIIENKO на 11 число'}, {r: 13, a: 'KUBIK MAŁGORZATA'}],
    opex: L.opex.concat([{r: 34, a: 'WSPÓLNOTA MIESZKANIOWA'}, {r: 78, a: 'SPRZEDAWCA WSPÓLNOTA MIESZKANIOWA'}, {r: 40, a: 'P 4 sp. z o.o.'}, {r: 53, a: 'ZWROT ZA FA'}])});
  const RD = (o) => { const r = X._plRoute(o, LD); return r.kind + ':' + (r.row || ''); };
  ck('pl: дублі рядків і фіксовані контрагенти', 'KOLADA → 5, WSPÓLNOTA → 34, Arval → Salary 50, P4 → 40',
     [RD({type: 'Przelew z rachunku', amount: -6069.92, to: 'KOLADA MAŁGORZATA', desc: 'Tytuł : WYNAGRODZENIE'}), RD({type: 'Przelew z rachunku', amount: -650, to: 'WSPÓLNOTA MIESZKANIOWA', desc: 'Tytuł : czynsz'}),
      RD({type: 'Przelew z rachunku', amount: -1200, to: 'ARVAL SERVICE LEASE POLSKA', desc: 'Tytuł : FA'}), RD({type: 'Przelew z rachunku', amount: -215.25, to: 'P4 SP. Z O.O.', desc: 'Tytuł : FA'})],
     ['salary:5', 'opex:34', 'salary:50', 'opex:40']);
  ck('pl: відшкодування працівнику', '«ZWROT ZA FA» → рядок ZWROT, не зарплата', RD({type: 'Przelew z rachunku', amount: -192.12, to: 'KUBIK MAŁGORZATA', desc: 'Tytuł : ZWROT ZA FA'}), 'opex:53');
  const LB = Object.assign({}, L, {payment: [{r: 16, a: 'Bator Karol', block: 'OWLS', budget: 1850}, {r: 43, a: 'Bator Karolina (знайти)', block: 'BEES', budget: 1950},
    {r: 5, a: 'Miroslava Vinichenko', block: 'Misie', budget: 708}, {r: 30, a: 'Marusceac Ivan (MARIANA ONUFRAK )', block: 'MOTYLKI', budget: 950}, {r: 28, a: 'Leon Bliski', block: 'OWLS', budget: 1950}]});
  const sb = X._plRoute({type: 'Przelew na konto', amount: 5246.5, from: 'ANNA BATOR', desc: 'Tytuł : BATOR KAROL BATOR KAROLINA'}, LB);
  ck('pl: брати й сестри', 'частки за бюджетом, сума не губиться', [sb.split.map((x) => x.row), Math.round(sb.split.reduce((s, x) => s + x.amount, 0) * 100) / 100, sb.split[0].amount], [[16, 43], 5246.5, 2554.22]);
  const RB = (o) => { const r = X._plRoute(o, LB); return r.kind + ':' + (r.row || ''); };
  ck('pl: дитину знайдено без імені + прізвища', 'прізвище; платник у дужках; ім\'я в призначенні',
     [RB({type: 'Przelew na konto', amount: 708, from: 'KATERYNA VINICHENKO', desc: 'Tytuł : PŁATNOŚĆ ZA PAŹDZIERNIK 2026 MYROSL AVAVINICHENKO'}),
      RB({type: 'Przelew na konto', amount: 1478, from: 'MARIANA ONUFRAK', desc: 'Tytuł : Paźdzernik. grupa Motylki'}),
      RB({type: 'Przelew na konto', amount: 2425, from: 'MARLENA M JAROSZ-BILSKA', desc: 'Tytuł : Leon gr. Misie'}),
      RB({type: 'Przelew na konto', amount: 500, from: 'JAN KOWALSKI', desc: 'Tytuł : opłata'})], ['payment:5', 'payment:30', 'payment:28', 'decide:']);
  const LO = Object.assign({}, L, {loc: 'PRUZSKOW', opex: [{r: 48, a: 'Biedronka  магазин'}, {r: 57, a: '456991******1621'}, {r: 79, a: 'OPŁATA - PRZELEW NATYCH. WYCH.'}, {r: 155, a: 'OPŁATA ZA MODYF.PEŁNOMOC. DO RACH.'}], feeRow: 0});
  const ro = (o) => { const r = X._plRoute(o, LO); return r.kind + ':' + (r.row || ''); };
  ck('pl: Biedronka, повернення по картці, Obciążenie', 'усі магазини Biedronka → 48; повернення → мінус у тому ж рядку; списання за повною назвою рядка',
     [ro({type: 'Płatność kartą', amount: -102.9, desc: 'Tytuł : 1 | Lokalizacja : Adres : JMP S.A. BIEDRONKA 4035 Miasto : GRODZIS'}),
      ro({type: 'Zwrot płatności kartą', amount: 102.9, desc: 'Tytuł : 1 | Lokalizacja : Adres : JMP S.A. BIEDRONKA 4035 Miasto : GRODZIS'}),
      ro({type: 'Obciążenie', amount: -2, desc: '456991******1621, 27.10-26.11'}), ro({type: 'Obciążenie', amount: -30, desc: 'OPŁATA ZA MODYF.PEŁNOMOC. DO RACH.'})],
     ['opex:48', 'opex:48', 'opex:57', 'opex:155']);
  const be = X._plBankEnds([{amount: -100, saldo: 900}, {amount: 50, saldo: 1000}]);
  const cfr = [{r: 77, a: 'Opening Balance (Bank Account)', f: {40: '=IF(AL80<>"";AL80;AL76)'}}, {r: 80, a: 'Closing Balance (Bank Account)', f: {}}];
  ck('pl: CF Opening з банку', 'пишемо Closing попереднього місяця й цього; формула не та — нічого',
     [be, X._plCfOpenPlan(cfr, {prev: 38, cur: 40}, be).cells.map((x) => [x.r, x.c, x.value]), X._plCfOpenPlan([{r: 77, a: 'Opening Balance', f: {40: '=AL76'}}, cfr[1]], {prev: 38, cur: 40}, be).cells.length],
     [{open: 950, close: 900, net: -50, byDate: 900, gap: 0}, [[80, 38, 950], [80, 40, 900]], 0]);
  // v7.586
  ck('pl: залишки банку за ланцюжком saldo', 'картка проведена пізніше за переказ; проведене поза датами → gap',
     [X._plBankEnds([{date: '2026-10-31', amount: -45, saldo: 955}, {date: '2026-10-30', amount: 200, saldo: 1200}, {date: '2026-10-01', amount: -100, saldo: 1000}]),
      X._plBankEnds([{date: '2026-10-05', amount: 50, saldo: 1030}, {date: '2026-10-02', amount: -100, saldo: 1000}]).gap],
     [{open: 1100, close: 955, net: 55, byDate: 1155, gap: -200}, -20]);
  const cfr2 = [{r: 87, a: 'LUBLIN 1767 +'}, {r: 88, a: 'LUBLIN 1767 -'}, {r: 91, a: 'Fedor  1650 закрывает своими'}, {r: 94, a: 'ZUS DLA KONSTANCINA 4078'}, {r: 98, a: 'OWN TRANSFER+'}, {r: 99, a: 'PERSPICIO SPÓŁKA'}, {r: 97, a: 'KONSTANCIN 2951 -'}];
  const cr = (loc, op, r) => { const m = X._plCfRow(cfr2, loc, op, r); return m ? m.r : null; };
  ck('pl: рядок CF для переказу', 'власний ±; Федір; PERSPICIO; PRIMROSE ← PERSPICIO; ZUS KONSTANCIN',
     [cr('PRUZSKOW', {amount: 500}, {interco: 'LUBLIN'}), cr('PRUZSKOW', {amount: -3500}, {interco: 'LUBLIN'}), cr('PRUZSKOW', {amount: -2500}, {journal: 'Позики Федора'}),
      cr('PRUZSKOW', {amount: -500}, {journal: 'PERSPICIO', peer: 'PRIMROSE'}), cr('PRIMROSE', {amount: 5000}, {journal: 'PERSPICIO', peer: 'LUBLIN'}),
      cr('PRIMROSE', {amount: 5880}, {journal: 'PERSPICIO', peer: ''}), cr('PRUZSKOW', {amount: 1500}, {awzPeer: true, loc: 'KONSTANCIN'}), cr('PRUZSKOW', {amount: -100}, {interco: 'OVERHEAD'})],
     [87, 88, 91, 99, 98, 98, 94, null]);
  ck('pl: PERSPICIO у формулу BALANCE', 'у підсумок відтоків; ручна поправка лишається в кінці; уже є — не чіпаємо',
     [X._plBalFix('=AJ77+AJ106+AJ107', {106: '=AJ5+AJ87+AJ89', 107: '=AJ39+AJ88+AJ103'}, 39, 104, 'AJ'),
      X._plBalFix('=AL77+AL106+AL107', {106: '=AL5+AL87', 107: '=AL39+AL88+AL103+0,72'}, 39, 104, 'AL').after,
      !!X._plBalFix('=AJ77+AJ107+AJ108', {107: '=AJ5', 108: '=AJ39+AJ99'}, 39, 99, 'AJ').skip],
     [{aggRow: 107, before: '=AJ39+AJ88+AJ103', after: '=AJ39+AJ88+AJ103+AJ104'}, '=AL39+AL88+AL103+AL104+0,72', true]);
  const LT = Object.assign({}, L, {loc: 'PRIMROSE', payment: [{r: 9, a: 'Then Teodor', block: 'OWLS', budget: 1850}, {r: 54, a: 'IZABELA THEN', block: 'OWLS', budget: 0}]});
  const tt = X._plRoute({type: 'Przelew na konto', amount: 2630, from: 'IZABELA THEN', desc: 'Tytuł : TEO THEN PAZDZIERNIK'}, LT);
  ck('pl: Teo Then → рядок дитини', 'рядок 9, платник у підставі', [tt.row, /платник IZABELA THEN/.test(tt.why)], [9, true]);
  // v7.587
  ck('pl: доданки з клітинки', 'ru-формула, посилання, число', [X._plParseF('=276,23-102,9'), X._plParseF('=T5'), X._plParseF('', 870), X._plParseF('', '')], [[276.23, -102.9], 'ref', [870], []]);
  const pc = X._plPlanCells([
    {key: 'Bied', file: 'P', parts: [{val: 276.23}, {val: 102.9}], old: [276.23, -102.9]},
    {key: 'BRECHKO', file: 'K', parts: [{val: 5000}], old: [5000, 680]},
    {key: 'BRZ', file: 'L', parts: [{val: 1086.21}], old: [1086.21, 925.37]}, {key: 'KULIK', file: 'L', parts: [{val: 925.37}], old: []},
    {key: 'B1', file: 'R', group: 'g', parts: [{val: 2690.16}], old: [2623]}, {key: 'B2', file: 'R', group: 'g', parts: [{val: 2556.34}], old: [2623]},
    {key: 'ARVAL', file: 'A', parts: [{val: 3258.27}], old: [3258.27, 1.1]}, {key: 'FEE', file: 'A', parts: [{val: 1.1}], old: []},
    {key: 'PRY76', file: 'Y', parts: [], old: [603.07, 1.1]}, {key: 'PRY62', file: 'Y', parts: [{val: 603.07}, {val: 1.1}], old: []},
    {key: 'MK', file: 'M', parts: [{val: 11700}], old: [-500, 11700], drop: [{val: -500, why: 'PERSPICIO'}]},
    {key: 'X', file: 'Q', parts: [{val: 300}], old: [100]}]);
  const st2 = (k) => { const x = pc.find((q) => q.key === k); return x.status + ':' + (x.formula || ''); };
  ck('pl: план клітинок (запис доданками)', 'знак-помилка; готівка лишається; перенесене; брати й сестри; дрібна комісія; PERSPICIO з MKIDS; незрозуміле',
     ['Bied', 'BRECHKO', 'BRZ', 'KULIK', 'B1', 'ARVAL', 'PRY76', 'PRY62', 'MK', 'X'].map(st2),
     ['write:=276.23+102.9', 'same:=5000+680', 'write:=1086.21', 'write:=925.37', 'write:=2690.16', 'same:=3258.27+1.1', 'clear:', 'write:=603.07+1.1', 'write:=11700', 'unsafe:']);
  ck('pl: примітка PKO', 'блок замінюється, примітка Іри лишається', [X._plNoteMerge('моя примітка', 'a'), X._plNoteMerge('моя примітка\n── PKO ──\nстаре', 'нове'), X._plNoteMerge('x\n── PKO ──\nстаре', ''), X._plEvalPlus('=1.1+2.25-0.35')],
     ['моя примітка\n── PKO ──\na', 'моя примітка\n── PKO ──\nнове', 'x', 3]);
  ck('pl: відшкодування за чек', '«FAKTURA - SKLEP ZABKA» → ZWROT; «FAKTURA» компанії — ні',
     [RD({type: 'Przelew z rachunku', amount: -12, to: 'KUBIK MAŁGORZATA', desc: 'Tytuł : FAKTURA - SKLEP ZABKA- 13.10.2026'}), RD({type: 'Przelew z rachunku', amount: -2400, to: 'KUBIK MAŁGORZATA', desc: 'Tytuł : FAKTURA 12/2026'})], ['opex:53', 'salary:13']);
  ck('pl: рішення CFO — лише суми банку', 'NINETAILS 2578 → 2857; Arval без 4 × 1,10',
     X._plPlanCells([{key: 'N', file: 'P', parts: [{val: 2857}], old: [2578], force: 'CFO'}, {key: 'A', file: 'L', parts: [{val: 3258.27}, {val: 2913.87}], old: [2913.87, 1.1, 3258.27, 1.1], force: 'CFO'}]).map((x) => x.status + ':' + x.formula),
     ['write:=2857', 'write:=3258.27+2913.87']);
  // v7.589: внесення через систему
  const FL = {tabs: {
    'Payment 26': {months: {dec: {actual: 24, budget: 25}}, rows: [{r: 4, a: 'Misie', decF_actual: '=SUM(X5:X6)'}, {r: 5, a: 'Klara Trzcinka', dec_budget: '870'}, {r: 6, a: 'Myron Rakitin', dec_budget: '870'}]},
    'Salary 26': {months: {dec: {actual: 24}}, rows: [{r: 3, a: 'personel', decF_actual: '=sum(X4:X10)'}, {r: 5, a: 'KOLADA MAŁGORZATA'}]},
    'OPEX 26': {months: {dec: {actual: 24}}, rows: [{r: 20, a: 'TOTAL'}, {r: 29, a: 'MKIDS'}, {r: 33, a: 'PGE OBRÓT S.A.'}, {r: 56, a: 'Opłata za Powiadomienia SMS/OPŁATA MIESIĘCZNA ZA KART'}]},
    'CF': {months: {dec: {actual: 40}}, rows: [{r: 87, a: 'PRUZSKOW 4078 +'}, {r: 88, a: 'PRUZSKOW 4078 -'}, {r: 91, a: 'Fedor  1650'}]}}};
  const LL = X._plLayout(FL, 'LUBLIN', 'dec');
  ck('pl: розмітка файлу', 'діти / працівники / контрагенти / MKIDS', [LL.payment.map((x) => x.r), LL.salary.map((x) => x.r), LL.opex.map((x) => x.r), LL.mkidsRow, LL.feeRow, LL.col.cf], [[5, 6], [5], [29, 33, 56], 29, 56, 40]);
  const OPS = [
    {acc: '96102010970000760208391767', date: '2026-12-02', type: 'Przelew na konto', amount: 870, saldo: 1870, from: 'BOHDAN RAKITIN', desc: 'Tytuł : grudzień RAKITIN MYRON'},
    {acc: '96102010970000760208391767', date: '2026-12-03', type: 'Opłata', amount: -1.1, saldo: 1868.9, desc: 'OPŁATA PRZELEW ZEW.DOWOL.'},
    {acc: '96102010970000760208391767', date: '2026-12-03', type: 'Przelew z rachunku', amount: -211.99, saldo: 1656.91, to: 'PGE OBRÓT S.A.', desc: 'Tytuł : FA 12'},
    {acc: '96102010970000760208391767', date: '2026-12-04', type: 'Przelew z rachunku', amount: -500, saldo: 1156.91, to: 'M KIDS SPÓŁKA', to_acc: '69102010970000720208524078', desc: 'Tytuł : OWN TRANSFER'},
    {acc: '96102010970000760208391767', date: '2026-12-05', type: 'Przelew z rachunku', amount: -300, saldo: 856.91, to: 'NOWY KONTRAHENT', desc: 'Tytuł : FA 1'},
    {acc: '96102010970000760208391767', date: '2026-09-05', type: 'Przelew z rachunku', amount: -10, saldo: 0, to: 'X', desc: 'Tytuł : y'}];
  const B1 = X._plBuild(OPS.map((o) => Object.assign({}, o)), {LUBLIN: FL}, {});
  ck('pl: розноска всієї виписки', 'дитина; комісія до переказу; власний переказ → MKIDS + CF; невідомий → рішення; вересень закритий',
     B1.map((i) => i.status + ':' + i.cells.map((c) => c.tab.split(' ')[0] + c.a1 + '=' + c.val).join(',') + (i.cf.length ? '|CF' + i.cf[0].a1 : '')),
     ['ok:PaymentX6=870', 'ok:OPEXX33=1.1', 'ok:OPEXX33=211.99', 'ok:OPEXX29=-500|CFAN88', 'decide:', 'closed:']);
  const k5 = B1[4].key, B2 = X._plBuild(OPS.map((o) => Object.assign({}, o)), {LUBLIN: FL}, {ledger: {[B1[0].key]: 1}, overrides: {[k5]: {kind: 'opex', row: 56}}, memory: {}});
  const B3 = X._plBuild(OPS.map((o) => Object.assign({}, o)), {LUBLIN: FL}, {memory: {['LUBLIN|' + B1[4].party]: {kind: 'opex', row: 33}}});
  ck('pl: повтор, вибір вручну, пам\'ять контрагента', 'внесене — dup; вибір → рядок; наступного разу — з пам\'яті',
     [B2[0].status, B2[4].status + ':' + B2[4].cells[0].a1, B3[4].status + ':' + B3[4].cells[0].a1, X._plOpKey(OPS[0]) === X._plOpKey(Object.assign({}, OPS[0]))], ['dup', 'ok:X56', 'ok:X33', true]);
  const CP = X._plCellParts(B1, [{cellKey: 'LUBLIN|OPEX 26|X33', val: 100, note: 'старе'}]);
  ck('pl: частини клітинки', 'внесене раніше + нове', [CP['LUBLIN|OPEX 26|X33'].parts.map((x) => x.val), Object.keys(CP).length], [[100, 1.1, 211.99], 4]);
  ck('pl: внесення не чіпає власних доданків', 'готівка 680 + новий банк 5000 → обидва; без «unsafe»',
     X._plPlanCells([{key: 'K', file: 'K', parts: [{val: 5000}], old: [680]}, {key: 'M', file: 'K', parts: [{val: 680}], old: []}], {incremental: true}).map((x) => x.status + ':' + x.formula), ['write:=5000+680', 'write:=680']);
  ck('pl: журнал з залишком', 'по локації наростаючим', X._plJournalRows([{status: 'ok', journal: 'PERSPICIO', acc: 'LUBLIN', op: {date: '2026-12-02', amount: -500}, key: 'a'}, {status: 'ok', journal: 'PERSPICIO', acc: 'LUBLIN', op: {date: '2026-12-01', amount: 2000}, key: 'b'}], 'PERSPICIO', {LUBLIN: -5000}).map((x) => x.balance), [-3000, -3500]);
  // v7.590: звірка з ручними записами
  const FC = JSON.parse(JSON.stringify(FL));
  FC.tabs['Payment 26'].rows[2].dec_actual = '870'; FC.tabs['OPEX 26'].rows[2].decF_actual = '=211,99+1,1'; FC.tabs['OPEX 26'].rows[3].decF_actual = '=300+15';
  FC.tabs['OPEX 26'].rows[1].decF_actual = '=-450'; FC.tabs['CF'].rows[1].decF_actual = '=-500';
  const IC = X._plBuild(OPS.slice(0, 5).map((o) => Object.assign({}, o)), {LUBLIN: FC}, {}), CC = X._plCompare(IC, {LUBLIN: FC}, ['LUBLIN']);
  ck('pl: звірка з ручними записами', '✓ дитина, комісія, PGE; ⚠ MKIDS інша сума; без рядка, але сума є у файлі — ✓; зайве в файлі',
     [CC.ops.map((o) => o.group), CC.ops[3].parts.map((p) => p.st + ':' + (p.file != null ? p.file : '')), CC.extra.map((e) => e.a1 + '=' + e.val).sort()],
     [['match', 'match', 'match', 'diff', 'match'], ['diff:-450', 'match:-500'], ['X56=15']]);
  // v7.592
  const RM = (to, t) => X._plIsReimb(X._plFold(to), X._plFold(t), t);
  ck('pl: чек працівнику → ZWROT', 'FAKTURA NR / перелік покупок / RETURN — так; ЗП, оренда, рахунок підрядника N/MM/РРРР, фірма — ні',
     [RM('DOROTA WALDON', 'FAKTURA NR- 45284'), RM('CHINI PULIKAL', 'TEDI 76,00; PEPCO 6,00; AUCHAN 11,86;'), RM('MONIKA BURSKA', 'MEDICAL TEST RETURN'),
      RM('JULIA BERNAT', 'WYNAGRODZENIE 10/26'), RM('JERZY GAWOR', 'CZYNSZ 01/26'), RM('SPORTOWI FACHOWCY DARIA', 'NUMER FAKTURY: FS 71/10/2026'), RM('CTR ARTYSTYKA SP. Z O.O.', 'FAKTURA NR 2')],
     [true, true, true, false, false, false, false]);
  const LBT = Object.assign({}, L, {payment: [{r: 16, a: 'Bator Karol', block: 'OWLS', budget: 1950}, {r: 43, a: 'Bator Karolina (знайти)', block: 'OWLS', budget: 1853}]});
  ck('pl: Bator Karolina — не брати й сестри', 'довша назва перемагає; обидва імені — частки',
     [X._plRoute({type: 'Przelew na konto', amount: 2527.5, from: 'AUTOPAY SPÓŁKA AKCYJNA', desc: 'Tytuł : /OPF/X///// MT_2611 Bator K arolina, 11.2026, Rozliczenia'}, LBT).row,
      X._plRoute({type: 'Przelew na konto', amount: 3177, from: 'AUTOPAY SPÓŁKA AKCYJNA', desc: 'Tytuł : /OPF/X///// MT_2611 Bator K arol, 11.2026, Rozliczenia'}, LBT).row,
      !!X._plRoute({type: 'Przelew na konto', amount: 5000, from: 'ANNA BATOR', desc: 'Tytuł : BATOR KAROL I BATOR KAROLINA'}, LBT).split], [43, 16, true]);
  ck('pl: невідомий контрагент', 'у список рішень', R({type: 'Przelew z rachunku', amount: -500, to: 'ARVAL SERVICE LEASE', desc: 'Tytuł : FA'}), 'decide:');
}

// ── v7.597: Польща — блокади PKO (реальні рядки PRUZSKOW 25–26.11: −24,99 Biedronka, PEPCO −30 / −382,80 / −299,52) ──
{
  const vv = (n) => /var [A-Z0-9_]+ *=[\s\S]*?;\n/.exec(src.slice(src.indexOf('var ' + n + ' ')))[0];
  const names = ['_plFold', '_plTokens', '_plLev1', '_plTokHit', '_plRowName', '_plRowNames', '_plRowHit', '_plJoined', '_plMerchant', '_plTitle', '_plRoute', '_plZusPass',
    '_plRedir', '_plRedirMap', '_plFixedRow', '_plCatsOf', '_plCatNorm', '_plCatsOfRow', '_plGuessCat', '_plNewRowPlan', '_plNewRowOk', '_plIsReimb', '_plUniqRows', '_plKidFallback', '_plSplit', '_plBankEnds', '_plColNum', '_plPayerName', '_plCfRow', '_plParseF', '_plPlanCells',
    '_plNum', '_plColL', '_plIsRef', '_plTab', '_plMonOf', '_plWritable', '_plLayout', '_plOpKey', '_plPartyKey', '_plDm', '_plNote', '_plBuild', '_plRowLabel', '_plMoney2', '_plCellParts',
    '_plIsHold', '_plIsCardOp', '_plDayN', '_plCardOf', '_plMerchKey', '_plExecDate', '_plHoldRec', '_plHoldMatch', '_plHoldIssues', '_plHoldAdj', '_plLedgerFrom', '_plHoldAdjOf'];
  const X = new Function(['PL_ACC4', 'PL_STOP', 'PL_AWZ_PEER', 'PL_FEDIR_RE', 'PL_PERSPICIO_RE', 'PL_REDIRECT', 'PL_FIXED', 'PL_MONS', 'PL_WRITE_FROM', 'PL_NEWROW_FROM', 'PL_FILES_26'].map(vv).join('\n') + names.map(fn).join('\n') + '\nreturn {' + names.join(',') + '};')();
  const ck = (id, t, g, e) => check(id, t, {r: g}, {r: e});
  const ACC = '69102010970000720208524078';
  const FP = {tabs: {
    'Payment 26': {months: {nov: {actual: 22}, dec: {actual: 24}}, rows: [{r: 5, a: 'Makar Didur'}]},
    'Salary 26': {months: {nov: {actual: 22}, dec: {actual: 24}}, rows: [{r: 5, a: 'KOLADA MAŁGORZATA'}]},
    'OPEX 26': {months: {nov: {actual: 22}, dec: {actual: 24}}, rows: [{r: 20, a: 'TOTAL'}, {r: 29, a: 'MKIDS'}, {r: 48, a: 'Biedronka'}, {r: 55, a: 'PEPCO 1669 PRUSZKOW 2'}]},
    'CF': {months: {nov: {actual: 38}, dec: {actual: 40}}, rows: []}}};
  const H = (d, a, t, adr) => ({acc: ACC, date: d, type: 'Blokada', amount: a, saldo: 0, desc: 'Tytuł : ' + t + '    | Lokalizacja : Adres : ' + adr + ' Miasto : PRUSZKOW Kraj : POLSKA'});
  const K = (d, ex, a, adr) => ({acc: ACC, date: d, type: 'Płatność kartą', amount: a, saldo: 5000, desc: 'Tytuł :  74988856 | Lokalizacja : Adres : ' + adr + ' Miasto : PRUSZKOW Kraj : POLSKA | Data wykonania operacji : ' + ex + ' | Oryginalna kwota operacji : ' + (-a) + ' | Numer karty : 456991******1621'});
  const h1 = H('2026-11-25', -24.99, 'P456991000051162187810016', 'JMP S.A. BIEDRONKA 546'), h2 = H('2026-11-26', -382.8, 'P456991000051162193809002', 'PEPCO 1581 MILANOWEK 1');
  const b1 = X._plBuild([Object.assign({}, h1), Object.assign({}, h2)], {PRUZSKOW: FP}, {});
  ck('pl блокада: розноска як витрата', 'дата = Data waluty; Biedronka → OPEX 48, PEPCO → рядок PEPCO; примітка без «блокада»',
     b1.map((i) => i.status + ':' + i.cells.map((c) => c.a1 + '=' + c.val).join(',') + ':' + /блок/i.test(i.cells.map((c) => c.note).join(' '))), ['ok:V48=24.99:false', 'ok:V55=382.8:false']);
  ck('pl блокада: картка / магазин', 'P + 16 цифр → 456991*1621 як у проведеній; номер магазину не важить', [X._plCardOf(h1), X._plCardOf(K('2026-11-27', '2026-11-25', -24.99, 'x')), X._plMerchKey(h1)], ['456991*1621', '456991*1621', 'JMP S A BIEDRONKA']);
  const pend = X._plBuild([{acc: ACC, date: '', type: 'Blokada', amount: -30, saldo: 0, desc: 'Tytuł : P4569910000511621'}], {PRUZSKOW: FP}, {});
  // журнал: обидві блокади внесено
  const row = (it) => [it.key, 'PRUZSKOW', it.op.date, it.op.amount, it.party, JSON.stringify(it.cells.map((c) => ({k: c.loc + '|' + c.tab + '|' + c.a1, v: c.val, n: c.note}))), it.why, '', '', JSON.stringify(it.hold)];
  global.Utilities = {formatDate: (d) => d.toISOString().slice(0, 10)};
  const led = X._plLedgerFrom(b1.map(row));
  ck('pl блокада: журнал', 'дві відкриті блокади з клітинками', [led.open.length, led.open[0].cells[0].k, led.open[0].acc4], [2, 'PRUZSKOW|OPEX 26|V48', '4078']);
  // проведено: Biedronka тією ж сумою (через 2 дні, інший № магазину), PEPCO — іншою сумою
  const p1 = K('2026-11-27', '2026-11-25', -24.99, 'JMP S.A. BIEDRONKA 546'), p2 = K('2026-11-28', '2026-11-26', -380.5, 'PEPCO 1581 MILANOWEK 1');
  const b2 = X._plBuild([Object.assign({}, p1), Object.assign({}, p2)], {PRUZSKOW: FP}, {ledger: led.keys, holds: led.open});
  ck('pl блокада проведена', 'та сама сума → «вже внесено», не вдруге; інша сума → доданок блокади × (проведена / блокада)',
     [b2[0].status, b2[0].holdOf === led.open[0].key, b2[1].status, b2[1].cells.map((c) => c.a1 + '=' + c.val).join(','), b2[1].holdFix.key === led.open[1].key, /блок/i.test(b2[1].cells[0].note)],
     ['dup', true, 'ok', 'V55=380.5', true, false]);
  const pl = X._plPlanCells([{key: 'C', file: 'F', parts: [{val: 380.5}], old: [100, 382.8], drop: [{val: 382.8, why: 'x'}]}], {incremental: true});
  ck('pl блокада: корекція клітинки', 'старий доданок 382,80 → 380,50, власні доданки лишаються', [pl[0].status, pl[0].formula], ['write', '=380.5+100']);
  const p3 = K('2026-12-08', '2026-12-07', -24.99, 'JMP S.A. BIEDRONKA 546'), p4 = Object.assign(K('2026-11-27', '2026-11-25', -24.99, 'JMP S.A. BIEDRONKA 546'), {desc: K('2026-11-27', '2026-11-25', -24.99, 'JMP S.A. BIEDRONKA 546').desc.replace('1621', '9877')});
  const b3 = X._plBuild([Object.assign({}, p3), Object.assign({}, p4)], {PRUZSKOW: FP}, {ledger: led.keys, holds: led.open});
  ck('pl блокада: не та покупка', 'за 13 днів або інша картка — звичайна нова операція', [b3[0].status + (b3[0].holdOf ? '!' : ''), b3[1].status + (b3[1].holdOf ? '!' : '')], ['ok', 'ok']);
  const b4 = X._plBuild([Object.assign({}, h1), Object.assign({}, p1)], {PRUZSKOW: FP}, {});
  ck('pl блокада й проведена в одній виписці', 'вноситься лише проведена', b4.map((i) => i.status), ['skip', 'ok']);
  // скасована: виписка 25–30.11 без блокади й без проведеної
  const seen = {}, iss = X._plHoldIssues(led.open, {'4078': {from: '2026-11-25', to: '2026-12-02'}}, seen, {[led.open[0].key]: 1});
  const iss2 = X._plHoldIssues(led.open, {'4078': {from: '2026-11-25', to: '2026-11-28'}}, seen, {});
  ck('pl блокада зникла', 'не проведена за 5 днів → рішення Іри (нічого не віднімаємо); раніше — чекаємо; проведену не показуємо',
     [iss.map((x) => x.status + ':' + x.amount + ':' + x.cells.join()), iss2.map((x) => x.status)], [['cancelled:-382.8:PRUZSKOW|OPEX 26|V55'], ['wait', 'wait']]);
  ck('pl BALANCE з блокадами', 'листопад: банк без блокад → + блокади; проведена в грудні — назад; проведена в тому ж місяці — без поправки',
     X._plHoldAdj([{loc: 'P', holdMon: 'nov', cfAmount: -24.99, postMon: ''}, {loc: 'P', holdMon: 'nov', cfAmount: -380.5, postMon: 'dec'}, {loc: 'P', holdMon: 'nov', cfAmount: -10, postMon: 'nov'}]),
     {'P|nov': -405.49, 'P|dec': 380.5});
  ck('pl BALANCE: блокада не ламає залишки', 'saldo блокади (0) не в ланцюжку', X._plBankEnds([{date: '2026-11-25', amount: -100, saldo: 900}, {date: '2026-11-26', amount: 50, saldo: 950}]).close, 950);
  ck('pl PRUZSKOW: PEPCO будь-якого магазину', 'Grodzisk / Milanówek → OPEX 55', ['PEPCO 1813 GRODZISK MA', 'PEPCO 1581 MILANOWEK 1', 'PEPCO 110794 GRODZISK'].map((m) => { const r = X._plRoute(H('2026-11-26', -30, 'P4569910000511621', m), X._plLayout(FP, 'PRUZSKOW', 'nov')); return r.kind + ':' + r.row; }), ['opex:55', 'opex:55', 'opex:55']);
  ck('pl блокада без дати', 'без Data waluty — не операція (фронт відкидає)', pend.length, 1);
}

// ── v7.599 (фронт): «📄 Звіт для батьків (PDF)» — лише внесене, період, права ──
{
  const dp = path.join(__dirname, '..', '..', 'dev_report.js');
  if (fs.existsSync(dp)){
    const DR = require(dp);
    const T = {'1': {title: 'Емоційний інтелект', items: [{id: '1.1', text: 'Розпізнає почуття.'}, {id: '1.2', text: 'Підтримує товариша.'}, {id: '1.3', text: 'Пояснює емоції.'}]},
               '2': {title: 'Мовленнєвий розвиток', items: [{id: '2.1', text: 'Речення з 5 слів.'}, {id: '2.2', text: 'Переказує казку.'}]}};
    const dev = {'2025-09': {criteria: {'1.1': '+', '1.2': '-', '1.3': '−'}}, '2026-01': {criteria: {'1.1': '+', '1.2': '+', '1.3': '-'}}, '2026-06': {criteria: {}}, 'x': {criteria: {'1.1': '+'}}};
    const card = {name: 'Тест Дитина', loc: 'Оранж', group: 'Study-ki', teacher: 'Масловська Анна', development: dev};
    const q = DR.periodOf('quarter', '2025-11'), m = DR.periodOf('month', '2026-06'), r = DR.periodOf('range', '2026-01', '2025-09');
    check('звіт батькам: період', 'квартал / місяць / свій діапазон (у будь-якому порядку)', {q: [q.from, q.to], m: [m.from, m.to], r: [r.from, r.to], l: DR.periodLabel(r)},
          {q: ['2025-10', '2025-12'], m: ['2026-06', '2026-06'], r: ['2025-09', '2026-01'], l: 'вересень 2025 – січень 2026'});
    check('звіт батькам: немає записів', 'квартал без спостережень і порожня точка червня → кнопка неактивна', {q: DR.hasData(dev, q), jun: DR.hasData(dev, m), sep: DR.hasData(dev, DR.periodOf('month', '2025-09'))}, {q: false, jun: false, sep: true});
    const D = DR.buildData(card, T, r, new Date(2026, 10, 27));
    check('звіт батькам: лише внесене', 'розділ без позначок не показується; «−» = вчиться; динаміка було → стало; нове вміння',
          {secs: D.sections.map((s) => s.title), can: D.sections[0].can, learn: D.sections[0].learn, trend: D.sections[0].trend.map((t) => t.pct), nw: D.sections[0].newSkills, obs: D.observations, gen: D.generated},
          {secs: ['Емоційний інтелект'], can: ['Розпізнає почуття.', 'Підтримує товариша.'], learn: ['Пояснює емоції.'], trend: [33, 67], nw: ['Підтримує товариша.'], obs: ['Вересень 2025', 'Січень 2026'], gen: '27 листопада 2026'});
    const html = DR.renderHtml(D, 'mkids-logo.png');
    check('звіт батькам: вигляд', 'шапка (логотип, локація, ПІБ, група, період, вихователь), шкала словами, підпис; без коментарів, яких немає',
          ['mkids-logo.png', 'Оранж', 'Тест Дитина', 'Study-ki', 'вересень 2025 – січень 2026', 'Масловська Анна', 'Активно розвивається', 'з турботою,<br>команда m.kids', 'Було → стало'].map((x) => html.includes(x)).concat([/коментар/i.test(html), /\d+%/.test(html.replace(/<[^>]+>/g, ""))]),
          [true, true, true, true, true, true, true, true, true, false, false]);
    const pg = DR.pageHtml(D, DR.LOGO), src2 = fs.readFileSync(dp, 'utf8');
    check('звіт батькам: друк замість знімка (v7.600)', 'окрема сторінка A4: чекає шрифти й логотип → window.print(); логотип вбудований; назва = ім\'я файлу; без html2pdf',
          {a4: /@page\{size:A4/.test(pg), wait: /document\.fonts/.test(pg) && /decode\(\)/.test(pg), print: /window\.print\(\)/.test(pg), mob: pg.includes('Поділитися / Зберегти PDF'), logo: /^data:image\/png;base64,/.test(DR.LOGO) && pg.includes(DR.LOGO.slice(0, 60)),
           title: pg.includes('<title>Звіт_Тест_Дитина_2025-09_2026-01</title>'), h2p: /html2pdf\(/.test(src2), scriptEnd: (pg.match(/<\/script>/g) || []).length},
          {a4: true, wait: true, print: true, mob: true, logo: true, title: true, h2p: false, scriptEnd: 1});
    const U = (role, loc, extra) => Object.assign({id: 5, role, loc}, extra || {});
    check('звіт батькам: права (v7.601)', 'усі ролі, що бачать вкладку «Розвиток» — без обмежень за роллю й локацією (Полякова rnd_director «Менеджмент»)',
          ['cfo', 'director', 'vyhovatel', 'nurse', 'rnd_director', 'ceo', 'cco', 'hr', 'founder'].map((r) => DR.canReport(U(r, r === 'rnd_director' ? 'Менеджмент' : 'Позняки'), card)).concat([DR.canReport(null, card), DR.canReport(U('cfo', ''), null)]),
          [true, true, true, true, true, true, true, true, true, false, false]);
  }
}

// ── v7.606: рахунки — спільна логіка груп «Банк» (_invBankView): поточний місяць, вступний, відкладені CFO (bankDebtHold) ──
if (src.indexOf('\nfunction _invBankView(') >= 0){
  const B = require('./_bankload.js')(SRC);
  const H = ['Локація', 'Напрямок', 'Тип', 'Група', 'Вихователь', "Ім'я дитини"]; for (let m = 0; m < 12 * 6; m++) H.push('m' + m); H.push('a', 'b', 'c', 'd', 'e', 'Вибув');
  const row = (name, months) => { const a = H.map(() => 0); a[0] = 'Голосієво'; a[5] = name; a[a.length - 1] = ''; Object.keys(months).forEach((mm) => { const b = 6 + (mm - 1) * 6, v = months[mm]; a[b] = v[0]; a[b + 1] = v[1]; a[b + 2] = v[2] || 0; a[b + 3] = v[3]; a[b + 4] = v[4]; }); return a; };
  const rows = [row('Ющенко Мія', {10: [28000, 0, 0, 28000, 0], 11: [20200, 1760, 0, 24000, 1760]}),          // листопад: бюджет 24 000, факт 20 200 → борг 3 800
                row('Шевель Єсенія', {11: [24000, 0, 0, 19200, 0]}),                                          // переплата 4 800 — не борг
                row('Зимуха-Романов Ян', {11: [12600, 0, 0, 0, 0]}),
                row('Відкладена Дитина', {11: [0, 0, 0, 24000, 0]}),                                          // bankDebtHold
                row('Новенька Соня', {11: [24000, 0, 5000, 24000, 0]})];
  const V = B._invBankView('Голосієво', rows, 11, 2026, [{name: 'Новенька Соня', fee: 25500, contract: '2026-11-03'}, {name: 'Відкладена Дитина', fee: 25500, contract: '2026-11-03'}],
    '2026-11-27', ['Відкладена Дитина'], {});
  const k = (n) => B._dopAnKid(n);
  check('рахунки = групи «Банк»: борг поточного місяця', 'бюджет − факт листопада (навч і доп окремо); минулі місяці не тягнемо; переплата — не борг; відкладена CFO — ні в боргах, ні у вступних, ні в «потрібно звірити»',
    {yus: V.debt[k('Ющенко Мія')] && V.debt[k('Ющенко Мія')].navch.debt, yusDop: V.debt[k('Ющенко Мія')] && V.debt[k('Ющенко Мія')].dop, shev: !!V.debt[k('Шевель Єсенія')],
     held: [!!V.debt[k('Відкладена Дитина')], !!V.entry[k('Відкладена Дитина')], !!V.suspect[k('Відкладена Дитина')], !!V.hold[k('Відкладена Дитина')]], entry: V.entry[k('Новенька Соня')]},
    {yus: 3800, yusDop: null, shev: false, held: [false, false, false, true], entry: {fee: 25500, paid: 5000, debt: 20500, contract: '03.11.2026'}});
  const sameFns = ['_bankKidsFromRows', '_bankDebtorsCalc', '_bankEntryCalc', '_bankSuspectDebts', '_bankHoldFilter'].every((f) => new RegExp(f + '\\(').test(fn('_invBankView')));
  check('рахунки = групи «Банк»: та сама функція', 'рахунки кличуть ті самі _bank*-функції, що й боржники груп; _bankDebtData — теж через _bankKidsFromRows; старої логіки v7.528 немає',
    {same: sameFns, bank: /_bankKidsFromRows\(rows, M(, Y(, prevRows)?)?\)/.test(fn('_bankDebtData')), old: ['_invPrevBalances', '_invSplit', '_invStudyCalc', '_invExtrasCalc'].filter((f) => src.indexOf('\nfunction ' + f + '(') >= 0)},
    {same: true, bank: true, old: []});
}

// ── v7.605: «Оплати-Рік» — оновлення однієї локації (_yearlyMergeLoc): інші локації цілі, запобіжники ──
if (src.indexOf('\nfunction _yearlyMergeLoc(') >= 0){
  const YM = new Function([fn('_yearlyMergeLoc')].join('\n') + '\nreturn _yearlyMergeLoc;')();
  const H = ['Локація', 'Ім\'я', 'Грудень-Бюджет-доп'];
  const V = [H, ['Позняки', 'А', 100], ['Голосієво', 'Благовісна Аліса', 3950], ['Голосієво', 'Бучковський Лука', 2980], ['Оранж', 'Б', 200]];
  const same = YM(V, 'Голосієво', [['Голосієво', 'Благовісна Аліса', 4300], ['Голосієво', 'Бучковський Лука', 3410]], 3);
  const grow = YM(V, 'Голосієво', [['Голосієво', 'Благовісна Аліса', 4300], ['Голосієво', 'Бучковський Лука', 3410], ['Голосієво', 'Нова Дитина', 400]], 3);
  const shrink = YM(V, 'Голосієво', [['Голосієво', 'Благовісна Аліса', 4300]], 3);
  const empty = YM(V, 'Голосієво', [], 3);
  const big = [H].concat(Array.from({length: 20}, (_, i) => ['Голосієво', 'Д' + i, i])).concat([['Оранж', 'Б', 200]]);
  const half = YM(big, 'Голосієво', [['Голосієво', 'Д0', 0], ['Голосієво', 'Д1', 1]], 3);
  const fresh = YM(V, 'Тичини', [['Тичини', 'Т', 7, 'зайве']], 3);
  check('Оплати-Рік: одна локація (Голосієво 27.11 +4 940)', 'та сама кількість — запис на місці; більше / менше — тіло з інших локацій без змін; 0 або < половини — нічого не пишемо; нова локація — у кінець',
    {same: [same.inPlace, same.start, same.rows.map((r) => r[2])], grow: grow.data.map((r) => r[0] + ':' + r[2]), shrink: shrink.data.map((r) => r[0] + ':' + r[2]),
     empty: empty.error, half: half.error, fresh: fresh.data.map((r) => r.join('|'))},
    {same: [true, 3, [4300, 3410]], grow: ['Позняки:100', 'Голосієво:4300', 'Голосієво:3410', 'Голосієво:400', 'Оранж:200'], shrink: ['Позняки:100', 'Голосієво:4300', 'Оранж:200'],
     empty: 'Payment «Голосієво» дав 0 рядків (було 2) — зведення не змінено', half: 'Payment «Голосієво» дав 2 рядків замість 20 — зведення не змінено',
     fresh: ['Позняки|А|100', 'Голосієво|Благовісна Аліса|3950', 'Голосієво|Бучковський Лука|2980', 'Оранж|Б|200', 'Тичини|Т|7']});
  const scat = YM([H, ['Голосієво', 'X', 1], ['Оранж', 'Б', 2], ['Голосієво', 'Y', 3]], 'Голосієво', [['Голосієво', 'X', 10], ['Голосієво', 'Y', 30]], 3);
  check('Оплати-Рік: рядки локації не поспіль', 'збираються в один блок на місці першого, Оранж не губиться', {d: scat.inPlace ? 'inPlace' : scat.data.map((r) => r[0] + ':' + r[2])}, {d: ['Голосієво:10', 'Голосієво:30', 'Оранж:2']});
  check('Оплати-Рік: не той перезбір', 'refreshYearlyLoc рахує рядки через _aggYearLocRows (як повний), без _aggregateOneLoc; експорт допів і масова розсилка його викликають',
    {fn: /_aggYearLocRows\(cfgRow/.test(fn('refreshYearlyLoc')) && !/_aggregateOneLoc/.test(fn('refreshYearlyLoc')), exp: /refreshYearlyLoc\(/.test(fn('exportAttendanceToPayments')), bulk: /refreshYearlyLoc\(/.test(fn('_invBulkGuard')), inv: /refreshYearlyLoc\(/.test(fn('getInvoiceListData'))},
    {fn: true, exp: true, bulk: true, inv: true});
}

// ── v7.604: рахунки — розсилку не блокує підтвердження CFO; ⛔ лише дитині з явно помилковою сумою; список «на перевірку CFO» ──
if (src.indexOf('\nfunction _invPrecheckBlock(') >= 0){
  // v7.606: перевірку реальних цифр Голосієва за логікою v7.528 прибрано — тепер invoice_budget.js (рахунки = бюджет Payment, усі локації)
  const base = {name: 'Тест', group: 'G', studyBudget: 20000, studyNet: 20000, studyCarry: 0, studyChange: 0, paymentSum: 20000, extrasPayment: 0, extrasBreakdownSum: 0, extrasAdjustment: 0, extrasPaymentDiff: 0, extrasOnlySum: 0};
  const neg = F._invPrecheckItems([Object.assign({}, base, {paymentSum: -500})]), err = F._invPrecheckItems([Object.assign({}, base, {budgetError: ['Грудень-Бюджет-навч = «#ERROR!»']})]), clean = F._invPrecheckItems([base]);
  check('рахунки: ⛔ лише явно помилкове', 'від\'ємне «До сплати» або #ERROR! у клітинці бюджету → дитина в списку з ⛔; чисті цифри — не в списку',
    {neg: neg[0] && neg[0].block, err: err[0] && err[0].block, clean: clean.length},
    {neg: ['До сплати за навчання від\'ємне: -500'], err: ['Помилка в Payment: Грудень-Бюджет-навч = «#ERROR!»'], clean: 0});
  const CE = new Function([fn('_invCellErr')].join('\n') + '\nreturn _invCellErr;')();
  check('рахунки: клітинка бюджету', 'число / порожньо / «24 000» — ок; #ERROR!, #REF!, текст — помилка', {v: [CE(24000), CE(''), CE('24 000'), CE('#ERROR!'), CE('#REF!'), CE('див. договір')]}, {v: ['', '', '', '#ERROR!', '#REF!', 'див. договір']});
  const PF = new Function('_promoStampOut', [varLine('INVCHK_PENDING'), fn('_invPendingFrom')].join('\n') + '\nreturn _invPendingFrom;')((v) => String(v));
  const R = (k, h, st, who, at) => ({'Ключ': k, 'Локація': k.split('|')[0], 'Навчання': '2026-12', 'Додаткові': '2026-11', 'Хеш': h, 'Дітей у списку': 15, 'Хто': who, 'Коли': at, 'Статус': st});
  const pend = PF([R('Голосієво|2026-12|2026-11', 'aaa', 'на перевірку CFO', 'Директор', '27.11 14:00'), R('Позняки|2026-12|2026-11', 'bbb', 'на перевірку CFO', 'Директор', '27.11 15:00'),
                   R('Позняки|2026-12|2026-11', 'bbb', 'переглянуто CFO', 'CFO', '27.11 16:00'), R('Оранж|2026-12|2026-11', 'c1', '', 'CFO', '20.11'), R('Оранж|2026-12|2026-11', 'c2', 'на перевірку CFO', 'Директор', '27.11')]);
  check('рахунки: список «на перевірку CFO»', 'надіслано з ⚠ і не переглянуто — у списку; переглянуто з тим самим хешем — ні; старе підтвердження іншого хешу не закриває',
    {locs: pend.map((x) => x.loc), by: pend[0] && pend[0].by}, {locs: ['Оранж', 'Голосієво'], by: 'Директор'});
  const pd = PF([Object.assign(R("Кар'єрна|2026-12|2026-11", 'k1', 'на перевірку CFO', 'Директор Кар\'єрна', '27.11.2026 14:41'), {'Навчання': new Date(2026, 11, 1), 'Додаткові': new Date(2026, 10, 1)})]);
  check('рахунки: місяць у списку «на перевірку»', 'Sheets зробив з «2026-12» дату — показуємо «2026-12», а не «Tue Dec 01 2026…» (Кар\'єрна 27.11)', {pay: pd[0].pay, ext: pd[0].ext}, {pay: '2026-12', ext: '2026-11'});
}

// ── v7.602: вага і зріст дитини — бекенд (перевірка введення, старі заміри) і фронт (потрібно виміряти, текст, телефон, звіт) ──
{
  const U = {formatDate: (d) => d.toISOString().slice(0, 10)};
  const G = new Function('Utilities', 'trim', ['_growthNum', '_growthIso', '_growthValid', '_growthLegacy'].map(fn).join('\n') + '\nreturn {_growthNum, _growthIso, _growthValid, _growthLegacy};')(U, (x) => String(x == null ? '' : x).trim());
  check('вага/зріст (бекенд): введення', 'кома, 1 знак, дата з майбутнього і описки відхиляються',
    {a: G._growthValid({date: '2026-11-27', weight: '15,94', height: '96'}, '2026-11-27'), f: G._growthValid({date: '2026-11-28', weight: 15, height: 96}, '2026-11-27').error,
     w: G._growthValid({date: '2026-11-20', weight: '159', height: 96}, '2026-11-27').error, h: G._growthValid({date: '2026-11-20', weight: 15.9, height: '9,6'}, '2026-11-27').error,
     d: G._growthValid({date: '', weight: 15.9, height: 96}, '2026-11-27').error, ua: G._growthIso('05.11.2026')},
    {a: {date: '2026-11-27', weight: 15.9, height: 96}, f: 'Дата виміру — не з майбутнього', w: 'Вага — у кг, напр. 15,9', h: 'Зріст — у см, напр. 96', d: 'Вкажіть дату виміру', ua: '2026-11-05'});
  check('вага/зріст (бекенд): старі квартальні заміри', 'Качан Ярема 2026-09 «15.900» / 96 → історія з датою внесення; порожня точка не потрапляє',
    G._growthLegacy({measurements: {'2026-09': {weight: '15.900', height: '96', headCirc: '49', by: 'director', at: '2026-11-12'}, '2027-01': {weight: '', height: ''}, '2026-06': {weight: '14,2', height: ''}}}),
    {0: {id: 'legacy_2026-09', date: '2026-11-12', weight: 15.9, height: 96, by: 'director', legacy: true, sent: []}, 1: {id: 'legacy_2026-06', date: '2026-06-01', weight: 14.2, height: null, by: '', legacy: true, sent: []}, length: 2});
  const gp = path.join(__dirname, '..', '..', 'growth.js');
  if (fs.existsSync(gp)){
    const MG = require(gp);
    const hist = [{id: 'legacy_2026-09', date: '2026-08-20', weight: 15.9, height: 96, legacy: true}, {id: 'g1', date: '2026-05-10', weight: 15.1, height: 93}];
    check('вага/зріст: потрібно виміряти', 'немає виміру або останній старший за 3 місяці; рівно 3 місяці — ще ні; 31 травня → 28/29 лютого',
      {none: MG.isDue([], '2026-11-27'), fresh: MG.isDue(hist, '2026-11-19'), edge: MG.isDue(hist, '2026-11-20'), old: MG.isDue(hist, '2026-11-21'), feb: MG.minus3m('2026-05-31'), last: MG.last(hist).id},
      {none: true, fresh: false, edge: false, old: true, feb: '2026-02-28', last: 'legacy_2026-09'});
    check('вага/зріст: текст батькам', 'рівно як задано; вага з 1 знаком, зріст без «,0»', {t: MG.messageText(16, 96), t2: MG.messageText(15.94, 96.5)},
      {t: 'Вітаю, рада сповістити, що малеча фізично розвивається та зростає відповідно графіку на сьогодні:\nВага: 16,0 кг\nЗріст: 96 см',
       t2: 'Вітаю, рада сповістити, що малеча фізично розвивається та зростає відповідно графіку на сьогодні:\nВага: 15,9 кг\nЗріст: 96,5 см'});
    check('вага/зріст: номер батьків', 'підписант → його номер; немає — другий; немає жодного — лише копіювання; Viber як у рахунках',
      {mom: MG.parentPhone({signerParent: 'mom', momPhone: '067 123 45 67', dadPhone: '0501112233'}).intl, dad: MG.parentPhone({signerParent: 'dad', momPhone: '0671234567', dadPhone: ''}).who,
       none: MG.parentPhone({momPhone: '—', dadPhone: ''}), url: MG.viberUrl('380671234567', 'Вага: 16,0 кг')},
      {mom: '380671234567', dad: 'мама', none: null, url: 'viber://chat?number=%2B380671234567&text=%D0%92%D0%B0%D0%B3%D0%B0%3A%2016%2C0%20%D0%BA%D0%B3'});
    check('вага/зріст: хто вносить', 'медсестра й директор — свої локації, CFO — усі; вихователь, R&D, HR — лише перегляд',
      {nurse: MG.canEdit({role: 'nurse', loc: "Кар'єрна", locs: ["Кар'єрна", "Школа Кар'єрна"]}, "Школа Кар'єрна"), nurseX: MG.canEdit({role: 'nurse', loc: 'Оранж'}, 'Позняки'),
       dir: MG.canEdit({role: 'director', loc: 'Позняки'}, 'Позняки'), cfo: MG.canEdit({role: 'cfo'}, 'Оранж'),
       vyh: MG.canEdit({role: 'vyhovatel', loc: 'Оранж'}, 'Оранж'), rnd: MG.canEdit({role: 'rnd_director', loc: 'Менеджмент'}, 'Оранж'), hr: MG.canEdit({role: 'hr'}, 'Оранж'), list: MG.canList({role: 'vyhovatel'})},
      {nurse: true, nurseX: false, dir: true, cfo: true, vyh: false, rnd: false, hr: false, list: false});
    check('вага/зріст: введення (фронт)', 'та сама перевірка, що в бекенді', {a: MG.validate({date: '2026-11-27', weight: '15,94', height: '96'}, '2026-11-27'), e: MG.validate({date: '2026-11-27', weight: '', height: 96}, '2026-11-27').error},
      {a: {date: '2026-11-27', weight: 15.9, height: 96}, e: 'Вага — у кг, напр. 15,9'});
    const DR = require(path.join(__dirname, '..', '..', 'dev_report.js'));
    const T = {'1': {title: 'Емоційний інтелект', items: [{id: '1.1', text: 'Розпізнає почуття.'}]}};
    const card = {name: 'Тест Дитина', loc: 'Оранж', group: 'Study-ki', development: {'2026-09': {criteria: {'1.1': '+'}}}, growth: hist.concat([{id: 'g0', date: '2026-10-02', weight: 16, height: 97}])};
    const D1 = DR.buildData(card, T, DR.periodOf('quarter', '2026-09')), D2 = DR.buildData(card, T, DR.periodOf('quarter', '2026-11')), D3 = DR.buildData(Object.assign({}, card, {growth: []}), T, DR.periodOf('quarter', '2026-09'));
    const H1 = DR.renderHtml(D1, ''), H3 = DR.renderHtml(D3, '');
    check('вага/зріст у «Звіті для батьків»', 'останній вимір періоду окремим блоком; поза періодом / без вимірів — блоку немає; без норм і оцінок',
      {g1: D1.growth, g2: D2 && D2.growth, has: /Вага і зріст/.test(H1) && /15,9 кг/.test(H1) && /96 см/.test(H1), none: /Вага і зріст/.test(H3), norm: /норм|ВООЗ/i.test(H1)},
      {g1: {date: '20 серпня 2026', weight: '15,9', height: '96'}, g2: null, has: true, none: false, norm: false});
  }
}
// ── v7.603: вага і зріст — редагування / видалення / журнал змін (макет аркушів) ──
{
  const mkSheet = (rows) => { const sh = {rows, getLastRow: () => sh.rows.length, getLastColumn: () => Math.max(...sh.rows.map((r) => r.length)),
    getRange: (r, c, nr, nc) => { if (typeof r === 'string') return {setNumberFormat(){ return this; }};
      const g = {getValues: () => sh.rows.slice(r - 1, r - 1 + (nr || 1)).map((x) => { const o = x.slice(c - 1, c - 1 + (nc || 1)); while (o.length < (nc || 1)) o.push(''); return o; }),
        setValues: (v) => { v.forEach((row, i) => { const t = sh.rows[r - 1 + i] = sh.rows[r - 1 + i] || []; row.forEach((x, j) => { t[c - 1 + j] = x; }); }); return g; },
        setValue: (x) => { (sh.rows[r - 1] = sh.rows[r - 1] || [])[c - 1] = x; return g; }, setNumberFormat: () => g, setFontWeight: () => g, getValue: () => (sh.rows[r - 1] || [])[c - 1]};
      return g; }, setFrozenRows(){}}; return sh; };
  const head = ['ID виміру', 'ID дитини', 'ПІБ дитини', 'Локація', 'Дата', 'Вага, кг', 'Зріст, см', 'Хто вніс', 'Коли внесено', 'Надіслано батькам (JSON)'];
  const SH = {'Вага_і_зріст': mkSheet([head, ['g1', 'c_Дядюша Злата_Кар\'єрна', 'Дядюша Злата', "Кар'єрна", '2026-11-27', 15.9, 96, 'Оксана', '2026-11-27 12:00', '[]'],
                                      ['g2', 'c_Інша_Оранж', 'Інша Дитина', 'Оранж', '2026-11-20', 18, 105, 'Медсестра', '2026-11-20 10:00', '[]']])};
  const ss = {getSheetByName: (n) => SH[n] || null, insertSheet: (n) => (SH[n] = mkSheet([]))};
  let AUTH = null, NURSE = null, DIR = null;
  const env2 = {Utilities: {formatDate: () => '2026-11-27'}, trim: (x) => String(x == null ? '' : x).trim(), getCRMSpreadsheet: () => ss, formatDate: () => '2026-11-28 09:15',
    LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})}, _getActor: () => ({role: ''}), _roleKey: (r) => String(r || '').toLowerCase(),
    _nurseAuth: () => NURSE, _nurseLocOk: (nu, l) => nu.locs.indexOf(l) >= 0, _dirAuth: () => DIR, _dirHas: (d, l) => d.all.indexOf(l) >= 0, _dirSameLoc: (a, b) => a === b};
  const names = ['_growthNum', '_growthIso', '_growthValid', '_growthSheet', '_growthItem', '_growthActor', '_growthStr', '_growthMayEdit', '_growthLog', '_growthFind', 'editGrowth', 'deleteGrowth'];
  const GE = new Function(...Object.keys(env2), '_AUTH', [varLine('SHEET_GROWTH'), varBlock('GROWTH_HEAD'), varLine('SHEET_GROWTH_LOG'), varBlock('GROWTH_LOG_HEAD'), varBlock('GROWTH_ROLES'), 'var _CURRENT_AUTH = null;']
    .concat(names.map(fn)).join('\n') + '\nreturn {setAuth: function(a){ _CURRENT_AUTH = a; }, ' + names.join(', ') + '};')(...Object.values(env2), null);
  GE.setAuth({role: 'nurse', id: 5}); NURSE = {locs: ["Кар'єрна"]};
  const e1 = GE.editGrowth({id: 'g1', date: '2026-11-26', weight: '16,1', height: '96', actorName: 'Оксана'});
  const eBad = GE.editGrowth({id: 'g2', date: '2026-11-20', weight: '18,2', height: '105', actorName: 'Оксана'});
  const eSame = GE.editGrowth({id: 'g1', date: '2026-11-26', weight: '16.1', height: 96, actorName: 'Оксана'});
  const d1 = GE.deleteGrowth({id: 'g1', actorName: 'Оксана'}), eDel = GE.editGrowth({id: 'g1', date: '2026-11-26', weight: 17, height: 96});
  const LOGR = SH['Вага_і_зріст_Журнал'].rows;
  check('вага/зріст: редагування й видалення (медсестра)', 'своя локація — так, чужа — ні; без змін — без запису; видалення м\'яке (рядок лишається); журнал хто/коли/було → стало',
    {e1: e1.ok && e1.item.weight, row: SH['Вага_і_зріст'].rows[1].slice(4, 7), bad: eBad.code, same: !!eSame.unchanged, d1: d1.ok, kept: SH['Вага_і_зріст'].rows.length, mark: SH['Вага_і_зріст'].rows[1][10], eDel: eDel.ok,
     head: SH['Вага_і_зріст'].rows[0].length, log: LOGR.slice(1)},
    {e1: 16.1, row: ['2026-11-26', 16.1, 96], bad: 'PERM_DENIED', same: true, d1: true, kept: 3, mark: '2026-11-28 09:15 · Оксана', eDel: false, head: 11,
     log: [['2026-11-28 09:15', 'Оксана', 'nurse', 'зміна', 'g1', "c_Дядюша Злата_Кар'єрна", 'Дядюша Злата', "Кар'єрна", '27.11.2026 · 15,9 кг · 96 см', '26.11.2026 · 16,1 кг · 96 см'],
           ['2026-11-28 09:15', 'Оксана', 'nurse', 'видалення', 'g1', "c_Дядюша Злата_Кар'єрна", 'Дядюша Злата', "Кар'єрна", '26.11.2026 · 16,1 кг · 96 см', '']]});
  NURSE = null; GE.setAuth({role: 'director', id: 7}); DIR = {all: ['Позняки']};
  const dDir = GE.deleteGrowth({id: 'g2', actorName: 'Директор'}); DIR = null;
  GE.setAuth({role: 'vyhovatel', id: 9}); const dV = GE.deleteGrowth({id: 'g2'});
  GE.setAuth({role: 'cfo', id: 1}); const dC = GE.deleteGrowth({id: 'g2', actorName: 'CFO'});
  check('вага/зріст: права на видалення', 'директор чужої локації — ні; вихователь — ні; CFO — будь-яка', {dir: dDir.code, v: dV.code, cfo: dC.ok, log: LOGR.length}, {dir: 'PERM_DENIED', v: 'PERM_DENIED', cfo: true, log: 4});
  const gp = path.join(__dirname, '..', '..', 'growth.js');
  if (fs.existsSync(gp)){ const MG = require(gp);
    check('вага/зріст: «було → стало» однаково у фронті й бекенді', 'той самий рядок журналу', {f: MG.describe({date: '2026-11-26', weight: 16.1, height: 96.5}), b: GE._growthStr({date: '2026-11-26', weight: 16.1, height: 96.5})},
      {f: '26.11.2026 · 16,1 кг · 96,5 см', b: '26.11.2026 · 16,1 кг · 96,5 см'}); }
}

// ── v7.562: Предметники (фронт) — «Не передбачено для цієї групи» лише за справжньою нормою 0 ──
{
  const hp = path.join(__dirname, '..', '..', 'predmetnyky.html');
  if (fs.existsSync(hp)){
    const h = fs.readFileSync(hp, 'utf8');
    const hf = (name) => { const i = h.indexOf('function ' + name + '('); let d = 0;
      for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(i, k + 1); } };
    const hv = (name) => /var [A-Z_]+ *=[\s\S]*?;\n/.exec(h.slice(h.indexOf('var ' + name + ' ')))[0];
    const code = ['PRED_LVIV_LOCATIONS', 'GT_TRANSLIT', 'GT_BABY', 'PRED_GROUP_TYPES', 'PRED_UNLIMITED_SUBJ'].map(hv).join('\n') +
      ['groupLetters', 'groupKey', 'canonGroupType', 'normalizeGroupType', 'predLocToRegion', 'isSchoolLoc', 'locNormFor',
       'getNormFor', 'catGroupAllowed', 'regionPlansSubject'].map(hf).join('\n');
    const z = {miniBaby: 0, Baby: 0, Find: 0, Study: 0, Preschool: 0};
    const S = {locations: [], catalog: [],
      norms: {'Київ': {'Фітнес': z, 'Логопед': {miniBaby: 0, Baby: 4, Find: 4, Study: 4, Preschool: 4}}},
      locNorms: {'Нац.Гвардії (Благо)': {'Польська': {byName: {beshketnyky: 0}, byType: {Find: 8}, any: null}}}};
    const P = new Function('S', code + ';return {normalizeGroupType, locNormFor, getNormFor, catGroupAllowed, regionPlansSubject, isSchoolLoc};')(S);
    const forb = (loc, subj, g) => { const gt = P.normalizeGroupType(g), ln = P.locNormFor(loc, subj, g, gt);
      const unl = (!gt && ln === null) || (ln === null && !P.isSchoolLoc(loc) && !P.regionPlansSubject(loc, subj));
      return (!unl && (unl ? 0 : P.getNormFor(loc, subj, gt, g)) <= 0) || !P.catGroupAllowed(loc, subj, g, gt); };
    check('предметники: Фітнес Хіміків', 'рядок нулів у матриці = норму не задано → можна відмічати; справжній 0 лишається забороною',
          {fit: ['Карапузи', 'Малюки', 'Розумники'].map((g) => forb('Хіміків (Благо)', 'Фітнес', g)),
           log: [forb('Бровари', 'Логопед', 'miniBaby-ki'), forb('Бровари', 'Логопед', 'Baby-ki')],
           pol: forb('Нац.Гвардії (Благо)', 'Польська', 'Бешкетники')},
          {fit: [false, false, false], log: [true, false], pol: true});
  }
}

// ── v7.593: звірка (Україна) — однакове прізвище не «авто»; дитина без рядка в Payment не «авто» (реальні випадки листопада) ──
{
  const ok = src.indexOf('\nfunction _rcNamesakeResolve(') >= 0;
  if (ok){
    const code = ['_lat2cyr', '_normPayerName', '_rcFold', '_rcKidName', '_rcSurFold', '_rcFirstFold', '_rcLev', '_rcSameKid', '_rcNamesakePool', '_rcNamedIn', '_rcNamesakeResolve'].map(fn).join('\n');
    const X = new Function('trim', code + ';return {_rcNamesakeResolve, _rcSameKid};')((x) => String(x == null ? '' : x).trim());
    const R = (cands, roster, cardOnly, text, payer, amount, bud) => {
      const r = X._rcNamesakeResolve(cands, roster, cardOnly, text, payer, amount, (row) => (bud && row in bud) ? bud[row] : null);
      return r ? {status: r.status, kids: r.candidates.map((c) => c.childName + '|' + c.row), noRow: !!r.noRow} : null;
    };
    const ROSTER_KAR = [{name: 'Поворозник Емілія', row: 117, group: 'Findi-Ki'}, {name: "Поворозник Дем'ян", row: 179, group: "Школа · Школа Кар'єрна"}, {name: 'Іванов Петро', row: 20, group: 'Baby-ki'}];
    const EM = [{childName: 'Поворозник Емілія', row: 117, group: 'Findi-Ki'}];
    check('звірка: Поворозник 860 (25.11)', "у Школі є Дем'ян з тим самим прізвищем, ім'я в призначенні — батька, сума ≠ бюджету → 🟡 вибір з обома",
      R(EM, ROSTER_KAR, [], 'Додаткові заняття Кар.Дачі, Поворозник Юрій Миколайович, Поворозник Юрій Миколайович', 'Поворозник Юрій Миколайович', 860, {117: 2100, 179: 1800}) || {},
      {status: 'multi', kids: ['Поворозник Емілія|117', "Поворозник Дем'ян|179"], noRow: false});
    check('звірка: Поворозник 23 800', 'сума = бюджет лише Емілії → 🟢 авто',
      R(EM, ROSTER_KAR, [], 'Оплата за навчання, Поворозник Юрій Миколайович', 'Поворозник Юрій Миколайович', 23800, {117: 23800, 179: 27500}) || {},
      {status: 'auto', kids: ['Поворозник Емілія|117']});
    check('звірка: Каньшіна Варвара 8 305', 'кандидат лише з картки (кирилична і), рядок Payment «Каньшiна» (латинська i) → той самий рядок, не «нема рядка»',
      R([{childName: 'Каньшіна Варвара', row: -1, group: 'Findi-Ki'}], [{name: 'Каньшiна Варвара', row: 77, group: 'Findi-Ki'}], [], 'Оплата за навчання, Каньшіна Варвара Сергіївна', 'K3_транз.рахунок', 8305, {77: 0}) || {},
      {status: 'auto', kids: ['Каньшiна Варвара|77']});
    check('звірка: дитина лише з карткою', 'рядка в Payment нема ні в кого → 🔴 з вибором рядка (не 🟢)',
      R([{childName: 'Новенька Оля', row: -1}], ROSTER_KAR, [], 'Оплата', 'Новенька Ірина', 5000, {}) || {},
      {status: 'none', noRow: true});
    check('звірка: Шевченко 17 000 (Школа 228)', 'знайдено за мамою, але є Владислав з тим самим прізвищем і тим самим бюджетом → 🟡',
      R([{childName: 'Шевченко Максим', row: 153}], [{name: 'Шевченко Максим', row: 153}, {name: 'Шевченко Владислав', row: 152}], [], 'Оплата за навчання, 28-15-25, Пирогова Анастасія Володимирівна', 'Пирогова Анастасія Володимирівна', 17000, {152: 17000, 153: 17000}) || {},
      {status: 'multi', kids: ['Шевченко Максим|153', 'Шевченко Владислав|152']});
    check('звірка: Терещук — ім\'я в призначенні', 'брати в індексі, призначення «за Луку» → 🟢 Лука',
      R([{childName: 'Терещук Максим', row: 60}, {childName: 'Терещук Лука', row: 61}], [{name: 'Терещук Максим', row: 60}, {name: 'Терещук Лука', row: 61}], [], 'Оплата за навчання Терещук Луки, 4 клас', 'Терещук Ольга', 14720, {60: 17000, 61: 17000}) || {},
      {status: 'auto', kids: ['Терещук Лука|61']});
    check('звірка: обоє в призначенні', 'названо обох дітей → 🟡 вибір',
      R([{childName: 'Солодуха Лука', row: 70}], [{name: 'Солодуха Лука', row: 70}, {name: 'Солодуха Арсеній', row: 71}], [], 'Оплата Солодуха Арсеній, Солодуха Лука', 'Солодуха Ірина', 17000, {70: 17000, 71: 14720}) || {},
      {status: 'multi'});
    check('звірка: Кіщенко Міланія / картка «Меланія»', 'та сама дитина інакше записана — не однофамілець, лишається 🟢 як було',
      {r: R([{childName: 'Кіщенко Міланія', row: 62}], [{name: 'Кіщенко Міланія', row: 62}], [{childName: 'Кіщенко Меланія', row: -1}], 'Оплата за навчання, пл. Кіщенко Олена', 'Кіщенко Олена', 39000, {62: 39000})},
      {r: null});
    check('звірка: «(Study-ki)» — та сама дитина', 'рядки «Жосткій Нікіта» і «Жосткій Нікіта (Study-ki)» — одна дитина',
      {same: X._rcSameKid('Жосткій Нікіта (Study-ki)', 'Жосткій Нікіта'), diff: X._rcSameKid('Іваненко Катруся', 'Іваненко Саша')}, {same: true, diff: false});
    check('звірка: одна дитина без однофамільців', 'нічого не змінюється',
      {r: R([{childName: 'Іванов Петро', row: 20}], ROSTER_KAR, [], 'Оплата', 'Іванова Марія', 100, {20: 100})}, {r: null});
  } else { fail++; console.log('✗ звірка: _rcNamesakeResolve не знайдено'); }
}

// ── v7.595: звірка — транзит не платник; ім'я з картки не ключ прізвища (Копил Давид на всіх «Юліях», Щербина 06.11) ──
{
  if (src.indexOf('\nfunction _rcParentKey(') >= 0){
    const code = [varLine('_RC_TECH_RE'), fn('_lat2cyr'), fn('_normPayerName'), fn('_rcNameStats'), fn('_rcIsFirstName'), fn('_rcParentKey'), fn('_rcIsTechPayer'), fn('_rcByRemainder')].join('\n') +
      ';return {_rcNameStats, _rcParentKey, _rcIsTechPayer, _rcByRemainder};';
    const X = new Function('trim', code)((x) => String(x == null ? '' : x).trim());
    const names = ['Копил Давид', 'Копил Богдан', 'Пархоменко Юлія', 'Іванова Юлія', 'Сидоренко Юлія', 'Щербина Данило', 'Григоренко Анна', 'Петренко Анна', 'Коваль Анна', 'Погосян Марина', 'Бондар Марина', 'Шевченко Максим', 'Олійник Наталія', 'Мельник Наталія'];
    const st = X._rcNameStats(names);
    const K = (v) => X._rcParentKey(v, st).key;
    check('звірка: ключі батьків', "«Юлія» — не ключ; «Анна Щербина» → щербина; справжнє прізвище лишається; телефон, «-», транзит — не ключ",
      {yu: K('Юлія'), an: K('Анна Щербина'), kop: K('Копил Богдан Костянтинович'), mar: K('Марина'), tel: K('+380 93 302 8528'), dash: K('-'), tr: K('K3_транз.рахунок платежі BP 3916731'), nat: K('Наталія Петрівна'), q: K('"Трикур Тарас Васильович "')},
      {yu: '', an: 'щербина', kop: 'копил', mar: '', tel: '', dash: '', tr: '', nat: '', q: 'трикур'});
    check('звірка: технічний платник', 'транзитний рахунок і організація без «Платник …» — технічні; людина (10 цифр, «від …») — ні; файл без коду — як було',
      {k3: X._rcIsTechPayer({raw: 'K3_транз.рахунок платежі BP 3916731', via: 'bank-unparsed'}, {edrpou: '14360570'}),
       k7: X._rcIsTechPayer({raw: 'К7_Транз.рахунок платежі bp 4696335', via: 'bank-unparsed'}, {}),
       org: X._rcIsTechPayer({raw: 'ТОВ ФК ЕЛАЄНС', via: 'bank-unparsed'}, {edrpou: '38324133'}),
       ind: X._rcIsTechPayer({raw: 'Копил Богдан Костянтинович', via: 'individual'}, {edrpou: '3012345678'}),
       vid: X._rcIsTechPayer({raw: 'Кобзар Оксана', via: 'bank-vid'}, {edrpou: '14360570'}),
       file: X._rcIsTechPayer({raw: 'Іваненко Олена', via: 'bank-unparsed'}, {edrpou: ''})},
      {k3: true, k7: true, org: true, ind: false, vid: false, file: false});
    const roster = [{name: 'Копил Давид', row: 50, group: 'Preschool'}, {name: 'Пархоменко Єва', row: 51}, {name: 'Горідько Юля', row: 52}, {name: 'Кулієва Софія', row: 53}];
    const rem = {50: 20500, 51: 23800, 52: 23800, 53: 0};
    check('звірка: транзит за сумою', '23 800 — двоє з таким залишком (🟡), 20 500 — один (🟢), 999 — нікого (🔴), уже сплачено (0) не кандидат',
      {two: X._rcByRemainder(roster, 23800, (r) => rem[r]).map((c) => c.childName), one: X._rcByRemainder(roster, 20500, (r) => rem[r]).map((c) => c.childName),
       none: X._rcByRemainder(roster, 999, (r) => rem[r]).length, zero: X._rcByRemainder(roster, 0, (r) => rem[r]).length},
      {two: ['Пархоменко Єва', 'Горідько Юля'], one: ['Копил Давид'], none: 0, zero: 0});
    {
      const Y = new Function('trim', [fn('_lat2cyr'), fn('_normPayerName'), fn('_surnameKey'), fn('_fixHomoglyph'), fn('_recSearchBlob'), fn('_rcSurStem'), fn('_rcKidScan')].join('\n') + ';return {_scanRecordForChildren: _rcKidScan};')((x) => String(x == null ? '' : x).trim());
      const kidIdx = {'істомін': [{childName: 'Істомін Родіон', row: 70}], 'кустовський': [{childName: 'Кустовський Микита', row: 71}], 'кулієва': [{childName: 'Кулієва Софія', row: 53}], 'щербина': [{childName: 'Щербина Данило', row: 20}], 'погосян': [{childName: 'Погосян Емілія', row: 30}, {childName: 'Погосян Ерік', row: 31}]};
      const S = (purpose) => Y._scanRecordForChildren({purpose, counterparty: 'K3_транз.рахунок платежі BP 3916731'}, kidIdx).map((c) => c.childName);
      check('звірка: транзит — прізвище дитини в призначенні', 'Кулієва (мама Кулієва Ксенія) → дитина знайдена; Григоренко Анна → нікого (далі за сумою); Погосян — двоє однофамільців (🟡)',
        {k: S('Оплата за навчання, 61-06-09, Кулієва Ксенія Олегівна'), g: S('Оплата за послуги. Львів, згідно договору № 02.50, Григоренко Анна Андріївна'), p: S('Оплата за навчання, дог.№ 75-31-94, Погосян Марина Станіславівна'),
         ist: S('Оплата за навчання, 28-20-26, Істоміна Юлія Іванівна'), kus: S('Додаткові заняття Кар.Дачі, Кустовська Наталія Олегівна'), low: S('Оплата за навчання. Київ від данило щербина'), up: S('Сплата за освітні послуги, КУЛІЄВА КСЕНІЯ')},
        {k: ['Кулієва Софія'], g: [], p: ['Погосян Емілія', 'Погосян Ерік'], ist: ['Істомін Родіон'], kus: ['Кустовський Микита'], low: ['Щербина Данило'], up: ['Кулієва Софія']});
    }
  } else { fail++; console.log('✗ звірка: _rcParentKey не знайдено'); }
}

// ── v7.594: відмітки допів не губляться — експорт не тримає ScriptLock, черга експорту, повтор на фронті ──
{
  const need = ['_dopMutexTry', '_dopQueueAdd', 'dopExportQueueRun', '_dopExpLocked', 'bulkAttendanceMarks', '_attRejectLog'];
  if (need.every((n) => src.indexOf('\nfunction ' + n + '(') >= 0)){
    const LOCK = {held: false, external: false};
    const lockObj = {waitLock(){ if (LOCK.external || LOCK.held) throw new Error('Час очікування для отримання виключного права доступу вичерпано'); LOCK.held = true; },
      tryLock(){ if (LOCK.external || LOCK.held) return false; LOCK.held = true; return true; }, releaseLock(){ LOCK.held = false; }};
    const PROPS = {};
    const props = {getProperty: (k) => (k in PROPS ? PROPS[k] : null), setProperty: (k, v) => { PROPS[k] = String(v); }, deleteProperty: (k) => { delete PROPS[k]; }, getProperties: () => Object.assign({}, PROPS)};
    const mkSheet = (head) => { const d = head.length ? [head] : []; return {d, getDataRange: () => ({getValues: () => d.map((r) => r.slice())}), getLastRow: () => d.length,
      getRange: (r, c, n) => ({setValues: (rows) => { rows.forEach((x, i) => { d[r - 1 + i] = x.slice(); }); }}), appendRow: (x) => d.push(x.slice())}; };
    const ATT = mkSheet(['id', 'date', 'loc', 'group', 'child', 'actId', 'act', 'price', 'by', 'at']);
    const sheets = {};
    const ss = {getSpreadsheetTimeZone: () => 'Europe/Kiev', getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = mkSheet([]))};
    ATT.getParent = () => ss;
    const EXPORTS = [];
    let duringExport = null;
    const env = {
      LockService: {getScriptLock: () => lockObj}, PropertiesService: {getScriptProperties: () => props},
      ScriptApp: {getProjectTriggers: () => [], newTrigger: () => ({timeBased: () => ({everyMinutes: () => ({create(){ PROPS.__trig = '1'; }})})})},
      Utilities: {sleep(){}}, SpreadsheetApp: {flush(){}}, Logger: {log(){}}, MARKS_LOCK_TZ: 'Europe/Kiev', ATTENDANCE_HEADER: new Array(10),
      _getAttendanceSheet: () => ATT, _nextAttendanceId: (sh) => sh.d.slice(1).reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0) + 1, _attIdCommit(){},
      _attDupKey: (d, c, a, tz, l) => [String(d).slice(0, 10), String(l || '').toLowerCase(), String(c).toLowerCase(), Number(a)].join('|'),
      _marksActorIsCfo: () => false, _marksDateLockError: () => '', _subLimitByActId: () => ({}), _journalNormName: (x) => String(x).toLowerCase(),
      _attDateISO: (d) => String(d).slice(0, 10), _dopSubPriceByActId: () => ({}), _dopSubKeysFor: () => null, _subCountInMonth: () => 0, _dopSubNormalize(){},
      _exportAttendanceCore: (p) => { EXPORTS.push(p.loc + ' ' + p.year + '-' + p.month); if (duringExport){ const f = duringExport; duringExport = null; f(); } return {ok: true}; },
    };
    const code = varLine('_DOP_EXP_LOCKED') + '\n' + src.match(/\nvar DOP_EXP_MUTEX_KEY[^\n]*\n/)[0] + varLine('DOP_REJECT_SHEET') + '\n' +
      ['_dopMutexTry', '_dopMutexTouch', '_dopMutexRelease', '_dopQueueAdd', '_dopQueueTargets', '_dopQueueEnsureTrigger', 'dopExportQueueRun', '_dopExportQueueRun__impl', '_dopExpLocked', '_attRejectLog', 'bulkAttendanceMarks'].map(fn).join('\n') +
      ';function _ownerNew(){ return false; } return {dopExportQueueRun, _dopExpLocked, bulkAttendanceMarks, _dopQueueAdd};';
    const X = new Function(...Object.keys(env), code)(...Object.values(env));
    const realNow = Date.now; let NOW = 1e12; Date.now = () => NOW;
    try {
      const T = ['Житомир', 'Житомир', 'Житомир', 'Позняки', 'Осокорки'];
      const mk = (ti) => ({actorId: 9, items: [0, 1, 2].map((k) => ({date: '2026-11-25', loc: T[ti], group: 'Find-iki', child: 'Дитина ' + ti + '-' + k, activityId: 70 + k, activityName: 'Лего', price: 350, markedBy: 'vyhovatel ' + ti}))});
      // 1) експорт іде (тримає прапорець), у цей час 5 вихователів ставлять по 3 відмітки
      PROPS['DOPQ|Житомир|2026|11'] = String(NOW - 60000);
      const res = [];
      duringExport = () => { T.forEach((_, ti) => res.push(X.bulkAttendanceMarks(mk(ti)))); };
      const run1 = X.dopExportQueueRun();
      const allOk = res.every((r) => r.ok && r.results.every((x) => x.ok));
      check('допи: 5 вихователів під час експорту', 'експорт не тримає ScriptLock — усі 15 відміток збережені, жодного LOCK_TIMEOUT',
        {allOk, rows: ATT.d.length - 1, ids: new Set(ATT.d.slice(1).map((r) => r[0])).size, runOk: run1.ok, exported: EXPORTS.slice()},
        {allOk: true, rows: 15, ids: 15, runOk: true, exported: ['Житомир 2026-11']});
      check('допи: черга після відміток', 'місяць оновлений під час прогону лишився в черзі; Позняки й Осокорки додались; прапорець знято',
        {q: Object.keys(PROPS).filter((k) => k.indexOf('DOPQ|') === 0).sort(), busy: PROPS.DOP_EXP_BUSY || null, trig: PROPS.DOPQ_TRIG || null},
        {q: ['DOPQ|Житомир|2026|11', 'DOPQ|Осокорки|2026|11', 'DOPQ|Позняки|2026|11'], busy: null, trig: '1'});
      // 2) повтор тих самих відміток (фронт повторив після обриву мережі) — без дублів
      const again = X.bulkAttendanceMarks(mk(0));
      check('допи: повтор запиту не дублює', 'та сама відмітка вдруге — dup, рядків не додано', {dup: again.results.every((x) => x.dup), rows: ATT.d.length - 1}, {dup: true, rows: 15});
      // 3) зайнятий експорт — не чекає й не падає, а стає в чергу
      PROPS.DOP_EXP_BUSY = String(NOW);
      const q = X._dopExpLocked({loc: 'Бровари', year: 2026, month: 11, _waitMs: 0}, () => ({ok: true}));
      check('допи: експорт зайнятий', '→ ok + queued (не LOCK_TIMEOUT), ключ у черзі', {ok: q.ok, queued: q.queued, inQ: 'DOPQ|Бровари|2026|11' in PROPS}, {ok: true, queued: true, inQ: true});
      delete PROPS.DOP_EXP_BUSY;
      // 4) розбір черги: свіжі (< 15 с) чекають, решта експортується
      NOW += 20000; EXPORTS.length = 0; PROPS['DOPQ|Кругла|2026|11'] = String(NOW - 1000);
      const run2 = X.dopExportQueueRun();
      check('допи: тригер розбирає чергу', 'експортовано 4 місяці, свіжий (Кругла, 1 с тому) — наступної хвилини',
        {n: EXPORTS.length, left: Object.keys(PROPS).filter((k) => k.indexOf('DOPQ|') === 0), runLeft: run2.left}, {n: 4, left: ['DOPQ|Кругла|2026|11'], runLeft: 1});
      // 5) справді зайнятий ScriptLock (інша довга дія) — відмова з retry і запис у «Допи_Відмови»
      LOCK.external = true;
      const rj = X.bulkAttendanceMarks(mk(1));
      LOCK.external = false;
      check('допи: LOCK_TIMEOUT', 'відповідь retry:true (фронт повторить), 3 відмітки в журналі «Допи_Відмови»',
        {ok: rj.ok, retry: rj.retry, code: rj.code, logged: (sheets['Допи_Відмови'] ? sheets['Допи_Відмови'].d.length - 1 : 0)}, {ok: false, retry: true, code: 'LOCK_TIMEOUT', logged: 3});
    } finally { Date.now = realNow; }
  } else { fail++; console.log('✗ допи: функцій черги експорту не знайдено'); }
}
// ── v7.668 (фронт): розклад — «Зараз» (день, половина до/після 13:00), запис без половини — в обох ──
{
  const hp = path.join(__dirname, '..', '..', 'activities.html');
  if (fs.existsSync(hp)){
    const h = fs.readFileSync(hp, 'utf8');
    const hf = (name) => { const i = h.indexOf('function ' + name + '('); let d = 0;
      for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(h.lastIndexOf('\n', i) + 1, k + 1); } };
    const F = new Function(hf('_schNow') + hf('_schIn') + 'return {_schNow, _schIn};')();
    const n1 = F._schNow(new Date(2026, 11, 8, 12, 59)), n2 = F._schNow(new Date(2026, 11, 8, 13, 0)), n3 = F._schNow(new Date(2026, 11, 13, 10, 0));
    const both = {day: 2, half: 'both'}, one = {day: 2, half: '1'};
    check('Розклад: «Зараз» v7.668', 'вт 12:59 → І, 13:00 → ІІ, неділя → 7; «половину не вказано» — в обох половинах, «І» — лише в І',
      [n1, n2, n3.day, F._schIn(both, 2, '1'), F._schIn(both, 2, '2'), F._schIn(one, 2, '2'), F._schIn(one, 3, '1')],
      [{day: 2, half: '1'}, {day: 2, half: '2'}, 7, true, true, false, false]);
  }
}
// ── v7.594 (фронт): відмітка при LOCK_TIMEOUT / обриві мережі — повтор, а не зникнення ──
{
  const hp = path.join(__dirname, '..', '..', 'activities.html');
  if (fs.existsSync(hp)){
    const h = fs.readFileSync(hp, 'utf8');
    const hf = (name) => { const i = h.indexOf('function ' + name + '('); let d = 0;
      for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(h.lastIndexOf('\n', i) + 1, k + 1); } };
    const hv = (name) => /var [A-Z_]+ *=[^;]*;/.exec(h.slice(h.indexOf('var ' + name + ' ')))[0];
    const server = {rows: {}, calls: 0, failFirst: 0, netFail: 0};
    const fetchMock = async (url, o) => {
      server.calls++;
      if (server.netFail > 0){ server.netFail--; throw new Error('Fetch is aborted'); }
      const b = JSON.parse(o.body);
      if (server.failFirst > 0){ server.failFirst--; return {ok: true, text: async () => JSON.stringify({ok: false, code: 'LOCK_TIMEOUT', retry: true, error: 'LOCK_TIMEOUT: Час очікування для отримання виключного права доступу вичерпано'})}; }
      const res = (b.items || []).map((it) => { const k = it.date + '|' + it.child + '|' + it.activityId; if (server.rows[k]) return {ok: true, dup: true}; server.rows[k] = 1; return {ok: true, id: Object.keys(server.rows).length}; });
      return {ok: true, text: async () => JSON.stringify({ok: true, results: res})};
    };
    const QUEUE = [];
    const code = hv('_SP_RETRY_ACTIONS') + '\n' + hv('_SP_RETRY_DELAYS') + '\n' + hf('_spRetryable') + '\n' + hf('safePost') + ';return {safePost};';
    const F2 = new Function('fetch', 'setTimeout', 'clearTimeout', 'AbortController', 'CFG', '_tokBody', 'showToast', 'setSyncState', '_queueOffline', 'navigator', 'replayOfflineQueue',
      code)(fetchMock, (f) => { f(); return 0; }, () => {}, undefined, {SCRIPT_URL: 'x'}, (b) => b, () => {}, () => {}, (a, p) => QUEUE.push(a), {onLine: false}, null);
    (async () => {
      const mk = (t) => ({items: [0, 1, 2].map((k) => ({date: '2026-11-25', loc: 'Житомир', child: 'Д' + t + '-' + k, activityId: 70 + k}))});
      server.failFirst = 7; server.netFail = 2;   // 7 відмов LOCK_TIMEOUT і 2 обриви мережі впереміш між 5 вихователями
      const out = await Promise.all([0, 1, 2, 3, 4].map((t) => F2.safePost('bulkAttendanceMarks', mk(t))));
      check('допи (фронт): 5 вихователів, сервер зайнятий', 'жодна з 15 відміток не загубилась: повтор після LOCK_TIMEOUT і обриву, без дублів, без черги на пристрої',
        {ok: out.every((r) => r.ok), rows: Object.keys(server.rows).length, queued: QUEUE.length}, {ok: true, rows: 15, queued: 0});
      server.failFirst = 100;
      const last = await F2.safePost('bulkAttendanceMarks', mk(9));
      check('допи (фронт): сервер зайнятий довго', 'після 5 повторів — збережено на пристрої (localOnly), не відкат', {localOnly: !!last.localOnly, queued: QUEUE.length}, {localOnly: true, queued: 1});
      server.failFirst = 0;
      const ml = await (async () => { const f = fetchMock; return F2.safePost('bulkAttendanceMarks', {items: []}); })();
      console.log('\n' + pass + ' пройдено, ' + fail + ' з помилкою — ' + path.basename(SRC));
      process.exit(fail ? 1 : 0);
    })();
  }
}

// ── v7.607: зв'язок картка ↔ рядок Payment не на точному збігу імені (Пуща, «Кіщенко Меланія» ↔ «Кіщенко Міланія») ──
if (src.indexOf('\nfunction _kidLinkMap(') >= 0){
  const B = require('./_bankload.js')(SRC);
  const cards = [{name: 'Кіщенко Меланія', id: 'c_Кіщенко Міланія_Пуща'}, {name: 'Лапутько Максим', id: 'c_Лапутько М аксим Віталій_Бігова'},
                 {name: 'Гриб Дарʼя', id: 'c_Гриб Дарʼя_Житомир'}, {name: 'Каньшiна Варвара', id: 'c_x_y'}, {name: 'Невинний Данїїл', id: 'c_Невинний Данїїл_Голосієво'},
                 {name: 'Петренко Іван', id: 'c_Петренко Іван_Пуща'}, {name: 'Петренко Ірина', id: 'c_Петренко Ірина_Пуща'}, {name: 'Солодуха Матвій', id: 'c_s_Голосієво'}];
  const L = B._kidLinkMap(cards, ['Кіщенко Міланія', 'Лапутько М аксим Віталійович', "Гриб Дар'я", 'Каньшіна Варвара', 'Невинний Даніїл', 'Петренко Іра', 'Солодуха Лука', 'Чужий Хтось']);
  const m = {}; Object.keys(L).forEach((n) => { m[n] = L[n].card + ' · ' + L[n].how; });
  check("Payment ↔ картка: зв'язок не на точному імені", 'ID картки (Кіщенко), початок імені (Лапутько), апостроф і латиниця, і/ї; однофамільці й інше ім\'я — не склеюються навмання',
    m, {'Кіщенко Міланія': 'Кіщенко Меланія · id', 'Лапутько М аксим Віталійович': 'Лапутько Максим · prefix', "Гриб Дар'я": 'Гриб Дарʼя · exact',
        'Каньшіна Варвара': 'Каньшiна Варвара · loose', 'Невинний Даніїл': 'Невинний Данїїл · loose'});
  const H = ['Локація', 'Напрямок', 'Тип', 'Група', 'Вихователь', "Ім'я дитини"]; ['Січень','Лютий','Березень','Квітень','Травень','Червень','Липень','Серпень','Вересень','Жовтень','Листопад','Грудень']
    .forEach((mm) => ['Факт-навч', 'Факт-доп', 'Факт-вступ', 'Бюджет-навч', 'Бюджет-доп', 'Статус'].forEach((x) => H.push(mm + '-' + x))); H.push('Вибув');
  const r = (n, bn, bd) => { const a = H.map(() => ''); a[0] = 'Пуща'; a[5] = n; a[H.indexOf('Грудень-Бюджет-навч')] = bn; a[H.indexOf('Грудень-Бюджет-доп')] = bd; return a; };
  const P = B._invPayByName([H, r('Кіщенко Міланія', 20500, 980), r('Інша Дитина', 21000, 0)], 'Пуща', 12);
  const lk = B._kidLinkMap([{name: 'Кіщенко Меланія', id: 'c_Кіщенко Міланія_Пуща'}, {name: 'Інша Дитина', id: 'c_Інша Дитина_Пуща'}], Object.keys(P.pay));
  const sum = (a, b) => a + b, pay = B._kidRekey(P.pay, lk, sum), dop = B._kidRekey(P.dop, lk, sum);
  check('рахунки: Кіщенко Меланія (Пуща)', 'рахунок грудня береться з рядка «Кіщенко Міланія»: навчання 20 500, допи 980', {pay: pay['Кіщенко Меланія'], dop: dop['Кіщенко Меланія']}, {pay: 20500, dop: 980});
  const ver = B._invVerifyDiff([{name: 'Кіщенко Меланія', payName: 'Кіщенко Міланія', paymentSum: 20500, extrasOnlySum: 980}],
    {[B._dopAnKid('Кіщенко Міланія')]: {bs: 20500, be: 980}});
  check('звірка перед розсилкою: інше написання', 'звіряє з рядком Payment за зв\'язком, а не «0 ≠ 20 500»', {ver}, {ver: {}});
  const CH = path.join(__dirname, '..', '..', 'clients.html');
  if (fs.existsSync(CH)){
    const h = fs.readFileSync(CH, 'utf8'), a = h.indexOf('var _KID_HG='), b = h.indexOf('// Індекс «локація|ПІБ рядка Payment»');
    const nf = (() => { const i = h.indexOf('\nfunction nameFold('); let d = 0; for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(i, k + 1); } })();
    const ap = /\nvar _APOSTROPHES_FE\s*=\s*([^\n]*);/.exec(h);
    const FE = new Function((ap ? 'var _APOSTROPHES_FE = ' + ap[1] + ';' : '') + nf + h.slice(a, b) + ';return kidLinkMap;')();
    const cards2 = cards.concat([{name: 'Олександренко Олександр', id: 'c_a_b'}, {name: 'Бойко Іван', id: 'c_b_c'}]);
    const names2 = ['Кіщенко Міланія', 'Лапутько М аксим Віталійович', "Гриб Дар'я", 'Каньшіна Варвара', 'Невинний Даніїл', 'Петренко Іра', 'Солодуха Лука', 'Олександренко Олександра', 'Бойко Іванна'];
    const L2 = B._kidLinkMap(cards2, names2);
    check('Payment ↔ картка: не описка', '«Олександр»/«Олександра», «Іван»/«Іванна» — різні діти, не склеюються', [!!L2['Олександренко Олександра'], !!L2['Бойко Іванна'], L2['Кіщенко Міланія'] && L2['Кіщенко Міланія'].how], [false, false, 'id']);
    check('Payment ↔ картка: 1–2 літери', '«Меланія»/«Міланія» без ID — описка, склеюється', (B._kidLinkMap([{name: 'Кіщенко Меланія', id: ''}], ['Кіщенко Мілания'])['Кіщенко Мілания'] || {}).how, 'loose');
    check('дубль ПІБ v7.742: Ступак Іванка', 'рядок — активній картці, не розірваній',
      B._kidLinkMap([{name: 'Ступак Іванка', id: 'c_old', status: 'terminated'}, {name: 'Ступак Іванка', id: 'c_new', status: 'active'}], ['Ступак Іванка'])['Ступак Іванка'].id, 'c_new');
    check("Payment ↔ картка: фронт = бекенд", 'картка в clients.html знаходить рядок Payment тією ж логікою, що й рахунки', FE(cards2, names2), B._kidLinkMap(cards2, names2));
  }
  const used = ['getInvoiceListData', '_invoiceSumFromYearly', '_bankDebtData'].filter((f) => fn(f).indexOf('_kidLinkMap(') < 0);
  check('зв\'язок картка ↔ Payment — одна функція', 'рахунки, PDF навчання і групи «Банк» беруть зв\'язок з _kidLinkMap', {used}, {used: []});
}

// ── v7.608: ручна знижка відсутності в наступному місяці — експорт не подвоює (Кругла, листопад → грудень) ──
if (src.indexOf('\nfunction _absMovedParse(') >= 0){
  const lat = {'c':'с','o':'о','e':'е','a':'а','p':'р','x':'х','y':'у','i':'і','k':'к','m':'м','t':'т'};
  const E = new Function('_nameFold', '_normNameVac', /\nvar ABS_MOVED_RE[^\n]*/.exec(src)[0] + '\n' + fn('_absMovedParse') + ';return _absMovedParse;')(
    (x) => String(x || '').trim().toLowerCase(), (x) => String(x || '').replace(/\s+/g, '').toLowerCase());
  const H = ['Коли','Ким','Роут','Локація','Дитина','Рік','Місяць','Колонка','Було','Стало','Причина'];
  const M = E([H, ['', 'CFO', 'addLocPaymentStudyDiscount', 'Кругла', 'Яременко Ярослав', 2026, 12, 'Бюджет-навч BH52', 18000, '=18000-4500', 'відпустка листопада, 1 тиждень [знижка відсутності 2026-11 → 2026-12]'],
                  ['', 'CFO', 'addLocPaymentStudyDiscount', 'Кругла', 'Інша Дитина', 2026, 12, 'x', 1, 1, 'Приведи друга'],
                  ['', 'CFO', 'setLocPaymentBudget', 'Кругла', 'Третя Дитина', 2026, 12, 'x', 1, 1, '[знижка відсутності 2026-11 → 2026-12]']], 'Кругла');
  check('знижка відсутності вручну: без подвоєння', 'експорт бачить ручний запис і в листопаді, і в грудні; інші правки не рахуються',
    {keys: Object.keys(M).sort()}, {keys: ['яременкоярослав|2026-11', 'яременкоярослав|2026-12']});
  check('знижка відсутності вручну: експорт пропускає', 'exportVacationDiscountToPayments не пише клітинку дитини з ручним записом місяця',
    {uses: /_absMovedParse\(/.test(fn('exportVacationDiscountToPayments')) && /status: 'moved'/.test(fn('exportVacationDiscountToPayments'))}, {uses: true});
}

if (src.indexOf('\nfunction _invYearBudgetsRead(') >= 0) check('рахунки Управління 2027', 'бюджет місяця читається і для Управління', {on: /_payFileFor\(loc, payYear, \{allowUpr:true\}\)/.test(fn('_invYearBudgetsRead'))}, {on: true});
if (src.indexOf('_in && _f < _c1') >= 0){
  const x = fn('exportVacationDiscountToPayments'), y = fn('_vacDiscForTarget');
  check('ручна знижка: порядок і межа місяців', 'експорт до ручного запису — без хибної тривоги; журнал не прочитано — не пишемо; частина місяця',
    {ord: /_jm\.sum\) \+ _left\) < 1\) _left = 0/.test(x), jr: /catch\(_mv\)[^\n]*return \{ok:false/.test(x), clip: /_in && _f < _c1 \? _c1 : _f/.test(y)}, {ord: true, jr: true, clip: true});
}
// ── v7.831: ручний запис ховає лише свій тиждень ──
if (src.indexOf('\nfunction _absMovedLeft(') >= 0){
  const L = new Function(/\nvar ABS_MOVED_RE[^\n]*/.exec(src)[0] + '\n' + fn('_absMovedLeft') + ';return _absMovedLeft;')();
  const T = 'відпустка листопада, 1 тиждень (16.11–20.11), 25% [знижка відсутності 2026-11 → 2026-12] · -4500', D = {from:'2026-12-08', to:'2026-12-14', sum:4500}, N = {from:'2026-11-16', to:'2026-11-20', sum:4500};
  check('ручна знижка: інший тиждень', 'груднева відпустка рахується, листопадова вдруге — ні; без дат у записі — як раніше; межа року',
    {dec: L(T, [D]), nov: L(T, [N]), both: L(T, [N, D]), blind: L('[знижка відсутності 2026-11 → 2026-12]', [D]), two: L(T + ' || відпустка (08.12–14.12) [знижка відсутності 2026-12 → 2027-01]', [N, D]),
     year: L('(28.12–01.01) [знижка відсутності 2026-12 → 2027-01]', [{from:'2026-12-28', to:'2027-01-01', sum:9}, {from:'2027-01-11', to:'2027-01-15', sum:7}]), back: L('(29.12–05.01) [знижка відсутності 2027-01 → 2027-02]', [{from:'2026-12-29', to:'2027-01-05', sum:9}])},
    {dec: 4500, nov: 0, both: 4500, blind: 0, two: 0, year: 7, back: 0});
}

// ── v7.610: щоденна звірка експортів + знижки не в чужий рік ──
if (src.indexOf('\nfunction _auditEvalLoc(') >= 0){
  const A = new Function(varLine('MONTHS_CAL') + '\n' + ['_nextMonth', '_prevYM', '_htmlEsc', '_auditExpMonths', '_auditEvalLoc', '_auditExpPausesFrom', '_auditExpText'].map(fn).join('\n') +
    ';return {_auditExpMonths, _auditEvalLoc, _auditExpPausesFrom, _auditExpText};')();
  const closed = (y, m) => y === 2026 && m <= 9;
  check('звірка експортів: місяці', '27.11 — знижки за листопад і грудень, відмітки жовтня й листопада; 01.12 — без січня 2027 (інший файл)',
    {nov: A._auditExpMonths(2026, 11, 2026, closed), dec: A._auditExpMonths(2026, 12, 2026, closed), oct: A._auditExpMonths(2026, 10, 2026, closed).src},
    {nov: {disc: [{y: 2026, m: 11}, {y: 2026, m: 12}], src: [{y: 2026, m: 10}, {y: 2026, m: 11}]}, dec: {disc: [{y: 2026, m: 12}], src: [{y: 2026, m: 11}]}, oct: [{y: 2026, m: 10}]});
  const raw = {disc: [{m: 11, res: {ok: true, summary: {toApply: 3, toAdjust: 0, toRestore: 0, notFound: 0, expectedTotal: 25895, journalTotal: 12395}, rows: [{name: 'Яременко Ярослав', expected: 4500, journal: 0, action: 'apply'}, {name: 'Шиш Устим', expected: 4500, journal: 4500, action: 'ok'}]}},
                      {m: 12, res: {ok: true, summary: {toApply: 0, toAdjust: 0, toRestore: 0, notFound: 0}, rows: []}}],
               dop: [{m: 11, res: {ok: true, cellsWritten: 1, formulaCellsConverted: 0, notFound: [], details: [{child: 'Магомедов Самір', currentBefore: 1760, newCell: 2160}, {child: 'Інший', currentBefore: 500, newCell: 500}]}}],
               sal: [{m: 11, res: {ok: true, cellsWritten: 0, notFound: []}}, {m: 10, res: {ok: false, code: 'NO_MARKS', error: 'немає відміток'}}],
               pred: [{m: 11, res: {ok: true, cellsWritten: 0, rowsAdded: 0}}, {m: 10, res: {queued: true, ok: true}}]};
  check('звірка експортів: розбіжності', 'лише те, що експорт записав би; «немає відміток» — не розбіжність; черга — позначено',
    {lines: A._auditEvalLoc(raw)},
    {lines: ['знижки листопад: система 25895 ≠ Payment 12395 (дітей: 3 — Яременко Ярослав 4500/0)', 'допи → Payment (відмітки листопад): не збігається клітинок — 1 (Магомедов Самір 1760→2160)',
             'предметники → Salary (відмітки жовтень): експорт у черзі — не перевірено']});
  check('звірка експортів: паузи', 'пауза знижок, вимкнений PAY_AUTO, відсутній нічний тригер — у звіті; усе ввімкнено — порожньо',
    {on: A._auditExpPausesFrom({'Кругла': true}, {PAY_AUTO: '0'}, ['nightlyExportGuarantee', 'promoNightly']).length,
     off: A._auditExpPausesFrom({}, {PAY_AUTO: '1'}, ['nightlyVacExportGuarantee', 'nightlyExportGuarantee', 'promoNightly'])}, {on: 3, off: []});
  const ok = {day: '2026-11-28', locs: ['Кругла', 'Пуща'], pos: 2, res: []};
  check('звірка експортів: Telegram', 'без розбіжностей і пауз — нічого не надсилаємо; з розбіжністю — список; не запускалась — попередження',
    {empty: A._auditExpText(ok, [], '2026-11-28'), has: /Кругла[\s\S]*Яременко/.test(A._auditExpText({day: '2026-11-28', locs: ['Кругла'], pos: 1, res: [{loc: 'Кругла', issues: ['знижки: Яременко']}]}, [], '2026-11-28')),
     stale: /не запускалась/.test(A._auditExpText(ok, [], '2026-11-29'))}, {empty: '', has: true, stale: true});
  check('звірка експортів: без нових тригерів', 'їде на tgSlaCheck (ліміт тригерів проєкту), вмикач — властивість; жодного newTrigger у звірці',
    {piggy: /_auditExpPiggy\(\)/.test(fn('invoiceQueueTick')) && !/_auditExpPiggy/.test(fn('tgSlaCheck')),
     noTrig: ['_auditExpRun', '_auditExpPiggy', 'auditExportsSetup', '_auditExpStart'].every((f) => fn(f).indexOf('newTrigger') < 0)}, {piggy: true, noTrig: true});
  const PH = new Function(/\nvar AUDIT_EXP_KEY[^;]*;/.exec(src)[0] + '\n' + fn('_auditExpPhase') + ';return _auditExpPhase;')();
  check('звірка експортів: лише вночі', '01:00–06:00 — прогін; 09:00 і далі — лише звіт (раз на день); удень і ввечері прогонів немає; не в tgSlaCheck',
    {h: [0, 1, 3, 5, 6, 8, 9, 14, 23].map((h) => h + ':' + PH(h)), sla: !/_auditExp/.test(fn('tgSlaCheck'))},
    {h: ['0:idle', '1:run', '3:run', '5:run', '6:idle', '8:idle', '9:report', '14:report', '23:report'], sla: true});
  check('знижки відсутності: не в чужий рік', 'v7.724: січень 2027 — у файл 2027 (не у 2026); колонка — за розкладкою локації (7 колонок)',
    {year: /_y27 \? _payRegFor\(loc, year\)/.test(fn('exportVacationDiscountToPayments')) && /_y27 && \(!_yearFileId\(loc, year\)/.test(fn('exportVacationDiscountToPayments')), cpm: /_paymentLayout\(_vCpm\)/.test(fn('exportVacationDiscountToPayments'))}, {year: true, cpm: true});
}

// ── v7.610: картки для рядків Payment без картки (Нац.Гвардії) ──
if (src.indexOf('\nfunction _cardsFromPayPlan(') >= 0){
  const B = require('./_bankload.js')(SRC);
  const b = (n, d) => ({11: {navch: n, dop: d}, 12: {navch: 0, dop: 0}});
  const P = B._cardsFromPayPlan([{name: 'Капоріков Еван 715', group: 'Мандрівники', bud: b(18000, 980)}, {name: 'Савчук Софія 717', group: 'Preschool', bud: b(6750, 0)},
      {name: 'Єлагін Марк(Леонов)', group: 'Мандрівники', bud: b(18000, 0)}, {name: 'Тихий Без Бюджету', group: 'Пізнайки', bud: b(0, 0)}, {name: '(без імені, р.6)', group: '(без групи)', departed: true, bud: b(0, 0)},
      {name: 'Існуюча Дитина 12', group: 'Пізнайки', bud: b(18000, 0)}],
    [{name: 'Єлагін Марк', id: 'c_Єлагін Марк_Нац.Гвардії '}, {name: 'Існуюча Дитина 12', id: 'c_x'}], [11, 12], (g, n) => ({'Савчук Софія 717': 'Розумники'})[n] || g);
  check('картки з Payment: кому створюємо', 'лише рядки без картки (схоже написання — картка є) з бюджетом листопада/грудня; група — як у ростері «Оплат»; без бюджету — списком',
    {create: P.create.map((x) => x.name + ' · ' + x.group), noBudget: P.noBudget.map((x) => x.name), departed: P.departed.length, linked: P.linked.map((x) => x.name + '→' + x.card)},
    {create: ['Капоріков Еван 715 · Мандрівники', 'Савчук Софія 717 · Розумники'], noBudget: ['Тихий Без Бюджету'], departed: 1, linked: ['Єлагін Марк(Леонов)→Єлагін Марк']});
  check('картки з Payment: Payment не чіпаємо', 'createCardsFromPayment пише лише «Клієнти» (без addPaymentRow / setLocPaymentBudget / агрегату)',
    {bad: ['addPaymentRow(', 'setLocPaymentBudget(', '_aggregateOneLoc(', '_autoCreatePaymentForNewCard(', 'saveClient('].filter((f) => fn('createCardsFromPayment').indexOf(f) >= 0)}, {bad: []});
}

// ── v7.612: квота тригерів, допи → Payment за зв'язком, закриті місяці в OPEX / ЗП ──
if (src.indexOf('\nfunction _invTickDue(') >= 0){
  const Q = new Function(/\nvar INV_TICK_IDLE_MS[^\n]*/.exec(src)[0] + '\n' + (/\nvar DSNAP_MIN_AGE_S[^\n]*/.exec(src) || [''])[0] + '\n' + fn('_invTickDue') + '\n' + fn('_dsStale') + ';return {_invTickDue, _dsStale};')();
  const now = 1e12;
  check('квота: черга рахунків за подією', 'повний прохід — є нове (вебхук) або минуло 6 год (v7.689; було 2); інакше тік порожній',
    {dirty: Q._invTickDue('1', now - 60000, now), idle: Q._invTickDue(null, now - 121 * 60000, now), late: Q._invTickDue(null, now - 361 * 60000, now), first: Q._invTickDue(null, null, now)},
    {dirty: true, idle: false, late: true, first: true});
  check('квота: знімки дашборда', 'частина перебудовується, коли знімок застарів, або коли змінились дані — але не частіше 1 разу на годину (v7.616)',
    {same: Q._dsStale({sig: '1,2', at: now - 600000}, '1,2', 10800, now), changed10m: Q._dsStale({sig: '1,2', at: now - 600000}, '1,3', 10800, now), changed2h: Q._dsStale({sig: '1,2', at: now - 7200000}, '1,3', 10800, now),
     old: Q._dsStale({sig: '', at: now - 11000000}, '', 10800, now), none: Q._dsStale(null, '', 3600, now)},
    {same: false, changed10m: false, changed2h: true, old: true, none: true});
  check('квота: статті рахунків', 'заявки «чекає» без локації не забирають пачку; пропущені — кеш 6 год; час приміток на tgSlaCheck рахується',
    {noLoc: /не локація/.test(fn('_catPendingSweep')) && /cat_skip_/.test(fn('_catPendingSweep')), notes: /_trigAcc\('notesTick \(на tgSlaCheck\)'/.test(src), webhook: /_invDirty\(/.test(fn('tgInvoiceWebhook'))},
    {noLoc: true, notes: true, webhook: true});
  const B = require('./_bankload.js')(SRC);
  const L = new Function('_kidLinkMap', fn('_dopLinkMarks') + ';return _dopLinkMarks;')(B._kidLinkMap);
  const norm = (x) => String(x).replace(/\s+/g, '').toLowerCase();
  const sum = {[norm('Лапутько Максим')]: {names: {'Лапутько Максим': 1}, m: {12: 2550}}, [norm('Кіщенко Меланія')]: {names: {'Кіщенко Меланія': 1}, m: {12: 980}},
               [norm('Петренко Іван')]: {names: {'Петренко Іван': 1}, m: {12: 500}}, [norm('Нема Ніде')]: {names: {'Нема Ніде': 1}, m: {12: 100}}};
  const pay = {[norm('Лапутько М аксим Віталійович')]: 5, [norm('Кіщенко Міланія')]: 6, [norm('Петренко Іванна')]: 7};
  const out = L(sum, pay, ['Лапутько М аксим Віталійович', 'Кіщенко Міланія', 'Петренко Іванна'], [{name: 'Кіщенко Меланія', id: 'c_Кіщенко Міланія_Пуща'}], norm);
  check('допи → Payment: зв\'язок картка ↔ рядок', 'відмітки «Кіщенко Меланія» → рядок «Кіщенко Міланія» (ID картки), «Лапутько Максим» → «Лапутько М аксим Віталійович»; Іван ≠ Іванна; невідомий — у «немає рядка»',
    {links: out.map((x) => x.marks + '→' + x.payment), kish: sum[norm('Кіщенко Міланія')] && sum[norm('Кіщенко Міланія')].m[12], left: Object.keys(sum).filter((k) => !pay[k]).sort()},
    {links: ['Лапутько Максим→Лапутько М аксим Віталійович', 'Кіщенко Меланія→Кіщенко Міланія'], kish: 980, left: [norm('Нема Ніде'), norm('Петренко Іван')].sort()});
  check('закриті / заморожені місяці: OPEX і ЗП з відомості', 'opexAddExpenses пропускає позицію закритого місяця, salaryReconcileApply відмовляє (запис і відкат)',
    {opex: /_isMonthClosed\((year|iy), mon\)/.test(fn('opexAddExpenses')), sal: /if \(!dryRun && _isMonthClosed\(year, month\)\) return _closedMonthError/.test(fn('salaryReconcileApply')),
     dop: /_dopLinkMarks\(/.test(fn('_exportAttendanceToPaymentsCore'))}, {opex: true, sal: true, dop: true});
}

// ── v7.613: SLA лідів — кнопки-переходи не закривають SLA ──
if (src.indexOf('\nfunction _leadIsNavAct(') >= 0){
  const N = new Function(/\nvar LEAD_NAV_ACTS[^\n]*/.exec(src)[0] + '\n' + fn('_leadIsNavAct') + ';return _leadIsNavAct;')();
  check('SLA лідів: що є реакцією', 'меню екскурсії / передзвону, години, «назад», запит примітки — не реакція; взяти, додзвонився, не відповів, дата, договір, причина відмови — реакція',
    {nav: ['exc', 'later', 'note', 'campaign', 'back', 'exth:10', 'cbth:9', 'extback', 'refuse', 'exother'].filter((a) => !N(a)),
     real: ['take', 'call_ok', 'call_no', 'sign', 'exd:28.11', 'ext:10:00', 'cbd:28.11', 'cbt:9:00', 'r:price'].filter((a) => N(a)), reassign: N('reassign')}, {nav: [], real: [], reassign: true});
  check('SLA лідів: першочергово', 'у tgSlaCheck немає нічної звірки; реакцію ставить лише не-перехід',
    {sla: !/_auditExpPiggy/.test(fn('tgSlaCheck')), gate: /if \(!_leadIsNavAct\(act\)\) _leadTouchReaction/.test(fn('_tgHandleCallback'))}, {sla: true, gate: true});
}

// ── v7.615: ліди — лише наша таблиця, таблицю маркетолога не читаємо ──
if (/\nvar LEADS_HISTORY_IN_STATS/.test(src)){
  check('ліди: без таблиці маркетолога', 'id таблиці маркетолога немає в коді; імпорт «Ліди_Історія» вимкнено; історія не йде в статистику / воронку / звіт',
    {id: /1XfLgI_0hEO/.test(src), srcId: /\nvar LEADS_HIST_SRC_ID\s*=\s*'';/.test(src), off: /\nvar LEADS_HISTORY_IN_STATS = false;/.test(src),
     guardImport: /if \(!LEADS_HIST_SRC_ID\)/.test(fn('_importLeadsHistory')), guardStats: /if \(!LEADS_HISTORY_IN_STATS\) return \[\];/.test(fn('_leadsFromHistory'))},
    {id: false, srcId: true, off: true, guardImport: true, guardStats: true});
  check('звірка: тригер-сирота', 'auditExportsNightly нічого не робить без AUDIT_EXP_ON; auditExportsSetup прибирає тригери звірки',
    {nightly: /AUDIT_EXP_ON'\) !== '1'( \|\| _trigPaused\('audit'\))?\) return;/.test(fn('auditExportsNightly')), setup: /deleteTrigger/.test(fn('auditExportsSetup'))}, {nightly: true, setup: true});

  // v7.742
  const TP = new Function(fn('_trigPausedIn') + '\nreturn _trigPausedIn;')();
  check('квота v7.742: пауза до кінця доби', 'звірка експортів, пропозиції «Залишилось рознести», «Боржники» — лише сьогодні; інші ключі й завтра — ні',
    {today: TP({day: '2026-12-16', keys: ['audit', 'rcPend', 'bankDebt']}, 'rcPend', '2026-12-16'), tomorrow: TP({day: '2026-12-16', keys: ['audit']}, 'audit', '2026-12-17'),
     other: TP({day: '2026-12-16', keys: ['audit']}, 'bankDebt', '2026-12-16'), tick: /_trigPaused\('audit'\)[\s\S]*_trigPaused\('rcPend'\)[\s\S]*_trigPaused\('bankDebt'\)/.test(fn('invoiceQueueTick'))},
    {today: true, tomorrow: false, other: false, tick: true});

}

// ── v7.616: бот лідів за аудитом ──
if (src.indexOf('\nfunction _slaActions(') >= 0){
  const H = /\nvar LEADS_BOT_HEADER = \[([\s\S]*?)\];/.exec(src)[1];
  const consts = 'var LEADS_BOT_HEADER = [' + H + ']; var LB = {}; LEADS_BOT_HEADER.forEach(function(h,i){ LB[h]=i; }); var TG_M15 = 15, TG_M30 = 30, TG_CALLH = 2, TG_TEST = false; function _leadObj(){ return {}; } function _leadCardText(){ return "CARD"; }' + (/\nvar TG_QUIET_FROM[^\n]*/.exec(src) || [''])[0];
  const L = new Function(consts + '\n' + ['_leadMs', '_fmtTime', '_htmlEsc', '_leadDateParts', '_leadDateFull', '_leadDM', '_leadDateTimeMs', '_exc2hOk', '_leadWaits', '_leadsWaitingCount', '_slaSkip', '_slaActions'].concat(src.indexOf('\nfunction _slaBaseMs(') >= 0 ? ['_tgQuietAt', '_slaBaseMs'] : []).map(fn).join('\n') +
    '\n' + /\nvar EXC2H_GRACE_MS[^\n]*/.exec(src)[0] + '\n' + /\nvar LEADS_WAITING_PROP[^\n]*/.exec(src)[0] + ';return {LB, LEADS_BOT_HEADER, _leadDateFull, _leadDM, _leadDateTimeMs, _exc2hOk, _leadsWaitingCount, _slaSkip, _slaActions, _leadMs};')();
  const dec = new Date(2026, 11, 30, 12, 0).getTime(), nov = new Date(2026, 10, 29, 12, 0).getTime();
  check('ліди: дата з роком', 'нова дата — дд.мм.рррр; «05.01» у грудні — наступний рік; дата до 7 днів тому — цей рік; рік у тексті береться як є',
    {jan: L._leadDateFull('05.01', dec), week: L._leadDateFull('25.12', dec), old: L._leadDateFull('20.11', dec), full: L._leadDateFull('03.03.2026', dec), dm: L._leadDM('05.01.2027')},
    {jan: '05.01.2027', week: '25.12.2026', old: '20.11.2027', full: '03.03.2026', dm: '05.01'});
  const row = (o) => { const a = L.LEADS_BOT_HEADER.map(() => ''); Object.keys(o).forEach((k) => { a[L.LB[k]] = o[k]; }); return a; };
  const who = () => ({tag: '@dir', warn: '', missing: false});
  const at = (s) => L._leadMs(s);
  const ex = row({lead_id: 'x', status: 'excursion', excursion_date: '05.01', excursion_time: '11:00', reminders: '{}', child: 'Софія'});
  const keys = (r, nowS) => L._slaActions(r, at(nowS), nowS, who).map((a) => a.key + (a.text ? '+' : '-'));
  check('ліди: екскурсія в січні, записана в грудні', 'нагадування не «згоряють»: 30.12 нічого; 04.01 18:00 — «завтра»; 05.01 09:00 — «за 2 год»',
    {dec30: keys(ex, '30.12.2026 12:00'), eve: keys(ex, '04.01.2027 18:02'), pre2: keys(row({lead_id: 'x', status: 'excursion', excursion_date: '05.01.2027', excursion_time: '11:00', reminders: '{"exEve":1}'}), '05.01.2027 09:03')},
    {dec30: [], eve: ['exEve+'], pre2: ['ex2h+']});
  const late = row({lead_id: 'y', status: 'excursion', excursion_date: '27.11.2026', excursion_time: '21:40', reminders: '{"exEve":1}'});
  check('ліди: «за 2 год» лише коли ≥ 2 год', 'екскурсію записали за 38 хв — «за 2 год» не шлемо, лише позначаємо',
    {late: keys(late, '27.11.2026 21:02'), ok: L._exc2hOk(at('27.11.2026 21:40'), at('27.11.2026 19:43')), no: L._exc2hOk(at('27.11.2026 21:40'), at('27.11.2026 21:02'))},
    {late: ['ex2h-'], ok: true, no: false});
  const nw = row({lead_id: 'z', status: 'new', created_at: '28.11.2026 10:00', reminders: '{}'});
  check('ліди: SLA 15 / 30 хв', '15 хв — нагадування (r1_sent_at), 30 хв — ескалація (r2_sent_at); реакція — нічого',
    {m14: keys(nw, '28.11.2026 10:14'), m15: keys(nw, '28.11.2026 10:15'), m31: keys(row({lead_id: 'z', status: 'new', created_at: '28.11.2026 10:00', reminders: '{"r1":"x"}'}), '28.11.2026 10:31'),
     reacted: keys(row({lead_id: 'z', status: 'new', created_at: '28.11.2026 10:00', first_reaction_at: '28.11.2026 10:05', reminders: '{}'}), '28.11.2026 10:40'),
     col: (() => { const r = nw.slice(); L._slaActions(r, at('28.11.2026 10:16'), '28.11.2026 10:16', who)[0].patch.forEach((f) => f(r)); return [r[L.LB.r1_sent_at], r[L.LB.first_reaction_at]]; })()},
    {m14: [], m15: ['r1+'], m31: ['r2+'], reacted: [], col: ['28.11.2026 10:16', '']});
  const na = row({lead_id: 'n', status: 'no_answer', last_noanswer_at: '28.11.2026 08:00', call_attempts: '0', reminders: '{}'});
  const na1 = row({lead_id: 'n', status: 'no_answer', last_noanswer_at: '28.11.2026 08:00', call_attempts: '1', reminders: '{"na1":"28.11.2026 10:01"}'});
  check('ліди: «не відповів» (v7.619)', '+2 год після натиску — «час набрати ще раз» (спроба 2/3); 30 хв без дії — ескалація повним текстом у групу (v7.633), статус не змінюється; повтор — без дублю',
    {h1: keys(na, '28.11.2026 09:30'), h2: keys(na, '28.11.2026 10:01'), wait: keys(na1, '28.11.2026 10:20'), esc: keys(na1, '28.11.2026 10:31'),
     escDm: /Родина чекає на повторний дзвінок/.test(L._slaActions(na1, at('28.11.2026 10:31'), '28.11.2026 10:31', who)[0].text) && !L._slaActions(na1, at('28.11.2026 10:31'), '28.11.2026 10:31', who)[0].dm, noAuto: L._slaActions(na1, at('28.11.2026 10:31'), '28.11.2026 10:31', who).every((a) => !a.mirror),
     done: keys(row({lead_id: 'n', status: 'no_answer', last_noanswer_at: '28.11.2026 08:00', call_attempts: '1', reminders: '{"na1":"x","naEsc1":"y"}'}), '28.11.2026 12:00')},
    {h1: [], h2: ['na1+'], wait: [], esc: ['naEsc1+'], escDm: true, noAuto: true, done: []});
  const W = [L.LEADS_BOT_HEADER, nw, row({lead_id: 'a', status: 'signed'}), row({lead_id: 'b', status: 'excursion', excursion_date: '27.11.2026', reminders: '{"exEve":1,"ex2h":1,"exAfter":1}'}), na];
  check('ліди: лічильник, що чекають', 'новий без реакції і «не відповів» — чекають; договір і відпрацьована екскурсія — ні; 0 — tgSlaCheck не читає таблицю (але раз на годину — повний прохід)',
    {n: L._leadsWaitingCount(W), skip0: L._slaSkip('0', Date.now() - 600000, Date.now()), hourly: L._slaSkip('0', Date.now() - 3700000, Date.now()), unknown: L._slaSkip(null, Date.now(), Date.now())},
    {n: 2, skip0: true, hourly: false, unknown: false});
  const sla = fn('_tgSlaCheck__impl');
  check('ліди: tgSlaCheck під замком', 'перечитує рядок під LockService і пише лише поля нагадувань; реакція не чіпає r1_sent_at; doPost вебхука й макс. час логуються; tgWebhookInfo — лише читання',
    {lock: /getUserLock\(\)/.test(sla) && /tryLock/.test(sla) && /var fresh = sh\.getRange/.test(sla), noOldWrite: !/sh\.getRange\(r\+1,1,1,row\.length\)\.setValues\(\[row\]\)/.test(sla),
     touch: !/r1_sent_at/.test(fn('_leadTouchReaction')), doPost: /_trigAcc\('·doPost: tgWebhook'/.test(src), max: /x\.max = ms/.test(fn('_trigAcc')),
     info: /getWebhookInfo/.test(fn('tgWebhookInfo')) && !/setWebhook|deleteWebhook/.test(fn('tgWebhookInfo')), notes: /NOTES_TICK_EVERY_MS/.test(fn('_notesTickPiggy')), net: /weeklyOwnerReport\(\)/.test(fn('_ownerReportSafetyNet'))},
    {lock: true, noOldWrite: true, touch: true, doPost: true, max: true, info: true, notes: true, net: true});
  const RL = path.join(__dirname, '..', '..', '_worker', 'tg-relay.js');
  if (fs.existsSync(RL)) check('реле: помилки в лог', 'замість .catch(() => {}) — console.error зі статусом і текстом; Telegram і далі отримує 200',
    {silent: /\.catch\(\(\) => \{\}\)\s*\/\/ збій exec/.test(fs.readFileSync(RL, 'utf8')), log: /console\.error/.test(fs.readFileSync(RL, 'utf8')), ok200: /return new Response\('ok', \{ status: 200 \}\)/.test(fs.readFileSync(RL, 'utf8'))},
    {silent: false, log: true, ok200: true});
}

// ── v7.617: бот лідів — швидкодія натиску і відмова «інше» ──
if (src.indexOf('\nfunction _leadRowV(') >= 0){
  const cb = fn('_tgHandleCallback'), seen = fn('_tgSeen'), sheet = fn('_leadsBotSheet');
  check('ліди: відповідь на натиск першою', 'answerCallbackQuery — перший рядок обробника; дедуп апдейтів без ScriptLock; шапка «Ліди_Бот» перевіряється раз на 6 год',
    {ackFirst: /try\{\s*_tgAck\(cq\);/.test(cb.slice(0, 120)), noLock: !/getScriptLock/.test(seen), hdr: /lb_hdr_ok_/.test(sheet) && /_LB_SHEET_MEMO/.test(sheet)}, {ackFirst: true, noLock: true, hdr: true});
  check('ліди: без читання всього аркуша', 'натиск читає лише рядок ліда (TextFinder), директорів — з CacheService, дзеркало — після відповіді',
    {row: ['_leadTouchReaction', '_tgUpdateLead', '_tgEditKb', '_tgSetPending', '_tgHandlePending'].filter((f) => !/_leadRowV\(sh, /.test(fn(f)) || /getDataRange\(\)\.getValues\(\)/.test(fn(f))),
     dirs: /CacheService/.test(fn('_tgDirsRows')), learn: /_tgDirsRows\(\)\.some/.test(fn('_tgLearnUserId')), mirror: /_mirrorFlush\(\)/.test(fn('tgWebhook')) && /_MIRROR_DEFER\[/.test(fn('_mirrorSafe'))},
    {row: [], dirs: true, learn: true, mirror: true});
  const R = /\nvar LEAD_REFUSE = (\[[\s\S]*?\]\s*\]);/.exec(src);
  const LR = new Function('return ' + R[1])();
  check('ліди: відмова — 5 причин', 'переїзд / за кордон, фінанси / дорого, школа / держсадок, логістика / далеко, інше; «інше» просить свій текст; причина на картці',
    {list: LR.map((x) => x[2]), other: /act==='r:other'/.test(cb) && /'refother'/.test(cb), pending: /kind==='refother'/.test(fn('_tgHandlePending')), reply: /'інше: '\+/.test(fn('_tgHandleReply')),
     card: /Причина відмови/.test(fn('_leadCardText'))},
    {list: ['переїзд / за кордон', 'фінанси / дорого', 'школа / держсадок', 'логістика / далеко', 'інше'], other: true, pending: true, reply: true, card: true});
  check('ліди: ручна дата ставить статус', 'після «✏️ Інша» дата екскурсії / передзвону знову ставить статус (баг коментаря v7.616)',
    {exc: /_leadDateFull\(\('0'\+dm\[1\]\)\.slice\(-2\)\+'\.'\+\('0'\+dm\[2\]\)\.slice\(-2\)\); row\[LB\.status\]='excursion';/.test(fn('_tgHandlePending')),
     cb: /_leadDateFull\(\('0'\+cm\[1\]\)\.slice\(-2\)\+'\.'\+\('0'\+cm\[2\]\)\.slice\(-2\)\); row\[LB\.status\]='callback_later';/.test(fn('_tgHandlePending'))}, {exc: true, cb: true});
  // псевдо-v з _leadRowV: v[r] — рядок, r+1 — номер рядка в аркуші
  const RV = new Function('LB', 'LEADS_BOT_HEADER', fn('_leadRowV') + ';return _leadRowV;')({lead_id: 0}, ['lead_id', 'x']);
  const fake = {getLastRow: () => 5, getLastColumn: () => 2, getRange: (r, c, n, w) => ({createTextFinder: () => ({matchEntireCell: () => ({findNext: () => ({getRow: () => 4})})}), getValues: () => [['ld_b', 'дані']]})};
  const vv = RV(fake, 'ld_b');
  check('ліди: рядок ліда без читання аркуша', 'знайдений у рядку 4 → v[3] — рядок, sh.getRange(r+1) = 4', {len: vv.length, row: vv[3], nulls: vv.slice(0, 3).every((x) => x === null)}, {len: 4, row: ['ld_b', 'дані'], nulls: true});
}

// ── v7.617: маршрут тексту в групі лідів (Тест4) ──
if (src.indexOf('\nfunction _tgTextRoute(') >= 0){
  const RT = new Function(fn('_tgTextRoute') + ';return _tgTextRoute;')();
  const digits = (t) => t.replace(/\D/g, '').length;
  check('ліди: новий лід не губиться як введення', 'від тієї ж людини чекали примітку, а вона пише лід з телефоном — створюється новий лід',
    {lead: RT(true, false, digits('Позняки Тест4 3 роки 0670000004'), false), cmd: RT(true, false, 0, true)}, {lead: 'newlead', cmd: 'newlead'});
  check('ліди: очікуване введення', 'без телефону від тієї ж людини — введення (примітка/кампанія/час); дата з часом не плутається з телефоном; без очікування — звичайний чат',
    {note: RT(true, false, digits('передзвонити ввечері'), false), time: RT(true, false, digits('25.08 о 14:30'), false), chat: RT(false, false, digits('привіт'), false)},
    {note: 'pending', time: 'pending', chat: 'chat'});
  check('ліди: відповідь на картку', 'reply на картку йде до цього ліда — навіть коли чекали введення і навіть з телефоном у тексті',
    {plain: RT(true, true, 0, false), phone: RT(false, true, digits('новий номер 0671112233'), false)}, {plain: 'reply', phone: 'reply'});
  const wh = fn('_tgWebhookCore');
  check('ліди: очікування — лише від тієї ж людини, 3 хв', 'ключ очікування — user_id того, хто натиснув; час — 180 с',
    {key: /'tgpend_'\+\(msg\.from&&msg\.from\.id\)/.test(wh), ttl: /\nvar TG_PEND_TTL_S = 180;/.test(src), put: /TG_PEND_TTL_S\)/.test(fn('_tgSetPending')), route: /_tgTextRoute\(/.test(wh)},
    {key: true, ttl: true, put: true, route: true});
}

// ── v7.618: Польща OPEX — прив'язки за назвою, нові рядки контрагентів (синтетичні дані) ──
if (src.indexOf('\nfunction _plNewRowPlan(') >= 0){
  const vb = (n) => { const i = src.indexOf('\nvar ' + n + ' '); let d = 0; for (let k = src.indexOf('=', i); k < src.length; k++){ const ch = src[k]; if (ch === '{' || ch === '[') d++; else if (ch === '}' || ch === ']') d--; else if (ch === ';' && d === 0) return src.slice(i, k + 1); } };
  const NM = ['_plLayout', '_plTab', '_plNum', '_plIsRef', '_plColL', '_plCatsOf', '_plCatNorm', '_plCatsOfRow', '_plRedirMap', '_plRedir', '_plFold', '_plFixedRow', '_plGuessCat', '_plTokens', '_plJoined', '_plRowHit', '_plTokHit', '_plLev1', '_plRowName', '_plRowNames', '_plNewRowPlan'];
  const P = new Function([vb('PL_STOP'), vb('PL_REDIRECT'), vb('PL_FIXED')].join('\n') + '\n' + NM.map(fn).join('\n') + ';return {' + NM.join(',') + '};')();
  const mk = (rows) => ({tabs:{'OPEX 26':{months:{dec:{actual:24}}, rows:rows}, 'Salary 26':{months:{dec:{actual:24}}, rows:[{r:3, a:'FEDIR KORNIIENKO на 11 число'}, {r:5, a:'KOLADA MAŁGORZATA'}, {r:51, a:'KOLADA MAŁGORZATA'}]}}});
  const rows = [{r:3, a:'Rent', decF_actual:'=sum(X32:X33)'}, {r:4, a:'utilities', decF_actual:'=sum(X34:X35)'}, {r:5, a:'Catering', decF_actual:'=X36'},
    {r:8, a:'other expenses', decF_actual:'=sum(X37:X38)+sum(X40:X45)'}, {r:13, a:'RETURN', decF_actual:'=X39'}, {r:20, a:'TOTAL', decF_actual:'=SUM(X3:X19)'},
    {r:32, a:'LANDLORD A'}, {r:33, a:'WSPÓLNOTA MIESZKANIOWA'}, {r:34, a:'PGE OBRÓT S.A.'}, {r:35, a:'P 4 sp. z o.o.'}, {r:36, a:'CATERER X'}, {r:37, a:'SHOP Y'}, {r:38, a:'SPRZEDAWCA WSPÓLNOTA MIESZKANIOWA'}, {r:39, a:'RETURN'}, {r:40, a:'SHOP Z'}, {r:41, a:''}];
  const L = P._plLayout(mk(rows), 'LUBLIN', 'dec');
  check('Польща: прив\'язки за назвою', 'дубль → рядок за назвою (не за номером); P4 / Arval — рядок за назвою; номерів у PL_REDIRECT / PL_FIXED немає',
    {redir: P._plRedirMap(L), p4: P._plFixedRow(L, {kind:'opex', rowRe:/^P ?4\b/i}), arval: P._plFixedRow(L, {kind:'salary', rowRe:/^FEDIR KORNIIENKO на 11/i}),
     noNums: !/row:\s*\d/.test(vb('PL_FIXED')) && !/\{\s*\d+\s*:/.test(vb('PL_REDIRECT'))},
    {redir: {salary: {51: 5}, payment: {}, opex: {38: 33}}, p4: 35, arval: 3, noNums: true});
  check('Польща: новий рядок у статті', 'утиліти 34–35 → вставка 36 і формула до 36; other має порожній рядок у діапазоні → без вставки; Catering — одна клітинка → вручну',
    {util: (({at, insert, fAfter}) => ({at, insert, fAfter}))(P._plNewRowPlan(L, 'utilities', 'NEW').plan), other: (({at, insert}) => ({at, insert}))(P._plNewRowPlan(L, 'other expenses', 'NEW').plan),
     cat: P._plNewRowPlan(L, 'catering', 'NEW').why},
    {util: {at: 36, insert: true, fAfter: '=sum(X34:X36)'}, other: {at: 41, insert: false}, cat: 'стаття «Catering» — одна клітинка без діапазону (=X36)'});
  const L2 = P._plLayout(mk(rows.map((r) => r.r === 8 ? Object.assign({}, r, {decF_actual: '=sum(X33:X38)+sum(X40:X45)'}) : r)), 'LUBLIN', 'dec');
  check('Польща: новий рядок не в дві статті', 'якщо після діапазону статті йде рядок, який уже рахує інша стаття, — вручну',
    {why: /дві статті/.test(P._plNewRowPlan(L2, 'rent', 'NEW').why || '')}, {why: true});
  const O1 = P._plLayout(mk([{r:3, a:'utilities', decF_actual:'=sum(X32:X33)'}, {r:20, a:'TOTAL'}, {r:32, a:'PGE OBRÓT S.A.'}, {r:33, a:'ORANGE POLSKA'}]), 'KONSTANCIN', 'dec');
  const O2 = P._plLayout(mk([{r:6, a:'service', decF_actual:'=sum(X32:X32)'}, {r:20, a:'TOTAL'}, {r:32, a:'ORANGE POLSKA SA'}]), 'PRIMROSE', 'dec');
  check('Польща: стаття за схожими платежами', 'PGE — utilities в іншій локації; ORANGE у двох різних статтях → незрозуміло (вручну)',
    {pge: P._plGuessCat('PGE OBRÓT S.A.', [{L: O1}]).norms, orange: P._plGuessCat('ORANGE POLSKA', [{L: O1}, {L: O2}]).norms.sort()},
    {pge: ['utilities'], orange: ['service', 'utilities']});
  const ap = fn('_plApplyNewRows');
  check('Польща: запис нового рядка', 'лише грудень; Pruszków / Konstancin / Primrose — план до підтвердження CFO; вставка → номери в журналах зсуваються; порожній рядок — без вставки',
    {dec: /нові рядки — лише з грудня 2026/.test(ap), ok: /_plNewRowOk\(P\.loc\)/.test(ap) && /loc === 'LUBLIN'/.test(fn('_plNewRowOk')), shift: /_plShiftRows\(P\.loc, P\.tab, P\.at\)/.test(ap), empty: /P\.insert === false/.test(ap),
     check: /формула статті «' \+ P\.cat \+ '» змінилась/.test(ap)}, {dec: true, ok: true, shift: true, empty: true, check: true});
}

// ── v7.619: бот лідів — ескалація, тихі години, «Не відповів», ім'я / вік ──
if (src.indexOf('\nfunction _slaBaseMs(') >= 0){
  const Q = new Function(/\nvar TG_QUIET_FROM[^\n]*/.exec(src)[0] + '\n' + ['_leadMs', '_tgQuietAt', '_slaBaseMs', '_leadAgeText', '_leadNotName'].map(fn).join('\n') + '\n' + /\nvar LEAD_NOT_NAME[^\n]*/.exec(src)[0] + ';return {_leadMs, _tgQuietAt, _slaBaseMs, _leadAgeText, _leadNotName};')();
  const ms = (s) => Q._leadMs(s);
  check('ліди: тихі години 21:00–8:00', 'уночі тиша; лід о 23:10 — SLA з 8:00 наступного дня; о 6:30 — з 8:00 того ж дня; удень — з часу створення',
    {q2059: Q._tgQuietAt(ms('29.11.2026 20:59')), q2100: Q._tgQuietAt(ms('29.11.2026 21:00')), q0759: Q._tgQuietAt(ms('30.11.2026 07:59')), q0800: Q._tgQuietAt(ms('30.11.2026 08:00')),
     night: Q._slaBaseMs('29.11.2026 23:10') === ms('30.11.2026 08:00'), morning: Q._slaBaseMs('30.11.2026 06:30') === ms('30.11.2026 08:00'), day: Q._slaBaseMs('30.11.2026 14:05') === ms('30.11.2026 14:05')},
    {q2059: false, q2100: true, q0759: true, q0800: false, night: true, morning: true, day: true});
  check('ліди: вік на картці', '«3.1 роки» → «3 роки 1 міс»; «4 роки» — як є; «1.5 р» → «1 рік 6 міс» (пів року); «5 років»; «10 міс» — як є',
    {a: Q._leadAgeText('3.1 роки'), b: Q._leadAgeText('4 роки'), c: Q._leadAgeText('1.5 р'), d: Q._leadAgeText('5 років'), e: Q._leadAgeText('10 міс'), f: Q._leadAgeText('2,0 роки')},
    {a: '3 роки 1 міс', b: '4 роки', c: '1 рік 6 міс', d: '5 років', e: '10 міс', f: '2 роки'});
  check('ліди: «,5» — пів року', '2,5 → 2 роки 6 міс; 3.11 → 3 роки 11 міс', {a: Q._leadAgeText('2,5 роки'), b: Q._leadAgeText('3.11 р')}, {a: '2 роки 6 міс', b: '3 роки 11 міс'});
  check('ліди: ім\'я дитини', '«Зателефонувати», «сад» — не ім\'я; «олена» — ім\'я',
    {zat: Q._leadNotName('Зателефонувати'), sad: Q._leadNotName('сад'), olena: Q._leadNotName('олена'), ivan: Q._leadNotName('Іван')}, {zat: true, sad: true, olena: false, ivan: false});
  const up = fn('_tgUpdateLead'), sla = fn('_tgSlaCheck__impl'), act = fn('_slaActions');
  check('ліди: «не вдалось» лише після 3 натисків', 'натиск «Не відповів» +1 спроба; 3-й — «не вдалось додзвонитись»; tgSlaCheck статус не змінює; уночі tgSlaCheck мовчить; ескалація — завжди, повним текстом у групі (v7.633: особисті вимкнено)',
    {press: /_att>=3\)\{ row\[LB\.status\]='unreachable'/.test(up), noAuto: !/'unreachable'/.test(act), quiet: /_tgQuietAt\(nowRef\)\) return/.test(sla), dm: /function _tgEscalate\(text\)\{ return 0; \}/.test(src.replace(/\s+/g, ' ').replace(/\{ /g, '{').replace(/; \}/g, '; }')) || /function _tgEscalate\(text\)\s*\{\s*return 0;\s*\}/.test(src),
     always: !/missing\)\s*\{[^}]*r2/.test(act) && /mins >= TG_M30 && !rem\.r2/.test(act), sheet: /'Ескалація'/.test(src), oneMsg: /texts\.join/.test(sla)},
    {press: true, noAuto: true, quiet: true, dm: true, always: true, sheet: true, oneMsg: true});
}

// ── v7.621: лід без локації ──
if (src.indexOf('\nfunction _leadLocRows(') >= 0){
  const K = new Function('_tgDirsRows', 'LEAD_REFUSE', ['_leadLocList', '_leadLocRows', '_leadKb'].map(fn).join('\n') + ';return {_leadKb};')(
    () => [['локація'], ['Осокорки'], ['Позняки'], ['Тичини'], ['*']], []);
  const kbNo = K._leadKb('ld_x', null, {loc: ''}).inline_keyboard, kbYes = K._leadKb('ld_x', null, {loc: 'Позняки'}).inline_keyboard;
  check('ліди: без локації — кнопки вибору', 'локації з ТГ_Директори (без «*»), по 2 в ряд, над звичайними; з локацією — як раніше',
    {first: kbNo[0].map((b) => b.text + '=' + b.callback_data), second: kbNo[1].map((b) => b.text), rows: kbNo.length - kbYes.length, yes: kbYes[0][0].text},
    {first: ['📍 Осокорки=L|ld_x|loc:0', '📍 Позняки=L|ld_x|loc:1'], second: ['📍 Тичини'], rows: 2, yes: '📞 Додзвонився'});
  const cb = fn('_tgHandleCallback');
  check('ліди: без локації — текст і вибір', 'картка «📍 Локацію не вказано»; нагадування «локацію не вказано», не «⚠️ — —»; вибір — рядок, дзеркало, картка; не реакція SLA',
    {card: /Локацію не вказано/.test(fn('_leadCardText')), warn: /локацію не вказано<\/b> — оберіть/.test(fn('_tgWhoFor')), esc: /w\.noLoc \? '\\n⚠️ локацію не вказано'/.test(fn('_slaActions')),
     pick: /act\.indexOf\('loc:'\)===0/.test(cb) && /_mirrorDropFrom\('Без локації', id\)/.test(cb) && /_mirrorSafe\(_row\)/.test(cb), nav: /act\.indexOf\('loc:'\) === 0/.test(fn('_leadIsNavAct'))},
    {card: true, warn: true, esc: true, pick: true, nav: true});
}

// ── v7.622: дублі лідів, нечітка локація, список рядків OPEX ──
if (src.indexOf('\nfunction _leadLocFuzzy(') >= 0){
  const H = /\nvar LEADS_BOT_HEADER = \[([\s\S]*?)\];/.exec(src)[1];
  const D = new Function(varLine('_APOSTROPHES') + '\nvar LEADS_BOT_HEADER = [' + H + ']; var LB = {}; LEADS_BOT_HEADER.forEach(function(h,i){ LB[h]=i; });\n' + /\nvar LEAD_CLOSED_ST[^\n]*/.exec(src)[0] + '\n' +
    ['_nameFold', '_levSalary', '_leadLocFuzzy', '_leadPhoneKey', '_leadOpenDup'].map(fn).join('\n') + ';return {LB, LEADS_BOT_HEADER, _leadLocFuzzy, _leadOpenDup};')();
  const locs = ['Осокорки', 'Позняки', 'Тичини', "Кар'єрна", 'Голосієво', 'Школа Осокорки', 'Нац.Гвардії (Благо)', 'Бігова', 'Бровари'];
  check('ліди: локація з опечаткою', '«оолосієво» → Голосієво; «Позняак» → Позняки; звичайне слово / двозначність — нічого',
    {g: (D._leadLocFuzzy('оолосієво олена', locs) || {}).loc, p: (D._leadLocFuzzy('Позняак 3 роки', locs) || {}).loc, none: D._leadLocFuzzy('олена сад', locs), short: D._leadLocFuzzy('Бігов', ['Бігова', 'Бігове'])},
    {g: 'Голосієво', p: 'Позняки', none: null, short: null});
  check('ліди: локація з іншим апострофом', '«Карʼєрна» (ʼ) → Кар\'єрна', {k: (D._leadLocFuzzy('Карʼєрна 3 роки', locs) || {}).loc}, {k: "Кар'єрна"});
  const row = (o) => { const a = D.LEADS_BOT_HEADER.map(() => ''); Object.keys(o).forEach((k) => { a[D.LB[k]] = o[k]; }); return a; };
  const V = [D.LEADS_BOT_HEADER, row({lead_id: 'a', phone: '+380630010114', status: 'signed'}), row({lead_id: 'b', phone: '+380630010114', status: 'callback_later'}), row({lead_id: 'c', phone: '+380671112233', status: 'refused'})];
  check('ліди: дубль за телефоном', 'відкритий лід з тим самим номером (будь-який формат) — повторне звернення; договір / відмова — новий лід',
    {open: D._leadOpenDup(V, '0630010114'), closed: D._leadOpenDup(V, '+38 067 111 22 33'), none: D._leadOpenDup(V, '0501234567')}, {open: 2, closed: -1, none: -1});
  check('ліди: повторне звернення і злиття', 'нова картка не створюється — reply «🔁 Родина звернулась ще раз», текст у коментар; leadMerge: журнал і коментар у ціль, дубль — з таблиці й дзеркала, картка дубля без кнопок',
    {repeat: /🔁 <b>Родина звернулась ще раз<\/b>/.test(fn('_tgCreateLead')) && /_leadOpenDup\(/.test(fn('_tgCreateLead')), merge: /sh\.deleteRow\(rf \+ 1\)/.test(fn('leadMerge')) && /_mirrorDropFrom\(/.test(fn('leadMerge')) && /dryRun !== false/.test(fn('leadMerge'))},
    {repeat: true, merge: true});
  const rec = fs.readFileSync(path.join(__dirname, '..', '..', 'pl_reconcile.js'), 'utf8');
  check('Польща: вибір рядка для витрати', 'для витрати — лише рядки контрагентів OPEX (усі підряд, зі статтею); бекенд віддає opexBlock',
    {front: /Number\(it\.amount\) < 0 && o\.opexBlock/.test(rec) && /Salary — працівники/.test(rec) && rec.indexOf('OPEX — контрагенти') < rec.indexOf('Salary — працівники'), back: /o\.opexBlock = /.test(fn('_plRowOptions')), allRows: /for \(var _q = _bs; _q <= _mx; _q\+\+\)/.test(fn('_plLayout'))}, {front: true, back: true, allRows: true});
}

// ── v7.623: тижневий звіт власнику — новий формат ──
if (src.indexOf('\nfunction _ownerReport2(') >= 0){
  const R = new Function(/\nvar RPT_LEAD[^\n]*/.exec(src)[0] + '\n' + ['_plural', '_rptN', '_rptIsTest', '_rptPct', '_rptDelta', '_ownerReport2', '_htmlEsc', '_dm'].map(fn).join('\n') + ';return {_plural, _ownerReport2, _rptIsTest};')();
  check('звіт: відмінки', '1 лід / 2 ліди / 5 лідів / 11 лідів / 21 лід; 1 локація / 4 локації',
    {l: [1, 2, 5, 11, 21, 22].map((n) => n + ' ' + R._plural(n, ['лід', 'ліди', 'лідів'])), loc: [1, 4].map((n) => R._plural(n, ['локація', 'локації', 'локацій']))},
    {l: ['1 лід', '2 ліди', '5 лідів', '11 лідів', '21 лід', '22 ліди'], loc: ['локація', 'локації']});
  const L = (o) => Object.assign({day: '2026-11-25', loc: 'Позняки', source: '', status: 'new', reactMin: 5, didExc: false, didSign: false, didRefuse: false, phone: '+380671234567', child: 'Софія', assignee: '@dir'}, o);
  const leads = [L({}), L({didSign: true, status: 'signed', source: 'SMM'}), L({loc: 'Тичини', reactMin: 45, assignee: '@yana'}), L({loc: 'Тичини', status: 'refused', didRefuse: true, refuseGroup: 'фінанси / дорого'}),
    L({child: 'Тест', phone: '+380670000009'}), L({phone: '+380630010113', child: 'Олена'}), L({day: '2026-11-10', loc: 'Бровари', status: 'no_answer'})];
  const rep = R._ownerReport2(leads, {from: '2026-11-23', to: '2026-11-29'}, {from: '2026-11-16', to: '2026-11-22'}, ['Хіміків'], '2026-11-30', false);
  const t = rep.text;
  check('звіт: новий формат', 'тестові відсіяно; підсумок без порівняння, коли минулого тижня 0; усі локації за кількістю лідів; проблеми; джерела; відмови; без старих блоків',
    {tests: rep.tests, cur: rep.cur, noDelta: !/▲|▼/.test(t), order: t.indexOf('Позняки') < t.indexOf('Тичини'), slow: /реакція > 30 хв: Тичини — 1 лід \(@yana\)/.test(t), stale: /без результату > 7 днів: Бровари — 1 лід/.test(t),
     dir: /не призначено директорку: Хіміків/.test(t), src: /SMM — 1 лід, 1 договір/.test(t), ref: /фінанси \/ дорого — 1/.test(t), old: /ВОРОНКА|ПО МІСЯЦЯХ|архів|відсіяно|у графіки/.test(t), plur: /4 ліди/.test(t) && /2 локації/.test(t)},
    {tests: 2, cur: {n: 4, exc: 0, sign: 1}, noDelta: true, order: true, slow: true, stale: true, dir: true, src: true, ref: true, old: false, plur: true});
  const empty = R._ownerReport2([L({loc: 'Позняки'})], {from: '2026-11-23', to: '2026-11-29'}, {from: '2026-11-16', to: '2026-11-22'}, [], '2026-11-30', false).text;
  check('звіт: порожні блоки не показуємо', 'немає джерел / відмов / проблем — блоків немає', {src: /ДЖЕРЕЛА/.test(empty), ref: /ВІДМОВИ/.test(empty), pr: /ПРОБЛЕМИ/.test(empty)}, {src: false, ref: false, pr: false});
}

// ── v7.624: знак знижки відсутності ──
if (src.indexOf('\nfunction _vacSignCancel(') >= 0){
  const S = new Function(fn('_vacSignCancel') + ';return _vacSignCancel;')();
  // Бігова, Волошина: жовтень переписано повною сумою (18000), у журналі −5163 → N+1 не заморожуємо «18000 + 5163»
  const vol = F._vacCellPlan(18000, -5163, 5163, false, '=AY29');
  const v2 = F._vacCellPlan(18000, -5163, 4000, false, '=AY29');
  const first = F._vacCellPlan(20650, 0, 5163, true, '=AY29');
  check('знак: N+1 не отримує «ціна + знижка»', 'Волошина: клітинка 18000, журнал −5163 — N+1 не чіпаємо; змінена знижка — теж; перший запис — N+1 = ціна до знижки',
    {vol: vol.protectNext, v2: v2.protectNext, first: [first.newValue, first.protectNext, first.base]}, {vol: false, v2: false, first: [15487, true, 20650]});
  let worst = 0;   // інваріант: знижка > 0 ніколи не дає клітинці більше, ніж база, а N+1 — більше, ніж клітинка до знижки
  for (const cur of [0, 9000, 18000, 20650]) for (const lw of [0, -500, -5163]) for (const d of [1, 500, 5163]) for (const nf of ['', '=AY29']){
    const r = F._vacCellPlan(cur, lw, d, false, nf); if (r.newValue > r.base) worst++; if (r.protectNext && r.base > cur) worst++; }
  check('знак: інваріант знижки', 'жодна комбінація не збільшує бюджет знижкою', {bad: worst}, {bad: 0});
  check('знак: «−D+D» у формулі', 'Носовська =24000-2400+2400 → 2400; =24000-2400 / =20650+2513 / =24000-24000+2400 → 0',
    {a: S('=24000-2400+2400', -2400, 2400), b: S('=24000-2400', -2400, 2400), c: S('=20650+2513', -5163, 5163), d: S('=24000-24000+2400', -2400, 2400)}, {a: 2400, b: 0, c: 0, d: 0});
}

// ── v7.637: розбиття одного надходження на кількох дітей ──
if (src.indexOf('\nfunction _rcAutoSplit(') >= 0){
  const R = new Function('Utilities', [varLine('RC_SPLIT_COL')].concat(src.indexOf('\nvar RC_AUTO_BY') >= 0 ? [varLine('RC_AUTO_BY')] : []).concat(['trim','_invMoneyUa','_bankMoney','_rcSplitBase','_rcSplitText','_rcAutoSplit','_factColForType','_rcLazyAt','_rcAppliedByRef','reconcileApply'].concat(src.indexOf('\nfunction _reconcileApplyCore(') >= 0 ? ['_reconcileApplyCore'] : []).concat(src.indexOf('\nfunction _rcAcctKinds(') >= 0 ? ['_rcAcctKinds'] : []).map(fn)).join('\n') +
    '\nreturn {_rcSplitBase, _rcSplitText, _rcAutoSplit, _rcAppliedByRef, reconcileApply, _rcAcctKinds: (typeof _rcAcctKinds === "function" ? _rcAcctKinds : null)};')({formatDate: () => '01.12.2026 10:00'});
  // вигадані діти: платник Петренко Олена — мама двох дітей з прізвищем Коваль
  const C = [{childName: 'Коваль Марта', row: 10, group: 'Пізнайки'}, {childName: 'Коваль Ігор', row: 11, group: 'Карапузи'}, {childName: 'Коваль Ігор', row: 11}];
  const V = {10: {11: {budget: 20000, remainder: 0}, 12: {budget: 20000, remainder: 20000}}, 11: {11: {budget: 18400, remainder: 0}, 12: {budget: 18400, remainder: 18400}}};
  const val = (row, m, by) => ((V[row] || {})[m] || {})[by];
  const a = R._rcAutoSplit(C, 38400, [11, 12], val);
  check('розбиття: авто-підказка', '38 400 = 20 000 + 18 400 (залишки грудня двох дітей платника) → розбиття за грудень',
    {m: a && a.month, by: a && a.by, parts: a && a.parts.map((p) => p.childName + ' ' + p.amount)}, {m: 12, by: 'remainder', parts: ['Коваль Марта 20000', 'Коваль Ігор 18400']});
  const amb = R._rcAutoSplit([{childName: 'А', row: 1}, {childName: 'Б', row: 2}, {childName: 'В', row: 3}], 200, [12], () => 100);
  check('розбиття: без підказки', 'одна дитина / сума не сходиться / кілька варіантів — підказки нема',
    {one: R._rcAutoSplit([C[0]], 20000, [12], val), off: R._rcAutoSplit(C, 38000, [11, 12], val), amb: amb}, {one: null, off: null, amb: null});
  check('розбиття: базовий референс', 'частина «/2» з колонкою «Розбиття» → платіж; звичайний «/2» без розбиття — як є',
    {a: R._rcSplitBase('D3K4QB/2', '➗ 2/2'), b: R._rcSplitBase('ABC/2', ''), t: R._rcSplitText(1, 2, 38400, 'Петренко Олена', [{child: 'Коваль Марта', amount: 20000}, {child: 'Коваль Ігор', amount: 18400}])},
    {a: 'D3K4QB', b: 'ABC/2', t: '➗ 1/2 · один платіж 38 400 ₴ від Петренко Олена: Коваль Марта 20 000; Коваль Ігор 18 400'});
  // reconcileApply на макеті: Payment 15 рядків, грудень з колонки 5 (навч 5, вступ 6, доп 7)
  const mk = (cpm) => {
    const pay = Array.from({length: 15}, () => Array(12).fill(''));
    pay[10][5] = 1000;   // у Марти вже 1 000 факту грудня
    const log = [['Коли','Ким','Локація','IBAN','Дата платежу','Референс','Платник','Дитина','Рядок','Місяць','Колонка','Сума','Було','Стало','Ключ дедупу','']];
    const cell = (r, c) => ({getValue: () => pay[r - 1][c - 1], setValue: (v) => { pay[r - 1][c - 1] = v; }, setValues: () => {}});
    const paySh = {getDataRange: () => ({getValues: () => pay.map((r) => r.slice())}), getRange: (r, c) => cell(r, c)};
    const logSh = {getDataRange: () => ({getValues: () => log.map((r) => r.slice())}), getLastRow: () => log.length,
      getRange: (r, c, n, w) => ({setValue: (v) => { log[r - 1][c - 1] = v; }, setValues: (vals) => { vals.forEach((x) => log.push(x.slice())); }})};
    const env2 = {LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})}, _entryAuthor: (b) => b, _closedMonthsSet: () => ({}),
      _resolveAccountByIban: () => ({loc: 'Тест', type: 'navch'}), _getLocationPaymentRegistry: () => ({sheetId: 'X', sheetName: 'Payment', colsPerMonth: cpm || 5}),
      _paymentLayout: (n) => (Number(n) === 7 ? {cpm: 7, factNavch: 0, factVstup: 1, factDop: 2, factHarch: 3, budDop: 4, budHarch: 5, budNavch: 6} : {cpm: 5, factNavch: 0, factVstup: 1, factDop: 2, budDop: 3, budNavch: 4}),
      SpreadsheetApp: {openById: () => ({getSheetByName: () => paySh, getSheets: () => [paySh]})}, _getReconcileLogSheet: () => logSh,
      _recParseDate: () => new Date(2026, 11, 1), _detectMonthColByHeader: (d, m) => (m === 11 ? 5 : -1), _payRedirect: (d, r) => r,
      _fxAddCell: () => false, toNum: (v) => Number(v) || 0, _colLetter: (c) => 'C' + c, _prepayGuessAfterApply: () => 0, _kyivYear: () => 2026};
    const RA = new Function(...Object.keys(env2), [varLine('RC_SPLIT_COL')].concat(src.indexOf('\nfunction _payRegFor(') >= 0 ? [varLine('PAY_BASE_YEAR'), fn('_opYear'), fn('_rcTargetYear'), fn('_payRegFor'), fn('_reconcileApplyByYear')] : []).concat(src.indexOf('\nvar RC_AUTO_BY') >= 0 ? [varLine('RC_AUTO_BY')] : []).concat(['trim','_invMoneyUa','_bankMoney','_rcSplitBase','_rcSplitText','_factColForType','reconcileApply'].concat(src.indexOf('\nfunction _reconcileApplyCore(') >= 0 ? ['_reconcileApplyCore'] : []).map(fn)).join('\n') + '\nreturn reconcileApply;')(...Object.values(env2));
    return {pay, log, RA};
  };
  const parts = (ref, amts, types) => amts.map((x, k) => ({childRow: 10 + k, childName: k ? 'Коваль Ігор' : 'Коваль Марта', amount: x, date: '01.12.2026', ref: ref + '/' + (k + 1), payerRaw: 'Петренко Олена',
    type: (types || [])[k], month: 12, split: {id: ref, ref: ref, total: 38400, payer: 'Петренко Олена', n: amts.length, k: k + 1}}));
  const T = mk();
  const r1 = T.RA({iban: 'UA1', by: 'cfo', items: parts('RF1', [20000, 18400])});
  const r2 = T.RA({iban: 'UA1', by: 'cfo', items: parts('RF1', [20000, 18400])});
  const r3 = T.RA({iban: 'UA1', by: 'cfo', items: [{childRow: 10, childName: 'Коваль Марта', amount: 38400, date: '01.12.2026', ref: 'RF1', payerRaw: 'Петренко Олена', month: 12}]});
  check('розбиття: запис і дедуп', 'Факт += частина кожній дитині; повторне застосування й той самий платіж цілим — пропуск',
    {w: [r1.written, r2.written, r2.skipped, r3.written, r3.skipped], marta: T.pay[10][5], igor: T.pay[11][5], refs: T.log.slice(1).map((r) => r[5]), txt: T.log[1][15], hdr: T.log[0][15]},
    {w: [2, 0, 2, 0, 1], marta: 21000, igor: 18400, refs: ['RF1/1', 'RF1/2'], txt: '➗ 1/2 · один платіж 38 400 ₴ від Петренко Олена: Коваль Марта 20 000; Коваль Ігор 18 400', hdr: 'Розбиття'});
  const U = mk();
  const u1 = U.RA({iban: 'UA1', by: 'cfo', items: [{childRow: 10, childName: 'Коваль Марта', amount: 38400, date: '01.12.2026', ref: 'RF2', payerRaw: 'П', month: 12}]});
  const u2 = U.RA({iban: 'UA1', by: 'cfo', items: parts('RF2', [20000, 18400])});
  const u3 = U.RA({iban: 'UA1', by: 'cfo', items: parts('RF3', [20000, 18000])});
  const u4 = U.RA({iban: 'UA1', by: 'cfo', items: parts('RF4', [20000, 18400], ['navch', 'extras'])});
  check('розбиття: цілий → не розбивається вдруге; сума ≠ — нічого', 'внесено цілим — частини пропущено; 38 000 ≠ 38 400 — жодної частини; доп — у колонку доп',
    {u1: u1.written, u2: [u2.written, u2.skipped], u3: [u3.written, u3.errors], marta: U.pay[10][5], igorDop: U.pay[11][7]},
    {u1: 1, u2: [0, 2], u3: [0, 2], marta: 1000 + 38400 + 20000, igorDop: 18400});
  // v7.638: статті однієї дитини (Школа 228: харчування + додаткові на рахунок допів) і дитина × стаття
  if (R._rcAcctKinds){
    const W = {10: {12: {extras: 3000, harch: 2500, navch: 31000}}, 11: {12: {extras: 2000, harch: 1500}}};
    const wv = (row, m, by, kd) => (((W[row] || {})[m] || {})[kd]);
    const one = R._rcAutoSplit([C[0]], 5500, [12], wv, ['extras', 'harch']);
    check('статті: харчування + допи однієї дитини', '5 500 = 🎨 3 000 + 🍽 2 500 → дві частини однієї дитини',
      {parts: one && one.parts.map((x) => x.row + ':' + x.kind + ':' + x.amount)}, {parts: ['10:extras:3000', '10:harch:2500']});
    const two = R._rcAutoSplit(C, 9000, [12], wv, ['extras', 'harch']);
    check('статті: кілька дітей × кілька статей', '9 000 = 3 000 + 2 500 + 2 000 + 1 500', {n: two && two.parts.length}, {n: 4});
    check('статті: без підказки', 'сума ≠ / одна стаття = сумі (звичайний платіж) / лише одна стаття на рахунку',
      {off: R._rcAutoSplit([C[0]], 5400, [12], wv, ['extras', 'harch']), single: R._rcAutoSplit([C[0]], 3000, [12], wv, ['extras', 'harch']), oneKind: R._rcAutoSplit([C[0]], 5500, [12], wv, ['extras'])},
      {off: null, single: null, oneKind: null});
    const L7 = {factHarch: 3}, L5 = {};
    check('статті рахунку', 'Школа 228 допи → доп + харчування; Тичини/Пуща (один рахунок) → навч + доп; навчання → навч; допи 5 колонок → доп',
      {s228: R._rcAcctKinds({type: 'extras', types: {extras: 1}}, L7), both: R._rcAcctKinds({type: 'studies', types: {studies: 1, extras: 1}}, L5),
       st: R._rcAcctKinds({type: 'studies', types: {studies: 1}}, L5), ex: R._rcAcctKinds({type: 'extras', types: {extras: 1}}, L5)},
      {s228: ['extras', 'harch'], both: ['navch', 'extras'], st: ['navch'], ex: ['extras']});
    const H7 = mk(7), H5 = mk(5);
    const hp = (ref) => [{childRow: 11, childName: 'Коваль Ігор', amount: 3000, type: 'extras'}, {childRow: 11, childName: 'Коваль Ігор', amount: 2500, type: 'harch'}]
      .map((x, k) => Object.assign(x, {date: '01.12.2026', ref: ref + '/' + (k + 1), payerRaw: 'Петренко Олена', month: 12, split: {id: ref, ref: ref, total: 5500, payer: 'Петренко Олена', n: 2, k: k + 1}}));
    const h7 = H7.RA({iban: 'UA1', by: 'cfo', items: hp('RH')}), h5 = H5.RA({iban: 'UA1', by: 'cfo', items: hp('RH')});
    check('статті: запис у колонки факту', '7 колонок: доп → +2, харчування → +3; 5 колонок (харчування нема) — нічого не записано',
      {h7: [h7.written, H7.pay[11][7], H7.pay[11][8]], h5: [h5.written, h5.errors, H5.pay[11][7]]}, {h7: [2, 3000, 2500], h5: [0, 2, '']});
  }
  const ap = R._rcAppliedByRef(T.log);
  check('розбиття: «вже внесено»', 'під референсом платежу — обидві дитини з сумами', {kids: (ap.RF1 || []).map((e) => e.child + ' ' + e.amount)}, {kids: ['Коваль Марта 20000', 'Коваль Ігор 18400']});
}

// ── v7.639: допи грудня → «доп бюджет» січня у файлі наступного року ──
if (src.indexOf('\nfunction _exportAttendanceToPaymentsWithNext(') >= 0){
  const run = (cpm, opts) => {
    // Payment-файл 2027: шапка 3 рядки, група, дві дитини (вигадані)
    const W = cpm === 7 ? 2 + 12 * 7 : 2 + 12 * 5;
    const pay = [Array(W).fill(''), Array(W).fill(''), Array(W).fill(''), ['Пізнайки'].concat(Array(W - 1).fill('')), ['Коваль Марта'].concat(Array(W - 1).fill('')), ['Коваль Ігор'].concat(Array(W - 1).fill(''))];
    const att = [['h'], ['m1'], ['m2'], ['m3'], ['m4']];
    const recs = {m1: {loc: 'Тест', date: '2026-12-01', child: 'Коваль Марта', price: 250}, m2: {loc: 'Тест', date: '2026-12-02', child: 'Коваль Марта', price: 250},
                  m3: {loc: 'Тест', date: '2026-12-01', child: 'Коваль Ігор', price: 400}, m4: {loc: 'Тест', date: '2026-11-20', child: 'Коваль Ігор', price: 999}};
    const journal = [], writes = [], sh = {getDataRange: () => ({getValues: () => pay, getFormulas: () => pay.map((r) => r.map(() => ''))}),
      getRange: (r, c) => ({setValue: (v) => { writes.push([r, c, v]); pay[r - 1][c - 1] = v; }})};
    const env = {
      PAY_BASE_YEAR: 2026, MONTHS_CAL_UA: ['Січень','Лютий','Березень','Квітень','Травень','Червень','Липень','Серпень','Вересень','Жовтень','Листопад','Грудень'],
      Logger: {log(){}}, trim: (x) => String(x == null ? '' : x).trim(), _nameFoldTight: (x) => String(x).toLowerCase().replace(/\s+/g, ''),
      _closedGuard: () => null, _getAttendanceSheet: () => ({getDataRange: () => ({getValues: () => att})}), _parseAttendanceRow: (r) => recs[r[0]] || {},
      _nextMonth: (m, y) => (m === 12 ? {month: 1, year: y + 1} : {month: m + 1, year: y}),
      _getLocationPaymentRegistry: () => ({sheetId: 'X26', sheetName: 'Payment', colsPerMonth: cpm}),
      _payFileFor: (loc, y, o) => (opts.noFile ? null : (o && o.allowUpr ? {sh: sh, cpm: cpm} : null)), _payYearRO: () => false, _payRO: () => ({ok: false}),
      SpreadsheetApp: {openById: () => { throw new Error('файл 2026 не мав відкриватись'); }},
      isGroupHeaderRow: (r) => String(r[0]) === 'Пізнайки', _dopLinkMarks: () => [], _kidCardsOfLoc: () => [], _closedMonthsSet: () => ({}),
      _journalMonthsForPayment: () => [], _readJournalForTarget: (loc, k, y, m) => ({byNormName: {}, y: y, m: m}),
      _commitJournalUpdates: (j, ops) => ops.forEach((o) => journal.push([o.year, o.month, o.name, o.newSum])),
      _payPickRow: (rows) => rows[0], _paymentLayout: (n) => (Number(n) === 7 ? {cpm: 7, budDop: 4} : {cpm: 5, budDop: 3}),
      _colLetter: (i) => 'C' + (i + 1), _xProtNotify: () => null, _journalAdopt: () => [], _journalAdoptWrite: () => null,   // v7.745; v7.801
    };
    Object.assign(env, new Function(varLine('DOP_CFO_CUTOFF_MS') + '\n' + fn('_dopMarkedMs') + '\n' + fn('_dopAfterCutoffOk') + '\nreturn {DOP_CFO_CUTOFF_MS, _dopMarkedMs, _dopAfterCutoffOk};')());   // v7.791
    env._fxParseArith = (f) => /[A-Za-z]/.test(String(f).slice(1)) ? 'ref' : [{}];
    new Function('env', 'PAY_BASE_YEAR', ['_xProtOn', '_xProtForeign'].map(fn).join('\n') + '\nenv._xProtOn = _xProtOn; env._xProtForeign = _xProtForeign;')(env, 2026);
    if (opts.cfo) pay[4][4] = 777;   // v7.745: у Марти в «доп бюджет» січня вже є число CFO
    const R = new Function(...Object.keys(env), ['_exportAttendanceToPaymentsCore', '_exportAttendanceToPaymentsWithNext'].map(fn).join('\n') +
      '\nreturn {core:_exportAttendanceToPaymentsCore, withNext:_exportAttendanceToPaymentsWithNext};')(...Object.values(env));
    const res = R.core({loc: 'Тест', year: 2027, srcYear: 2026, month: 12});
    return {res, writes, journal};
  };
  const a = run(5, {}), b = run(7, {}), c = run(5, {noFile: true}), d = run(5, {cfo: true});
  check('допи → Payment 2027: число CFO v7.745', 'у Марти в E5 вже 777 (не від експорту) → не перезаписано, status protected; Ігоря записано',
    {w: d.writes.map((w) => w.join(':')), prot: (d.res.protectedCells || []).map((p) => p.name + ':' + p.was + '→' + p.would), st: (d.res.details || []).filter((x) => x.status === 'protected').length},
    {w: ['6:5:400'], prot: ['Коваль Марта:777→1277'], st: 1});
  check('допи грудня → січень 2027', 'Марта 2×250, Ігор 400 → «доп бюджет» січня: 5 колонок — E (5), 7 колонок (Школа 228) — F (6); листопадові відмітки не беруться; журнал — рік 2027',
    {w5: a.writes.map((w) => w.join(':')), w7: b.writes.map((w) => w.join(':')), j: a.journal.map((x) => x.join(':')), months: a.res.months, noFile: !!c.res.skipped},
    {w5: ['5:5:500', '6:5:400'], w7: ['5:6:500', '6:6:400'], j: ['2027:1:Коваль Марта:500', '2027:1:Коваль Ігор:400'], months: [1], noFile: true});
  // обгортка: прохід за рік файлу + другий — у наступний рік (лише грудень / повний прохід)
  const calls = [];
  const W2 = new Function('_exportAttendanceToPaymentsCore', fn('_exportAttendanceToPaymentsWithNext') + '\nreturn _exportAttendanceToPaymentsWithNext;')((p) => { calls.push([p.year, p.month || 0, p.srcYear || 0]); return {ok: true}; });
  W2({loc: 'Тест', year: 2026, month: 12}); W2({loc: 'Тест', year: 2026, month: 11}); W2({loc: 'Тест', year: 2026});
  check('допи: другий прохід у наступний рік', 'грудень і повний прохід → ще й 2027 (srcYear 2026, month 12); листопад — ні',
    {calls: calls.map((x) => x.join('/'))}, {calls: ['2026/12/0', '2027/12/2026', '2026/11/0', '2026/0/0', '2027/12/2026']});
  check('2027 розблоковано', 'PAY_READONLY_YEARS порожній; файли 2027 Управління підключені',
    {ro: /var PAY_READONLY_YEARS = \{\};/.test(src), upr: ['Житомир', 'Манхетен (Благо)', 'Нац.Гвардії (Благо)', 'Хіміків (Благо)'].every((l) => src.indexOf("'" + l + "':") > 0)}, {ro: true, upr: true});
}

// ── v7.640: формули справа (план BQ–CB → PL) у новому рядку Payment ──
if (src.indexOf('\nfunction _payRightPlan(') >= 0){
  const P = new Function('trim', ['_payRightFrom0', '_payOwnRowR1C1', '_payRightPlan', '_payRightCanon', '_payNeighborChild'].map(fn).join('\n') +
    '\nreturn {_payRightFrom0, _payOwnRowR1C1, _payRightPlan, _payRightCanon, _payNeighborChild};')((x) => String(x == null ? '' : x).trim());
  const W = 81, like = Array(W).fill(''); like[10] = '=RC[-5]';   // K = F (до BJ — не беремо)
  for (let m = 0; m < 12; m++) like[68 + m] = '=RC[' + (-(68 + m) + (5 + m * 5)) + ']';   // BQ… = F, K, … BI свого рядка
  like[62] = ''; like[80] = '=IMPORTRANGE("x";"A1")';
  const tgtF = Array(W).fill(''), tgtV = Array(W).fill(''); tgtV[70] = 123;   // одна клітинка вже з даними
  const plan = P._payRightPlan(like, tgtF, tgtV, P._payRightFrom0(5));
  check('формули справа: новий рядок', 'план BQ–CB як у сусіда (11 з 12 — одна клітинка з даними лишається), до BJ і IMPORTRANGE — ні; 7 колонок — з 86',
    {n: plan.length, first: plan[0] && plan[0].c0, has70: plan.some((x) => x.c0 === 70), has10: plan.some((x) => x.c0 === 10), imp: plan.some((x) => x.c0 === 80), f7: P._payRightFrom0(7)},
    {n: 11, first: 68, has70: false, has10: false, imp: false, f7: 86});
  check('формули справа: лише свій рядок', 'R[-1]C / R5C — ні; RC[-63] — так',
    {a: P._payOwnRowR1C1('=RC[-63]'), b: P._payOwnRowR1C1('=R[-1]C[2]'), c: P._payOwnRowR1C1('=R5C3'), d: P._payOwnRowR1C1('=SUM(R[1]C:R[10]C)')}, {a: true, b: false, c: false, d: false});
  const rows = [1, 2, 3, 4, 5].map((r) => ({row: r, f: Array(W).fill('')}));
  rows.forEach((r, i) => { if (i < 4) r.f[68] = '=RC[-63]'; });
  rows[4].f[68] = ''; rows[0].f[69] = '=RC[-59]';
  const canon = P._payRightCanon(rows, 62, W);
  check('формули справа: зразок колонки', 'BQ — формула 4 з 5 рядків; BR — лише 1 рядок, зразка нема', {bq: canon[68], br: canon[69] || null}, {bq: '=RC[-63]', br: null});
  const data = [[], [], [], ['Група'], ['А'], [''], [''], ['Б'], ['Наступна']];
  check('формули справа: сусід у блоці', 'новий рядок 6 → найближча дитина вище (5); рядок 7 → 8 нижче', {a: P._payNeighborChild(data, 6, {hdr: 4, next: 9}), b: P._payNeighborChild(data, 7, {hdr: 4, next: 9})}, {a: 5, b: 8});
}

// ── v7.642: бекапи CRM в архівний файл, 3 останні в групі ──
if (src.indexOf('\nfunction _archivePruneList(') >= 0){
  const A = new Function(fn('_archivePruneList') + '\nreturn _archivePruneList;')();
  const names = ['BKP_Оплати_20261201_070519', 'BKP_Оплати_20261203_070541', 'BKP_Оплати_20261202_070632', 'BKP_Оплати_20261204_070500', 'BKP_Оплати-Рік_20261203_081502', 'Табель_MRGBKP_2026-11-19_15-38-44'];
  check('архів бекапів: 3 останні', 'з 4 знімків «Оплат» прибирається найстаріший; «Оплати-Рік» і табель — інші групи',
    {del: A(names, 'BKP_Оплати_', 3), other: A(names, 'Табель_MRGBKP_', 3)}, {del: ['BKP_Оплати_20261201_070519'], other: []});
}
if (src.indexOf('\nfunction _archiveTabelPrune(') >= 0){
  const T = new Function(varLine('CRM_TABEL_BKP_RE') + '\n' + fn('_archiveTabelPrune') + '\nreturn _archiveTabelPrune;')();
  const nm = ['Табель_MRGBKP_2026-11-19_15-38-44', 'BKP_Табель_20261210_010101', 'Табель_DEDUPBKP_x', 'ADDED_Табель_20260819_190848', 'Клієнти_MRGBKP_2026-11-19_15-38-44'];
  check('архів: Табель — лише 1 останній', 'новий BKP_Табель лишається, старий MRGBKP і DEDUPBKP — прибрати; ADDED_Табель і Клієнти — не чіпати',
    {del: T(nm, 'BKP_Табель_20261210_010101')}, {del: ['Табель_MRGBKP_2026-11-19_15-38-44', 'Табель_DEDUPBKP_x']});
}

// ── v7.644: автовнесення надходжень ──
if (src.indexOf('\nfunction _rcAutoPick(') >= 0){
  const A = new Function('_htmlEsc', '_bankMoney', ['RC_AUTO_BY', 'RC_AUTO_KEY', 'RC_PAGE_URL', 'RC_AUTO_MANUAL_RE'].map(varLine).join('\n') + '\n' + ['_rcAutoPick', '_rcBankDaysMissed', '_rcAutoText'].map(fn).join('\n') +
    '\nreturn {_rcAutoPick, _rcBankDaysMissed, _rcAutoText};')((x) => String(x), (n) => String(Math.round(n)));
  const base = {status: 'auto', candidates: [{childName: 'Коваль Марта', row: 10}], amount: 20000, autoBudget: 20500, existing: 0, ref: 'R1', matchVia: 'payer', date: '01.12.2026', payerRaw: 'Петренко'};
  const rows = [base,
    Object.assign({}, base, {ref: 'R2', amount: 22000, candidates: [{childName: 'Коваль Ярема', row: 11}]}),   // 22 000 > 20 500 × 1.1? ні (22 550) → внести (v7.658: інша дитина — сума однієї дитини рахується разом)
    Object.assign({}, base, {ref: 'R3', amount: 23000}),                       // > залишку +10% → чекає
    Object.assign({}, base, {ref: 'R4', matchVia: 'amount'}),                  // транзит «за сумою» → чекає
    Object.assign({}, base, {ref: '', amount: 100}),                           // без референсу → чекає
    Object.assign({}, base, {ref: 'R6', existing: 20500}),                     // залишок 0 → чекає
    Object.assign({}, base, {ref: 'R7', status: 'multi'}),
    Object.assign({}, base, {ref: 'R8', status: 'none'}),
    Object.assign({}, base, {ref: 'R9', status: 'dup'})];
  const p = A._rcAutoPick(rows, false), sh = A._rcAutoPick([base], true);
  check('автовнесення: лише впевнені «авто»', '2 внести (у межах залишку +10%), 5 чекають вибору, 1 не знайдено, дубль — пропуск; спільний рахунок навч+допи — нічого',
    {items: p.items.map((x) => x.ref), wait: p.wait, none: p.none, shared: sh.items.length}, {items: ['R1', 'R2'], wait: 5, none: 1, shared: 0});
  check('автовнесення: пропущені банківські дні', 'останнє пт 27.11, вчора пн 30.11 → 1; останнє ср 25.11 → 3; сьогоднішнє → 0',
    {a: A._rcBankDaysMissed('2026-11-27', '2026-11-30'), b: A._rcBankDaysMissed('2026-11-25', '2026-11-30'), c: A._rcBankDaysMissed('2026-11-30', '2026-11-30')}, {a: 1, b: 3, c: 0});
  const t = A._rcAutoText({day: '2026-12-03', queue: ['a', 'b'], pos: 2, applied: [{amount: 20000}, {amount: 3500}], wait: 4, none: 2, errors: [], failed: []}, '2026-12-03',
    [{iban: 'UA123', loc: 'Тест', label: 'ФОП Тест', days: 3, last: '2026-11-27'}]);
  check('автовнесення: підсумок CFO', 'внесено 2 (23 500), чекають 4, не знайдено 2, незавантажений рахунок, посилання на звірку',
    {a: /Внесено автоматично: <b>2<\/b> \(23500 ₴\)/.test(t), b: /Чекають вибору: <b>4<\/b>/.test(t), c: /Не знайдено: <b>2<\/b>/.test(t), d: /…A123|…0123|рахунок …/.test(t) && /не завантажено 3 банк/.test(t), e: /reconcile\.html#auto/.test(t)},
    {a: true, b: true, c: true, d: true, e: true});
}

// ── v7.645: квота тригерів ──
if (src.indexOf('\nfunction _bankSweepSig(') >= 0){
  const Q = new Function('_invDateMs', '_htmlEsc', ['DSNAP_DAY_MIN_AGE_S', 'QUOTA_WARN_MIN'].map(varLine).join('\n') + '\n' +
    ['_strHash', '_bankSweepSig', '_dsDayStale', '_quotaTotalMin', '_quotaWarnText'].map(fn).join('\n') + '\nreturn {_bankSweepSig, _dsDayStale, _quotaTotalMin, _quotaWarnText};')
    ((v) => Date.parse(String(v)) || 0, (x) => String(x));
  const H = ['invoice_id', 'локація', 'статус', 'стаття (з підпису)', 'сума', 'created_at'];
  const v = [H, ['1', 'Тест', 'розпізнано', '', 1000, '2026-12-03'], ['2', 'Тест', 'розпізнано', 'КУХНЯ', 500, '2026-12-03'], ['3', 'Чужа', 'розпізнано', '', 9, '2026-12-03']];
  const g = {'Тест': '-1'}, since = Date.parse('2026-12-01');
  const s1 = Q._bankSweepSig(v, H, g, since), s2 = Q._bankSweepSig(v.map((r) => r.slice()), H, g, since);
  const v3 = v.map((r) => r.slice()); v3[1][3] = 'ОРЕНДА';
  const v4 = v.map((r) => r.slice()); v4[3][4] = 99;   // заявка чужої (не підключеної) локації — не впливає
  check('квота: бюджети лише при змінах', 'ті самі заявки — той самий відбиток (пропуск без OPEX); стаття змінилась — новий; заявка не підключеної групи — без впливу',
    {same: s1 === s2, changed: s1 !== Q._bankSweepSig(v3, H, g, since), other: s1 === Q._bankSweepSig(v4, H, g, since)}, {same: true, changed: true, other: true});
  const now = 1e12;
  check('квота: знімок дашборда вдень', 'v7.689: без змін — ні (навіть старий); змінились < 5 год — ні; змінились ≥ 5 год — так; v7.697 знімка немає — ні (добудує дашборд на запит)',
    {a: Q._dsDayStale({sig: 'x', at: now - 3600e3}, 'x', now), b: Q._dsDayStale({sig: 'x', at: now - 11000e3}, 'y', now), c: Q._dsDayStale({sig: 'x', at: now - 18100e3}, 'y', now), d: Q._dsDayStale({sig: 'x', at: now - 20000e3}, 'x', now), e: Q._dsDayStale(null, 'x', now)},
    {a: false, b: false, c: true, d: false, e: false});
  const o = {invoiceQueueTick: {ms: 40 * 60000}, '·inv: бюджети': {ms: 30 * 60000}, notesTick: {ms: 35 * 60000}};
  check('квота: контроль 70 хв', 'розбивка «·…» у суму не йде; 75 хв > 70 — текст з тригерами',
    {tot: Q._quotaTotalMin(o), txt: /75 хв з 90/.test(Q._quotaWarnText(o, '2026-12-03')) && !/inv: бюджети/.test(Q._quotaWarnText(o, '2026-12-03'))}, {tot: 75, txt: true});
}

// ── v7.647: Salary — дописування до формули з ручною правкою ──
if (src.indexOf('\nfunction _salaryFormulaAppend(') >= 0){
  const A = new Function(fn('_salaryFormulaAppend') + '\nreturn _salaryFormulaAppend;')();
  check('Salary: формула з ручною правкою', '=9570-870 +870 → =9570-870+870; мінус; посилання/функції, без журналу, нуль, дріб — не чіпати',
    {a: A('=9570-870', 870, true), b: A('=10000+5380-2500', -290, true), c: A('=X34+V34', 290, true), d: A('=9570-870', 870, false),
     e: A('=SUM(1;2)', 5, true), f: A('=9570', 0, true), g: A('=9570', 0.5, true)},
    {a: '=9570-870+870', b: '=10000+5380-2500-290', c: '', d: '', e: '', f: '', g: ''});
}

// ── v7.648: закриття місяця CFO, борги вступних з приміток ──
if (src.indexOf('\nfunction _entryNoteParse(') >= 0){
  const E = new Function(['ENTRY_NOTE_MONTH', '_UA_MON_GEN', 'PAY_BASE_YEAR'].map(varLine).join('\n') + '\n' + ['_entryNoteText', '_entryNoteParse'].map(fn).join('\n') + '\nreturn {_entryNoteText, _entryNoteParse};')();
  const P = (t) => { const r = E._entryNoteParse(E._entryNoteText(t), '2026-12-03'); return r ? (r.ok ? r.amount + '|' + r.due : '×') : null; };
  check('вступні: примітки CFO', 'борг / до місяця / до дня; ✎ у системній; кілька сум — остання; число без «борг» — теж борг',
    {a: P('6375 борг'), b: P('12000 борг до 20 січня'), c: P('9000 до січня'), d: P('ⓘ Пєший Даня, оплата вступу, листопад: 3 800\n+ вручну 3 800\n\n✎ 3800 борг вступного'),
     e: P('25500 до лютого\n15500 до лютого'), f: P('5000+3800'), g: P('ⓘ Х, оплата вступу: 500'), h: P('20000 до 20 лютого'), i: P('25 500 борг'), j: P('22500 всьупний')},
    {a: '6375|', b: '12000|2027-01-20', c: '9000|2027-01', d: '3800|', e: '15500|2027-02', f: '8800|', g: null, h: '20000|2027-02-20', i: '25500|', j: '22500|'});
}
if (src.indexOf('\nfunction _cfoClosedUpTo(') >= 0){
  const W = new Function(['_invR2', '_invCarryCalc'].map(fn).join('\n') + '\nreturn {_invCarryCalc};')();
  const kid = {bs: 20000, fs: 0, be: 3000, fe: 0, overN: 0, overD: 0};
  check('закриття CFO: залишок у рахунку', 'листопад закрито — борг не додається; не закрито — як було',
    {closed: W._invCarryCalc(kid, false, {closed: true}), open: W._invCarryCalc(kid, false, {})}, {closed: {n: 0, d: 0}, open: {n: 20000, d: 3000}});
  const K2 = new Function('toNum', '_dopAnKid', 'MONTHS_CAL', 'BANK_DEBT_MIN', '_bankMoney', '_cfoClosedUpTo', 'PAY_BASE_YEAR', fn('_bankKidsFromRows') + '\nreturn _bankKidsFromRows;');
  const row = ['Тест', '', '', '', '', 'Дитина'].concat(new Array(72).fill(0)); row[6 + 9 * 6] = 30000; row[6 + 9 * 6 + 3] = 20000;   // жовтень: переплата 10 000
  const mk = (upTo) => K2((v) => Number(v) || 0, (n) => String(n), ['Січень','Лютий','Березень','Квітень','Травень','Червень','Липень','Серпень','Вересень','Жовтень','Листопад','Грудень'], 10, (x) => String(x), () => upTo, 2026);
  check('закриття CFO: переплата попередніх місяців', 'листопад закрито — жовтнева переплата не рахується; не закрито — 10 000',
    {closed: mk(11)([row], 12, 2026).by['Дитина'].overN, open: mk(0)([row], 12, 2026).by['Дитина'].overN}, {closed: 0, open: 10000});
}

// ── v7.651: фін. дашборд — розбір PL / CF (синтетичні дані) ──
if (src.indexOf('\nfunction _finParsePL(') >= 0){
  const FD = new Function(['FIN_MON_EN', 'FIN_MON_UA', 'FIN_MON_RU'].map(varLine).join('\n') + '\n' + varBlock('FIN_PL_RE') + '\n' +
    ['_finMonthOf', '_finMonthCols', '_finNum', '_finFindRow', '_finParsePL', '_finParseCF'].map(fn).join('\n') + '\nreturn {_finParsePL, _finParseCF, _finMonthOf};')();
  const MS = ['Jan 25','Feb 25','Mar 25','','Apr 25','May 25','Jun 25','','Jul 25','Aug 25','Sep 25','','Oct 25','Nov 25','Dec 25',''];
  const row = (lab, f) => ['', lab].concat(MS.map((m, i) => m ? f(i) : 999999));
  const pl = [[], row('Students', () => '  30 '), [], ['', '', 'План'], ['', 'PL, UAH'].concat(MS),
    row(' TOTAL GROSS REVENUES', (i) => 100000 + i), row('Оплата за навчання', () => 1), row('TOTAL EXPENCES ', () => 80000), row('Rent', () => 5),
    row('Labour', () => 40000), row('', () => 0.4), row('Taxes  Labour', () => '  8 000 '), row('EBITDA', () => 20000), row('% Ebitda', () => 0.2),
    [], row('На 1 дитину', () => 1), row('Labour (основний персонал)', () => 7), row('EBITDA', () => 3)];
  const P = FD._finParsePL(pl);
  const cf = [[], [], ['CF UAH', '', ' Факт', ' Бюджет', '', ' Факт'], ['', '', ' Січень', '', '', ' Лютий', '', '', 'Березень', '', '', 'Квітень', '', '', 'Травень', '', '', 'Червень', '', '', 'Липень', '', '', 'Серпень', '', '', 'Вересень', '', '', 'Жовтень', '', '', 'Листопад', '', '', 'Грудень'],
    ['Надходження грошових коштів', '', 500, 999, 0, 600], ['Грошовий потік накопичувально ', '', 100, 777, 0, 250], ['Залишок ГК на початок', 1000]];
  const C = FD._finParseCF(cf);
  check('фін. дашборд: розбір PL і CF', 'місяці без кварталів; ФЗП = Labour + Taxes; OPEX = витрати − ФЗП; перший EBITDA; CF — факт, залишок = початок + накопичувально',
    {hdr: P.hdr, jan: P.months[0], apr: P.months[3].rev, dec: P.months[11].rev, miss: P.miss, cfJan: C.months[0], cfFeb: C.months[1], m: [FD._finMonthOf('Січень'), FD._finMonthOf('Dec 26'), FD._finMonthOf('Q1'), FD._finMonthOf('План')]},
    {hdr: 5, jan: {rev: 100000, exp: 80000, fund: 48000, opex: 32000, ebitda: 20000, kids: 30}, apr: 100004, dec: 100014, miss: [], cfJan: {cfIn: 500, cash: 1100}, cfFeb: {cfIn: 600, cash: 1250}, m: [0, 11, -1, -1]});
}

if (src.indexOf('\nfunction _finParseCF(') >= 0 && src.indexOf('FIN_MON_RU') >= 0){
  const FD = new Function(['FIN_MON_EN', 'FIN_MON_UA', 'FIN_MON_RU'].map(varLine).join('\n') + '\n' +
    ['_finMonthOf', '_finMonthCols', '_finNum', '_finFindRow', '_finParseCF'].map(fn).join('\n') + '\nreturn {_finParseCF, _finMonthOf};')();
  const ru = ['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'];
  const h3 = ['', '', 'Факт', 'Факт', 'Факт', 'Факт', ''], h4 = ['', '', ' Сентябрь', ' Октябрь', ' Ноябрь', ' Декабрь', ''];
  ru.forEach((m) => { h3.push('Бюджет', 'Факт'); h4.push(' ' + m, ''); });
  const inR = ['Поступление денежных средств', '', 1, 2, 3, 4, ''], cum = ['Денежный поток накопительно', '', 10, 20, 30, 40, ''];
  ru.forEach((_, i) => { inR.push(999, 100 + i); cum.push(999, 50 + i); });
  const C = FD._finParseCF([[], [], h3, h4, inR, cum, ['Остаток ДС на начало', 500]]);
  check('фін. дашборд: CF 2021 (рос.)', 'вересень–грудень 2020 пропускаються; колонка «Факт» поруч із назвою місяця; рос. мітки',
    {jan: C.months[0], dec: C.months[11], may: FD._finMonthOf('Май 21'), mar: FD._finMonthOf('Март 21')}, {jan: {cfIn: 100, cash: 550}, dec: {cfIn: 111, cash: 561}, may: 4, mar: 2});
}

// ── v7.690: файл року = рік операції; сухий прогін на 05.01.2027 ──
if (src.indexOf('\nfunction _payRegFor(') >= 0){
  const ids = {}, opened = [];
  const envY = {trim: (x) => String(x == null ? '' : x).trim(), _kyivYear: () => 2027, _journalNormName: env._journalNormName,
    SpreadsheetApp: {openById: (id) => { opened.push(id); return {getName: () => 'F_' + id.slice(0, 4), getSheetByName: (n) => (n === 'OPEX' || n === 'Payment' || n === 'Salary') ? {name: n, id} : null}; }},
    _getLocationPaymentRegistry: (l) => (l === 'Невідома' ? null : {typ: /Житомир|Благо/.test(l) ? 'Управління' : 'Садочок', sheetId: 'REG26_' + l, sheetName: 'Payment', colsPerMonth: l === 'Школа 228' ? 7 : 5}),
    _cfoClosedUpTo: (l, y) => (l === 'Закрито' && y === 2026 ? 12 : 0)};
  const Y = new Function(...Object.keys(envY), [varBlock('PAY_FILES_BY_YEAR'), varLine('PAY_BASE_YEAR'), varBlock('CLOSED_LOCS'), varBlock('PAY_SUBLOCATIONS'),
    varLine('BANK_DEBT_MIN'), varLine('MONTHS_CAL'), varLine('FIN_LOC_EXCLUDE')].join('\n') + '\n' +
    ['_locClosed', '_subLocOf', '_recParseDate', '_yearFileId', '_opYear', '_logYearOf', '_payRegFor', '_payCfgRowYear', '_finLocsYear', '_invMoneyUa', '_bankMoney', '_dopAnKid', 'toNum', '_bankKidsFromRows']
      .filter((f) => f !== 'toNum' || src.indexOf('\nfunction toNum(') >= 0).map(fn).join('\n') +
    '\nreturn {PAY_FILES_BY_YEAR, _yearFileId, _opYear, _logYearOf, _payRegFor, _payCfgRowYear, _finLocsYear, _bankKidsFromRows, _opexLocSheet: null};')(...Object.values(envY));
  const F27 = Y.PAY_FILES_BY_YEAR[2027];
  check('2027 v7.690: Борщагівка прибрана з файлів 2027', 'закрита 30.11.2026 — у реєстрі 2027 її немає, решта 12 локацій + 4 Управління',
    {bor: 'Борщагівка' in F27, n: Object.keys(F27).length, fin: Object.keys(Y._finLocsYear(2027)).sort().length, finBor: 'Борщагівка' in Y._finLocsYear(2027), finUpr: Object.keys(Y._finLocsYear(2027)).some((l) => /Житомир|Благо/.test(l))},
    {bor: false, n: 16, fin: 12, finBor: false, finUpr: false});
  check('2027 v7.690: рік операції', 'дата платежу визначає рік: 05.01.2027 → 2027, 31.12.2026 → 2026 (навіть у січні); явний рік головніший; без дати — сьогодні',
    [Y._opYear('', '05.01.2027', 2026), Y._opYear('', '31.12.2026', 2027), Y._opYear('', '2027-01-05', 2026), Y._opYear(2026, '05.01.2027', 2027), Y._opYear('', '', 2027), Y._opYear(undefined, undefined, 2026),
     Y._logYearOf('03.01.2027'), Y._logYearOf('31.12.2025'), Y._logYearOf('05.01.2027', 2026)],
    [2027, 2026, 2027, 2026, 2027, 2026, 2027, 2026, 2026]);
  const kar = F27["Кар'єрна"];
  check('2027 v7.690: файл року за локацією', 'Осокорки 2027 → Осокорки_27; Школа Кар\'єрна 2027 → файл Кар\'єрної (спільний бюджет); Борщагівка 2027 — немає; 2026 — реєстр CONFIG',
    {oso: Y._yearFileId('Осокорки', 2027) === F27['Осокорки'], sch: Y._yearFileId("Школа Кар'єрна", 2027) === kar, bor: Y._yearFileId('Борщагівка', 2027), base: Y._yearFileId('Осокорки', 2026),
     reg: Y._payRegFor('Осокорки', 2027), reg26: Y._payRegFor('Осокорки', 2026).sheetId, regBor: Y._payRegFor('Борщагівка', 2027), reg228: Y._payRegFor('Школа 228', 2027).colsPerMonth},
    {oso: true, sch: true, bor: '', base: '', reg: {typ: 'Садочок', sheetId: F27['Осокорки'], sheetName: 'Payment', colsPerMonth: 5, year: 2027}, reg26: 'REG26_Осокорки', regBor: null, reg228: 7});
  const cfg = ['Садочки', 'Садочок', 'Тичини', 'REG26', 'Payment', 5];
  check('2027 v7.690: агрегат «Оплати-Рік» і «Боржники» — файл поточного року', 'рядок реєстру CONFIG з id файлу 2027; 2026 — без змін; Борщагівка 2027 — пропуск',
    {y27: Y._payCfgRowYear(cfg, 2027).slice(2, 5), y26: Y._payCfgRowYear(cfg, 2026) === cfg, bor: Y._payCfgRowYear(['', '', 'Борщагівка', 'B', 'Payment'], 2027), orig: cfg[3]},
    {y27: ['Тичини', F27['Тичини'], 'Payment'], y26: true, bor: null, orig: 'REG26'});
  // «Боржники» січня 2027: бюджет/факт — 2027, залишок / переплата — грудень 2026 (поки CFO не закрила грудень)
  const row = (loc, name, m, f, b) => { const r = Array(6 + 72 + 6).fill(0); r[0] = loc; r[5] = name; r[r.length - 1] = ''; r[6 + (m - 1) * 6] = f; r[6 + (m - 1) * 6 + 3] = b; return r; };
  const cur = [row('Тест', 'Коваль Марта', 1, 0, 20000), row('Закрито', 'Іванюк Ліна', 1, 0, 20000)];
  const prev = [row('Тест', 'Коваль Марта', 12, 25000, 20000), row('Тест', 'Вибула Оля', 12, 0, 20000), row('Закрито', 'Іванюк Ліна', 12, 26000, 20000)];
  const K = Y._bankKidsFromRows(cur, 1, 2027, prev), K0 = Y._bankKidsFromRows(cur, 1, 2027);
  const kk = (k) => Object.values(k.by).map((x) => x.name + ' ' + x.bs + '/' + x.overN + (x.overMonths.n.length ? ' ' + x.overMonths.n.join(',') : ''));
  check('2027 v7.690: «Боржники» січня — переплата грудня 2026', 'бюджет січня 2027; переплата грудня 2026 (+5 000) — так; грудень закрито CFO — ні; вибула (нема в 2027) — не з\'являється',
    {with: kk(K), without: kk(K0)},
    {with: ['Коваль Марта 20000/5000 грудень 2026 +5 000', 'Іванюк Ліна 20000/0'], without: ['Коваль Марта 20000/0', 'Іванюк Ліна 20000/0']});
  // сухий прогін: кожен шлях на 05.01.2027 → той самий файл 2027 локації
  const D = '05.01.2027', yr = Y._opYear('', D, 2026), locs = ['Осокорки', 'Позняки', 'Тичини', "Кар'єрна", "Школа Кар'єрна", 'Голосієво', 'Пуща', 'Оранж', 'Бровари', 'Кругла', 'Бігова', 'Школа Осокорки', 'Школа 228'];
  const bad = [];
  locs.forEach((l) => {
    const host = l === "Школа Кар'єрна" ? "Кар'єрна" : l, want = F27[host];
    const paths = {payment: (Y._payRegFor(l, yr) || {}).sheetId, opex: Y._yearFileId(l, yr), salary: Y._yearFileId(l, yr), aggregate: (Y._payCfgRowYear(['', '', l, 'X', 'Payment'], yr) || [])[3]};
    Object.keys(paths).forEach((k) => { if (!want || paths[k] !== want) bad.push(l + ':' + k); });
  });
  check('2027 v7.690: сухий прогін 05.01.2027', 'оплати / OPEX / ЗП / агрегат → файл 2027 кожної локації (Школа Кар\'єрна → Кар\'єрна_27); Борщагівка — пропуск',
    {year: yr, bad, bor: [Y._payRegFor('Борщагівка', yr), Y._yearFileId('Борщагівка', yr)]}, {year: 2027, bad: [], bor: [null, '']});
  // reconcileApply: виписка через Новий рік — кожен рядок у файл свого року, details у порядку items
  const calls = [];
  const RB = new Function('_reconcileApplyCore', '_kyivYear', '_recParseDate', 'trim', fn('_opYear') + '\n' + fn('_rcTargetYear') + '\n' + fn('_reconcileApplyByYear') + '\nreturn _reconcileApplyByYear;')(
    (b) => { calls.push(b.year + ':' + b.items.map((x) => x.ref).join(',')); return {ok: true, loc: 'Тест', written: b.items.length, skipped: 0, errors: 0, details: b.items.map((x) => ({ref: x.ref, status: 'written'}))}; },
    () => 2027, new Function(fn('_recParseDate') + '\nreturn _recParseDate;')(), envY.trim);
  const ra = RB({iban: 'UA1', items: [{ref: 'A', date: '31.12.2026'}, {ref: 'B', date: '05.01.2027'}, {ref: 'C', date: '30.12.2026'}]});
  check('2027 v7.690: звірка оплат через Новий рік', '31.12 і 30.12 — Payment 2026, 05.01 — Payment 2027; відповідь у порядку виписки',
    {calls, order: ra.details.map((d) => d.ref + d.year), written: ra.written}, {calls: ['2026:A,C', '2027:B'], order: ['A2026', 'B2027', 'C2026'], written: 3});
  check('2027 v7.690: шляхи переведено на рік операції', 'OPEX/Salary/примітки/готівка/агрегати/«Банк»/дашборд — через файл року; грудень 2026 і далі в 2026',
    {opexItem: /var iy = _opYear\(it\.year, date, year\)/.test(fn('opexAddExpenses')) && /getCtx\(iloc, iy\)/.test(fn('opexAddExpenses')),
     opexSheet: /_yearFileId\(loc, y\)[\s\S]*getSheetByName\('OPEX'\)/.test(fn('_opexLocSheet')),
     salExtras: /_salaryOpenSheetY\(l, y\)/.test(fn('salaryAddExtrasPayments')),
     salRecon: /_salaryEntryFor\(loc, year\)/.test(fn('salaryReconcileApply')) && /_loadSalaryRowIndex\(\[loc\], _sy\)/.test(fn('salaryReconcilePreview')),
     yearly: /_payCfgRowYear\(cfgRow, _aggY\)/.test(fn('_aggregatePaymentsYearlyImpl')),
     debt: /_payCfgRowYear\(cfg, Y\)/.test(fn('_bankDebtData')) && /_cfoClosedUpTo\(loc, Y - 1\) >= 12/.test(fn('_bankDebtData')),
     limits: /_opexLocSheet\(loc, Number\(y\) \|\| _kyivYear\(\)\)/.test(fn('_bankOpexCats')),
     fund: /_salaryEntryFor\(loc, Y - 1\)/.test(fn('_bankSalaryData')),
     fin: /2027\]/.test(varLine('FIN_YEARS')), pend: /_payRegFor\(loc, year\)/.test(fn('rcPendApply'))},
    {opexItem: true, opexSheet: true, salExtras: true, salRecon: true, yearly: true, debt: true, limits: true, fund: true, fin: true, pend: true});
}

// ── v7.692: перевірка HR-карток для директорів ──
{
  const env = {}; new Function('env', fn('_htmlEsc') + '\n' + fn('_hrCardIssues') + '\n' + fn('_hrCardText') + '\nenv._hrCardIssues=_hrCardIssues; env._hrCardText=_hrCardText;')(env);
  const I = [
    {loc:'Л', last:'Тестова', first:'Анна', pos:'вихователь', stat:'працює', fired:'30.11.2026', rate:'23000'},
    {loc:'Л', last:'Друга', first:'Оля', pos:'помічник', stat:'працює', fired:'', rate:'2016'},
    {loc:'Л', last:'Третя', first:'Іра', pos:'медсестра', stat:'', fired:'', rate:''},
    {loc:'Л', last:'Допівець', first:'Ян', pos:'Лего', stat:'', typ:'Викладач додаткових', fired:'', rate:''},
    {loc:'Л', last:'Звільнена', first:'Віра', pos:'помічник', stat:'звільнена', fired:'01.05.2026', rate:''},
    {loc:'Л', last:'Архів', first:'Ліза', pos:'помічник', stat:'працює', fired:'', rate:'', archived:true},
    {loc:'Л', last:'Архівна', first:'Ода', pos:'помічник', stat:'працює', fired:'01.10.2026', rate:'15000', archived:true},
    {loc:'Л', last:'Норма', first:'Катя', pos:'вихователь', stat:'працює', fired:'', rate:'21 500'},
    {loc:'Інша', last:'Чужа', first:'Ніна', pos:'помічник', stat:'працює', fired:'', rate:''}];
  const r = env._hrCardIssues(I, 'Л'), t = env._hrCardText('Л', r, '09.12.2026');
  check('HR-картки v7.692: що виправити', 'дата звільнення при «працює»; рік у ставці; порожня ставка (без допівців, архіву, звільнених, інших локацій); у тексті немає сум ставок',
    [r.fired.map(x => x.name), r.year.map(x => x.name), r.empty.map(x => x.name), /23000|21 500|21500|15000/.test(t), /Чужа|Архів Ліза|Допівець|Звільнена Віра/.test(t), env._hrCardText('Л', {fired:[], year:[], empty:[]}, 'x')],
    [['Тестова Анна', 'Архівна Ода'], ['Друга Оля'], ['Третя Іра'], false, false, '']);
}

// ── v7.697: квота — чисті частини ──
if (src.indexOf('\nfunction _trigBufAdd(') >= 0){
  const Q = new Function(['_trigBufAdd','_bankQueueSumWithout','_rcPendIso','_rcAutoFresh','_notesGroup'].map(fn).join('\n') + '\nreturn {_trigBufAdd,_bankQueueSumWithout,_rcAutoFresh,_notesGroup};')();
  const B = {o:{}, h:{}}; Q._trigBufAdd(B, 'a', 1500, '13', false); Q._trigBufAdd(B, 'a', 500, '13', false); Q._trigBufAdd(B, '·x', 0, '', true);
  check('Квота v7.697: лічильники в пам\'яті тіку', 'n/ms/max; погодинно лише ≥ 1 с; події без часу',
    [B.o.a, B.h['13'].a, B.o['·x']], [{n:2, ms:2000, max:1500}, [1, 1500], {n:1, ms:0}]);
  const q = {sum:{'РЕМОНТ':5000, 'КАНЦ':300}, list:[{id:'7', cat:'РЕМОНТ', amount:2000}, {id:'8', cat:'РЕМОНТ', amount:3000}, {id:'9', cat:'КАНЦ', amount:300}]};
  check('Квота v7.697: черга без заявки', 'сума статті без цієї заявки = як _bankQueue з exceptId',
    [Q._bankQueueSumWithout(q, 'РЕМОНТ', '7'), Q._bankQueueSumWithout(q, 'РЕМОНТ', '9'), Q._bankQueueSumWithout(q, 'КАНЦ', '9'), Q._bankQueueSumWithout(q, 'ОРЕНДА', '1')], [3000, 5000, 0, 0]);
  check('Квота v7.697: автовнесення — лише нові', 'внесений референс і старші за межу — не переглядаємо; без референсу — за датою',
    Q._rcAutoFresh([{ref:'A', date:'08.12.2026'}, {ref:'B', date:'08.12.2026'}, {ref:'C', date:'01.12.2026'}, {ref:'', date:'09.12.2026'}], {A:1}, '2026-12-02').map(p => p.ref || '-'), ['B', '-']);
  check('Квота v7.697: примітки по файлу', 'місяці одного файлу — одним проходом',
    Q._notesGroup(['payment|Тичини|2026|12', 'opex|Тичини|2026|12', 'payment|Тичини|2026|11', 'payment|Пуща|2026|12']).map(g => g.kind + '|' + g.loc + ':' + g.months.join(',')),
    ['payment|Тичини:11,12', 'opex|Тичини:12', 'payment|Пуща:12']);
}

// ── v7.695: онлайн-навчання ──
if (src.indexOf('\nfunction _onlinePick(') >= 0){
  const O = new Function(['_onlinePick','_onlineBudCalc'].map(fn).join('\n') + '\nreturn {_onlinePick,_onlineBudCalc};')();
  const L = [{sum:6000, from:'2026-11-15', to:'2027-02-01'}, {sum:15000, from:'2027-03-01', to:''}];
  check('Онлайн v7.695: місяці онлайну', 'з місяця «З» до місяця «По» (не включно); пізніший запис; 0 — ні',
    ['2026-10','2026-11','2027-01','2027-02','2027-03','2027-09'].map(m => { const r = O._onlinePick(L, m); return r ? r.sum : 0; }), [0, 6000, 6000, 0, 15000, 15000]);
  check('Онлайн v7.695: до сплати', 'бюджет 18000 = договір → 6000; бюджет 20000 (залишок 2000) → 8000; бюджет 0 → 0; договору немає → онлайн',
    [O._onlineBudCalc(18000, 6000, 18000), O._onlineBudCalc(20000, 6000, 18000), O._onlineBudCalc(0, 6000, 18000), O._onlineBudCalc(18000, 6000, 0)], [6000, 8000, 0, 6000]);
}

// ── v7.695: кнопки статті, «Зарплата», сума-дата, сума з акта Word ──
if (src.indexOf('\nfunction _catKeyboard(') >= 0){
  const B = new Function(['INV_CAT_SALARY','CAT_SALARY_RE','INV_UTIL_RE'].map(varLine).join('\n') + '\n' +
    ['trim','_catNorm','_catKeyboard','_catAnswerParse','_invAmountDateLike','_invNum','_invPickAmount'].map(fn).join('\n') +
    '\nreturn {_catKeyboard,_catAnswerParse,_invAmountDateLike,_invPickAmount,INV_CAT_SALARY,CAT_NOT_INVOICE};')();
  const cats = ['ОРЕНДА','КАНЦТОВАРИ','ХОЗ.ТОВАРИ','РЕМОНТ','СНІДАНКИ'];
  const kb = B._catKeyboard('651', ['ХОЗ.ТОВАРИ','РЕМОНТ','немає такої'], cats, false), kf = B._catKeyboard('651', [], cats, true);
  check('Бот v7.695: кнопки статті', '2–3 найімовірніші + «Усі статті» + ЗП / Не рахунок; повний список — по 2 в ряд; callback ≤ 64 байти',
    [kb.inline_keyboard.map(r => r.map(b => b.text + '=' + b.callback_data).join(' ; ')), kf.inline_keyboard.length,
     kf.inline_keyboard.every(r => r.every(b => Buffer.byteLength(b.callback_data) <= 64))],
    [['✅ ХОЗ.ТОВАРИ=cat|651|2', '✅ РЕМОНТ=cat|651|3', '📋 Усі статті=cat|651|all', '💼 ЗП (Salary)=cat|651|sal ; 🚫 Не рахунок=cat|651|no'], 4, true]);
  check('Бот v7.695: текстова відповідь', '«Зарплата», «Заробітна плата», «ЗП» → ЗП (Salary); «не рахунок»; «ремонт» як і раніше',
    ['Зарплата', 'заробітна плата', 'ЗП', 'Не рахунок', 'ремонт'].map(x => B._catAnswerParse(x, ['ХОЗ.ТОВАРИ','РЕМОНТ'], cats)),
    ['ЗП (Salary)', 'ЗП (Salary)', 'ЗП (Salary)', B.CAT_NOT_INVOICE, 'РЕМОНТ']);
  check('Бот v7.695: сума схожа на дату', '30,11 / 2,12 / 1,01 — так; 30,00 / 30,13 / 4860 / 32,11 — ні',
    [30.11, 2.12, 1.01, 30, 30.13, 4860, 32.11].map(B._invAmountDateLike), [true, true, true, false, false, false, false]);
  check('Бот v7.695: сума з акта Word (#651)', '«Разом: \\r\\n 4 860,0» → 4860, дата акта 30.11.2026 — не сума',
    B._invPickAmount('АКТ № 18 від 30.11.2026 \r\n Ціна \r\n Сума\r\n 4 860,0 \r\n Разом: \r\n\t4 860,0\r\n').amount, 4860);
}

// ── v7.698: ЗП викладачів допів без питання; кнопки з історії локації ──
if (src.indexOf('\nfunction _catSalaryPick(') >= 0){
  const Z = new Function(['INV_CAT_SALARY','CAT_SAL_TEACH_POS_RE','CAT_SAL_TEXT_RE'].map(varLine).join('\n') + '\n' +
    ['trim','_catNorm','_catFold','_catIsFop','_catNameKeys','_catActStems','_catSalaryPick','_catLocTop','_catKbTop'].map(fn).join('\n') +
    '\nfunction _catInList(c, cats){ for (var i = 0; i < cats.length; i++) if (_catNorm(cats[i]) === _catNorm(c)) return cats[i]; return \'\'; }' +
    '\nreturn {_catSalaryPick,_catNameKeys,_catActStems,_catLocTop,_catKbTop};')();
  const idx = {edrpou:{'1111111111':'ТЕСТОВИЙ А.Б. ФОП · Локація1'}, names:{}, acts:{}};
  Z._catNameKeys('Петренко Остап', true).forEach(k => idx.names[k] = 'каталог допів');
  Z._catNameKeys('Марина Шевчук', true).forEach(k => idx.names[k] = 'каталог допів');
  ['Робототехніка','Майнкрафт','Шахи'].forEach(a => Z._catActStems(a).forEach(st => idx.acts[st] = a));
  const pick = (r) => { const x = Z._catSalaryPick(idx, r); return x ? x.src.replace(/\s*\(.*$/, '').replace(/,.*$/, '') : '—'; };
  check('Бот v7.700: ЗП без питання', 'лише ЄДРПОУ з мапи і викладач з каталогу (ініціали теж); текст призначення, ТОВ, чужі ПІБ — ні',
    [pick({edrpou:'1111111111', supplier:'ФОП ТЕСТОВИЙ АНДРІЙ БОРИСОВИЧ'}),
     pick({edrpou:'2222222222', supplier:'ФОП Петренко О. В.'}),
     pick({edrpou:'2222222222', supplier:'ФОП Шевчук Марина Іванівна'}),
     pick({edrpou:'3333333333', supplier:'ФОП Іваненко Марина Петрівна', items:['Папір А4']}),
     pick({edrpou:'3333333333', supplier:'ФОП Іваненко Ольга', items:['Надання інформаційно-консультаційних послуг з творчих занять']}),
     pick({edrpou:'3333333333', supplier:'ФОП Іваненко Ольга', items:['Послуги з робототехніки']}),
     pick({edrpou:'44444444', supplier:'ТОВ «Тест»', items:['Інформаційно-консультаційні послуги']}),
     pick({edrpou:'3333333333', supplier:'ФОП Іваненко Ольга', items:['Послуги з ремонту']})],
    ['ЗП: Salary_ФОП_Мапа', 'ЗП: викладач', 'ЗП: викладач', '—', '—', '—', '—', '—']);   // v7.700: текст призначення ЗП не ставить
  const hidx = {'1':{'Л1':{'РЕМОНТ':5,'КАНЦТОВАРИ':3}}, '2':{'Л1':{'ХОЗ.ТОВАРИ':4,'Чужа стаття':9}, 'Л2':{'ІГРАШКИ':20}}};
  const cats = ['РЕМОНТ','КАНЦТОВАРИ','ХОЗ.ТОВАРИ','ІГРАШКИ'], top = Z._catLocTop(hidx, 'Л1', cats, 3);
  check('Бот v7.698: кнопки питання', 'статті з історії локації (лише свої статті); здогадка ШІ + 2 з історії; без здогадки — 3 з історії',
    [top, Z._catKbTop(['ІГРАШКИ','РЕМОНТ'], top), Z._catKbTop([], top), Z._catKbTop(['РЕМОНТ'], top)],
    [['РЕМОНТ','ХОЗ.ТОВАРИ','КАНЦТОВАРИ'], ['ІГРАШКИ','РЕМОНТ','ХОЗ.ТОВАРИ'], ['РЕМОНТ','ХОЗ.ТОВАРИ','КАНЦТОВАРИ'], ['РЕМОНТ','ХОЗ.ТОВАРИ','КАНЦТОВАРИ']]);
}

// ── v7.699: рядок Salary — лише за назвою; поділ пропорційно нарахуванню ──
if (src.indexOf('\nfunction _salRowsByName(') >= 0){
  const N = new Function(['_nameFold','_nameFoldTight','_journalNormName','_salRowsByName','_salItemRowName','_salSplitByAccrual'].map(fn).join('\n') +
    '\nvar _APOSTROPHES = /[’ʼ`]/g;\nreturn {_salRowsByName,_salItemRowName,_salSplitByAccrual};')();
  const A = [['Salary'],['шапка'],['ПІБ'],['Директор'],['Логопед груповий'],['Майнкрафт'],['Робототехніка'],['Логопед'],['Логопед']];
  const map = [{edrpou:'1111111111', loc:'Л1', salaryRowNum:5, activityName:'Майнкрафт'}, {edrpou:'1111111111', loc:'Л1', salaryRowNum:3, activityName:'Робототехніка'},
               {edrpou:'2222222222', loc:'Л1', salaryRowNum:99, activityName:'Шахи'}];
  check('Salary v7.699: рядок за назвою', 'знайдено один → номер; рядки зсунулись — номер з мапи ігнорується; немає / 2+ → []',
    [N._salRowsByName(A, 'майнкрафт'), N._salRowsByName(A, ' Робототехніка '), N._salRowsByName(A, 'Шахи'), N._salRowsByName(A, 'Логопед')],
    [[6], [7], [], [8, 9]]);
  check('Salary v7.699: назва для запису', 'явна назва зі звірки; одна прив\'язка ФОП → її заняття; кілька — за старим номером; невідомий ФОП → \'\'',
    [N._salItemRowName({salaryRowName:'Танці', edrpou:'1111111111'}, 'Л1', map), N._salItemRowName({edrpou:'2222222222', salaryRowNum:5}, 'Л1', map),
     N._salItemRowName({edrpou:'1111111111', salaryRowNum:3}, 'Л1', map), N._salItemRowName({edrpou:'3333333333', salaryRowNum:5}, 'Л1', map)],
    ['Танці', 'Шахи', 'Робототехніка', '']);
  check('Salary v7.699: поділ суми ФОПа', 'пропорційно нарахуванню (9100 : 6650), копійки в останній; нарахування немає → null (питати)',
    [N._salSplitByAccrual(15050, [9100, 6650]), N._salSplitByAccrual(100, [1, 2]), N._salSplitByAccrual(15050, [0, 0])],
    [[8695.56, 6354.44], [33.33, 66.67], null]);
}

// ── v7.705: «❓ Стаття витрати» — назва, давність, оплата ──
if (src.indexOf('\nfunction _catGenericName(') >= 0){
  const G = new Function(['CAT_ASKED_SRC'].map(varLine).join('\n') + '\n' + ['_catGenericName','_catTooOld','_catInvNo','_catNameTok','_catPaidMatch'].map(fn).join('\n') + '\nvar CAT_FROM_MS = Date.UTC(2026, 10, 1);\nreturn {_catGenericName,_catTooOld,_catPaidMatch};')();
  check('Стаття v7.705: службова назва', '«—», ЗАМОВНИК, Покупець, «Фізична особа-підприємець» — так; ФОП з прізвищем, ТОВ з назвою — ні',
    ['—', '', 'ЗАМОВНИК', 'Покупець', 'Фізична особа-підприємець', 'ФІЗИЧНА ОСОБА-ПІДПРИЄМЕЦЬ', 'ФОП Тестенко О.А.', 'ТОВ "ТЕСТ"'].map(G._catGenericName), [true, true, true, true, true, true, false, false]);
  const D = (d, m, y) => Date.UTC(y, m - 1, d);
  check('Стаття v7.705: старі рахунки', 'дата рахунку < 01.11.2026 → прибрати; без дати — за датою заявки',
    [G._catTooOld(D(1, 5, 2024), D(8, 12, 2026)), G._catTooOld(D(30, 11, 2026), 0), G._catTooOld(0, D(13, 11, 2026)), G._catTooOld(0, 0)], [true, false, false, false]);
  const pays = [{loc:'Л1', edr:'1111111111', amount:9625, ms:D(5, 12, 2026), cp:'Тестенко О. ФОП', purpose:'оплата'},
                {loc:'Л1', edr:'2222222222', amount:1557, ms:D(4, 12, 2026), cp:'Пробний І. І. ФОП', purpose:'Оплата за товар згідно рахунку № 45458 від 03.12.2026р.'},
                {loc:'Л2', edr:'3333333333', amount:700, ms:D(4, 12, 2026), cp:'Інший', purpose:'послуги'},
                {loc:'Л1', edr:'4444444444', amount:500, ms:D(4, 12, 2026), cp:'А', purpose:'x'}, {loc:'Л1', edr:'5555555555', amount:500, ms:D(6, 12, 2026), cp:'Б', purpose:'y'}];
  const M = (o) => { const r = G._catPaidMatch(Object.assign({loc:'Л1', edr:'', amount:0, ms:0, cms:0, no:'', text:'', sup:''}, o), pays); return r ? (r.weak ? 'лише сума:' + r.p.edr : r.edr) : ''; };
  check('Стаття v7.706: оплачено у виписці локації', 'ЄДРПОУ+сума; без ЄДРПОУ — № рахунку в призначенні; отримувач; єдина сума; інша локація / > 14 днів / дві однакові суми без ознак — ні',
    [M({edr:'1111111111', amount:9625, ms:D(1, 12, 2026)}), M({amount:1557, ms:D(3, 12, 2026), text:'Оплата за товар згiдно рахунку № 45458'}), M({amount:9625, ms:D(1, 12, 2026), sup:'ФОП Тестенко Олег'}),
     M({amount:1557, ms:D(3, 12, 2026)}), M({loc:'Л1', amount:700, ms:D(3, 12, 2026)}), M({edr:'1111111111', amount:9625, ms:D(1, 11, 2026)}), M({amount:500, ms:D(3, 12, 2026)}),
     M({edr:'9999999999', amount:9625, ms:D(1, 12, 2026)})],
    ['1111111111', '2222222222', '1111111111', 'лише сума:2222222222', '', '', '', '']);   // v7.709: вікно 60 днів скасовано
  const IV = new Function(['_catInvNo','_catNameTok','_catInvForPay','_catDefaultPeriod'].map(fn).join('\n') + '\nreturn {_catInvForPay,_catDefaultPeriod};')();
  const invs = [{id:'a', loc:'Л1', edr:'1111111111', amount:9625, ms:D(1, 12, 2026), no:'', text:'', sup:'ФОП Тестенко'},
                {id:'b', loc:'Л1', edr:'', amount:1557, ms:D(3, 12, 2026), no:'', text:'Оплата за товар згідно рахунку № 45458', sup:''},
                {id:'c', loc:'Л1', edr:'', amount:700, ms:D(3, 12, 2026), no:'', text:'', sup:'ФОП Пробний Іван'},
                {id:'d', loc:'Л1', edr:'', amount:300, ms:D(3, 12, 2026), no:'', text:'', sup:''}];
  const F = (o) => { const r = IV._catInvForPay(Object.assign({loc:'Л1', edr:'', amount:0, ms:D(4, 12, 2026), purpose:'', cp:''}, o), invs); return r ? r.id : ''; };
  check('Стаття v7.709: рахунок із групи до витрати', 'ЄДРПОУ; № у призначенні; отримувач; лише сума / інша локація / рахунок після оплати — ні',
    [F({edr:'1111111111', amount:9625}), F({amount:1557, purpose:'ОПЛАТА ЗГІДНО РАХУНКУ № 45458'}), F({amount:700, cp:'Пробний І. ФОП'}), F({amount:300}), F({loc:'Л2', edr:'1111111111', amount:9625}), F({edr:'1111111111', amount:9625, ms:D(20, 11, 2026)})],
    ['a', 'b', 'c', '', '', '']);
  check('Стаття v7.709: період за замовчуванням (запасний)', 'пн → пт–нд; ср → вт', [IV._catDefaultPeriod('2026-12-14'), IV._catDefaultPeriod('2026-12-09')],
    [{from:'2026-12-11', to:'2026-12-13'}, {from:'2026-12-08', to:'2026-12-08'}]);   // v7.707: лише сума — підказка, не ховаємо
}

// ── v7.704: нічний прогрів звірки ──
if (src.indexOf('\nfunction _catWarmPack(') >= 0){
  const WP = new Function(fn('_catWarmPack') + '\nreturn _catWarmPack;')();
  const big = Array.from({length:400}, (_, i) => 'СТАТТЯ ДОВГА НАЗВА ' + i);
  const a = WP(['РЕМОНТ','СНІДАНКИ'], ['РЕМОНТ','СНІДАНКИ','ОРЕНДА','ЗАЙВА'], 5), b = WP(big, [], 5);
  check('Звірка v7.704: прогрів «Стаття витрати»', 'топ ≤ 3; JSON вкладається у властивість (< 8,5 КБ)', [a.top.length, a.cats.length, JSON.stringify(b).length < 8500, b.cats.length > 0], [3, 2, true, true]);
  check('Звірка v7.704: прогрів після нічного завантаження', 'bankNightly → _reconcileWarm; getCatPending бере статті з прогріву', [/_reconcileWarm\(\)/.test(fn('_bankNightly__impl')), /_catWarmGet\(loc\)/.test(fn('getCatPending'))], [true, true]);
}

// ── v7.701: «❓ Стаття витрати» ──
if (src.indexOf('\nfunction _catPendingRow(') >= 0){
  const CP = new Function(['INV_ST','CAT_CFO_SRC'].map(varLine).join('\n') + '\n' + ['_htmlEsc','_invMoneyUa','_bankMoney','_catAcceptText','_invIsKitchen','_catPendingRow'].map(fn).join('\n') + '\nreturn {_catAcceptText,_catPendingRow,_invIsKitchen};')();
  const row = (o) => Object.assign({'статус':'розпізнано','локація':'Л1','стаття_джерело':'чекає CFO','стаття (з підпису)':''}, o);
  check('Бот v7.701: заявка чекає CFO', 'чекає CFO / старе питання без статті — так; є стаття, відповідь директора, оплачено, без локації, ще в обробці — ні',
    [row({}), row({'стаття_джерело':'питання'}), row({'стаття_джерело':'історія локації: 3 внес.','стаття (з підпису)':'РЕМОНТ'}), row({'стаття_джерело':'відповідь Директор','стаття (з підпису)':'РЕМОНТ'}),
     row({'статус':'оплачено'}), row({'локація':''}), row({'стаття_джерело':'чекає'})].map(CP._catPendingRow), [true, true, false, false, false, false, false]);
  check('Бот v7.702: кухні поза блоком', '«Кухня Карʼєрна (не локація)», «Кухня Львів (не локація)» — не в «❓ Стаття витрати»; звичайна локація — так',
    [row({'локація':'Кухня Карʼєрна (не локація)'}), row({'локація':'Кухня Львів (не локація)'}), row({'локація':'Тичини'})].map(CP._catPendingRow), [false, false, true]);
  check('Бот v7.702: кухня в автовнесенні', '_opxClassify: оплата рахунку кухні → «net» (не вноситься)', /_invIsKitchen\(_kInv\.loc\)\) return R\('net'/.test(fn('_opxClassify')), true);
  check('Бот v7.701: «Рахунок прийнято»', 'контрагент і сума, без питань', CP._catAcceptText('ФОП Тест <А>', 1500), '✅ Рахунок прийнято: ФОП Тест &lt;А&gt;, 1 500 ₴');
  check('Бот v7.701: Telegram без питання', '_invSmartCategory не шле catQ; catPendingAsk — шле', [/'catQ'/.test(fn('_invSmartCategory')), /'catQ'/.test(fn('catPendingAsk'))], [false, true]);
}

// ── v7.700: стаття лише з історії локації ──
if (src.indexOf('\nfunction _catLocHist(') >= 0){
  const LH = new Function(['trim','_catNorm','_catInList','_catLocHist'].map(fn).join('\n') + '\nfunction _invEdrMatch(a,b){ return a===b; }\nreturn _catLocHist;')();
  const cats = ['РЕМОНТ','КАНЦТОВАРИ','СНІДАНКИ'];
  const h = {'111':{'Л1':{'РЕМОНТ':2,'КАНЦТОВАРИ':1}, 'Л2':{'СНІДАНКИ':9}}, '222':{'Л1':{'РЕМОНТ':1}}, '333':{'Л1':{'РЕМОНТ':3,'КАНЦТОВАРИ':2}}, '444':{'Л1':{'РЕМОНТ':3}}, '555':{'Л1':{'РЕМОНТ':4,'Стара стаття':1}}};
  check('Бот v7.710: стаття з історії локації — лише коли ВСІ внесення в одній статті', 'усі 3 в РЕМОНТ → РЕМОНТ; 2 ремонт + 1 канцтовари / 1 раз / інша локація / 3+2 / стаття поза списком / мінус сама заявка → без статті',
    [LH(h,'444','Л1',cats).cat, LH(h,'111','Л1',cats).cat, LH(h,'222','Л1',cats).cat, LH(h,'111','Л3',cats).cat, LH(h,'333','Л1',cats).cat, LH(h,'555','Л1',cats).cat, LH(h,'444','Л1',cats,[{loc:'Л1',cat:'РЕМОНТ'},{loc:'Л1',cat:'РЕМОНТ'}]).cat, LH(h,'','Л1',cats).cat, LH(h,'111','Л2',cats).cat],
    ['РЕМОНТ', '', '', '', '', '', '', '', 'СНІДАНКИ']);
  const MX = new Function(['trim','_catNorm','_catLocMix'].map(fn).join('\n') + '\nfunction _invEdrMatch(a,b){ return a===b; }\nreturn _catLocMix;')();
  const ep = {'32490244':{'Пуща':{'КАНЦТОВАРИ':7,'ХОЗ.ТОВАРИ':6,'РЕМОНТ':2}, 'Оранж':{'РЕМОНТ':2}}};
  check('Бот v7.710: статті контрагента з історії (кнопки)', 'Епіцентр Пуща — 3 статті за частотою, mixed; Оранж лише РЕМОНТ — не mixed, але з вибором КАНЦТОВАРИ — mixed; немає історії — порожньо',
    [MX(ep,'32490244','Пуща').list, MX(ep,'32490244','Пуща').mixed, MX(ep,'32490244','Оранж').mixed, MX(ep,'32490244','Оранж','КАНЦТОВАРИ').mixed, MX(ep,'32490244','Оранж','ремонт').mixed, MX(ep,'1','Пуща').list],
    [['КАНЦТОВАРИ','ХОЗ.ТОВАРИ','РЕМОНТ'], true, false, true, false, []]);
  check('Бот v7.710: вибір у блоці не вчить правило для змішаного контрагента', '_catLearn: різні статті → без правил (перевірка _catLocMix з вибраною статтею)',
    /_catLocMix\(_catHistIndex\(_catHistRows\(\)\), e, loc, cat\)\.mixed[\s\S]*if \(mixed\) return \{saved:\[\], mixed:true\}/.test(fn('_catLearn')), true);
  check('Бот v7.710: розділені частини правил не створюють', '_catLearnFromAlloc пропускає ref …-split-N',
    /split-\\d\+\$\/\.test/.test(fn('_catLearnFromAlloc')), true);
  const SC = new Function(['trim','_catNorm','_catInList','_catSplitCheck'].map(fn).join('\n') + '\nreturn _catSplitCheck;')();
  const sc = (parts, amt) => { const r = SC(parts, amt, ['РЕМОНТ','КАНЦТОВАРИ','Методична частина'], 'ЗП (Salary)'); return r.ok ? r.parts.map(q => q.cat + ':' + q.amount + (q.sal ? ':зп' : '')).join('|') : 'ERR ' + r.error; };
  check('Бот v7.710: «✂️ Розділити» — сума частин = платежу', 'рівно → ок (у т.ч. копійки й ЗП-частина); менше / більше / 1 частина / стаття поза OPEX / без суми → помилка',
    [sc([{cat:'ремонт',amount:'1200.50'},{cat:'КАНЦТОВАРИ',amount:799.5}], 2000), sc([{cat:'РЕМОНТ',amount:1500},{cat:'ЗП (Salary)',amount:500}], 2000),
     sc([{cat:'РЕМОНТ',amount:1000},{cat:'КАНЦТОВАРИ',amount:999.99}], 2000).slice(0, 18), sc([{cat:'РЕМОНТ',amount:1500},{cat:'КАНЦТОВАРИ',amount:600}], 2000).slice(0, 18),
     sc([{cat:'РЕМОНТ',amount:2000}], 2000), sc([{cat:'Оренда',amount:1000},{cat:'РЕМОНТ',amount:1000}], 2000), sc([{cat:'РЕМОНТ',amount:2000},{cat:'КАНЦТОВАРИ',amount:''}], 2000)],
    ['РЕМОНТ:1200.5|КАНЦТОВАРИ:799.5', 'РЕМОНТ:1500|ЗП (Salary):500:зп', 'ERR сума частин 19', 'ERR сума частин 21', 'ERR потрібно щонайменше 2 частини', 'ERR статті «Оренда» немає в OPEX локації', 'ERR частина 2: сума']);
  check('Бот v7.700: _catForRow без ШІ', 'немає виклику _invCatLlm / _catDecide / підпису у виборі статті',
    /_invCatLlm|_catDecide|_invCaptionCategory/.test(fn('_catForRow')), false);
}

// ── v7.700: перейменовані рядки Salary ──
if (src.indexOf('\nfunction _salRowsByNameLoc(') >= 0){
  const RN = new Function(varLine('SAL_ROW_RENAMED') + '\n' + ['_nameFold','_nameFoldTight','_journalNormName','_salRowsByName','_salRenamed','_salRowsByNameLoc'].map(fn).join('\n') + '\nvar _APOSTROPHES = /[’ʼ`]/g;\nreturn {_salRowsByNameLoc,_salRenamed};')();
  const names = [['h'],['h'],['h'],['Арт'],['МК Чобіток'],['CREATIVE CLUB'],['МК']];
  check('Salary v7.700: перейменований рядок', 'Тичини «МК» → «МК Чобіток» лише коли «МК» немає; Школа 228 «Модельне агентство» → «CREATIVE CLUB»; інша локація — ні',
    [RN._salRowsByNameLoc(names.slice(0,6), 'МК', 'Тичини'), RN._salRowsByNameLoc(names, 'МК', 'Тичини'), RN._salRowsByNameLoc(names, 'Модельне агентство', 'Школа 228'), RN._salRowsByNameLoc(names, 'Модельне агентство', 'Тичини')],
    [[5], [7], [6], []]);
  const fe = require('fs').readFileSync(__dirname + '/../../reconcile.html', 'utf8');
  check('Salary v7.700: дзеркало перейменувань у звірці', 'RC_SAL_RENAMED = SAL_ROW_RENAMED',
    JSON.stringify(new Function('return ' + fe.match(/var RC_SAL_RENAMED=(\{.*?\});/)[1])()), JSON.stringify(new Function(varLine('SAL_ROW_RENAMED') + '\nreturn SAL_ROW_RENAMED;')()));
}

// ── v7.700: getSalaryData — рік файлу ──
if (src.indexOf('\nfunction _salaryDataFileYear(') >= 0){
  const FY = new Function(fn('_salaryDataFileYear') + '\nreturn _salaryDataFileYear;')();
  check('Salary v7.700: getSalaryData за роком', '2027 → файл 2027; 2026 / порожньо / сміття → базовий 2026',
    [FY('2027', 2026), FY(2026, 2026), FY('', 2026), FY('abc', 2026), FY(undefined, 2026)], [2027, 2026, 2026, 2026, 2026]);
  check('Salary v7.700: getSalaryData бере файл через _salaryEntryFor', 'без власного пошуку в реєстрі (той самий шлях, що й запис)',
    /_salaryEntryFor\(loc, _fy\)/.test(fn('getSalaryData')), true);
}

// ── v7.694: група вихователя в картці HR ──
if (src.indexOf('\nfunction _hrGroupIssues(') >= 0){
  const G = new Function([varLine('PAY_CLASS_HEADER_RE'), 'function trim(x){ return String(x == null ? \'\' : x).trim(); }', varBlock('_GT_TRANSLIT'),
    ['_groupLetters','_predGroupKey','normalizeGroupName','_hrGroupIssues'].map(fn).join('\n'), 'return _hrGroupIssues;'].join('\n'))();
  const it = [
    {loc:'Тест', last:'Перша', first:'Ая', pos:'вихователь', stat:'працює', grp:'Preschool', typ:'Садочок'},
    {loc:'Тест', last:'Друга', first:'Бая', pos:'вихователь', stat:'працює', grp:'Find-iki', typ:'Садочок'},
    {loc:'Тест', last:'Третя', first:'Вая', pos:'вихователь', stat:'працює', grp:'Baby-ki', typ:'Садочок'},
    {loc:'Тест', last:'Четверта', first:'Гая', pos:'вихователь', stat:'', grp:'', typ:'Садочок'},
    {loc:'Тест', last:'Звільнена', first:'Дая', pos:'вихователь', stat:'працює', grp:'Study-ki 1', fired:'01.11.2026', typ:'Садочок'},
    {loc:'Тест', last:'Четверта', first:'Гая', pos:'вихователь', stat:'', grp:'', typ:'Садочок'},
    {loc:'Тест', last:'Кухар', first:'Еля', pos:'кухар', stat:'працює', grp:'', typ:'Кухня'}];
  const sc = G([{loc:'Школа Т', last:'Вчителька', first:'Ія', pos:'вчитель', stat:'працює', grp:'2  клас', typ:'Школа'}], 'Школа Т', ['1D', '2D', '2S', '3 клас']);
  check('HR-групи v7.694: клас школи', 'підказка — лише класи з тією ж цифрою', sc.wrong[0].hint, ['2D', '2S']);
  const r = G(it, 'Тест', ['Baby-ki', 'Findi-Ki', 'Preschool 1', 'Preschool 2', 'Study-ki 1']);
  check('HR-групи v7.694: що виправити', 'без номера → варіанти; інше написання → точна назва; порожня група; групи без вихователя (звільнені й кухарі не рахуються)',
    [r.wrong.map(x => x.name + ':' + x.hint.join('|')), r.noGroup.map(x => x.name), r.missing],
    [['Перша Ая:Preschool 1|Preschool 2', 'Друга Бая:Findi-Ki'], ['Четверта Гая'], ['Study-ki 1']]);
}

// ── v7.693: «🕘 Розклад дня» — чисті функції ──
if (src.indexOf('\nfunction _dsAccess(') >= 0){
  const D = new Function([
    'var DS_DAYS = ' + "['Пн','Вт','Ср','Чт','Пт']" + ', DS_SLOTS = 22, DS_START_MIN = 480;',
    varLine('EMP_MGMT_ROLES'), varLine('PAY_CLASS_HEADER_RE'), varLine('_APOSTROPHES'),
    'function trim(x){ return String(x == null ? \'\' : x).trim(); }',
    'var _GROUP_CANON_MAP = {}; function _loadGroupMap(){ return {}; }',
    varBlock('_GT_TRANSLIT'),
    ['_roleKey','_empHasMgmtRole','_nameFold','_actorLocList','_actorHasLoc','_groupLetters','_predGroupKey','_groupCanon','normalizeGroupName',
     '_dsSlotLabel','_dsGridNorm','_dsGridFilled','_dsDiff','_dsAgeYears','_dsYearsWord','_dsAgeLabel','_dsEducators','_dsAccess'].map(fn).join('\n'),
    'return {_dsSlotLabel,_dsGridNorm,_dsGridFilled,_dsDiff,_dsAgeYears,_dsAgeLabel,_dsEducators,_dsAccess};'].join('\n'))();
  check('Розклад дня v7.693: сітка', '22 слоти 8:00–19:00; 5×22; зайве обрізається; «—» лишається',
    [D._dsSlotLabel(0), D._dsSlotLabel(21), D._dsGridNorm(null).length, D._dsGridNorm(null)[4].length, D._dsGridNorm([['  Сніданок  ', '—']])[0].slice(0, 2), D._dsGridFilled([['a', '', 'b'], ['—']])],
    ['8:00–8:30', '18:30–19:00', 5, 22, ['Сніданок', '—'], 3]);
  const g1 = D._dsGridNorm([['Сніданок']]), g2 = D._dsGridNorm([['Сніданок', '9:15–9:35 Заняття: мовлення'], [], [], [], ['Обід']]);
  check('Розклад дня v7.693: журнал змін', 'кожна змінена клітинка: день, час, було → стало',
    D._dsDiff(g1, g2), ['Пн 8:30–9:00: «» → «9:15–9:35 Заняття: мовлення»', 'Пт 8:00–8:30: «» → «Обід»']);
  const now = new Date(2026, 11, 9);
  check('Розклад дня v7.693: вік групи', 'повні роки; «рік/роки/років»; крайні відкидаються від 6 дітей',
    [D._dsAgeYears('10.12.2021', now), D._dsAgeYears('2021-12-09', now), D._dsAgeYears(new Date(2022, 0, 1), now), D._dsAgeYears('сміття', now),
     D._dsAgeLabel([4, 5, 4]), D._dsAgeLabel([1]), D._dsAgeLabel([2, 3, 3, 3, 3, 9]), D._dsAgeLabel([])],
    [4, 5, 4, null, '4–5 років', '1 рік', '3 роки', '']);
  const HR = [
    {loc:'Тест', last:'Перша', first:'Ая', pos:'вихователь', stat:'працює', grp:'Find-iki', typ:'Садочок'},
    {loc:'Тест', last:'Друга', first:'Бая', pos:'помічник вихователя', stat:'працює', grp:'Findi-Ki', typ:'Садочок'},
    {loc:'Тест', last:'Третя', first:'Вая', pos:'вихователь', stat:'працює', grp:'Findi-Ki', fired:'01.11.2026', typ:'Садочок'},
    {loc:'Тест', last:'Четверта', first:'Гая', pos:'вихователь 1\\2', stat:'', grp:'Baby-ki', typ:'Садочок'},
    {loc:'Інша', last:'Пʼята', first:'Дая', pos:'вихователь', stat:'працює', grp:'Findi-Ki', typ:'Садочок'}];
  check('Розклад дня v7.693: вихователь з HR', 'назва групи як у картці (Find-iki = Findi-Ki); звільнені, інша локація — ні; помічник рахується як вихователь (посада містить «вихов»)',
    [D._dsEducators(HR, 'Тест', 'Findi-Ki', ['Findi-Ki', 'Baby-ki']), D._dsEducators(HR, 'Тест', 'Baby-ki', ['Findi-Ki', 'Baby-ki'])],
    [['Перша Ая', 'Друга Бая'], ['Четверта Гая']]);
  const A = (role, loc, extra) => Object.assign({id:9, role:role, loc:loc, name:'X'}, extra || {});
  const f = (a, l, g, own) => { const r = D._dsAccess(a, l, g, own); return (r.read ? 'R' : '-') + (r.edit ? 'E' : '-'); };
  check('Розклад дня v7.693: права на сервері', 'CFO усе (власник — лише перегляд); директор — свої локації; вихователь — будь-яка група своєї локації (v7.782: без кодів); медсестра — перегляд своєї; CEO — перегляд; інші — ні',
    [f(A('CFO', ''), 'Тест', 'G1'), f(A('cfo', '', {founder:true}), 'Тест', 'G1'),
     f(A('director', 'Тест, Школа Тест'), 'Школа Тест', 'G1'), f(A('director', 'Тест'), 'Інша', 'G1'),
     f(A('vyhovatel', 'Тест'), 'Тест', 'G1', ['G1']), f(A('vyhovatel', 'Тест'), 'Тест', 'G2', ['G1']), f(A('vyhovatel', 'Тест'), 'Інша', 'G1', ['G1']),
     f(A('nurse', 'Тест'), 'Тест', 'G1'), f(A('CEO', ''), 'Тест', 'G1'), f(A('accountant', ''), 'Тест', 'G1'), f(null, 'Тест', 'G1')],
    ['RE', 'R-', 'RE', '--', 'RE', 'RE', '--', 'R-', 'R-', '--', '--']);
}

// ── v7.691: платіж січня «за грудень» → Payment 2026 (сухий прогін) ──
if (src.indexOf('\nfunction _rcTargetYear(') >= 0){
  const TY = new Function('_kyivYear', [fn('_recParseDate'), fn('_opYear'), fn('_rcTargetYear')].join('\n') + '\nreturn _rcTargetYear;')(() => 2027);
  check('2027 v7.691: місяць обрано вручну', '05.01.2027: за грудень / листопад → 2026; за січень, березень, липень, без місяця → 2027; явний рік головніший; 31.12 за грудень → 2026; 20.12.2026 за січень — як було (2026)',
    [TY('', '05.01.2027', 12, 2027), TY('', '05.01.2027', 11, 2027), TY('', '05.01.2027', 1, 2027), TY('', '05.01.2027', 3, 2027), TY('', '05.01.2027', 7, 2027), TY('', '05.01.2027', 0, 2027),
     TY(2027, '05.01.2027', 12, 2027), TY('', '31.12.2026', 12, 2027), TY('', '20.12.2026', 1, 2026), TY('', '15.02.2027', 12, 2027)],
    [2026, 2026, 2027, 2027, 2027, 2027, 2027, 2026, 2026, 2026]);
  const calls = [];
  const RB = new Function('_reconcileApplyCore', '_kyivYear', 'trim', [fn('_recParseDate'), fn('_opYear'), fn('_rcTargetYear'), fn('_reconcileApplyByYear')].join('\n') + '\nreturn _reconcileApplyByYear;')(
    (b) => { calls.push(b.year + ':' + b.items.map((x) => x.ref + '/' + (x.month || b.month || '')).join(',')); return {ok: true, loc: 'Тест', written: b.items.length, skipped: 0, errors: 0, details: b.items.map((x) => ({ref: x.ref, status: 'written'}))}; },
    () => 2027, (x) => String(x == null ? '' : x).trim());
  RB({iban: 'UA1', items: [{ref: 'A', date: '05.01.2027', month: 12}, {ref: 'B', date: '05.01.2027', month: 1}, {ref: 'C', date: '05.01.2027'}]});
  RB({iban: 'UA1', month: 12, items: [{ref: 'D', date: '06.01.2027'}]});
  check('2027 v7.691: сухий прогін звірки 05.01.2027', '«за грудень» (рядок або весь виклик) → Payment 2026 грудень; січень і без місяця → Payment 2027',
    calls, ['2026:A/12', '2027:B/1,C/', '2026:D/12']);
}

// ── v7.689: квота + сума заявки ──
if (src.indexOf('\nfunction _invAmountSane(') >= 0){
  const H = new Function('var INV_AMOUNT_MAX = 1000000, INV_BUDGET_GAP_MS = 3600000, DSNAP_DAY_MIN_AGE_S = 18000, DSNAP_DAY_MAX_AGE_S = 19800;\n' +
    ['_invAmountSane','_invBudgetDue','_dsDayStale'].map(fn).join('\n') + '\nreturn {_invAmountSane,_invBudgetDue,_dsDayStale};')();
  check('Рахунки v7.689: сума схожа на гроші', '8,07e+26, понад 1 млн, NaN, 3 знаки — ні; 1 000 000 і 15,10 — так; порожня — не перевіряється',
    [8.070201000000518e+26, 1000000.01, 'abc', 12.345, 0, -5, 1000000, 15.1, 2617.2, ''].map(H._invAmountSane),
    [false, false, false, false, false, false, true, true, true, true]);
  check('Квота v7.689: бюджети не частіше 1/год', 'через 30 хв — ні, через 61 хв — так, вперше — так',
    [H._invBudgetDue(1000, 1000 + 30 * 60000), H._invBudgetDue(1000, 1000 + 61 * 60000), H._invBudgetDue(null, 5)], [false, true, true]);
  check('Квота v7.689: знімок дашборда вдень', 'без змін — не перебудовується навіть старий; зі змінами — лише після 5 год; v7.697 без знімка — ні',
    [H._dsDayStale({sig:'a', at:0}, 'a', 6 * 3600000), H._dsDayStale({sig:'a', at:0}, 'b', 4 * 3600000), H._dsDayStale({sig:'a', at:0}, 'b', 5.1 * 3600000), H._dsDayStale(null, 'a', 1)],
    [false, false, true, false]);
}

// ── v7.686: рядок Salary = одна людина ──
if (src.indexOf('\nfunction _salAuditRows(') >= 0){
  const H = new Function(['_lat2cyr','_colLetter'].map(fn).join('\n') + '\n' + ['_salFiredMark','_salFiredBlocks','_salDmy','_salNmTok','_salRowCards','_salCovers','_salBestCard','_salStartMonth','_salLogYear','_salAuditRows','_salNewRowCells','_salNotWorked'].map(fn).join('\n') +
    '\nreturn {_salFiredBlocks,_salAuditRows,_salStartMonth,_salNewRowCells,_salLogYear,_salNotWorked};')();
  const ms = (f) => Array.from({length:12}, (_, i) => ({month:i + 1, fact:f[i] || 0, budget:0}));
  const cards = [{last:'Тестова', first:'Анна', stat:'звільнена', wday:'01.01.2026', fired:'23.10.2026'},
                 {last:'Нова', first:'Ольга', stat:'працює', wday:'03.11.2026'}];
  const rows = [{row:19, name:'Помічник Нова Ольга', _section:'main', _category:'assistant', months:ms([100,100,100,100,100,100,100,100,100,100])},
                {row:20, name:'Помічник Тестова Анна (звільнено 23.10.2026)', _section:'main', _category:'assistant', months:ms([100,100,100,100,100,100,100,100,90,100,50])}];
  const log = [{when:'23.09.2026', emp:'Стара Ірина', label:'Помічник Стара Ірина', month:9, now:100, sum:'40'}, {when:'23.09.2026', emp:'Тестова Анна', label:'Помічник Тестова Анна', month:9, now:90, sum:'40'}];
  const a = H._salAuditRows(rows, cards, log, 2026);
  check('Salary v7.686: перевірка власника рядка', 'рядок нової з виплатами до її початку + виплати звірки під старою назвою → у перевірку; звільнена з розрахунком у листопаді — ні',
    {r19: (a.byRow[19] || []).map(x => x.kind).sort(), fx: (a.byRow[19] || []).filter(x => x.kind === 'foreign-pay').map(x => [x.month, x.amount])[0], r20: !!a.byRow[20], start: H._salStartMonth(a.cardOf[19], 2026)},
    {r19: ['foreign-pay', 'not-working'], fx: [9, 40], r20: false, start: 11});
  // v7.796: двоє отримали однакову суму; рядок одного з них — поза секцією main
  const dz = [{last:'Перший', first:'Петро', stat:'працює'}, {last:'Друга', first:'Олена', stat:'працює'}], d12 = ms([0,0,0,0,0,0,0,0,0,0,0,1500]);
  const k17 = {row:17, name:'Тімлід  Друга Олена', _section:'main', _category:'teacher', months:d12}, k48 = {row:48, name:'ИНФОРМАТИКА Перший Петро', _section:'subjects', _category:'subject', months:d12};
  const lk = {when:'20.12.2026', emp:'Перший Петро', label:'ИНФОРМАТИКА Перший Петро', month:12, now:1500, sum:'500'}, la = {when:'20.12.2026', emp:'Друга Олена', label:'Тімлід  Друга Олена', month:12, now:1500, sum:'500'};
  check('Salary v7.796: виплата не в чужому рядку', 'рядок є в іншій секції — гаразд; сума пояснена власним записом — гаразд; справжній чужий запис — ловиться',
    [H._salAuditRows([k17, k48], dz, [lk], 2026).issues.length, H._salAuditRows([k17], dz, [lk, la], 2026).issues.length, H._salAuditRows([k17], dz, [lk], 2026).issues.map((x) => x.kind),
      H._salAuditRows([k17, Object.assign({}, k17, {row:18, name:'Тімлід Інша Ірина'})], dz, [lk, la], 2026).issues.length], [0, 0, ['foreign-pay'], 0]);
  const mm = (b, f) => b.map((x, i) => ({month:i + 1, budget:x, fact:f[i]}));
  check('Salary v7.687: стать у примітці', 'жіночі імена на -а/-я, чоловічі винятки (Микола, Ілля)',
    ['Олена', 'Наталія', 'Сергій', 'Микола', 'Ілля', 'Борис'].map(H._salNotWorked),
    ['не працювала', 'не працювала', 'не працював', 'не працював', 'не працював', 'не працював']);
  check('Salary v7.686: звільнення', 'після місяця розрахунку (звільнення + 1) нові суми не пишуться; грудень у січні — попередній рік',
    {nov: H._salFiredBlocks('Помічник Т (звільнено 23.10.2026)', 2026, 11), dec: H._salFiredBlocks('Помічник Т (звільнено 23.10.2026)', 2026, 12),
     plain: H._salFiredBlocks('Помічник Т', 2026, 12), ly: H._salLogYear('04.01.2027', 12)},
    {nov: false, dec: true, plain: false, ly: 2026});
  check('Salary v7.686: новий рядок — ланцюжок з нуля', 'бюджет місяця після початку = ставка; далі бюджет = попередній, різниця = бюджет + попередня − факт',
    H._salNewRowCells(20, 12, 16000), [{col:36, v:16000}, {col:37, f:'=AJ20-AI20'}]);
  check('Salary v7.686: новий рядок — наступні місяці', 'листопад → грудень посилається на листопад',
    H._salNewRowCells(7, 11, 1000).slice(2), [{col:36, f:'=AG7'}, {col:37, f:'=AJ7+AH7-AI7'}]);
}

// ── v7.685: рядки «(школа)» для під-локації; перерахунок закритого місяця — лише клітинки експорту ──
if (src.indexOf('\nfunction _salarySubRowMap(') >= 0){
  const M = new Function(fn('_salarySubRowMap') + '\nreturn _salarySubRowMap;')();
  const map = {'айкідо': 55, 'робототехніка': 56, 'айкідо(школа)': 63, 'робототехніка(школа)': 64, 'лего': 51};
  check('Salary v7.685: школа у файлі садка', 'Школа Кар\'єрна бачить лише «… (школа)» (ключ без суфікса); садок рядків школи не бачить',
    {school: M(map, true), host: M(map, false)}, {school: {'айкідо': 63, 'робототехніка': 64}, host: {'айкідо': 55, 'робототехніка': 56, 'лего': 51}});
  check('Salary v7.685: перерахунок закритого місяця', 'обхід закриття лише в режимі перерахунку; лише клітинка = журнал; формули й ручні — у списку; рядків не створює; роут CFO',
    {guard: /if \(!dryRun && !recalc\)\{ var _cg = _closedGuardExport/.test(src), onlyExp: /if \(recalc && currentValue !== lastWritten\)/.test(src),
     formula: /status:'manual-formula'/.test(src), noRows: /rowFound <= 0 && recalc/.test(src), route: /'salaryRecalcClosed'\)\s+result = salaryRecalcClosed/.test(src),
     cfo: /function salaryRecalcClosed\(body\)\{\s*body = body \|\| \{\};\s*if \(!_bankCfo/.test(src)},
    {guard: true, onlyExp: true, formula: true, noRows: true, route: true, cfo: true});
}

// ── v7.682: фін. дашборд — грудень ≠ річний підсумок; один файл — один раз; аномалії ──
if (src.indexOf('\nfunction _finAnomalies(') >= 0){
  const FD = new Function(['FIN_MON_EN', 'FIN_MON_UA', 'FIN_MON_RU'].map(varLine).join('\n') + '\n' + varBlock('FIN_PL_RE') + '\nvar FIN_LOC_EXCLUDE = /управл/i;\n' +
    ['_finMonthOf', '_finMonthCols', '_finNum', '_finFindRow', '_finParsePL', '_finDedupFiles', '_finMedian', '_finAnomalies'].map(fn).join('\n') + '\nreturn {pl:_finParsePL, dd:_finDedupFiles, an:_finAnomalies};')();
  // форма PL 2021 (Тичини): Декабрь 21 | Q4 | Итого 12 месяцев (над ним «Факт+Бюджет»)
  const ru = ['Январь 21','Февраль 21','Март 21','Q1','Апрель 21','Май 21','Июнь 21','Q2','Июль 21','Август 21','Сентябрь 21','Q3','Октябрь 21','Ноябрь 21','Декабрь 21','Q4','Итого 12 месяцев'];
  const fk = ['Факт','Факт','Факт','Итого','Факт','План','План','Итого','План','План','План','Итого','План','План','План','Итого','Факт+Бюджет'];
  const rr = (lab, f) => ['', lab].concat(ru.map((m, i) => /^Q|Итого/.test(m) ? 5000000 : f(i)));
  const P21 = FD.pl([[], rr('Students', () => 40), [], ['', ''].concat(fk), ['', 'PL, UAH'].concat(ru), rr('TOTAL GROSS REVENUES', (i) => 400000 + i), rr('TOTAL EXPENCES', () => 300000), rr('EBITDA', () => 100000)]);
  // форма PL 2024 (Бровари): Dec 24 | (порожньо, «Итого») | Year 24 (над ним «Факт+Бюджет»)
  const en = ['Jan 24','Feb 24','Mar 24','','Apr 24','May 24','Jun 24','','Jul 24','Aug 24','Sep 24','','Oct 24','Nov 24','Dec 24','','Year 24'];
  const fe = ['План','План','План','Итого','План','План','План','Итого','План','План','План','Итого','План','План','План','Итого','Факт+Бюджет'];
  const re = (lab, f) => ['', lab].concat(en.map((m, i) => (!m || /^Year/.test(m)) ? 10000000 : f(i)));
  const P24 = FD.pl([[], re('Students', () => 60), [], ['', ''].concat(fe), ['', 'PL, UAH'].concat(en), re('TOTAL GROSS REVENUES', () => 866000), re('TOTAL EXPENCES', () => 680000), re('EBITDA', () => 1)]);
  const dups = [], files = FD.dd({"Кар'єрна": 'K', "Школа Кар'єрна": 'K', 'Позняки': 'P'}, dups);
  const mk = (v) => Array.from({length: 12}, (_, i) => [i === 11 ? v : 1000000, 800000, 1, 1, 1, 40]);
  const an = FD.an({'Тичини': {pl: mk(4608523)}, 'Позняки': {pl: mk(1000000), file: 'A'}, 'Оранж': {pl: mk(1000000), file: 'B'}});
  check('фін. дашборд v7.682: грудень, дублі файлів, аномалії', 'грудень = колонка грудня (не «Итого 12 месяцев»/«Year»); файл однієї локації — один раз; > 3× медіани і ідентичні цифри → у список',
    [P21.months[11].rev, P21.months[10].rev, P24.months[11].rev, Object.keys(files).sort(), dups, an.length, /грудень = 4608523/.test(an[0].err), /ідентичні/.test(an[1].err) && an[1].loc],
    [400014, 400013, 866000, ["Кар'єрна", 'Позняки'], [{loc: "Школа Кар'єрна", id: 'K', same: "Кар'єрна"}], 2, true, 'Оранж']);
  check('фін. дашборд v7.682: перебудова старого знімка', 'рік версії < 2 перебудовується; піггі дозбирує, поки всі роки не нової версії; разом із тіком < 6 хв',
    {ver: /var FIN_SNAP_VER = 2;/.test(src), stale: /\(Number\(snap\.years\[y\]\.ver\) \|\| 1\) < FIN_SNAP_VER/.test(src), budget: /_finSnapBuild\(null, 300000 - tickMs\)/.test(src)},
    {ver: true, stale: true, budget: true});
}

// ── v7.655: автовнесення — вимкнено за замовчуванням; рахунок береться лише на початку виконання ──
if (src.indexOf('\nfunction _rcAutoCanStart(') >= 0){
  const A = new Function(varLine('RC_AUTO_START_MAX_MS') + '\n' + fn('_rcAutoCanStart') + '\nreturn _rcAutoCanStart;')();
  const on = (v) => new Function('PropertiesService', fn('_rcAutoOn') + '\nreturn _rcAutoOn();')({getScriptProperties: () => ({getProperty: () => v})});
  check('автовнесення v7.655', 'без властивості / off — вимкнено, лише on — увімкнено; новий рахунок — лише в перші 2 хв виконання',
    {none: on(null), off: on('off'), on: on('on'), early: A(0, 60000), late: A(0, 130000)}, {none: false, off: false, on: true, early: true, late: false});
}

// ── v7.656: «Залишилось рознести» — внесене/мережа/пропущене розходяться правильно ──
if (src.indexOf('\nfunction _rcPendSplit(') >= 0){
  const F = new Function(varLine('RC_NET_RE') + '\n' + ['_rcPendIso','_rcPendKey','_rcIsNetPay','_rcPendIsApplied','_rcPendSplit'].map(fn).join('\n') + '\nreturn {S:_rcPendSplit, K:_rcPendKey};')();
  const IB = 'UA00TEST1';
  const mk = (ref, date, amount, cp, edr, extra) => Object.assign({iban:IB, loc:'Тест', p:{ref, date, amount, counterparty:cp, edrpou:edr, purpose:'x'}}, extra || {});
  const items = {
    'R|A': mk('A', '05.12.2026', 1000, 'Транзит', '14360570'),          // уже внесено цілим
    'R|B': mk('B', '04.12.2026', 2000, 'Транзит', '14360570'),          // уже внесено розбиттям
    'R|C': mk('C', '06.12.2026', 3000, 'Батьки Тестові', '1111111111'), // чекає
    'R|D': mk('D', '02.12.2026', 4000, 'СОЛОМЕНКА ТОВ', '37210243'),    // мережа за назвою
    'R|E': mk('E', '03.12.2026', 5000, 'ФОП Хтось', '2222222222'),      // мережа за ЄДРПОУ з реквізитів
    'R|F': mk('F', '01.12.2026', 6000, 'Транзит', '14360570'),          // пропущено
    'R|G': mk('G', '01.12.2026', 7000, 'Транзит', '14360570'),          // чекає (раніше за датою)
  };
  const keyN = F.K(IB, {date:'02.12.2026', amount:500, counterparty:'Без реф'});
  items[keyN] = mk('', '02.12.2026', 500, 'Без реф', '');               // без референсу, внесено (IBAN+дата+сума)
  const r = F.S(items, {'R|F':{reason:'повернення'}}, {'REF|A':1}, {'REF|B':1}, {[IB + '|02.12.2026|500']:1}, {'2222222222':1});
  check('«Залишилось рознести» v7.656', 'внесене (цілим, розбиттям, без референсу) — не показується; мережа окремо; пропущені окремо; сорт за датою',
    {p:r.pending.map(x => x.ref), n:r.network.map(x => x.ref), s:r.skipped.map(x => x.ref + ':' + x.skip.reason)},
    {p:['G','C'], n:['D','E'], s:['F:повернення']});
}

// ── v7.658: автовнесення — вступний лише вручну, кілька платежів однієї дитини — сума проти залишку ──
if (src.indexOf('RC_AUTO_MANUAL_RE') >= 0){
  const F = new Function(varLine('RC_AUTO_BY') + '\n' + varLine('RC_AUTO_KEY') + '\n' + varLine('RC_AUTO_MANUAL_RE') + '\n' + fn('_rcAutoPick') + '\nreturn _rcAutoPick;')();
  const row = (i, amt, ref) => ({i, status:'auto', amount:amt, ref, candidates:[{row:148, childName:'Тест Лев'}], autoBudget:23850, existing:0, factCol:'BE', month:12, matchVia:'payer'});
  const r1 = F([row(0, 23850, 'A'), row(1, 5000, 'B')], false, [{purpose:'Оплата за навчання грудень'}, {purpose:'оплата другої частини вступного внеску 5 000 грн'}]);
  const r2 = F([row(0, 15000, 'A'), row(1, 15000, 'B')], false, [{purpose:'навчання'}, {purpose:'навчання'}]);
  check('автовнесення v7.658', 'вступний — у «чекають», навчання вноситься; два платежі на ту саму клітинку понад залишок — другий чекає',
    {r1:r1.items.map(x => x.ref), w1:r1.wait, r2:r2.items.map(x => x.ref), w2:r2.wait}, {r1:['A'], w1:1, r2:['A'], w2:1});
}

// ── v7.658: фонові пропозиції — у межах денного ліміту; v7.659: ранкового підсумку немає ──
if (src.indexOf('\nfunction _rcPendMayRun(') >= 0){
  const F = new Function(varLine('RC_PEND_DAY_MAX_MS') + '\n' + fn('_rcPendMayRun') + '\nreturn {M:_rcPendMayRun};')();
  check('пропозиції у фоні v7.658', 'рахуються лише коли є нові, на початку виконання, до 8 хв на добу і не під час черги автовнесення',
    {ok:F.M(true,true,0,false), clean:F.M(false,true,0,false), late:F.M(true,false,0,false), cap:F.M(true,true,8*60000,false), busy:F.M(true,true,0,true)},
    {ok:true, clean:false, late:false, cap:false, busy:false});
  const piggy = fn('_rcAutoPiggy');
  check('ранковий підсумок v7.659', 'вимкнено: тік автовнесення нічого не надсилає CFO, функцій підсумку немає',
    {send:/_invSend|RC_AUTO_SENT/.test(piggy), fns:/\nfunction _rcMorning(Text|Due)\(/.test(src)}, {send:false, fns:false});
}

// ── v7.660: швидке внесення з «Залишилось рознести» ──
if (src.indexOf('\nfunction _rcPaPartsErr(') >= 0){
  const F = new Function(varLine('RC_PA_KINDS') + '\n' + varLine('RC_NET_RE') + '\n' + varLine('RC_AUTO_BY') + '\n' + varLine('RC_AUTO_KEY') + '\n' + varLine('RC_AUTO_MANUAL_RE') + '\n' +
    ['_rcPaColMax','_rcPaPartsErr','_rcIsNetPay','_rcAutoPick','_rcPendIso','_rcPendKey','_rcPendIsApplied','_rcPendSplit'].map(fn).join('\n') + '\nreturn {C:_rcPaColMax, E:_rcPaPartsErr, A:_rcAutoPick, S:_rcPendSplit};')();
  // грудень 5-колонкового Payment починається з BE (56) → кінець BI (60) ≤ BJ (61); Школа 228 (7 колонок, грудень з CA=78) → CG (84)
  check('швидке внесення v7.660: межа колонок', 'звичайна локація — до BJ, не далі; 7-колонкова школа — кінець грудневого блоку',
    {c5:F.C(56, 5), c5far:F.C(70, 5), c7:F.C(78, 7)}, {c5:60, c5far:61, c7:84});
  check('швидке внесення v7.660: частини', 'без дитини / без статті / сума ≠ платежу — помилка; розбиття з точною сумою — ок',
    {none:F.E([], 100), noRow:F.E([{row:-1, type:'navch', amount:100}], 100), noType:F.E([{row:5, type:'x', amount:100}], 100),
     bad:F.E([{row:5, type:'navch', amount:60}, {row:6, type:'extras', amount:30}], 100), ok:F.E([{row:5, type:'navch', amount:60.5}, {row:6, type:'extras', amount:39.5}], 100)},
    {none:'оберіть дитину', noRow:'частина 1: оберіть дитину', noType:'частина 1: оберіть статтю', bad:'сума частин 90 ≠ платежу 100', ok:''});
  const row = {i:0, status:'auto', amount:5000, ref:'N1', candidates:[{row:9, childName:'Тест'}], autoBudget:9000, existing:0, factCol:'BE', month:12, matchVia:'text'};
  const pn = F.A([row], false, [{purpose:'фін. допомога', counterparty:'СОЛОМЕНКА ТОВ', edrpou:'37210243'}], {});
  const pp = F.A([row], false, [{purpose:'навчання Тест', counterparty:'Тест Мама', edrpou:'1234567890'}], {});
  check('автовнесення v7.660: переказ мережі', 'переказ від юрособи мережі — не вноситься; від батьків — вноситься', {net:pn.items.length, parent:pp.items.length}, {net:0, parent:1});
  const sp = F.S({'R|X':{iban:'UA0011112222', loc:'Тест', p:{ref:'X', date:'05.12.2026', amount:100, counterparty:'Мама', purpose:'н'}}}, {}, {}, {}, {}, {}, {'UA0011112222':{loc:'Тест', org:'ФОП Тестова', types:{extras:1}}});
  check('«Залишилось рознести» v7.660: підпис рахунку', 'юрособа/ФОП · …4 цифри IBAN; стаття за замовчуванням — за типом рахунку', {acc:sp.pending[0].acc, kind:sp.pending[0].kind}, {acc:'ФОП Тестова · …2222', kind:'extras'});
}

// ── v7.660: rcPendApply на макеті — запис, дубль, мережа, вступний, залишок, «Внести всі», сухий режим ──
if (src.indexOf('\nfunction rcPendApply(') >= 0){
  const pay = Array.from({length: 15}, () => Array(12).fill(''));
  pay[10][0] = 'Коваль Марта'; pay[10][5] = 1000; pay[10][9] = 20000;   // навч: факт 1 000, бюджет 20 000
  pay[11][0] = 'Коваль Ігор'; pay[11][8] = 3000;                       // доп: бюджет 3 000
  const log = [['Коли','Ким','Локація','IBAN','Дата платежу','Референс','Платник','Дитина','Рядок','Місяць','Колонка','Сума','Було','Стало','Ключ дедупу','']];
  const cell = (r, c) => ({getValue: () => pay[r - 1][c - 1], setValue: (v) => { pay[r - 1][c - 1] = v; }});
  const paySh = {getDataRange: () => ({getValues: () => pay.map((r) => r.slice())}), getRange: (r, c) => cell(r, c)};
  const logSh = {getDataRange: () => ({getValues: () => log.map((r) => r.slice())}), getLastRow: () => log.length,
    getRange: (r, c) => ({setValue: (v) => { log[r - 1][c - 1] = v; }, setValues: (vals) => { vals.forEach((x) => log.push(x.slice())); }})};
  const IB = 'UA11', IBX = 'UA22', it = (ref, amount, cp, purpose, prop, iban) => ({iban: iban || IB, loc: 'Тест', p: {ref, date: '05.12.2026', amount, counterparty: cp, purpose, edrpou: ''}, prop: prop || null});
  const store = {items: {
    'R|A': it('A', 19000, 'Коваль Олена', 'навчання Марта'),
    'R|B': it('B', 5000, 'Коваль Олена', 'навчання Марта'),
    'R|N': it('N', 90000, 'СОЛОМЕНКА ТОВ', 'фін. допомога'),
    'R|D': it('D', 1500, 'Коваль Олена', 'Марта й Ігор'),
    'R|G': it('G', 3000, 'Коваль Олена', 'гуртки Ігор', {v: 2, status: 'auto', month: 12, matchVia: 'text', cands: [{row: 11, childName: 'Коваль Ігор'}]}, IBX),
    'R|V': it('V', 2000, 'Коваль Олена', 'вступний внесок Ігор', {v: 2, status: 'auto', month: 12, matchVia: 'text', cands: [{row: 11, childName: 'Коваль Ігор'}]}, IBX),
    'R|M': it('M', 2000, 'Коваль Олена', 'гуртки', {v: 2, status: 'multi', month: 12, cands: [{row: 10, childName: 'А'}, {row: 11, childName: 'Б'}]}, IBX)}, skipped: {}};
  const accs = {[IB]: {loc: 'Тест', org: 'ФОП Тест', type: 'studies', types: {studies: 1}}, [IBX]: {loc: 'Тест', org: 'ФОП Доп', type: 'extras', types: {extras: 1}}};
  const env3 = {LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})}, CacheService: {getScriptCache: () => ({remove(){}})}, _bankCfo: () => true,
    _entryAuthor: (b) => b, _closedMonthsSet: () => ({}), _getLocationPaymentRegistry: () => ({sheetId: 'X', sheetName: 'Payment', colsPerMonth: 5}),
    _paymentLayout: (n) => (Number(n) === 7 ? {cpm: 7, factNavch: 0, factVstup: 1, factDop: 2, factHarch: 3, budDop: 4, budHarch: 5, budNavch: 6} : {cpm: 5, factNavch: 0, factVstup: 1, factDop: 2, budDop: 3, budNavch: 4}),
    SpreadsheetApp: {openById: () => ({getSheetByName: () => paySh, getSheets: () => [paySh]})}, _getReconcileLogSheet: () => logSh,
    _recParseDate: () => new Date(2026, 11, 5), _detectMonthColByHeader: (d, m) => (m === 11 ? 5 : -1), _payRedirect: (d, r) => r,
    _fxAddCell: () => false, toNum: (v) => Number(v) || 0, _colLetter: (c) => 'C' + c, _prepayGuessAfterApply: () => 0,
    _rcPendRead: () => store, _rcReqValues: () => [], _rcLocAccounts: () => accs, _rcNetEdr: () => ({}), Utilities: {formatDate: () => ''}, _kyivYear: () => 2026};
  const PA = new Function(...Object.keys(env3), ['RC_SPLIT_COL', 'RC_AUTO_BY', 'RC_AUTO_KEY', 'RC_AUTO_MANUAL_RE', 'RC_NET_RE', 'RC_PA_KINDS', 'RC_PEND_FROM_DEF'].concat(src.indexOf('\nfunction _payRegFor(') >= 0 ? ['PAY_BASE_YEAR'] : []).map(varLine).join('\n') + '\n' +
    ['trim', '_invMoneyUa', '_bankMoney', '_rcSplitBase', '_rcSplitText', '_factColForType', '_reconcileApplyCore', '_rcPendLogSets', '_rcPendIsApplied', '_rcIsNetPay', '_rcPaColMax', '_rcPaPartsErr', 'rcPendApply'].concat(src.indexOf('\nfunction _payRegFor(') >= 0 ? ['_opYear', '_rcTargetYear', '_payRegFor'] : []).map(fn).join('\n') +
    '\nreturn rcPendApply;')(...Object.values(env3));
  const one = (key, parts, x) => PA(Object.assign({actorId: 1, by: 'cfo', key, parts}, x || {})).results[0];
  const dry = one('R|D', [{row: 10, childName: 'Коваль Марта', amount: 1000, type: 'navch'}, {row: 11, childName: 'Коваль Ігор', amount: 500, type: 'extras'}], {dryRun: true});
  const a1 = one('R|A', [{row: 10, childName: 'Коваль Марта', amount: 19000, type: 'navch'}]);
  const a2 = one('R|A', [{row: 10, childName: 'Коваль Марта', amount: 19000, type: 'navch'}]);
  const b1 = one('R|B', [{row: 10, childName: 'Коваль Марта', amount: 5000, type: 'navch'}]);
  const b2 = one('R|B', [{row: 10, childName: 'Коваль Марта', amount: 5000, type: 'navch'}], {force: true});
  const n1 = one('R|N', [{row: 10, childName: 'Коваль Марта', amount: 90000, type: 'navch'}]);
  const h1 = one('R|D', [{row: 10, childName: 'Коваль Марта', amount: 1500, type: 'harch'}]);
  const all = PA({actorId: 1, by: 'cfo', keys: ['R|G', 'R|V', 'R|M'], auto: true});
  const st = all.results.map((r) => r.key + ':' + r.status);
  check('швидке внесення v7.660: rcPendApply', 'сухий — план без запису; запис у факт; повтор — дубль; понад залишок — підтвердження (force); мережа — ні; харч без колонки — ні; «Внести всі» — лише однозначні, вступний і «одна з» — вручну',
    {dry: [dry.status, dry.plan.map((q) => q.cell + ':' + q.amount).join(',')], a: [a1.status, a2.status], b: [b1.status, b2.status], n: n1.status, h: h1.status,
     all: st, marta: pay[10][5], igorDop: pay[11][7], logRefs: log.slice(1).map((r) => r[5])},
    {dry: ['dry', 'C5' + '11:1000,C7' + '12:500'], a: ['written', 'dup'], b: ['over', 'written'], n: 'error', h: 'error',
     all: ['R|G:written', 'R|V:wait', 'R|M:wait'], marta: 1000 + 19000 + 5000, igorDop: 3000, logRefs: ['A', 'B', 'G']});
}

// ── v7.661: перемикач автовнесення — лише CFO з id 1, пише RC_AUTO_APPLY = on / off ──
if (src.indexOf('\nfunction rcAutoSet(') >= 0){
  const props = {}, actors = {1: {role: 'cfo'}, 7: {role: 'cfo'}, 3: {role: 'director'}};
  const env = {PropertiesService: {getScriptProperties: () => ({getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; }})}, Logger: {log(){}},
    _CURRENT_AUTH: null, _getActor: (id) => actors[id] || null, _roleKey: (r) => r};
  const F = new Function(...Object.keys(env), varLine('RC_AUTO_HIST_KEY') + '\nvar RC_AUTO_KEY = "RC_AUTO_STATE";\n' + ['_bankCfo', '_rcAutoAdmin', '_rcAutoJson', '_rcAutoHistPush', '_rcAutoRunSummary', 'getRcAutoStatus', 'rcAutoSet'].map(fn).join('\n') + '\nreturn {G:getRcAutoStatus, S:rcAutoSet};')(...Object.values(env));
  const g0 = F.G({actorId: 1}), d3 = F.S({actorId: 3, on: true}), d7 = F.S({actorId: 7, on: true}), bad = F.S({actorId: 1, on: 'on'});
  const s1 = F.S({actorId: 1, on: true}), g1 = F.G({actorId: 1}), s2 = F.S({actorId: 1, on: false});
  check('перемикач автовнесення v7.661', 'стан до — вимкнено; директор і інший CFO — відмова; не булеве — відмова; CFO id 1: on → увімкнено, off → вимкнено',
    {g0: g0.on, d3: d3.code, d7: d7.code, bad: bad.ok, s1: [s1.on, g1.on, g1.value], s2: [s2.on, props.RC_AUTO_APPLY]},
    {g0: false, d3: 'PERM_DENIED', d7: 'PERM_DENIED', bad: false, s1: [true, true, 'on'], s2: [false, 'off']});
}
if (src.indexOf('function _rcAutoRunSummary(') >= 0){
  const props = {RC_AUTO_STATE: JSON.stringify({day:'2026-12-11', at:0, queue:['a','b','c'], pos:3, applied:[{amount:5970},{amount:5620.5}], wait:4, none:2, failed:['8762: x'], errors:[], dropped:1})};
  const actors = {1: {role: 'cfo'}};
  const env = {PropertiesService: {getScriptProperties: () => ({getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; }})}, Logger: {log(){}},
    _CURRENT_AUTH: null, _getActor: (id) => actors[id] || null, _roleKey: (r) => r};
  const F = new Function(...Object.keys(env), varLine('RC_AUTO_HIST_KEY') + '\nvar RC_AUTO_KEY = "RC_AUTO_STATE";\n' + ['_bankCfo', '_rcAutoAdmin', '_rcAutoJson', '_rcAutoHistPush', '_rcAutoRunSummary', 'getRcAutoStatus', 'rcAutoSet'].map(fn).join('\n') + '\nreturn {G:getRcAutoStatus, S:rcAutoSet, H:_rcAutoHistPush};')(...Object.values(env));
  F.S({actorId: 1, on: false}); F.S({actorId: 1, on: true}); const g = F.G({actorId: 1});
  check('журнал автовнесення v7.714', 'перемикання записуються (нові зверху, хто/з/на); поточний прогін — рахунки, внесено, сума; журнал ≤ max',
    {h: g.hist.map(x => [x.by, x.from, x.to]), c: [g.current.accounts, g.current.done, g.current.applied, g.current.sum, g.current.failed.length], cap: F.H([1,2,3], 0, 3)},
    {h: [['1', 'off', 'on'], ['1', '(не задано)', 'off']], c: [3, 3, 2, 11590.5, 1], cap: [0, 1, 2]});
}

// ── v7.662: список і автовнесення — лише з 07.12 ──
if (src.indexOf('RC_PEND_FLOOR') >= 0){
  const F = new Function(varLine('RC_NET_RE') + '\n' + ['_rcPendIso','_rcPendKey','_rcIsNetPay','_rcPendIsApplied','_rcPendSplit'].map(fn).join('\n') + '\nreturn _rcPendSplit;')();
  const it = (ref, date) => ({iban:'UA1', loc:'Т', p:{ref, date, amount:100, counterparty:'Мама', purpose:'н'}});
  const r = F({'R|a':it('a', '06.12.2026'), 'R|b':it('b', '07.12.2026'), 'R|c':it('c', '08.12.2026')}, {}, {}, {}, {}, {}, {}, '2026-12-07');
  check('«Залишилось рознести» v7.662', '06.12 (внесено вручну Інною) — не показується; 07.12 і новіші — так', r.pending.map(x => x.ref), ['b','c']);
}

// ── v7.663: «Боржники» щодня з 6-го о 08:00, після автовнесення ──
if (src.indexOf('function _bankDebtDue(') >= 0){
  const F = new Function(varLine('BANK_DEBT_HOUR') + '\n' + fn('_bankDebtDue') + '\nreturn _bankDebtDue;')();
  check('«Боржники» щодня v7.664', '13:00–19:59 з 6-го; не 1–5 числа, не зранку, не поки йде автовнесення',
    [F(13, 6, false), F(19, 31, false), F(12.99, 10, false), F(20, 10, false), F(14, 5, false), F(14, 7, true)], [true, true, false, false, false, false]);
}
if (src.indexOf('function _bankWeekendBlocked(') >= 0){
  const F = new Function(varLine('BANK_WEEKEND_QUIET') + '\n' + fn('_bankWeekendBlocked') + '\n' + varLine('BANK_DEBT_HOUR') + '\n' + fn('_bankDebtDue') + '\nreturn {W:_bankWeekendBlocked, D:_bankDebtDue};')();
  check('групи «Банк» мовчать у вихідні v7.715', 'сб/нд: боржники, Оплатили, OPEX, перевищення, Фонд ЗП — ні; прийняття рахунку, ⚠️ заявка понад бюджет, питання статті, ручні перевірки — так; будні — усе; боржники 13:00 у неділю — ні',
    {we: ['paid','debt','opex','over','salary','invOk','invOver','catQ','debtCheck','hrCheck'].map(x => F.W(x, false)), wd: ['paid','debt','salary','invOk'].map(x => F.W(x, true)), debt: [F.D(13, 13, false, false), F.D(13, 14, false, true)]},
    {we: [true,true,true,true,true,false,false,false,false,false], wd: [false,false,false,false], debt: [false, true]});
}

// ── v7.664: «Фонд ЗП» — виплати минулого місяця з виписок ──
if (src.indexOf('function _bankSalPayCalc(') >= 0){
  const env = {Utilities: {formatDate: () => ''}};
  const K = new Function(['BANK_SALPAY_SHEET','BANK_SAL_PAY_RE','BANK_SAL_EXC_RE','BANK_SAL_MONTH_RE'].map(varLine).join('\n') + '\n' +
    ['_rcPendIso','_normEmpNm','_lat2cyr','_bankSalPayRows','_bankSalMonthOk','_bankSalPayCalc','_bankInt','_bankPadR','_bankPadL','_bankCode','_htmlEsc','_bankSalaryPrevLines'].map(fn).join('\n') +
    '\nreturn {rows:_bankSalPayRows, calc:_bankSalPayCalc, lines:_bankSalaryPrevLines};')();
  const G = [{iban:'UA_LOC', expenses:[
      {date:'03.12.2026', amount:34326.16, purpose:'Заробітна плата за ІІ половину листопада 2026', counterparty:'Цільові зарах.ЗО', edrpou:'41402064', internal:false, bankId:'b1'},
      {date:'03.12.2026', amount:11951.49, purpose:'Сплата ПДФО за ІІ половину листопада 2026. Заробітна плата', counterparty:'ГУ ДКСУ', edrpou:'37993783', bankId:'b2'},
      {date:'04.12.2026', amount:200000, purpose:'НАДАННЯ ПОВОРОТНОЇ ФІНАНСОВОЇ ДОПОМОГИ', counterparty:'Власник Ф.Я.', edrpou:'1111111111', bankId:'b3'},
      {date:'02.12.2026', amount:831, purpose:'Оплата за товар згідно рахунка № 8159', counterparty:'Постачальник К.М. ФОП', edrpou:'2222222222', bankId:'b4'},
      {date:'07.12.2026', amount:750, purpose:'101 ВІЙСЬКОВИЙ ЗБІР З ОРЕНДИ ТЕСТ', counterparty:'ОВВ, ГУ ДКСУ', edrpou:'37993783', bankId:'b4a'},
      {date:'07.12.2026', amount:750, purpose:'101 ПОДАТОК З ДОХОДІВ ІНШИХ НІЖ ЗАРОБІТНА ПЛАТА. ОРЕНДА', counterparty:'ОВВ, ГУ ДКСУ', edrpou:'37993783', bankId:'b4b'},
      {date:'05.12.2026', amount:6000, purpose:'Оплата послуг за листопад', counterparty:'Тестова Олена Іванівна ФОП', edrpou:'3333333333', bankId:'b5'},
      {date:'05.12.2026', amount:2000, purpose:'Заробітна плата за листопад', counterparty:'Невідома Ганна Петрівна', edrpou:'4444444444', bankId:'b6'}]},
    {iban:'UA_SRV', service:true, expenses:[
      {date:'03.12.2026', amount:34326.16, purpose:'#261203PB000059926324#ПОПОВНЕННЯ ЗП/КАРТОК ПРОМIНЬ. Пакет:261203PB000059926324,реф.проєкту:23C,карток:11', counterparty:'Ціл-ві зарах.', edrpou:'', bankId:'b7'},
      {date:'03.12.2026', amount:1457.02, purpose:'#261203PB0000599266#ПОПОВНЕННЯ ЗП/КАРТОК ПРОМIНЬ. Пакет:261203PB0000599266,карток:1', counterparty:'Ціл-ві зарах.', edrpou:'', bankId:'b8'}]},
    {iban:'UA_OFF', office:true, expenses:[{date:'03.12.2026', amount:2035.9, purpose:'Заробітна плата за ІІ половину листопада 2026', counterparty:'x', edrpou:'', bankId:'b9'}]}];
  const rows = K.rows(G);
  const recs = rows.map((r) => ({date:r[0], iban:r[1], kind:r[2], amount:r[3], cp:r[4], edrpou:r[5], purpose:r[6], pkg:r[7]}));
  const C = K.calc(recs.concat([{date:'15.12.2026', iban:'UA_LOC', kind:'payroll', amount:9000, cp:'x', edrpou:'', purpose:'Аванс за грудень 2026', pkg:''},
                                {date:'28.11.2026', iban:'UA_LOC', kind:'payroll', amount:5000, cp:'x', edrpou:'', purpose:'Заробітна плата за листопад', pkg:''}]),
    {from:'2026-12-01', to:'2026-12-31', prevM:11, accLoc:{UA_LOC:'Осокорки'}, pkgLoc:{'261203PB000059926324':'Осокорки'}, empIpn:{}, empName:{'тестова олена':'Осокорки'}});
  const O = C.byLoc['Осокорки'];
  check('«Фонд ЗП» з виписок v7.664', 'пакет з відомістю → локація; другий пакет без пари й відомості → поза локаціями; податки, фіндопомога, постачальник, офісний рахунок — ні; ФОП з HR за ПІБ → напряму; «зарплата» людині не з HR → «не зіставлено»; аванс за грудень і листопадові списання — ні',
    {kinds: rows.map((r) => r[2]).join(','), paid: O.paid, pkgN: O.pkgN, direct: O.direct, un: O.unmatched.map((x) => x.amount), unassigned: C.unassigned.map((x) => x.amount)},
    {kinds: 'payroll,person,person,person,package,package', paid: 42326.16, pkgN: 1, direct: 6000, un: [2000], unassigned: [1457.02]});
  const LN = K.lines('Листопад', 50000, 52000);
  check('«Фонд ЗП» блок минулого місяця v7.665', 'лише нараховано / виплачено / залишок (факт Salary) у <code>, без банку',
    LN, ['', '<b>Листопад</b>', '<code>Нараховано  50 000</code>', '<code>Виплачено   52 000</code>', '<code>Залишок     −2 000</code>']);
}

// ── v7.670: «⏳ очікує оплати» — квитанції, сума з дати, повтор файлу, оплачено за випискою; розсилка 16:00 по локаціях ──
if (src.indexOf('function _bankQueueSkip(') >= 0){
  const Q = new Function(varLine('BANK_Q_PAID_DAYS') + '\n' + fn('_bankQueueSkip') + '\nreturn _bankQueueSkip;')();
  const D = Date.UTC(2026, 11, 4), day = 86400000;
  const inv = (o) => Object.assign({id: '9', amount: 1000, caption: '', fileName: 'Рахунок 1.pdf', fileId: 'f9', edrpou: '12345678', supplier: 'ТОВ Тест', createdMs: D}, o);
  const prior = [{id: '5', amount: 2500, fileName: 'світло.pdf', fileId: 'f5', createdMs: D - day}];
  const mk = () => [{amount: 960, edrpou: '40000001', ms: D - day, date: '03.12.2026'}, {amount: 945, edrpou: '', ms: D - 40 * day, date: '25.10.2026'}];
  const P = mk(), P2 = mk();
  const r = {
    sent: Q(inv({caption: 'Тільки що сплатили', amount: 500.18}), {}),
    paidQ: Q(inv({caption: 'Підскажіть, будь ласка, чи оплачено?', amount: 812}), {}),
    pay: Q(inv({caption: 'Оплатіть, будь ласка'}), {}),
    rest: Q(inv({caption: 'З цього рахунка 5000 вже оплачено, потрібно доплатити решту', amount: 30600}), {}),
    receipt: Q(inv({fileName: '3b537554-7e5d-4a99-8407-88312567bb31.pdf', edrpou: '', supplier: '', amount: 1988}), {}),
    receiptSup: Q(inv({fileName: '3b537554-7e5d-4a99-8407-88312567bb31.pdf', amount: 1988}), {}),
    d212: Q(inv({amount: 2.12}), {}), d812: Q(inv({amount: 8.12}), {}), d151: Q(inv({amount: 15.1}), {}), small: Q(inv({amount: 28.5}), {}), big: Q(inv({amount: 45}), {}),
    dup: Q(inv({id: '6', fileName: 'світло.pdf', fileId: 'x', amount: 2500, createdMs: D}), {prior: prior}),
    first: Q(inv({id: '5', fileName: 'світло.pdf', fileId: 'f5', amount: 2500, createdMs: D - day}), {prior: prior.concat([{id: '6', amount: 2500, fileName: 'світло.pdf', fileId: 'x', createdMs: D}])}),
    paid: Q(inv({amount: 960, edrpou: '40000001'}), {paid: P}),
    paidAgain: Q(inv({id: '10', amount: 960, edrpou: '40000001'}), {paid: P}),
    otherEdr: Q(inv({amount: 960, edrpou: '99999999'}), {paid: P2}),
    old: Q(inv({amount: 945, edrpou: ''}), {paid: P2}),
    real: Q(inv({amount: 49687.5}), {prior: prior, paid: mk()})};
  check('«очікує оплати» v7.670', 'квитанції («сплатили», PDF банку без постачальника), сума з дати, повтор файлу, оплачено за випискою — не в черзі; «оплатіть», «чи оплачено?», доплата решти, справжні рахунки — в черзі; одна оплата — одна заявка',
    Object.keys(r).map((k) => k + ':' + (r[k] ? r[k].split(' ')[0] : '')),
    ['sent:квитанція', 'paidQ:', 'pay:', 'rest:', 'receipt:квитанція', 'receiptSup:', 'd212:сума', 'd812:сума', 'd151:сума', 'small:', 'big:',
     'dup:повтор', 'first:', 'paid:оплачено', 'paidAgain:', 'otherEdr:', 'old:', 'real:']);
  const DD = new Function('var BANK_SEND_HOUR = 16;\n' + varLine('BANK_DAILY_UNTIL') + '\n' + fn('_bankDailyDone') + '\n' + fn('_bankDailyDue') + '\nreturn {done:_bankDailyDone, due:_bankDailyDue};')();
  const S = Date.UTC(2026, 11, 8, 13, 55);
  check('розсилка 16:00 по локаціях v7.670', 'зроблено — dailySent сьогодні або «Оплатили» після 15:55; тік — лише банківський день 16:00–19:59',
    [DD.done({dailySent: '2026-12-08'}, '2026-12-08', S), DD.done({dailySent: '2026-12-07', paidTs: S - 3600000}, '2026-12-08', S), DD.done({paidTs: S + 600000}, '2026-12-08', S), DD.done({}, '2026-12-08', S),
     DD.due(15, true), DD.due(16, true), DD.due(19, true), DD.due(20, true), DD.due(17, false)],
    [true, false, true, false, false, true, true, false, false]);
  check('розсилка 16:00: тригер і тік', 'bankGroupsDaily → _bankDailyRun з бюджетом; invoiceQueueTick підхоплює решту; кожна локація — окремий прогін з daily:true',
    {trig: /function bankGroupsDaily\(e\)\{[^\n]*_bankDailyRun\(BANK_DAILY_TRIG_MS\)/.test(src), tick: /_bankDailyPiggy\(\);[^\n]*BANK_DAILY_TRIG_NAME/.test(src),
     perLoc: /_bankDaily__impl\(\{daily:true, loc:l/.test(src), mark: /opts\.daily\) st\.dailySent = today/.test(src)},
    {trig: true, tick: true, perLoc: true, mark: true});
}

// ── v7.668: розклад додаткових — рядок аркуша → запис ──
if (src.indexOf('function _dopSchedRec(') >= 0){
  const R = new Function(fn('_dopSchedRec') + '\nreturn _dopSchedRec;')();
  const cat = {'5': {id:5, name:'Гончарство', active:true}, '9': {id:9, name:'Вокал', active:false}};
  const a = R(['ds_1', 'Оранж', 1, 'both', 'Гончарство', '1-2 гр', 5, 'Гончарство', true, 'Гончарство (1-2 гр) — І або ІІ?'], cat);
  const b = R(['ds_2', 'Тичини', 3, '2', 'Вокал', '', '9', '', false, ''], cat);
  const c = R(['ds_3', 'Тичини', 4, 1, 'Йога', '2 гр', '', '', 'FALSE', ''], cat);
  check('Розклад додаткових v7.668', 'обидві половини з позначкою; неактивне/відсутнє в каталозі → inCatalog=false; число 1 у половині → «1»',
    [a.half, a.halfUnknown, a.inCatalog, a.catName, b.inCatalog, b.half, c.half, c.inCatalog, c.halfUnknown, c.day],
    ['both', true, true, 'Гончарство', false, '2', '1', false, false, 4]);
}

// ── v7.671: автовнесення витрат (OPEX) — класифікатор ──
if (src.indexOf('function _opxClassify(') >= 0){
  const O = new Function('Utilities', [varLine('RC_NET_RE'), varLine('OPEX_TAX_MONTHS'), varLine('OPX_AUTO_BY'), varLine('OPX_PEND_FROM_DEF'), varLine('OPX_NET_SPEND_RE'),
    varLine('OPX_NONOPEX_RE'), varLine('OPX_PAYROLL_RE'), varLine('OPX_SAL_PURPOSE_RE'),
    ...['_opexContractorKey', '_opexTaxFold', '_opexTaxInfo', '_opxMs', '_opxNum', '_opxRefBase', '_opexLogNotApplied', '_opxHistBuild', '_opxShape', '_opxSameShape', '_opxSplitBy', '_opxCapSplit', '_opxMedian', '_opxClassify'].map(fn),
    'return {cls:_opxClassify, hist:_opxHistBuild};'].join('\n'))({formatDate: () => ''});
  const hd = ['Локація','IBAN','Дата платежу','Референс','ЄДРПОУ','Сума','Категорія','Місяць','Коли','Ким','Статус','Причина','Контрагент','Призначення'];
  const L = (loc, date, ref, edr, amt, cat, st, name) => [loc, 'UA1', date, ref, edr, amt, cat, Number(date.slice(3, 5)), date, 'Тест', st || 'внесено', '', name || 'ТОВ Тест', 'тест'];
  const log = [hd,
    L('Позняки', '02.11.2026', 'A1', '11111111', 500, 'Вода'), L('Позняки', '09.11.2026', 'A2', '11111111', 600, 'Вода'),
    L('Позняки', '03.11.2026', 'B1-split-0', '22222222', 800, 'СНІДАНКИ'), L('Позняки', '03.11.2026', 'B1-split-1', '22222222', 200, 'Персонал'),
    L('Позняки', '10.11.2026', 'B2-split-0', '22222222', 1600, 'СНІДАНКИ'), L('Позняки', '10.11.2026', 'B2-split-1', '22222222', 400, 'Персонал'),
    L('Позняки', '04.11.2026', 'C1', '33333333', 4000, '→Salary: Театр'),
    L('Позняки', '05.11.2026', 'D1', '44444444', 300, 'КАНЦТОВАРИ'), L('Позняки', '12.11.2026', 'D2', '44444444', 300, 'ІГРАШКИ'),
    L('Позняки', '06.11.2026', 'E1', '55555555', 50, '— не вносити —', 'пропущено'), L('Позняки', '07.11.2026', 'F1', '12121212', 100, 'Вода')];
  const H = O.hist(log, 0), cats = {'Позняки': ['Вода', 'СНІДАНКИ', 'Персонал', 'КАНЦТОВАРИ', 'ІГРАШКИ', 'КОМУНАЛЬНІ ПОСЛУГИ']};
  const ctx = {hist:H, netEdr:{'43038598':1}, cats, invByRef:{}, invs:[{id:'9', loc:'Позняки', status:'розпізнано', amount:777, edrpou:'66666666', cat:'КОМУНАЛЬНІ ПОСЛУГИ', src:'правило: постачальник (контрагенти)', createdMs:Date.UTC(2026, 11, 1)},
    {id:'10', loc:'Позняки', status:'розпізнано', amount:999, edrpou:'77777777', cat:'КАНЦТОВАРИ', src:'ШІ', createdMs:Date.UTC(2026, 11, 1)}]};
  const X = (o) => O.cls(Object.assign({loc:'Позняки', date:'02.12.2026', ms:Date.UTC(2026, 11, 2), purpose:'оплата за товар', counterparty:'ТОВ Тест'}, o), ctx);
  const r = {
    hist: X({ref:'Z1', edrpou:'11111111', amount:700}),
    once: X({ref:'Z15', edrpou:'12121212', amount:100}),
    big: X({ref:'Z2', edrpou:'11111111', amount:1500}),
    split: X({ref:'Z3', edrpou:'22222222', amount:3000}),
    sal: X({ref:'Z4', edrpou:'33333333', amount:4000}),
    mixed: X({ref:'Z5', edrpou:'44444444', amount:300}),
    neu: X({ref:'Z6', edrpou:'88888888', amount:300}),
    net: X({ref:'Z7', edrpou:'43038598', amount:5000}),
    done: X({ref:'A2', edrpou:'11111111', amount:600}),
    inv: X({ref:'Z8', edrpou:'66666666', amount:777}),
    invAi: X({ref:'Z9', edrpou:'77777777', amount:999}),
    metro: X({ref:'Z10', edrpou:'99999999', amount:900, counterparty:'МЕТРО КЕШ ЕНД КЕРІ УКРАЇНА'}),
    tax: X({ref:'Z11', edrpou:'', amount:1200, counterparty:'ГОЛОВНЕ УДКСУ У М.КИЄВІ', purpose:'*;101;ПДФО за листопад 2026 р.'}),
    zp: X({ref:'Z12', edrpou:'12345678', amount:20000, purpose:'Поповнення ЗП проєкту'}),
    skip: X({ref:'Z13', edrpou:'55555555', amount:50}),
    exc: X({ref:'Z14', edrpou:'98765432', amount:2000, purpose:'Оплата за екскурсію 4 грудня'}),
  };
  check('Автовнесення витрат v7.672', 'історія ≥2 → 🟢; заявка без історії → вручну (заявку видно) (розбиття як раніше); > 2×, Salary, різні статті, новий, мережа, Метро, податки, ЗП, ШІ-стаття без історії, «не вносити», екскурсія → не авто',
    [r.once.status, r.once.reason, r.once.sug, r.hist.status, r.hist.parts, r.big.status, r.split.status, r.split.parts, r.sal.status, r.mixed.status, r.neu.status, r.net.status, r.done.status,
     r.inv.status, r.inv.invId, r.invAi.status, r.metro.status, r.tax.status, r.zp.status, r.skip.status, r.exc.status],
    ['manual', 'контрагент вносився лише 1 раз', 'Вода', 'auto', [{loc:'Позняки', cat:'Вода', amount:700}], 'manual', 'auto', [{loc:'Позняки', cat:'Персонал', amount:600}, {loc:'Позняки', cat:'СНІДАНКИ', amount:2400}], 'manual', 'manual', 'manual', 'net', 'done',
     'manual', '9', 'manual', 'manual', 'manual', 'payroll', 'manual', 'manual']);
  check('Автовнесення витрат: вимкнено за замовчуванням', 'OPX_AUTO_APPLY лише "on"; тік — лише 🟢 від дня ввімкнення; нічне завантаження кладе списання у список',
    {on: /function _opxAutoOn\(\)\{[^\n]*=== 'on'/.test(src), from: /_rcPendIso\(row\.p\.date\) < from\) return/.test(src), night: /r\.opxPend = _opxPendIngest\(r\.groups\)/.test(src),
     tick: /_opxAutoPiggy\(\);/.test(src), admin: /function opexAutoSet\(body\)\{\s*body = body \|\| \{\};\s*if \(!_rcAutoAdmin/.test(src)},
    {on: true, from: true, night: true, tick: true, admin: true});
}

// ── v7.673: ЗП допів і предметників — у Salary року цільового місяця; перенесення грудня з Salary 2026 ──
if (src.indexOf('function _salaryYearFileId(') >= 0){
  const Y = new Function('PAY_FILES_BY_YEAR', '_locClosed', '_subLocOf', fn('_salaryYearFileId') + '\nreturn _salaryYearFileId;')(
    {2027: {'Осокорки': 'OSO27', "Кар'єрна": 'KAR27'}}, (l) => l === 'Борщагівка', (l) => l === "Школа Кар'єрна" ? {host:"Кар'єрна"} : null);
  const S = new Function([fn('_sal27Num'), fn('_sal27RowIndex'), fn('_sal27Pick'), 'return {num:_sal27Num, ix:_sal27RowIndex, pick:_sal27Pick};'].join('\n'))();
  const norm = (x) => String(x || '').trim().toLowerCase();
  const ix = S.ix(['', 'Логопед', 'Додаткові заняття', 'Логопед', 'm.Gym', 'Арт', 'Арт'], norm);
  check('Salary 2027 v7.673', 'файл року: садок/під-локація → файл _27, немає/закрита → порожньо; CSV-числа; рядок за назвою з урахуванням розділу',
    [Y('Осокорки', 2027), Y("Школа Кар'єрна", 2027), Y('Тичини', 2027), Y('Борщагівка', 2027),
     S.num('  6 900 '), S.num('  -   '), S.num(''), S.num(500), S.num('1 250,5'),
     S.pick(ix, 'логопед', 'salary'), S.pick(ix, 'логопед', 'predmetnyky'), S.pick(ix, 'm.gym', 'salary'), S.pick(ix, 'театр', 'salary'), S.pick(ix, 'арт', 'salary')],
    ['OSO27', 'KAR27', '', '', 6900, null, null, 500, 1250.5, 3, 1, 4, -1, -2]);
  check('Salary 2027: експорти за роком цілі', 'допи, предметники й старий експорт предметників відкривають Salary через _salaryEntryFor(рік цільового місяця)',
    {dop: /_salaryEntryFor\(loc, nextM\.year\);   \/\/ v7\.673/.test(src), pred: /_salaryEntryFor\(loc, _nextMonth\(month, year\)\.year\)/.test(src),
     legacy: /3\. Salary-файл локації \(v7\.673[\s\S]{0,80}_salaryEntryFor\(loc, nextM\.year\)/.test(src), route: /'salary2027Move'\)\s+result = salary2027Move/.test(src)},
    {dop: true, pred: true, legacy: true, route: true});
  // v7.677: діапазон підсумку CFO і рядок плану; лютий 2027 утримується; формули підсумку не змінюються
  const mkSheet = (rows) => ({   // rows[r-1] = [{v, f}, ...] (1-based)
    getRange: (r, c, nr, nc) => ({
      getFormula: () => String(((rows[r-1] || [])[c-1] || {}).f || ''),
      getFormulas: () => Array.from({length: nr || 1}, (_, i) => Array.from({length: nc || 1}, (_, j) => String(((rows[r-1+i] || [])[c-1+j] || {}).f || ''))),
      getValues: () => Array.from({length: nr || 1}, (_, i) => Array.from({length: nc || 1}, (_, j) => { const x = ((rows[r-1+i] || [])[c-1+j] || {}); return x.v == null ? '' : x.v; })),
    }),
  });
  const X = new Function([fn('_salaryBudgetCol'), fn('_salaryExtrasSpan'), fn('_salaryHoldFeb27'), 'return {span:_salaryExtrasSpan, hold:_salaryHoldFeb27};'].join('\n'))();
  const R = [];
  R[9] = [{v:'Додаткові заняття'}, {f:'=SUM(B12:B16)'}, {f:'=SUM(C12:C16)'}];   // рядок 10 — заголовок, діапазон 12..16
  R[10] = [{v:'Лего'}, {}, {v:500}];                                         // 11 — над діапазоном (вставлено раніше)
  R[11] = [{}, {}, {f:'=CF!D37/2'}, {}, {}, {f:'=CF!G37/2'}];                 // 12 — план CFO
  R[12] = [{v:'Арт'}, {}, {v:300}];                                          // 13
  const sp = X.span(mkSheet(R), 10, 8);
  const noSum = X.span(mkSheet([[], [{v:'Додаткові заняття'}, {}, {v:5}]]), 2, 8);
  check('Salary 2027 v7.677: діапазон підсумку', 'нові рядки — порожні рядки діапазону нижче останнього заповненого; план CFO; лютий 2027 не пишеться',
    [sp.start, sp.end, sp.planRow, sp.lastUsed, sp.empty.join(','), noSum, X.hold(sp, 2027, 6), X.hold(sp, 2027, 3), X.hold(sp, 2026, 6), X.hold({planRow:0}, 2027, 6)],
    [12, 16, 12, 13, '14,15,16', null, true, false, false, false]);
  check('Salary 2027 v7.677: формули CFO не чіпаються', 'v7.676 (_salaryExtrasSumStart) прибрано; P7 «in-range»; v7.678: утримання лютого знято, план N+2 не ставиться при плані CFO; роут salaryRevXlsx',
    {noFix: !/function _salaryExtrasSumStart|_salaryExtrasSumStart\(sheet/.test(src), inRange: /mode = 'in-range'/.test(src),
     hold: !/_salaryHoldFeb27\(_xSpan/.test(src) && /var _pc = sheet\.getRange\(_xSpan\.planRow, planCol\)/.test(src),
     route: /'salaryRevXlsx'\)\s+result = salaryRevXlsx/.test(src)},
    {noFix: true, inRange: true, hold: true, route: true});

  // v7.678: план — попередні дані, факт їх ЗАМІНЮЄ. Тестові дані у формі Осокорків (без запису в живі файли).
  if (src.indexOf('\nfunction _salaryPlanReplace(') >= 0){
    const P = new Function([fn('_salaryBudgetCol'), fn('_salaryExtrasSpan'), fn('_salaryIsPlanFormula'), fn('_salaryPlanReplace'),
      'return {span:_salaryExtrasSpan, isPlan:_salaryIsPlanFormula, dec:_salaryPlanReplace};'].join('\n'))();
    const O = [];                                   // Осокорки (тест): заголовок 39, діапазон 48..67, план CFO у 48
    O[38] = [{v:'Додаткові заняття'}, {f:'=SUM(B48:B67)'}, {f:'=SUM(C48:C67)'}, {}, {}, {f:'=SUM(F48:F67)'}];
    O[47] = [{}, {}, {}, {}, {}, {f:'=CF!G37/2', v:142334}, {}, {}, {f:'=CF!J37/2', v:150000}];
    const acts = [['Лего', 2100], ['Арт', 2400], ['m.Dance', 4100], ['Логопед', 1900], ['Гончарство', 2000], ['Англійська групові', 1500], ['Нейрофітнес', 800], ['m.Gym', 400]];
    acts.forEach((a, i) => { O[48 + i] = [{v:a[0]}, {}, {v:1000}]; });
    const sp = P.span(mkSheet(O), 39, 37);
    const F = 6, sumF = () => { let t = 0; for (let r = 48; r <= 67; r++) t += Number(((O[r-1] || [])[F-1] || {}).v) || 0; return t; };
    const before = sumF();
    acts.forEach((a, i) => { O[48 + i][F-1] = {v:a[1]}; });            // експорт пише факт лютого в рядки занять
    const mid = sumF();                                                // без правила: план + факт
    const fact = acts.reduce((t, a) => t + a[1], 0);
    const d = P.dec('extras-plan-row', O[47][F-1].f, O[47][F-1].v, fact);
    if (d.act === 'clear') O[47][F-1] = {};                            // рядок плану за лютий — очищено
    const after = sumF();
    check('Salary 2027 v7.678: факт замінює план (Осокорки, лютий)', 'рядок плану 142 334 очищається, підсумок F = лише факт; березень плану не чіпається; без факту план лишається',
      [sp.planRow, before, mid, d.act, after, after === fact, O[47][8].f, P.dec('extras-plan-row', '=CF!G37/2', 142334, 0).act, P.dec('extras-plan-row', '', '', 500).act],
      [48, 142334, 142334 + fact, 'clear', fact, true, '=CF!J37/2', 'keep', 'keep']);
    check('Salary 2027 v7.678: предметники — формула плану → факт', 'план (=290*12*OPEX!C37, =CF!…) у місяці факту → значення; арифметика, порожньо, нуль факту — без змін',
      [P.dec('pred', '=290*12*OPEX!C37', 3480, 1800).act, P.dec('pred', '=CF!G40', 5000, 1200).act, P.dec('pred', '=1500+300', 1800, 2000).act,
       P.dec('pred', '', 900, 1000).act, P.dec('pred', '=290*12*OPEX!C37', 3480, 0).act, P.isPlan('=SUM(C40:C52)'), P.isPlan('=1200')],
      ['value', 'value', 'keep', 'keep', 'keep', true, false]);
    check('Salary 2027 v7.678: підключено в експорти', 'допи: очищення рядка плану після запису + журнал; предметники: заміна формули плану лише в Salary 2027; журнал «Salary_План_Журнал»',
      {dop: /_salaryPlanReplace\('extras-plan-row', _pf, _pv, totalFact\)/.test(src) && /_prg\.clearContent\(\)/.test(src),
       pred: /_pred27 && _salaryPlanReplace\('pred', fP/.test(src) && /_salaryPlanLog\(planReplaced\)/.test(src),
       log: /var SALARY_PLAN_LOG_SHEET = 'Salary_План_Журнал'/.test(src)},
      {dop: true, pred: true, log: true});
  }
}

// v7.680: повний режим груп «Банк» — відповіді директорів у «Банк_Відгуки»
if (src.indexOf('\nfunction _bankOnGroupMessage(') >= 0 && /v7\.680/.test(src)){
  const g = fn('_bankOnGroupMessage');
  check('банк: повний режим — відповіді у відгуки v7.680', 'не-боржники → _bankOnTestReply (Оплатили/OPEX/перевищення/Фонд ЗП); Боржники — рядок відгуку + коментар як раніше; catQ і перевірка боржників без змін',
    {other: /String\(rec\[4\]\) !== 'debt'\)\{\s*if \(!_bankThreadOk\(inT, th, \['paid', 'debt', 'opex', 'salary'\]\)\)[^\n]*\n\s*return _bankOnTestReply\(loc, rec, msg, chatId\);/.test(g),
     debtFb: /BANK_FB_SHEET, BANK_FB_HEADER\)\.appendRow\(\[new Date\(\), loc, tg \? tg\.child : '', who, String\(msg\.text\), '🔴 Боржники', ''\]\)/.test(g),
     cmt: /BANK_CMT_SHEET, BANK_CMT_HEADER\)\.appendRow/.test(g), catQ: /_catOnAnswer\(loc, rec, msg, chatId\)/.test(g), noIgnore: !/bank-reply-other/.test(g)},
    {other: true, debtFb: true, cmt: true, catQ: true, noIgnore: true});
}

// ── v7.711: OPEX — запис без журналу заборонено; повтор за референсом не дописує суму (Оранж AI3 ×3, 10.12.2026) ──
if (src.indexOf('function flushLog()') >= 0){
  const termCount = (f, amt) => String(f || '').replace(/^=/, '').split('+').filter((x) => Number(x.replace(',', '.')) === amt).length;
  const mk = () => {
    const A = ['', 'ВИТРАТИ', 'ОРЕНДА', 'КОМУНАЛЬНІ ПОСЛУГИ'];
    const cells = {}, key = (r, c) => r + ':' + c;
    const sheet = {getLastRow: () => 30, getLastColumn: () => 37,
      getRange: (r, c, nr, nc) => {
        if (nr){ const out = []; for (let i = 0; i < nr; i++){ const row = []; for (let j = 0; j < nc; j++) row.push(c + j === 1 ? (A[r + i - 1] || '') : ''); out.push(row); } return {getValues: () => out}; }
        const k = key(r, c); cells[k] = cells[k] || {f: '', v: ''};
        return {getFormula: () => cells[k].f, getValue: () => cells[k].v, setValue: (v) => { cells[k] = {f: '', v}; }, setFormula: (f) => { if (noop) return; cells[k] = {f, v: String(f).replace(/^=/, '').split('+').reduce((s, x) => s + (Number(String(x).replace(',', '.')) || 0), 0)}; }, _k: k};
      }};
    const log = [OPEX_HDR.slice()];
    const logSh = {getLastColumn: () => OPEX_HDR.length, getLastRow: () => log.length, getDataRange: () => ({getValues: () => log.map((r) => r.slice())}),
      getRange: (r, c, nr) => ({setValues: (rows) => { rows.forEach((x) => log.push(x.slice())); }})};
    let closedThrow = false, noop = false;
    const envO = {trim: env.trim, SpreadsheetApp: {flush(){}}, Logger: {log(){}}, LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})},
      _opexLocSheet: () => ({sheet}), _opexEnsureCfgSheet: () => logSh, _entryAuthor: (b) => b || 'тест', getSalaryFopMap: () => ({items: []}),
      _opYear: (y, d, def) => def, _isMonthClosed: () => { if (closedThrow) throw new Error('salRow is not defined'); return false; }, _isFrozenMonth: () => false,
      _fxAddCell: (cell, amt) => { const f = cell.getFormula(); cell.setFormula((f || '=0') + '+' + amt); return true; },
      _opexLogExtra: () => ['', ''], _catLearnFromAlloc: () => {}, _cacheBump: () => {}, _nameFold: (x) => x, _tgErr: () => {}, _noteEntryCell: () => true, _noteEntryLine: () => '', saveOpexContractor: () => ({ok: true}),
      _catHistIndex: () => ({}), _catHistRows: () => [], _catLocMix: () => ({mixed: false}), _salRowsByNameLoc: () => [], _salSplitByAccrual: () => null};
    const O = new Function(...Object.keys(envO), ['var OPEX_EXP_LOG_HEADER = ' + JSON.stringify(OPEX_HDR) + ';', varLine('OPEX_EXP_LOG_SHEET'), varLine('OPEX_SKIP_CAT'), varLine('PAY_BASE_YEAR'), varLine('OPEX_LOG_NOT_APPLIED'), fn('_opexLogNotApplied'), fn('_opexRefLegacy'), fn('_opexWriteOk'),
      fn('_opexIsSkippedCategory'), fn('_opexNormalizeCategoryName'), fn('_opexNum'), fn('_opexDedupKey'), fn('_colLetter'), fn('opexAddExpenses'),
      'return {opexAddExpenses};'].join('\n'))(...Object.values(envO));
    return {O, cells, log, setThrow: (v) => { closedThrow = v; }, setNoop: (v) => { noop = v; }};
  };
  const OPEX_HDR = JSON.parse(/var OPEX_EXP_LOG_HEADER\s*=\s*(\[[^\]]*\])/.exec(src)[1].replace(/'/g, '"'));
  const rent = {loc: 'Оранж', category: 'ОРЕНДА', amount: 216271.5, month: 12, edrpou: '2895704765', ref: 'JBKLQCAOFDE77R.1', date: '10.12.2026'};
  const comm = {loc: 'Оранж', category: 'КОМУНАЛЬНІ ПОСЛУГИ', amount: 599, month: 12, edrpou: '1', ref: 'R2', date: '10.12.2026'};
  // 1) нормальний запис — клітинка + журнал; повтор того ж — пропуск
  const a = mk();
  const r1 = a.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [rent]});
  const r2 = a.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [rent]});
  const r3 = a.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [Object.assign({}, rent, {amount: 216271.49})]});   // той самий ref, інша сума
  check('OPEX v7.711: запис + журнал, повтор не дописує', 'клітинка AI3 =…+216271.5 рівно раз; журнал 1 рядок; повтор (і той самий референс з іншою сумою) — пропуск; out.cell без падіння',
    {ok1: r1.ok, cell: r1.results[0].cell, w1: r1.written, ok2: r2.ok, w2: r2.written, w3: r3.written, why3: /референс/.test(r3.results[0].reason), f: a.cells['3:35'].f, log: a.log.length - 1},
    {ok1: true, cell: 'AI3', w1: 1, ok2: true, w2: 0, w3: 0, why3: true, f: '=0+216271.5', log: 1});
  // 2) помилка ПІСЛЯ запису першої витрати (як 10.12) — журнал однаково дописано; повтор не дописує суму
  const b = mk();
  let calls = 0; b.setThrow(false);
  const items = [rent, comm];
  const orig = items[1]; items[1] = new Proxy(orig, {get: (o, k) => { if (k === 'month'){ calls++; b.setThrow(true); } return o[k]; }});
  const e1 = b.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items});
  b.setThrow(false);
  const e2 = b.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [rent, comm]});
  check('OPEX v7.711: падіння посеред запису', 'перша витрата записана й у журналі навіть при помилці; повтор: оренда пропущена (вже в журналі), комунальні записані раз — оренда в клітинці 1 раз',
    {ok1: e1.ok, logged1: e1.logged, rentAfter1: b.cells['3:35'].f, w2: e2.written, rentAfter2: termCount(b.cells['3:35'].f, 216271.5), comm: b.cells['4:35'].f, log: b.log.length - 1},
    {ok1: false, logged1: 1, rentAfter1: '=0+216271.5', w2: 1, rentAfter2: 1, comm: '=0+599', log: 2});
  check('OPEX v7.711: «+ salRow» прибрано', 'у opexAddExpenses немає змінної salRow; журнал — до запису клітинки й у catch',
    {salRow: /\+ salRow;/.test(fn('opexAddExpenses')), flushInCatch: /catch\(e\)\{[\s\S]{0,200}flushLog\(\)/.test(fn('opexAddExpenses')), noBackfill: src.indexOf('opexLogBackfill(') < 0 && src.indexOf('_opxBackfillOnce') < 0},
    {salRow: false, flushInCatch: true, noBackfill: true});
  // 3) v7.751: клітинка не змінилась → «не застосовано (помилка запису)», повтор записує; старий «ЄДРПОУ-split-N» не блокує новий платіж
  const c = mk(); c.setNoop(true);
  const bf = {loc: 'Оранж', category: 'ОРЕНДА', amount: 155, month: 12, edrpou: '43890867', ref: 'JBKLQCHOFF9DNO.1-split-2', date: '17.12.2026'};
  const n1 = c.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [bf]}); c.setNoop(false);
  const n2 = c.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [bf]});
  const old = {loc: 'Оранж', category: 'КОМУНАЛЬНІ ПОСЛУГИ', amount: 229, month: 12, edrpou: '43890867', ref: '43890867-split-1', date: '02.12.2026'};
  const o1 = c.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [old]});
  const o2 = c.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [Object.assign({}, old, {amount: 300, date: '09.12.2026'})]});
  const o3 = c.O.opexAddExpenses({loc: 'Оранж', year: 2026, dryRun: false, items: [old]});
  check('OPEX v7.751: помилка запису не блокує', 'клітинка не змінилась → пропуск «не застосовано», журнал зі статусом; повтор пише раз; старий референс-ЄДРПОУ: інша сума/дата пишеться, точний дубль — ні',
    {s1: n1.results[0].skipped, why1: n1.results[0].reason, st1: c.log[1][10], w2: n2.written, st2: c.log[2][10], f: c.cells['3:35'].f, w3: [o1.written, o2.written, o3.written], why3: o3.results[0].reason},
    {s1: true, why1: 'не застосовано (помилка запису)', st1: 'не застосовано (помилка запису)', w2: 1, st2: 'внесено', f: '=0+155', w3: [1, 1, 0], why3: 'уже застосовано (дубль)'});
}

// ── v7.716: внесення в Salary з «Витрат» — «fopMap is not defined» (з v7.699) ──
{
  const fnSrc = fn('salaryAddExtrasPayments');
  check('Salary з «Витрат» v7.716', 'fopMap оголошено в salaryAddExtrasPayments до використання (було ReferenceError — кожне внесення падало до запису)',
    /var fopMap\b/.test(fnSrc) && fnSrc.indexOf('var fopMap') < fnSrc.indexOf('_salItemRowName(it, iloc, fopMap)'), true);
}

// ── v7.717: випадайка Salary у «Витратах» — УСІ рядки з розділами (Оранж, 14.12: було лише 11 «Додаткових») ──
{
  const N = (x) => String(x == null ? '' : x).replace(/[\s ]+/g, '').replace(/[’ʼ`']/g, "'").toLowerCase();
  const S = new Function('_journalNormName', '_opexNum', [varLine('SAL_TOTAL_RE')].concat(['_salaryIsSkippedRow','_classifyAllSalaryRows','_salAllRowsList'].map(fn)).join('\n') +
    '\nreturn {_salaryIsSkippedRow, _classifyAllSalaryRows, _salAllRowsList};')(N, (v) => Number(v) || 0);
  const A = [' ї','',' персонал','Директор Марія Цуркан','',' Preschool','Вихователь Анна Масловська','Помічник Наталя Литвинко','','','',' Study-ki',' Вихователь Вікторія Сафонова','Помічник Тетяна Мала',' Findi-Ki','Вихователь ','Помічник ',' Baby-ki',' Вихователь ','Помічник ','','','','','','','Прибиральниця','','Медсестра Можарова Марія','Охорона  ','','Англійська мова 280','Логопед 400','Муз.керівник 340','Хореограф 260','','Чергування','',' Додаткові заняття',' Англійська',' Арт',' Карате','Акробатика',' Гончарство',' робототехніка',' логопед',' Шоу/Театр',' Фотосесія','','',' ДЕНЬ НАРОДЖЕННЯ',' m.Dance','Разом'];
  const raw = []; A.forEach((nm, i) => { const r = i + 1; if (r >= 4 && !S._salaryIsSkippedRow(String(nm).trim())) raw.push({row: r, name: String(nm).trim(), fact: 0, budget: 0}); });
  const L = S._salAllRowsList(S._classifyAllSalaryRows(raw), [], 37);
  const ext = S._classifyAllSalaryRows(raw).filter((c) => c._section === 'extras' && c._category !== 'section_header').length;
  const by = (n) => L.filter((r) => r.name === n)[0] || {};
  check('Salary-випадайка v7.717', 'Оранж: усі рядки (28) замість «Додаткових» (11 + синтетичний «Разом»)', [L.length, ext], [28, 12]);
  check('Salary-випадайка v7.717', 'розділи: директор/вихователь групи/предметник/ДН', [by('Директор Марія Цуркан').section, by('Вихователь Анна Масловська').section, by('Логопед 400').section, by('ДЕНЬ НАРОДЖЕННЯ').section],
    ['Персонал', 'Персонал · Preschool', 'Предметники', 'Додаткові заняття']);
  check('Salary-випадайка v7.717', 'без заголовків і «Разом»; повторювана назва — dup', [L.some((r) => /Preschool|Додаткові заняття|Разом/.test(r.name)), L.filter((r) => r.dup).length], [false, 4]);
}

// ── v7.718: примітка на кожне внесення OPEX/Salary (Інна 14.12) ──
{
  const fns = ['_noteMoney','_noteRound','_noteJoin','_noteDay','_noteSortKey','_noteParts','_noteBuild','_noteMerge','_noteEntryKey','_noteEntryApply','_noteDT','_noteFlat','_noteEntryLine','_noteEntryLineCash','_opexDedupKey','_noteEntryWanted'];
  const vars = ['NOTE_TAG','NOTE_USER_SEP','NOTE_ENTRY_HDR','NOTE_ENTRY_SKIP_LOC','OPEX_SKIP_CAT','PAY_BASE_YEAR'].map(varLine);
  const E = new Function('_opexNum','_opexNormalizeCategoryName','_logYearOf','Utilities', vars.concat(fns.map(fn)).join('\n') + '\nreturn {' + fns.join(',') + '};')(
    (v) => typeof v === 'number' ? v : (parseFloat(String(v == null ? '' : v).replace(/[\s ]/g, '').replace(',', '.')) || 0), (x) => String(x || ''),
    (d) => Number((/(20\d\d)/.exec(String(d)) || [])[1]) || 2026, {formatDate: () => '14.12.2026 09:15'});
  const r = ['Пуща','','11.12.2026','JBKLQCBOFDNKMW.1','3026813837','4014,5','РЕМОНТ','12','14.12.2026 09:15','Мельніченко Ірина (CFO)','внесено','','Мороз В.А. ФОП','Оплата за товар згідно рахунку № 1-12 від 03.12.2026р.\nБез ПДВ.','2026'];
  const L = E._noteEntryLine(r);
  check('Примітка внесень v7.718', 'рядок v7.719: дата · контрагент · сума · призначення повністю · стаття · хто/коли · реф — без ЄДРПОУ', L,
    '• 11.12.2026 · Мороз В.А. ФОП · 4 014,50 ₴ · Оплата за товар згідно рахунку № 1-12 від 03.12.2026р. Без ПДВ. · стаття РЕМОНТ · вніс Мельніченко Ірина (CFO) 14.12.2026 09:15 · реф JBKLQCBOFDNKMW.1');
  const sys = 'ⓘ РЕМОНТ · грудень · 5 663 ₴\n\n11.12  Мороз В.А. — 4 015 ₴', note0 = sys + '\n\n✎ світильник 648\n';
  const n1 = E._noteEntryApply(note0, [L]);
  const n2 = E._noteEntryApply(n1, [L]);   // повтор — без дубля
  const n3 = E._noteMerge(n1, 'ⓘ РЕМОНТ · грудень · 6 000 ₴');   // перебудова черги
  check('Примітка внесень v7.718', 'дописує, не дублює, черга не стирає ні блок, ні ✎', [n1.indexOf(L) > 0 && n1.indexOf('✎ світильник 648') > 0 && n1.indexOf(sys) === 0, n2 === n1, n3.indexOf(L) > 0 && n3.indexOf('✎ світильник 648') > 0 && n3.indexOf('6 000') > 0], [true, true, true]);
  check('Примітка внесень v7.718', 'скасування прибирає саме цей рядок; ручна примітка без ⓘ лишається', [E._noteEntryApply(n1, [], ['реф JBKLQCBOFDNKMW.1']), E._noteEntryApply('6375 борг', [L]).endsWith('\n\n✎ 6375 борг'), E._noteMerge('6375 борг', '')],
    [sys + '\n\n✎ світильник 648\n', true, '6375 борг']);
  const sal = r.slice(); sal[6] = '→Salary: Логопед'; sal[3] = 'X1'; const can = r.slice(); can[3] = 'C1'; can[10] = 'скасовано 14.12';
  const cash = [ '13.12.2026', 'Іра', 'expense', 'Пуща', 15, 'РЕМОНТ', 2026, 12, 648, 0, 0, 'світильник', 'k-1', 'внесено', ''];
  const zh = r.slice(); zh[0] = 'Житомир';
  const W = E._noteEntryWanted([r, sal, can, zh], [cash], 2026, [12]);
  check('Примітка внесень v7.718', 'бажані рядки: OPEX за статтею, Salary за назвою, готівка за рядком; скасовані окремо; Управління — ні',
    [Object.keys(W.want).sort().join(','), (W.want['opex|Пуща']['ремонт|12'] || []).length, (W.want['salary|Пуща']['Логопед|12'] || []).length, (W.want['opex|Пуща']['#15|12'] || []).length, Object.keys(W.cancelled).join(',')],
    ['opex|Пуща,salary|Пуща', 1, 1, 1, 'реф C1']);
}

// ── v7.719: аудит переписаних формул — чисті частини ──
{
  const A = new Function(['_fxaAddends','_fxaIsAppend','_fxaLost'].map(fn).join('\n') + '\nreturn {_fxaAddends,_fxaIsAppend,_fxaLost};')();
  check('Аудит формул v7.719', 'дописування не рахується; перескладання — так; зниклі доданки', [
    A._fxaIsAppend('=1142+250', '=1142+250+170'), A._fxaIsAppend('2548.24', '=2548.24+170'), A._fxaIsAppend('=2548.24+170+1900', '=1142+1263.24+250+170+1900-2548.24'),
    A._fxaLost('=4000+14.5', '=4014.5+14.5-14.5'), A._fxaLost('=SUM(A1:A3)', '=1')], [true, true, false, [4000], null]);
}

// ── v7.720: бот рахунків — без «✅ Рахунок прийнято», без питання про суму і «✅ Сума» ──
{
  const sendsOk = (src.match(/_catAcceptText\(res\.supplier, res\.amount\)/g) || []).length;
  const guardedOk = (src.match(/INV_ACCEPT_MSG_ON[^\n]*_catAcceptText\(res\.supplier, res\.amount\)/g) || []).length;
  check('Бот рахунків v7.720', 'прапорці вимкнені; обидва «Рахунок прийнято» і «✅ Сума» / питання — під прапорцями',
    [/var INV_ACCEPT_MSG_ON = false;/.test(src), /var INV_AMOUNT_ASK_ON = false;/.test(src), sendsOk === guardedOk && sendsOk === 2,
     /if \(INV_AMOUNT_ASK_ON\) _invSend\(chatId, '✅ Сума: '/.test(src), /if \(INV_AMOUNT_ASK_ON && d\.ask/.test(src)], [true, true, true, true, true]);
}

// ── v7.721: «сума схожа на дату» — директора не питаємо; заявка без суми — на звірці за ЄДРПОУ / № ──
{
  const M = new Function(['_catInvNo','_catNameTok','_catInvForPay'].map(fn).join('\n') + '\nreturn {_catInvForPay};')();
  const pay = {loc:'Пуща', edr:'3026813837', amount:4014.5, ms:Date.parse('2026-12-11'), purpose:'Оплата за товар згідно рахунку № 1-12', cp:'Мороз'};
  const noAmt = {id:'77', loc:'Пуща', edr:'3026813837', amount:0, ms:Date.parse('2026-12-03'), no:'', sup:'Мороз'};
  const other = {id:'78', loc:'Пуща', edr:'111', amount:0, ms:Date.parse('2026-12-03'), no:'', sup:'Інший'};
  check('Бот рахунків v7.721', 'без питання «схожа на дату»; ⚙️ — лише Іра особисто; заявка без суми — за ЄДРПОУ',
    [/схожа на дату\. <b>Яка сума/.test(src), /_invCfoTarget\(_invProp\('INVOICE_CFO_CHAT_ID'\), _invChatId\(\)\); if \(!to\) return;   \/\/ v7\.721/.test(src),
     (M._catInvForPay(pay, [other, noAmt]) || {}).id, M._catInvForPay(pay, [other])], [false, true, '77', null]);
}

// ── v7.722: підказки швидкого внесення (джерела, 🟢 лише для перевірених) ──
{
  const fns = ['_opxRefBase','_opxMs','_opexTaxBaseCat','_catInvNo','_catNameTok','_catInvForPay','_opexContractorKey','_opxShape','_opxSplitBy','_opxSuggest','_opxSugSame'];
  const S = new Function('Utilities', ['var OPX_HIST_MIN = 2;', "var INV_CAT_SALARY = 'ЗП (Salary)';"].concat(fns.map(fn)).join('\n') + '\nreturn {' + fns.join(',') + '};')({});
  const P = (loc, cat, amt, at, ref) => ({ref:ref || ('R' + at), status:'in', at:at, ms:at, date:'01.12.2026', total:amt, parts:[{loc, cat, amount:amt}]});
  const H = {byKey:{'Пуща|e:111':[P('Пуща','КАНЦТОВАРИ',100,1), P('Пуща','КАНЦТОВАРИ',300,2)],
                   'Пуща|e:222':[P('Пуща','КАНЦТОВАРИ',100,1), P('Пуща','ХОЗ.ТОВАРИ',300,2)],
                   'Бровари|e:333':[{ref:'S', status:'in', at:3, ms:3, date:'11.12.2026', total:1000, parts:[{loc:'Бровари', cat:'СНІДАНКИ', amount:900}, {loc:'Бровари', cat:'Персонал', amount:100}]}]}};
  const ctx = {hist:H, cats:{'Пуща':['КАНЦТОВАРИ','ХОЗ.ТОВАРИ','ПОДАТОК','ОРЕНДА'], 'Бровари':['СНІДАНКИ','Персонал']}, green:{hist:1, tax:1},
    fop:[{edrpou:'444', loc:'Пуща', activityName:'Логопед'}], taxInfo:(x) => /ЄСВ/.test(x.purpose) ? {base:''} : /оренд/.test(x.purpose) ? {base:'оренда'} : null};
  const g = (o) => S._opxSuggest(Object.assign({loc:'Пуща', date:'12.12.2026', ms:10, amount:500, at:10}, o), ctx);
  const a = g({edrpou:'111'}), b = g({edrpou:'222'}), c = g({edrpou:'444'}), d = g({purpose:'ЄСВ за грудень'}), e = g({purpose:'ПДФО з оренди'}), f = g({loc:'Бровари', edrpou:'333', amount:2000}), n = g({edrpou:'999'});
  check('Підказки v7.722', 'завжди одна стаття 🟢; різні статті — без підказки; ФОП → Salary (🟡, джерело не перевірене); податок/з оренди; поділ — 🟡 за пропорцією; новий',
    [a.src + ':' + a.parts[0].cat + ':' + a.green, b.parts.length + ':' + /різні статті/.test(b.why), c.parts[0].cat + ':' + c.green, d.parts[0].cat + ':' + d.green, e.parts[0].cat,
     f.src + ':' + f.parts.map((q) => q.amount).join('+') + ':' + f.green, n.why],
    ['hist:КАНЦТОВАРИ:true', '0:true', '→Salary: Логопед:false', 'ПОДАТОК:true', 'ОРЕНДА', 'split:200+1800:false', 'новий контрагент']);
  check('Підказки v7.722', 'історія — лише внесення ДО цього (at), без самого платежу; збіг з вибором людини',
    [g({edrpou:'111', at:2}).why, g({edrpou:'111', ref:'R2'}).why, S._opxSugSame([{loc:'Пуща', cat:'КАНЦТОВАРИ'}], [{loc:'Пуща', cat:'канцтовари'}]), S._opxSugSame([{loc:'Пуща', cat:'КАНЦТОВАРИ'}], [{loc:'Пуща', cat:'ХОЗ.ТОВАРИ'}])],
    ['контрагент вносився лише 1 раз (КАНЦТОВАРИ)', 'контрагент вносився лише 1 раз (КАНЦТОВАРИ)', true, false]);
}

// ── v7.723: ЗП за ПІБ, комісії, контрагенти з поділом не «завжди одна стаття», мапа ФОП 🟢 ──
{
  const fns = ['_opxRefBase','_opxMs','_opexTaxBaseCat','_catInvNo','_catNameTok','_catInvForPay','_opexContractorKey','_opxShape','_opxSplitBy','_opxSuggest','_opxOfficeType','_opxNameTokens','_opxSalaryRowByName','_opxSuggestSpecial','_opxComCatFn'];
  const S = new Function('Utilities', ['var OPX_HIST_MIN = 2;', "var INV_CAT_SALARY = 'ЗП (Salary)';"].concat(fns.map(fn)).join('\n') + '\nreturn {' + fns.join(',') + '};')({});
  const P = (loc, cat, amt, at, o) => Object.assign({ref:'R' + at, loc0:loc, status:'in', at:at, ms:at, date:'01.12.2026', total:amt, parts:[{loc, cat, amount:amt}]}, o || {});
  const H = {byKey:{'Оранж|e:555':[P('Оранж','СНІДАНКИ',100,1,{ckey:'e:555'}), {ref:'S', ckey:'e:555', status:'in', at:2, ms:2, date:'02.12.2026', total:300, parts:[{loc:'Оранж', cat:'СНІДАНКИ', amount:200}, {loc:'Оранж', cat:'Персонал', amount:100}]}, P('Оранж','СНІДАНКИ',100,3,{ckey:'e:555'})],
                   'Оранж|n:приватбанк':[P('Оранж','Обслуговування',12,1,{purpose:'Комісія за переказ', ckey:'n:приватбанк'})]}};
  const ctx = {hist:H, cats:{'Оранж':['СНІДАНКИ','Персонал','Обслуговування']}, green:{hist:1}, salNames:() => ['Іваненко Марія Петрівна', 'Петренко Олена', 'Петренко Ірина', 'Разом']};
  ctx.comCat = S._opxComCatFn(H);
  const a = S._opxSuggest({loc:'Оранж', edrpou:'555', amount:400, at:10, ms:10, date:'12.12.2026'}, ctx);
  const z1 = S._opxSuggestSpecial({loc:'Оранж', amount:5000, counterparty:'Іваненко Марія Петрівна', purpose:'Заробітна плата за листопад'}, {status:'payroll'}, ctx);
  const z2 = S._opxSuggestSpecial({loc:'Оранж', amount:5000, counterparty:'', purpose:'Зарплата Петренко Ірина Василівна'}, {status:'payroll'}, ctx);
  const z3 = S._opxSuggestSpecial({loc:'Оранж', amount:5000, counterparty:'Сидоренко Оксана', purpose:'Заробітна плата'}, {status:'payroll'}, ctx);
  const c1 = S._opxSuggestSpecial({loc:'Оранж', amount:7, purpose:'Комісія банку за переказ', at:5}, {status:'net'}, ctx);
  const o1 = S._opxSuggestSpecial({loc:'Оранж', amount:9000, purpose:'Зняття готівки'}, {status:'net'}, ctx);
  check('Підказки v7.723', 'контрагента ділили — 🟡 «як останнє»; ЗП за ПІБ (контрагент / призначення, тезки — за ім\'ям); нема в Salary — без підказки; комісія — куди вносили; готівка — без підказки',
    [a.src + ':' + a.parts[0].cat + ':' + a.green, z1.parts[0].cat, z2.parts[0].cat, z3.parts.length + ':' + z3.why, c1.src + ':' + c1.parts[0].cat, o1.src + ':' + o1.parts.length,
     S._opxOfficeType({purpose:'Комiсiя за виконання платежiв', counterparty:'ЗА ДЕБЕТУВАННЯ РАХУНКУ(UAH)'}) + '/' + S._opxOfficeType({purpose:'Погашення кредиту'}), S._opxOfficeType({purpose:'Плата за обслуговування поточного рахунку'})],
    ['split:СНІДАНКИ:false', '→Salary: Іваненко Марія Петрівна', '→Salary: Петренко Ірина', '0:ЗП: ПІБ не знайдено в Salary', 'com:Обслуговування', ':0', 'комісія банку/кредит / відсотки', 'РКО / обслуговування рахунку']);
  check('Підказки v7.723', 'мапа ФОП і податок — 🟢 завжди (рішення CFO)', /OPX_SUG_GREEN_FIXED = \{tax:1, fop:1\}/.test(src), true);
}

// ── v7.724: знижка відсутності у файл 2027 (формула CFO не замінюється числом), гарантії без тригерів, бюджети по локаціях, хто в журналі помилок ──
{
  const S = new Function(['_vacCellPlan27','_guardDue','_bankSweepSig','_strHash','_bankSweepChangedPure','_errWho'].map(fn).join('\n') + "\nvar _invDateMs = (x) => Number(x) || 0;\nreturn {_vacCellPlan27,_guardDue,_bankSweepChangedPure,_errWho};")();
  const a = S._vacCellPlan27('=AO86', 21250, 0, 6375, '=F86', 'F86');
  const b = S._vacCellPlan27('', 21000, 0, 1050, '', 'F40');
  const c = S._vacCellPlan27('=AO86-6375', 14875, -6375, 6375, '=F86+6375', 'F86');
  const d = S._vacCellPlan27('=AO86-6375', 14875, -6375, 3000, '=F86+6375', 'F86');
  const e = S._vacCellPlan27('=AO86', 14875, -6375, 3000, '', 'F86');
  const f = S._vacCellPlan27('=21000-1050', 19950, -1050, 0, '', 'F40');
  const g = S._vacCellPlan27('=AO86', 21250, 0, 500, '=AO86', 'F86');
  check('Знижки 2027 v7.724', 'формула − D; число → =V−D; N+1 «=F86» → «+D»; повтор — нічого; інша сума — хвіст замінюється; чужа формула — конфлікт; скасування; N+1 не на цю клітинку — не чіпаємо',
    [a.formula + '|' + a.nextFormula, b.formula + '|' + b.nextFormula, String(c.write), d.formula + '|' + d.nextFormula, String(e.conflict), String(f.formula), g.nextFormula],
    ['=AO86-6375|=F86+6375', '=21000-1050|', 'false', '=AO86-3000|=F86+3000', 'true', '=21000', '']);
  check('Гарантії v7.724', 'наступна пачка — коли настав час', [S._guardDue('', 10), S._guardDue('5', 10), S._guardDue('15', 10)], [false, true, false]);
  const H = ['invoice_id','статус','стаття (з підпису)','сума','локація','created_at'];
  const v = [H, ['1','розпізнано','КАНЦ','100','Пуща','5'], ['2','розпізнано','ХОЗ','50','Оранж','5']];
  const sigs = {}, s1 = S._bankSweepChangedPure(v, H, {'Пуща':1,'Оранж':1}, 0, {}, sigs, 1000);
  const prev = {'Пуща':{sig:sigs['Пуща'], at:900}, 'Оранж':{sig:sigs['Оранж'], at:900}};
  v[2][3] = '70';
  const s2 = S._bankSweepChangedPure(v, H, {'Пуща':1,'Оранж':1}, 0, prev, {}, 1000), s3 = S._bankSweepChangedPure(v, H, {'Пуща':1}, 0, prev, {}, 900 + 6 * 3600000);
  check('Бюджети v7.724', 'перший прохід — усі; далі лише локація зі зміною; через 6 год — повна перевірка локації', [Object.keys(s1).sort().join(','), Object.keys(s2).join(','), Object.keys(s3).join(',')], ['Оранж,Пуща', 'Оранж', 'Пуща']);
  check('Журнал помилок v7.724', 'хто й локація', [S._errWho({id:5, role:'director', loc:'Пуща', name:'Олена'}, {req:1, loc:'Пуща'}).who, S._errWho(null, null).who, S._errWho(null, {req:1, actorId:'7', loc:'Оранж'}).loc, S._errWho({id:1, role:'cfo', cli:true}, {req:1}).who],
    ['Олена (director)', 'система (тригер)', 'Оранж', 'id 1 (cfo) · термінал']);
  check('Кеш звірки v7.724', 'getCatPending/getOpexPending/getRcPending/bankStatus — 5 хв, скидає будь-який запис', [/getCatPending:\s*\{ttl: 300,\s*ver: \['anyw'\]\}/.test(src), /bankStatus:\s*\{ttl: 300/.test(src), /\['anyw',\s*\/\.\/\]/.test(src)], [true, true, true]);
  check('addGrowth v7.724', '11 колонок', /item\.by, item\.at, '\[\]', ''\]\]/.test(src), true);
}

// ── v7.725: немає знижки — не пишемо; межа колонок за розкладом (Школа 228 — до CG); позиція гарантії після кожної локації ──
{
  const S = new Function(varLine('PAY_MAX_COL') + '\n' + ['_vacCellPlan27','_payMaxCol','_guardTry'].map(fn).join('\n') + "\nreturn {_vacCellPlan27,_payMaxCol,_guardTry};")();
  const a = S._vacCellPlan27('', 0, 0, 0, '', 'F194'), b = S._vacCellPlan27('=AO86', 21250, 0, 0, '=F86', 'F86'), c = S._vacCellPlan27('', 21000, 0, 1050, '', 'F37');
  check('Знижки 2027 v7.725', 'немає знижки і не було — клітинку не чіпаємо; є знижка — «=ціна−знижка»', [a.write, b.write, c.formula], [false, false, '=21000-1050']);
  check('Межа колонок v7.725', '5 колонок — BJ (62); Школа 228, 7 колонок — CG (85)', [S._payMaxCol(5), S._payMaxCol(7), S._payMaxCol(0)], [62, 85, 62]);
  const st = {};
  check('Гарантії v7.725', 'локація, що двічі обірвала запуск, — пропуск на третій', [S._guardTry(st, 'A'), S._guardTry(st, 'A'), S._guardTry(st, 'A'), S._guardTry(st, 'B')], [false, false, true, false]);
  check('Гарантії v7.725', 'позиція зберігається після кожної локації; продовження заплановане до початку пачки', [/st\.pos = i \+ 1;[^\n]*\n\s*props\.setProperty\(_VAC_GUARD_KEY/.test(fn('_vacGuardRunBatch')), /GUARD_NEXT_EXP', String\(Date\.now\(\) \+ 8/.test(fn('_expGuardRunBatch'))], [true, true]);
  check('Реєстр 2027 v7.725', 'діти реєстру у 2027 — звичайним шляхом', /_ymT >= PROMO_START_YM && !_y27/.test(fn('exportVacationDiscountToPayments')), true);
}

// ── v7.726: київські дати карток; ліміти відсутностей у бекенді; «Оплати-Рік» після внесення; дашборд боргів ──
{
  const KY = {formatDate: (d, tz, f) => { const p = new Intl.DateTimeFormat('en-CA', {timeZone:'Europe/Kyiv', year:'numeric', month:'2-digit', day:'2-digit', hour:'2-digit', minute:'2-digit', second:'2-digit', hour12:false}).formatToParts(d);
    const g = (t) => p.find((x) => x.type === t).value, h = g('hour') === '24' ? '00' : g('hour');
    return f === 'HH:mm:ss' ? h + ':' + g('minute') + ':' + g('second') : g('year') + '-' + g('month') + '-' + g('day'); }};
  const D = new Function('Utilities', [varLine('_ISO_TS_RE'), fn('_kyivDateCell'), fn('_clientsKyivDates'), fn('_kyivDateIn'), fn('_promoISO'), 'return {_kyivDateCell,_clientsKyivDates,_kyivDateIn,_promoISO};'].join('\n'))(KY);
  check('Дати карток v7.726', '«…T22:00Z» = київська дата; дата з часом — як є; рядок дати — як є',
    [D._kyivDateCell('2026-11-30T22:00:00.000Z'), D._kyivDateCell('2026-09-14T21:00:00.000Z'), D._kyivDateCell('2026-11-30T10:15:00.000Z'), D._kyivDateCell('2026-11-30'), D._kyivDateCell(new Date('2026-11-29T22:00:00.000Z')), D._promoISO('2026-11-30T22:00:00.000Z'), D._kyivDateIn('2026-11-30'), D._kyivDateIn('2026-11-29T22:00:00.000Z')],
    ['2026-12-01', '2026-09-15', '2026-11-30T10:15:00.000Z', '2026-11-30', '2026-11-30', '2026-12-01', '2026-11-30', '2026-11-30']);
  check('Дати карток v7.726', 'getClients (compact і обʼєкти) і getClientCard — київська дата',
    [D._clientsKyivDates({ok:true, headers:['a','b'], rows:[['2026-11-30T22:00:00.000Z', 5]]}).rows[0], D._clientsKyivDates({ok:true, data:{x:'2026-10-04T21:00:00.000Z'}}).data.x, D._clientsKyivDates({ok:true, data:[{x:'2026-10-04T21:00:00.000Z'}]}).data[0].x],
    [['2026-12-01', 5], '2026-10-05', '2026-10-05']);
  check('Дати карток v7.726', 'маршрути getClients/getClientCard і saveClient — через київську дату',
    [/_clientsKyivDates\(_groupCanonRows\(getClients\(e\.parameter/.test(src), /_clientsKyivDates\(_groupCanonRows\(getClientCard/.test(src), /\['bday','contractDate','adaptDate','terminationDate'\]\.forEach\(function\(k\)\{ if \(data\[k\]\) data\[k\] = _kyivDateIn/.test(fn('saveClient'))], [true, true, true]);

  const A = new Function([varLine('ABS_SICK_WEEKS_LIMIT'), '\nfunction _pad2v(n){ return (n < 10 ? "0" : "") + n; }', fn('_vacParseISO'), fn('_vacISOof'), fn('_vacContractISO'), fn('_vacContractYear'), fn('_absActive'), fn('_absWorkDays'), fn('_absSickWeeks'), fn('_absValidateNew'), 'return {_absValidateNew};'].join('\n'))();
  const old = [{id:'s1', type:'sick', from:'2025-10-06', to:'2025-10-24', workDays:15, status:'done'},
               {id:'v1', type:'vacation', from:'2026-01-01', to:'2026-01-05', status:'done'}, {id:'v2', type:'vacation', from:'2026-01-01', to:'2026-01-05', status:'done'}];
  const OJ = JSON.stringify(old), CD = '2025-09-15';
  const ok1 = A._absValidateNew(old.concat([{id:'s2', type:'sick', from:'2026-10-05', to:'2026-10-16', workDays:10, status:'pending'}]), OJ, CD);   // наступний договірний рік
  const er1 = A._absValidateNew(old.concat([{id:'s2', type:'sick', from:'2026-03-02', to:'2026-03-13', workDays:10, status:'pending'}]), OJ, CD);  // 3 + 2 > 4
  const er2 = A._absValidateNew(old.concat([{id:'v3', type:'vacation', from:'2026-06-01', to:'2026-06-05', status:'pending'}, {id:'v4', type:'vacation', from:'2026-06-01', to:'2026-06-05', status:'pending'}]), OJ, CD);
  const er3 = A._absValidateNew(old.concat([{id:'v3', type:'vacation', from:'2026-06-01', to:'2026-06-10', status:'pending'}, {id:'v4', type:'vacation', from:'2026-06-08', to:'2026-06-12', status:'pending'}]), OJ, CD);
  const ok2 = A._absValidateNew(old, OJ, CD);   // старі дублі не блокують збереження
  const ok3 = A._absValidateNew(old.concat([{id:'s2', type:'sick', from:'2026-03-02', to:'2026-03-13', workDays:10, status:'rejected'}]), OJ, CD);
  const ok4 = A._absValidateNew([{id:'v5', type:'vacation', from:'2026-07-01', to:'2026-07-31', status:'pending'}, {id:'s5', type:'sick', from:'2026-07-06', to:'2026-07-10', workDays:5, status:'pending'}], '[]', CD);
  check('Відсутності в бекенді v7.726', 'лікарняний ≤ 4 тижні за ДОГОВІРНИЙ рік; дубль/перетин того ж типу — відмова; старі дублі, відхилені й різні типи — не блокують',
    [ok1, /ліміт 4 тижнів/.test(er1), /дубль/.test(er2), /перетинається/.test(er3), ok2, ok3, ok4], ['', true, true, true, '', '', '']);
  const nd = (t, o, cd) => A._absValidateNew([{id:'n1', type:t, from:'2026-07-06', to:'2026-07-10', workDays:5, status:'pending'}], JSON.stringify(o || []), cd);
  check('Без дати договору v7.815', 'нова відпустка / лікарняний без дати — відмова; з датою — так; стара відмітка й скасування не блокують картку',
    [/немає дати договору/.test(nd('vacation', [], '')), /немає дати договору/.test(nd('sick', [], '')), nd('vacation', [], CD), nd('sick', [], CD),
     nd('vacation', [{id:'n1', type:'vacation', from:'2026-07-06', to:'2026-07-10', status:'done'}], ''),
     A._absValidateNew([{id:'n1', type:'vacation', from:'2026-07-06', to:'2026-07-10', status:'cancelled'}], '[]', ''),
     nd('vacation', [{type:'vacation', from:'2026-07-06', to:'2026-07-10'}], ''), nd('vacation', [{from:'2026-07-06', to:'2026-07-10', days:5}], '')], [true, true, '', '', '', '', '', '']);
  check('Відсутності в бекенді v7.726', 'saveClient перевіряє перед записом', /_absValidateNew\(data\.absences, _oldAbs, data\.contractDate\);\s*\n\s*if \(_absErr\) return \{ok:false, code:'ABS_LIMIT'/.test(fn('saveClient')), true);

  check('Оплати-Рік v7.726', 'звірка позначає локацію; перезбір після reconcileApply/rcPendApply і на invoiceQueueTick',
    [/if \(written > 0\)\{ try \{ if \(typeof _payYrDirty === 'function'\) _payYrDirty\(loc\);/.test(fn('_reconcileApplyCore')), /_PAY_YR_FLUSH_ACTIONS\[body\.action\] && !result\.dryRun\)\{ try \{ result\.yearly = _payYrFlush\(3\)/.test(src), /_payYrFlush\(2\)/.test(fn('invoiceQueueTick')), /_subLocsOfHost\(host\)/.test(fn('_payYrFlush'))],
    [true, true, true, true]);

  const CH = path.join(__dirname, '..', '..', 'clients.html');
  if (fs.existsSync(CH)){
    const h = fs.readFileSync(CH, 'utf8');
    const hf = (name) => { const i = h.indexOf('\nfunction ' + name + '('); if (i < 0) throw new Error('clients.html: ' + name); let d = 0; for (let k = h.indexOf('{', i); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(i, k + 1); } };
    const F = new Function(['var SICK_WEEKS_LIMIT=4;', hf('pd'), hf('getContractYear'), hf('_ymdLocal'), hf('_sickWeeksOf'), hf('_sickWeeksUsedInContractYear'), hf('_absDupMsg'), 'return {getContractYear,_sickWeeksUsedInContractYear,_absDupMsg};'].join('\n'))();
    const c = {contractDate:'2025-09-15', absences:[{id:'s1', type:'sick', from:'2025-10-06', to:'2025-10-24', workDays:15, status:'done'}, {id:'s0', type:'sick', from:'2025-03-03', to:'2025-03-21', workDays:15, status:'done'}]};
    check('Форма v7.726', 'договірний рік — без зсуву на день; лікарняний рахується за договірний рік; дубль і при редагуванні',
      [JSON.stringify(F.getContractYear('2025-09-15', '2026-03-02')), F._sickWeeksUsedInContractYear(c, '2026-03-02', null), F._sickWeeksUsedInContractYear(c, '2026-10-05', null),
       /перетинається/.test(F._absDupMsg({absences:[{id:'a', type:'vacation', from:'2026-01-01', to:'2026-01-10'}, {id:'b', type:'vacation', from:'2026-02-01', to:'2026-02-05'}]}, 'vacation', '2026-01-05', '2026-01-12', 'b')),
       F._absDupMsg({absences:[{id:'a', type:'vacation', from:'2026-01-01', to:'2026-01-10'}]}, 'vacation', '2026-01-01', '2026-01-12', 'a')],
      ['{"from":"2025-09-15","to":"2026-09-14"}', 3, 0, true, '']);
    check('Дашборд боргів v7.726', 'Зібрано = навч + допи + вступний місяця; джерело — «Оплати-Рік»; Школа Кар\'єрна — з Кар\'єрною',
      [/totalCollected\+=\(ch\.factStudy\|\|0\)\+\(ch\.factExtra\|\|0\)\+\(ch\.factEntryMonth\|\|0\)/.test(h), /factEntry:fvY,factEntryMonth:fvM,factExtra:fe,factTotal:fs\+fe\+fvM/.test(h), /var GSRC=_yrOk\?S\._debtGrp:S\.groups;/.test(h), /_DEBT_HOST=\{"Школа Кар'єрна":"Кар'єрна"\}/.test(h)],
      [true, true, true, true]);
  }
}

// ── v7.727: розірвання 1-го числа — місяць розірвання не нараховується ──
{
  const P = new Function(fn('_payTermFirstMonth') + '\nreturn _payTermFirstMonth;')();
  check('Розірвання v7.727', '1-го числа — обнуляємо з місяця розірвання; інакше — з наступного', [P('2026-12-01'), P('2026-11-30'), P('2026-10-15')], [12, 12, 11]);
  check('Розірвання v7.727', 'payTermination — через правило і без заморожених місяців', [/_payTermFirstMonth\(end\)/.test(fn('payTermination')), /_isMonthClosed\(y, m\)\) continue;/.test(fn('payTermination'))], [true, true]);
}

// ── v7.729: рахунки ФОП директорів «Лише фінанси» — поза автовнесенням і списками ──
{
  const F = new Function([fn('_reqFinOnly'), fn('_reqDropFinOnly'), 'return {_reqFinOnly, _reqDropFinOnly};'].join('\n'))();
  const v = [['Локація','Тип'], ['Осокорки','Оплата за навчання'], ['Осокорки','Лише фінанси (рахунок ФОП директора)'], ['Бігова','лише  Фінанси']];
  check('ФОП директорів v7.729', 'рядки «Лише фінанси» відкидаються, заголовок і решта лишаються', [F._reqDropFinOnly(v).length, F._reqFinOnly(v[1]), F._reqFinOnly(v[2])], [2, false, true]);
  check('ФОП директорів v7.729', 'усі читачі реквізитів відкидають «Лише фінанси», крім залишків', [
    /_reqDropFinOnly\(sh \? sh\.getDataRange\(\)\.getValues\(\) : \[\]\)/.test(fn('_rcReqValues')),
    /_rcLocAccounts\(_rcReqValuesAll\(\)\)/.test(fn('getBankBalances')),
    /_reqFinOnly\(d\[r\]\)/.test(fn('_invIbanLocs')), /_reqFinOnly\(data\[r\]\)/.test(fn('_resolveAccountByIban')),
    /_reqFinOnly\(vals\[r\]\)/.test(fn('_getInvoiceRequisites')), /_reqFinOnly\(r\)/.test(fn('_recDayData')), /_reqFinOnly\(r\)/.test(fn('resolveIbanLocs'))], [true, true, true, true, true, true, true]);
}

// ── v7.731: роль Legal — лише перегляд, без ЗП і звірок ──
{
  const L = new Function([varLine('LEGAL_GET_DENY_RE'), varLine('LEGAL_EMP_FIELDS'), fn('_legalPostAllowed'), fn('_legalEmp'), 'return {_legalPostAllowed, _legalEmp, LEGAL_GET_DENY_RE};'].join('\n'))();
  check('Legal v7.731', 'POST: лише читання, пароль і картка локації', [L._legalPostAllowed({action:'getClients'}), L._legalPostAllowed({action:'saveClient'}), L._legalPostAllowed({action:'updatePassword'}), L._legalPostAllowed({action:'saveLocationCard'}), L._legalPostAllowed({action:'getRcPending'}), L._legalPostAllowed({action:'setLocPaymentBudget'})], [true, false, true, true, false, false]);
  check('Legal v7.731', 'GET заборонені: звірки, ЗП, контроль, розклад', ['getFillStatus','getRcPending','salaryReconcileRows','getSalaryData','getDaySchedule','getClients','getEmployees','getPaymentsYearly'].map(a => L.LEGAL_GET_DENY_RE.test(a)), [true,true,true,true,true,false,false,false]);
  const e = L._legalEmp({last:'А', first:'Б', pos:'вихователь', loc:'Пуща', phone:'1', email:'x', rate:20000, workCond:'ФОП', calcModel:'місяць', ipn:'123', passport:'АА', card:'4444'});
  check('Legal v7.731', 'співробітник — без ставки, ІПН, паспорта, картки', [e.rate, e.ipn, e.passport, e.card, e.workCond, e.calcModel, e.last, e.phone], [undefined, undefined, undefined, undefined, undefined, undefined, 'А', '1']);
}

// ── v7.712: залишки ПриватБанку для дашборду «💰 Фінанси» ──
if (src.indexOf('\nfunction _bankBalTree(') >= 0){
  const B = new Function('trim', [varLine('BANK_BAL_NOLOC'), fn('_bankBalRows'), fn('_bankRawJson'), fn('_bankBalIsCredit'), fn('_bankAccKind'), fn('_bankName'), fn('_bankRawObj'), fn('_bankRawExtra'), fn('_bankBalTree'), fn('_bankCreditView'), 'return {_bankBalRows, _bankBalTree, _bankCreditView, _bankAccKind, _bankRawExtra};'].join('\n'))(env.trim);
  const toks = {a:{label:'ТОВ Соломенка', accounts:{UA1:'СОЛОМЕНКА', UA2:'СОЛОМЕНКА', UA9:'Офіс'}}, b:{label:'ФОП Корнієнко', accounts:{UA3:'ФОП'}}};
  const resp = {a:{ok:true, balances:[{acc:'UA1', balanceOut:'1000.50', currency:'UAH', nameACC:'СОЛОМЕНКА'}, {acc:'UA2', balanceOut:'200', currency:'UAH'}, {acc:'UA5', balanceOut:'10', currency:'USD'}]},
                b:{ok:false, error:'HTTP 401'}};
  const rows = B._bankBalRows(toks, resp, '11.12.2026', '11.12.2026 10:00');
  check('Залишки v7.712: рядки з відповіді банку', 'з відповіддю — сума; рахунок токена без відповіді і токен з помилкою — порожньо + помилка (не 0)',
    rows.map((r) => [r[0], r[2], r[3], !!r[7]]),
    [['UA1', 1000.5, 'UAH', false], ['UA2', 200, 'UAH', false], ['UA5', 10, 'USD', false], ['UA9', '', 'UAH', true], ['UA3', '', 'UAH', true]]);
  const accs = {UA1:{loc:'Голосієво', org:'ТОВ «Мандаринка»'}, UA2:{loc:'Позняки', org:'ТОВ «Мандаринка»'}, UA3:{loc:'Пуща', org:'ФОП Корнієнко'}};
  const t = B._bankBalTree(rows, accs);
  const E = {}; t.entities.slice().sort((x, y) => x.name.localeCompare(y.name, 'uk')).forEach((e) => { E[e.name] = {total:e.total, err:e.err, locs:e.locs.map((l) => l.loc + ':' + l.total + (l.err ? '⚠️' : ''))}; });
  check('Залишки v7.712: мережа → юрособа → локація', 'сума лише UAH з даними; помилка рахується окремо (не нуль); рахунок без реквізитів — юрособа інших рахунків токена, «Без локації» в кінці',
    {total:t.total, errors:t.errors, at:t.at, E},
    {total:1200.5, errors:2, at:'11.12.2026 10:00', E:{'ТОВ «Мандаринка»':{total:1200.5, err:1, locs:['Голосієво:1000.5', 'Позняки:200', '🏢 Без локації (офіс / службовий):0⚠️']},
      'ФОП Корнієнко':{total:0, err:1, locs:['Пуща:0⚠️']}}});
  check('Залишки v7.712: доступ і маршрути', 'лише CFO (засновнику — ні); GET getBankBalances, POST bankBalancesRefresh; нічне оновлення в bankNightly',
    {cfo:/!a\.founder && !a\.ceo && _roleKey\(a\.role\) !== 'ceo' && _bankCfo\(a\.id\)/.test(fn('_bankBalOk')), get:/action === 'getBankBalances'/.test(src), post:/body\.action === 'bankBalancesRefresh'/.test(src), night:/_bankBalRefresh\(\)/.test(fn('_bankNightly__impl'))},
    {cfo:true, get:true, post:true, night:true});
  const cr = B._bankBalTree([['UA723052990000026000046205925', '', 34000, 'UAH', '', 'a', 'T', ''], ['UA163052990000020634016232077', '', -3590000, 'UAH', '', 'a', 'T', ''],
    ['UA603052990000020689030134753', '', -7267.96, 'UAH', '', 'a', 'T', ''], ['UA553052990000026077000146655', '', -2927.58, 'UAH', '', 'a', 'T', ''], ['UA093052990000026009020150031', '', -543571.47, 'UAH', '', 'a', 'T', '']], {});
  check('Залишки v7.713: кредитні рахунки окремо', '2063/2068/2607 — не в залишку, окремо «кредити»; від\'ємний 2600 (овердрафт) — у залишку',
    {total:cr.total, credit:cr.credit, ent:cr.entities[0].credit}, {total:-509571.47, credit:-3600195.54, ent:-3600195.54});
  // v7.753: кредити й овердрафти окремо
  check('Кредити v7.753: тип рахунку з IBAN', '2063 — тіло; 2068/2069/2607/2627 — відсотки; 2600/2604 — поточний',
    ['UA163052990000020634016232077', 'UA603052990000020689030134753', 'UA313052990000020685006232768', 'UA553052990000026077000146655', 'UA093052990000026009020150031', 'UA123052990000026043000118706', 'UA003052990000020671000000001'].map(B._bankAccKind),
    ['loan', 'interest', 'interest', 'interest', 'current', 'current', 'loan']);
  check('Кредити v7.753: сирі поля банку', 'ліміт і дата — лише якщо банк віддав; поля без них — нічого не вигадуємо; рядок зберігає JSON відповіді',
    {lim:B._bankRawExtra('{"acc":"UA1","creditLimit":"-50000.00","date_close_acc":"01.06.2027"}'), none:B._bankRawExtra('{"acc":"UA1","balanceOut":"-5","atp":"T","date_close_acc":""}'),
     due:B._bankRawExtra('{"repayDate":"15.01.2027"}').due, raw:B._bankBalRows({a:{label:'T', accounts:{}}}, {a:{ok:true, balances:[{acc:'UA1', balanceOut:'1', atp:'T', x:{y:1}}]}}, 'd', 'a')[0][8]},
    {lim:{lim:50000, due:'', close:'01.06.2027'}, none:{lim:null, due:'', close:''}, due:'15.01.2027', raw:'{"acc":"UA1","balanceOut":"1","atp":"T"}'});
  const rr = (iban, bal, tok, raw) => [iban, '', bal, 'UAH', '', '19.12.2026 03:10', tok, '', raw || ''];
  const tr = B._bankBalTree([
    rr('UA723052990000026000046205925', 34000, 'S'), rr('UA163052990000020634016232077', -3590000, 'S'), rr('UA313052990000020685006232768', -36401.25, 'S'),
    rr('UA883052990000020634046217846', 0, 'S'), rr('UA093052990000026009020150031', -543571.47, 'M', '{"creditLimit":"600000"}'), rr('UA553052990000026077000146655', -5343.45, 'M'),
    rr('UA143052990000026003010120345', -30072.86, 'F'), rr('UA223052990000026001010120345', 1000, 'F')], {});
  const cv = B._bankCreditView(tr);
  check('Кредити v7.753: таблиці й підсумки', 'тіло й відсотки окремо, нульові кредити не показуємо; овердрафт — ліміт лише з банку (інакше null → «—»); власні кошти — лише додатні поточні',
    {loans:cv.loans.map((r) => [r.org, r.kind, r.debt, r.interest, r.bank]), ods:cv.overdrafts.map((r) => [r.org, r.limit, r.used, r.avail]), T:cv.totals,
     org:cv.byOrg.map((o) => [o.org, o.own, o.loanDebt, o.interest, o.odUsed, o.odLimit]), fields:tr.fields},
    {loans:[['M', 'interest', null, 5343.45, 'ПриватБанк'], ['S', 'loan', 3590000, null, 'ПриватБанк'], ['S', 'interest', null, 36401.25, 'ПриватБанк']],
     ods:[['M', 600000, 543571.47, 56428.53], ['F', null, 30072.86, null]],
     T:{loanDebt:3590000, interest:41744.7, odUsed:573644.33, odLimit:600000, odAvail:56428.53, own:35000, net:tr.total, zeroLoans:1},
     org:[['S', 34000, 3590000, 36401.25, 0, null], ['M', 0, 0, 5343.45, 543571.47, 600000], ['F', 1000, 0, 0, 30072.86, null]], fields:['creditLimit']});
  const fd = fs.readFileSync(path.join(__dirname, '..', '..', 'fin_dash.js'), 'utf8');
  check('Кредити v7.753: віддає getBankBalances, рендер у «💰 Фінанси»', 'credits у відповіді (перегляд — CFO і засновник); фронт: кредити, овердрафти, по юрособах, «—» для відсутнього; новий кеш-ключ',
    {api:/t\.credits = _bankCreditView\(t\)/.test(fn('getBankBalances')), view:/_bankBalView\(p\)/.test(fn('getBankBalances')), hdr:/'Поля банку'/.test(src),
     ui:['Кредити', 'Овердрафти', 'Юрособи', 'Локації', 'Дата погашення', 'Доступно', 'Ліміт'].every((x) => fd.indexOf(x) >= 0),
     ver:/fin_dash\.js\?v=7\.(75[4-9]|7[6-9]\d)/.test(fs.readFileSync(path.join(__dirname, '..', '..', 'index.html'), 'utf8')), d1900:/Number\(m\[1\]\) > 1900/.test(fd) && /realDate\(a\.close\)/.test(fd)},
    {api:true, view:true, hdr:true, ui:true, ver:true, d1900:true});
}

// ── v7.754: «💰 Фінанси» — плитки клікаються, дерево мережа → юрособа → локація → рахунок; овердрафти й кредити по рахунках ──
{
  const fd = fs.readFileSync(path.join(__dirname, '..', '..', 'fin_dash.js'), 'utf8');
  const i = fd.indexOf('var BAL = null'), j = fd.indexOf('async function balLoad');
  const els = {}, $ = (id) => els[id] || (els[id] = {innerHTML:'', textContent:''});
  const esc = (x) => String(x == null ? '' : x).replace(/[&<>"]/g, (c) => ({'&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;'}[c]));
  const acc = (iban, bal, kind, extra) => Object.assign({iban, name:'', bal, cur:'UAH', at:'19.12.2026 14:41', err:'', kind}, extra || {});
  const BALD = {ok:true, total:-509571.47 + 1000, errors:0, at:'19.12.2026 14:41', fields:['acc', 'balanceOut', 'date_close_acc'], entities:[
    {name:'ЗО Мандаринка', locs:[{loc:"Школа Кар'єрна", accounts:[acc('UA093052990000026009020150031', -543571.47, 'current')]},
      {loc:'🏢 Без локації (офіс / службовий)', accounts:[acc('UA553052990000026077000146655', -5343.45, 'interest', {close:'01.01.1900 00:00:00'}), acc('UA723052990000026000046205925', 34000, 'current')]}]},
    {name:'ТОВ СОЛОМЕНКА', locs:[{loc:'🏢 Без локації (офіс / службовий)', accounts:[acc('UA163052990000020634016232077', -3590000, 'loan'), acc('UA883052990000020634046217846', 0, 'loan')]}]},
    {name:'ФОП Мельніченко', locs:[{loc:'Позняки', accounts:[acc('UA143052990000026003010120345', -30072.86, 'current'), acc('UA223052990000026001010120345', 1000, 'current')]}]}]};
  const F = new Function('$', 'esc', 'D0', fd.slice(i, j) + '\nBAL = D0; return {balRender, balClick, get BT(){ return BT; }, BOPEN};')($, esc, BALD);
  const txt = () => els.balBody.innerHTML.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
  const ev = (attrs) => ({target:{closest:(sel) => { if (sel === '[data-t]') return attrs.t ? {dataset:{t:attrs.t}} : null;
    if (sel === 'button[data-x]') return attrs.x != null ? {dataset:{x:attrs.x}} : null; if (sel === 'tr[data-o]') return attrs.o ? {dataset:{o:attrs.o}} : null; return null; }}});
  F.balRender(); const t0 = txt();
  F.balClick(ev({t:'od'})); const od = txt();
  F.balClick(ev({t:'cred'})); const cr = txt();
  F.balClick(ev({o:'cred||ТОВ СОЛОМЕНКА'})); const crClosed = txt();
  F.balClick(ev({t:'loc'})); const loc0 = txt(); F.balClick(ev({x:'1'})); const locAll = txt();
  check('Фінанси v7.754: плитки й дерево до рахунку', 'плитки клікаються; овердрафти й кредити — кожен рахунок окремим рядком (одразу розгорнуто); клік на юрособу згортає; «Розгорнути все» — до рахунків; 01.01.1900 — «—»; нульовий кредит не показано',
    {tiles:['Залишок на рахунках', 'Кредити', 'Овердрафти', 'Юрособи', 'Локації'].every((x) => t0.indexOf(x) >= 0) && /data-t="od"/.test(els.balBody.innerHTML),
     od:[/Школа Кар'єрна \(1 рах\.\)/.test(od), od.indexOf('UA093052990000026009020150031') >= 0, od.indexOf('543 571,47') >= 0, od.indexOf('UA143052990000026003010120345') >= 0, /Разом по мережі 573 644,33 ₴ — —/.test(od)],
     cred:[cr.indexOf('UA163052990000020634016232077') >= 0, cr.indexOf('UA553052990000026077000146655') >= 0, cr.indexOf('UA883052990000020634046217846') < 0, cr.indexOf('1900') < 0, /Ще 1 кредитних/.test(cr), cr.indexOf('ПриватБанк') >= 0],
     toggle:crClosed.indexOf('UA163052990000020634016232077') < 0 && crClosed.indexOf('ТОВ СОЛОМЕНКА') >= 0,
     loc:[loc0.indexOf('UA143052990000026003010120345') < 0, locAll.indexOf('UA143052990000026003010120345') >= 0, /Позняки .*ФОП Мельніченко/.test(locAll)], bt:F.BT},
    {tiles:true, od:[true, true, true, true, true], cred:[true, true, true, true, true, true], toggle:true, loc:[true, true, true], bt:'loc'});
  const sw = fs.readFileSync(path.join(__dirname, '..', '..', 'sw.js'), 'utf8');
  check('Фінанси v7.754: клік і кеш', 'обробник кліку — плитки / рядки / кнопки; плитки з клавіатури; кеш сервіс-воркера оновлено (інакше лишається стара сторінка)',
    {click:/\$\('balBody'\)\.onclick = balClick/.test(fd), key:/onkeydown/.test(fd), cache:/mkids-cache-v7\.(75[4-9]|7[6-9]\d|[89]\d\d)/.test(sw)}, {click:true, key:true, cache:true});
}

// ── v7.755: «🔴 Боржники» — ПІБ до 18 символів; «🛡 Захист CFO» — черга, звіт 09:00 особисто CFO, кнопка «Записати суму експорту» ──
if (src.indexOf('\nfunction _xProtRows(') >= 0){
  const esc = (x) => String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const N = new Function('_htmlEsc', [varLine('_APOSTROPHES'), varLine('BANK_NAME_MAX'), varLine('INV_TG_MAX'), varLine('BANK_DEBT_LIST_MIN'), ...['_bankShortName', '_bankInt', '_bankPadR', '_bankPadL', '_bankCode', '_bankKids', '_bankChunks', '_bankDebtParts', '_dopAnKid', '_nameFold', '_nameFoldTight', '_journalNormName', '_lat2cyr', '_bankDebtGroups', '_bankDebtorsTexts'].filter((n) => src.indexOf('\nfunction ' + n + '(') >= 0).map(fn),
    'return {_bankShortName, _bankDebtorsTexts};'].join('\n'))(esc);
  check('Боржники v7.755: довгі ПІБ', 'до 18 символів — як є; довше → «Прізвище І.»; одне слово — обрізано',
    ['Вовкотруб Олена', 'Скрипка-Петренко Артем', 'Абраменко Тимофій', 'Островський Тимур Олегович', 'Дуже-Довге-Прізвище-Одне'].map((x) => N._bankShortName(x)),
    ['Вовкотруб Олена', 'Скрипка-Петренко А.', 'Абраменко Тимофій', 'Островський Т.', 'Дуже-Довге-Прізви…']);
  const t = N._bankDebtorsTexts('Осокорки', 'грудень', [{name:'Островський Тимур', navch:{debt:25500}, dop:{debt:4700}}, {name:'Скрипка-Петренко Артем', dop:{debt:350}}], [{name:'Скрипка-Петренко Артем', fee:19500, paid:0}], '21.12', 'листопад')[0];
  const codes = (t.match(/<code>[^<]*<\/code>/g) || []).map((c) => c.slice(6, -7));
  check('Боржники v7.755: вигляд Осокорки', 'колонка імені без повного «Скрипка-Петренко Артем»; суми вирівняні; рядки не ширші за 30 символів (було 33 — переносилось)',
    {short:codes.some((c) => c.indexOf('2. Скрипка-Петренко А.') === 0), full:t.indexOf('Скрипка-Петренко Артем') >= 0, w:Math.max(...codes.map((c) => c.length)) <= 30, same:new Set(codes.map((c) => c.length)).size},
    {short:true, full:false, w:true, same:1});
  const X = new Function('_htmlEsc', '_bankInt', ['_xProtRows', '_xProtMerge', '_xProtPending', '_xProtNum', '_xProtWasText', '_xProtDigestMsgs'].map(fn).join('\n') + '\nreturn {_xProtRows, _xProtMerge, _xProtPending, _xProtDigestMsgs};')(esc, (n) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' '));
  const id = (k) => 'id' + k.length + k.slice(-3);
  const r1 = X._xProtRows('Salary, допи', 'Пуща', 'Пуща 2027', [{cell:'F12', name:'Англійська', was:5000, would:6000}, {cell:'F12', name:'Англійська', was:5000, would:6500}, {cell:'F13', name:'Шахи', was:'=CF!G3/2 (1200)', would:1500}],
    {ssId:'SS', sheet:'Salary', jk:'salary', jy:2027, jm:1}, id, '21.12.2026 08:00');
  const m1 = X._xProtMerge([], r1), p1 = X._xProtPending(m1.rows);
  const sent = m1.rows.map((r) => { const q = r.slice(); q[15] = String(q[8]) + '→' + Number(q[9]); return q; });
  const m2 = X._xProtMerge(sent, X._xProtRows('Salary, допи', 'Пуща', 'Пуща 2027', [{cell:'F12', name:'Англійська', was:5000, would:6500}, {cell:'F13', name:'Шахи', was:'=CF!G3/2 (1200)', would:1700}], {ssId:'SS', sheet:'Salary', jk:'salary', jy:2027, jm:1}, id, '22.12.2026 08:00'));
  const pay = X._xProtRows('Payment, допи', 'Пуща', 'Payment 2027', [{cell:'K7', name:'Іваненко Іван', month:2, was:4000, would:4300, sum:300}], {ssId:'P', sheet:'Лист1', jk:'payment', jy:2027}, id, 'x')[0];
  const dg = X._xProtDigestMsgs(p1, '21.12');
  check('Захист CFO v7.755: черга й ранковий звіт', 'одна клітинка — лише остання сума; надіслане з тими ж сумами не повторюється, змінене — знову; Payment — місяць і сума журналу з пункту; кнопка на кожну клітинку',
    {n:m1.rows.length, last:m1.rows[0][9], pend:p1.length, again:X._xProtPending(m2.rows).map((r) => r[6] + ':' + r[9]), unchanged:m2.changed,
     pay:[pay[10], pay[11], pay[12], pay[13]], btn:dg[0].keyboard.map((k) => k[0].callback_data), txt:/зараз <b>1 200 \(формула =CF!G3\/2\)<\/b>, експорт дав би <b>1 500<\/b>/.test(dg[0].text) && dg[0].text.indexOf('Пуща') > 0,
     done:X._xProtPending([Object.assign(m1.rows[0].slice(), {16:'записано 21.12 09:05'})]).length},
    {n:2, last:6500, pend:2, again:['F13:1700'], unchanged:1, pay:['payment', 2027, 2, 300], btn:['xp|' + id('SS|Salary|F12'), 'xp|' + id('SS|Salary|F13')], txt:true, done:0});
  const fx = fn('_xProtNotify'), fa = fn('_xProtApply'), fp = fn('_xProtPiggy'), cb = fn('_invOnCallback'), fd = fn('_xProtDigest');
  check('Захист CFO v7.755: куди і коли', 'не одразу і не в групу лідів — у чергу; звіт — особистий чат CFO бота рахунків, раз на добу з 09:00 (на invoiceQueueTick); кнопка — лише з особистого чату CFO, клітинка не змінена після звіту, + журнал експорту; усі експорти (3 + харчування в скані) передають таблицю й аркуш',
    {queue:/_xProtMerge\(/.test(fx) && !/_tgSend|_leadsChatId/.test(fx), to:/_invProp\('INVOICE_CFO_CHAT_ID'\)/.test(fd) && /_invSend\(to/.test(fd) && !/_tgSend/.test(fd),
     daily:/< XPROT_HOUR/.test(fp) && /XPROT_DAY/.test(fp) && /_xProtPiggy\(\)/.test(fn('invoiceQueueTick')), hour:/var XPROT_HOUR = 9;/.test(src),
     cfoOnly:/parts\[0\] === 'xp'[\s\S]{0,200}INVOICE_CFO_CHAT_ID/.test(cb), changed:/Клітинку вже змінено/.test(fa), journal:/_commitJournalUpdates\(/.test(fa), lock:/tryLock/.test(fa),
     ctx:(src.match(/_xProtNotify\([^\n]*\{ssId:/g) || []).length},
    {queue:true, to:true, daily:true, hour:true, cfoOnly:true, changed:true, journal:true, lock:true, ctx:4});
}

// ── v7.756: скан CFO (dry-run усіх експортів) і перенесення старої черги ──
if (src.indexOf('\nfunction xProtScan(') >= 0){
  const U = {formatDate:(d) => (d.getTime() ? '01.12.2026 10:00' : '')};
  const S = new Function('Utilities', ['_xProtOldRow', '_xProtScanItems', '_xProtPending'].map(fn).join('\n') + '\nreturn {_xProtOldRow, _xProtScanItems, _xProtPending};')(U);
  const old = S._xProtOldRow('Salary, допи|Пуща|Пуща 2027|F12|5000|6000', 1764576000000, (k) => 'ID:' + k.length);
  const it = S._xProtScanItems([{kind:'Payment, харчування', loc:'Осокорки', file:'Payment 2026', ctx:{sheet:'Лист1'}, items:[{cell:'AB7', name:'Іваненко', was:'=1500+300 (1800)', would:2100}, {cell:'AB8', name:'Петренко', was:900, would:600}]}]);
  check('Скан CFO v7.756: стара черга й рядки таблиці', 'підпис старої черги → рядок без таблиці (кнопки немає, у звіт не йде); скан — різниця «дав би − зараз» (і для формули)',
    {old:[old[1], old[2], old[3], old[6], old[8], old[9], old[4]], pend:S._xProtPending([Object.assign(old.slice(), {16:'стара черга: зараз не розходиться'})]).length,
     it:it.map((x) => [x.cell, x.sheet, x.would, x.diff])},
    {old:['Salary, допи', 'Пуща', 'Пуща 2027', 'F12', '5000', 6000, ''], pend:0, it:[['AB7', 'Лист1', 2100, 300], ['AB8', 'Лист1', 600, -300]]});
  const sc = fn('xProtScan'), mx = fn('exportMealToPayments'), nt = fn('_xProtNotify');
  check('Скан CFO v7.756: нічого не пише у файли', 'усі виклики dryRun:true; режим скану скидається в finally; харчування збирає пункти лише в скані; збір — раніше за перевірку dryRun; ціль закрита — пропуск; боржники — діти без повторів',
    {dry:/var p = \{loc:loc, month:m, year:y, dryRun:true\}/.test(sc) && !/dryRun:false/.test(sc), fin:/finally \{ _XPROT_SCAN = null; \}/.test(sc),
     kinds:['exportAttendanceToPayments', 'exportToSalaryExtras', 'exportMealToPayments', 'exportPredmetnykyToSalary'].every((f) => sc.indexOf(f) > 0),
     meal:/typeof _XPROT_SCAN !== 'undefined' && _XPROT_SCAN && newValue !== currentValue/.test(mx), first:nt.indexOf('_XPROT_SCAN.push') < nt.indexOf('if (dryRun ||'),
     closed:/_isMonthClosed\(t\.year, t\.month\)/.test(sc), uniq:/a\.indexOf\(n\) === i/.test(fn('bankDebtCheckSend')), cfo:/_bankCfo\(body\.actorId\)/.test(sc) && /_bankCfo/.test(fn('xProtMigrateOld'))},
    {dry:true, fin:true, kinds:true, meal:true, first:true, closed:true, uniq:true, cfo:true});
}

if (src.indexOf('\nfunction _xProtCellText(') >= 0){
  const T = new Function(fn('_xProtCellText') + '\nreturn _xProtCellText;')();
  check('Захист CFO v7.757: формула в черзі — текстом', '«=…» і «+…» з апострофом (інакше #ERROR!), решта як є; шапка пишеться щоразу',
    {f:T('=500*8 (4000)'), p:T('+5'), n:T(4000), m:T('-300'), e:T(''), hdr:/setValues\(\[XPROT_HEADER\]\)/.test(fn('_xProtWrite'))}, {f:"'=500*8 (4000)", p:"'+5", n:'4000', m:'-300', e:'', hdr:true});
}

// ── v7.758: ранковий звіт здоров'я ──
if (src.indexOf('\nfunction _healthText(') >= 0){
  const esc = (x) => String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const H = new Function('_htmlEsc', '_bankInt', 'Utilities', '_nextMonth', [varLine('QUOTA_WARN_MIN'), 'var HEALTH_BANK_DAYS = 3, HEALTH_LIST = 8;', varLine('HEALTH_CONTRACTS_SHEET'), 'function _nameFold(x){ return String(x || "").toLowerCase().replace(/\\s+/g, " ").trim(); }', ...['_xProtNum', '_xProtWasText', '_healthSkipIso', '_healthText', '_healthContractsDisk', '_healthMgmtNoContract', '_healthDropEnded', '_healthBankOld', '_healthCardYm'].map(fn),
    'return {_healthText, _healthContractsDisk, _healthMgmtNoContract, _healthDropEnded, _healthBankOld, _healthCardYm};'].join('\n'))(esc, (n) => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' '),
    {formatDate:(d, tz, f) => f === 'yyyy' ? String(d.getUTCFullYear()) : String(d.getUTCMonth() + 1)}, (m, y) => m === 12 ? {month:1, year:y + 1} : {month:m + 1, year:y});
  const okD = {worker:[{path:'/health', code:200}], hooks:[{bot:'рахунки', pending:0, lastErr:''}], errs:{n:0, top:[]}, quota:{min:40}, cards:{sum:[], groups:[], missing:[], term:[], noCard:[]}, xprot:[], bank:[], contracts:{}};
  const bad = JSON.parse(JSON.stringify(okD));
  bad.worker.push({path:'/hr', code:502}); bad.errs = {n:3, top:[['inv', 2], ['rc', 1]]};
  bad.cards.sum = [{loc:'Осокорки', name:'Ацеховський Ерік', payment:0, card:25500}]; bad.cards.groups = [{loc:'Бігова', name:'Волошина Вікторія', from:'Findi-Ki', to:'Preschool'}]; bad.cards.ym = '01.2027';
  bad.xprot = [['ID1', 'Payment, допи', 'Школа 228', '228_27', 'S', 'Payment', 'F81', 'Сторожук Макар', '=1560+750 (2310)', 5040]];
  bad.bank = [{date:'15.12.2026', iso:'2026-12-15', amount:25500, loc:'Позняки', purpose:'Оплата за навчання Іваненко'}]; bad.contracts = {'Позняки':2, 'Пуща':1}; bad.contractsMgmt = {'Хіміків (Благо)':3}; bad.contractsSrc = '«Договори_Диск»';
  const r1 = H._healthText(okD, '22.12'), r2 = H._healthText(bad, '22.12');
  check('Здоров\'я v7.758: текст звіту', 'усе гаразд — один рядок «✅ все ок»; інакше розділи з проблемами, кнопка на кожну клітинку CFO',
    {ok:[r1.ok, r1.text, r1.keyboard.length], bad:[r2.ok, ['Система', 'воркер /hr: 502', 'помилок: 3', 'Ацеховський Ерік', 'Волошина Вікторія', 'F81 Сторожук Макар', '2 310 (формула =1560+750)', 'Не рознесено понад 3 дні', '25 500 ₴', 'Позняки 2, Пуща 1', 'управління: Хіміків (Благо) 3', 'Payment правильний, виправити картку'].every((x) => r2.text.indexOf(x) >= 0), r2.keyboard.map((k) => k[0].callback_data)]},
    {ok:[true, '✅ все ок · 22.12', 0], bad:[false, true, ['xp|ID1']]});
  check('Здоров\'я v7.758: договори, банк, місяць', 'без договору — active/adaptation без дати чи номера; нерознесені старші 3 днів, без червня–вересня 2026; місяць карток — наступний, не 06–09.2026',
    {ct:H._healthContractsDisk([['Локація','Дитина','Дата','Сторона','Статус'], ['А','x','','','договір є'], ['А','y','','','папки немає'], ['Б','z','','','папка є, договору немає'], ['Борщагівка','q','','','папки немає'], [], ['ПАПКА В «ДІЮЧІ»…'], ['В','w','','','розірвано']], (l) => l === 'Борщагівка'),
     mg:H._healthMgmtNoContract([{loc:'Хіміків (Благо)', status:'active', contract:'', raw:{}}, {loc:'Хіміків (Благо)', status:'active', contract:'2026-01-01', raw:{'Номер договору':'5'}}, {loc:'Позняки', status:'active', contract:'', raw:{}}]),
     end:H._healthDropEnded([{loc:'А', name:'Х'}, {loc:'А', name:'У'}, {loc:'А', name:'Н'}], [{loc:'А', name:'Х', status:'terminated', end:'2027-01-01'}, {loc:'А', name:'У', status:'terminated', end:'2027-01-15'}], '2027-01-01').map((x) => x.name),
     bank:H._healthBankOld([{iso:'2026-12-18'}, {iso:'2026-12-19'}, {iso:'2026-12-10'}, {iso:'2026-07-01'}], '2026-12-22', 3).map((x) => x.iso),
     ym:[H._healthCardYm(new Date(Date.UTC(2026, 11, 22))), H._healthCardYm(new Date(Date.UTC(2026, 6, 10))), H._healthCardYm(new Date(Date.UTC(2026, 8, 10)))]},
    {ct:{'А':1, 'Б':1}, mg:{'Хіміків (Благо)':1}, end:['У', 'Н'], bank:['2026-12-18', '2026-12-10'], ym:[{y:2027, m:1}, null, {y:2026, m:10}]});
  const hc = fn('_healthCollect');
  check('Здоров\'я v7.758: лише читання, 09:00 пн–пт, особисто CFO', 'групи — dryRun:true; жодних setValue у файли; вихідні — пропуск; надсилання — INVOICE_CFO_CHAT_ID; пн–пт клітинки CFO — у цьому звіті',
    {dry:/syncCardGroupsFromPayment\(\{dryRun:true, actorId:1\}\)/.test(hc) && !/setValue|appendRow|deleteRow/.test(hc), wk:/_invBankDayKyiv/.test(fn('_healthPiggy')) && /_healthPiggy\(_t\)/.test(src), to:/INVOICE_CFO_CHAT_ID/.test(fn('_healthReport__impl')),
     xp:/HEALTH_ON/.test(fn('_xProtPiggy')), hour:/var HEALTH_HOUR = 9/.test(src), marked:/\n\s+rows\.forEach\(function\(x\)\{ if \(sent\[x\[0\]\]\) x\[15\]/.test(fn('_healthReport__impl')), sid:/scriptId:\(function\(\)\{ try \{ return ScriptApp\.getScriptId\(\)/.test(src)},
    {dry:true, wk:true, to:true, xp:true, hour:true, marked:true, sid:true});
  const due = new Function('var HEALTH_HOUR = 9;\n' + fn('_healthDue') + '\nreturn _healthDue;')();
  check('Здоров\'я v7.759: коли звіт', 'пн–пт з 09:05 до 13:00, раз на добу, лише коли увімкнено і тік не зайнятий > 2 хв',
    [due(0, 9, 4, true, true, '', 'D', 0), due(0, 9, 5, true, true, '', 'D', 0), due(0, 12, 59, true, true, '', 'D', 0), due(0, 13, 0, true, true, '', 'D', 0), due(0, 10, 0, false, true, '', 'D', 0), due(0, 10, 0, true, false, '', 'D', 0), due(0, 10, 0, true, true, 'D', 'D', 0), due(0, 10, 0, true, true, '', 'D', 130000)],
    [false, true, true, false, false, false, false, false]);
}

// ── v7.761: різниці січня _27 — передоплата / онлайн / пізній старт; квота; вузький кеш ──
if (src.indexOf('\nfunction _healthExcl(') >= 0){
  const X = new Function('_coverFor', '_prepayDetMap', '_onlineFor', ['function _nameFold(x){ return String(x || "").toLowerCase().replace(/\\s+/g, " ").trim(); }',
    'function _normNameVac(x){ return _nameFold(x); }', fn('_ymLast'), fn('_healthPrepayLeft'), fn('_healthLateStart'), fn('_healthExcl'),
    'return {left:_healthPrepayLeft, late:_healthLateStart, excl:_healthExcl};'].join('\n'))(() => null, () => ({}), () => null);
  const B = [15000, 15000, 15000, 15000, 15000, 15000, 140760, 0, 0, 0, 0, 0], sc = {credit:140760, lumps:[7], from:7, B:B};
  const cards = [{loc:'Школа 228', name:'Зарецька Мар\'яна', fee:17000, contract:'2023-04-17'}, {loc:'Бровари', name:'Шевчук Демян', fee:19500, contract:'2026-12-14', adapt:'2027-03-01'},
    {loc:'Осокорки', name:'Кармазін Лев', fee:27500, contract:'2023-02-22'}, {loc:'Школа Осокорки', name:'Матущенко Сара', fee:31000}, {loc:'Школа Осокорки', name:'Онлайн Дитя', fee:31000}];
  const g = {cover:(ym, id, n) => n === 'Матущенко Сара' ? {from:'2026-09', to:'2027-06', promoId:'A3'} : null,
    prepay:(l, y) => (l === 'Школа 228' && y === 2026 ? {'зарецька мар\'яна':sc} : {}), online:(l, n) => n === 'Онлайн Дитя' ? {sum:1} : null};
  const why = (n, l) => X.excl({loc:l, name:n}, cards, 2027, 1, g);
  check('Здоров\'я v7.761: що не різниця в січні _27', 'передоплата з реєстру чи з Payment минулого року із залишком, онлайн, старт пізніше січня — не різниця; решта — різниця',
    {left:[X.left(sc, 17000), X.left(Object.assign({}, sc, {credit:80000}), 17000), X.left(null, 1)], late:[X.late(cards[1], '2027-01-31'), X.late(cards[0], '2027-01-31')],
     why:[why('Зарецька Мар\'яна', 'Школа 228').indexOf('2026 (140760 грн, залишок ≈55760)') > 0, why('Шевчук Демян', 'Бровари'), why('Кармазін Лев', 'Осокорки'), why('Матущенко Сара', 'Школа Осокорки').slice(0, 2), why('Онлайн Дитя', 'Школа Осокорки')]},
    {left:[55760, -5000, 0], late:['старт 01.03.2027', ''], why:[true, 'старт 01.03.2027', '', '💳', 'онлайн-навчання']});
  const hb = fn('_healthCollect');
  check('Здоров\'я v7.761: банк і списки', 'рахунки «Лише фінанси» та закриті локації не йдуть у «Не рознесено»; виключені різниці — окремим списком із причиною',
    {fin:/_reqFinOnly\(r\)/.test(hb) && /finIb\[/.test(hb), closed:/_locClosed\(x\.loc\)/.test(hb), excl:/_healthExcl\(x, cardsAll, ym\.y, ym\.m\)/.test(hb), lists:/excl:d\.cards\.excl, bank:/.test(fn('_healthReport__impl'))},
    {fin:true, closed:true, excl:true, lists:true});
}
if (src.indexOf('\nfunction _gcIsRead(') >= 0){
  const bumped = [];
  const G = new Function('_cacheBump', [ 'var GC_BUMP_RULES = ' + /\nvar GC_BUMP_RULES = (\[[\s\S]*?\n\]);/.exec(src)[1] + ';', fn('_gcIsRead'), fn('_gcBumpFor'), 'return _gcBumpFor;'].join('\n'))((g) => bumped.push(g));
  const run = (a, b) => { bumped.length = 0; G(a, b); return bumped.slice().sort().join(','); };
  const spec = /\nvar GET_CACHE_SPEC = \{([\s\S]*?)\n\};/.exec(src)[1], ver = (a) => (new RegExp('\\n\\s*' + a + ':\\s*\\{[^}]*ver:\\s*\\[([^\\]]*)\\]').exec('\n' + spec) || [])[1];
  check('Кеш v7.761: скидання лише від потрібних записів', 'борги / звірка / огляд — свої групи, без «будь-який запис»; читання через POST нічого не скидає',
    {ver:[ver('getDebtsLive'), ver('getCatPending'), ver('getOverviewAnalytics')],
     reads:[run('getDebtsLive'), run('logClientError'), run('reconcilePreview'), run('payTermination', {dryRun:true})],
     att:run('saveAttendanceMarks').split(',').indexOf('debts') < 0 && run('saveAttendanceMarks').split(',').indexOf('catpend') < 0,
     lead:run('saveLead').indexOf('debts') < 0 && run('saveLead').indexOf('opexsal') < 0,
     pay:run('saveClient').indexOf('debts') >= 0, cat:run('rcPendSkip').indexOf('catpend') >= 0, opx:run('opexAddExpenses').indexOf('opexsal') >= 0,
     bump:/c\.put\('ver_opexsal'/.test(fn('_cacheBump')) && /c\.put\('ver_catpend'/.test(fn('_cacheBump'))},
    {ver:["'pay', 'clients', 'debts'", "'catpend'", "'opexsal', 'payyear'"], reads:['', '', '', ''], att:true, lead:true, pay:true, cat:true, opx:true, bump:true});
}
if (src.indexOf('\nfunction _guardCanSkip(') >= 0){
  const Q = new Function(['var GUARD_SIG_MAX_AGE_MS = 7 * 86400000;', varLine('GUARD_SOFT_AGE_MS'), fn('_guardCanSkip'), fn('_guardClean'), fn('_guardMarkGroups'), 'return {skip:_guardCanSkip, clean:_guardClean, groups:_guardMarkGroups};'].join('\n'))();
  const now = 10 * 86400000, last = {sig:'a', clean:true, at:now - 3600000};
  check('Квота v7.761: гарантії пропускають незмінене', 'пропуск лише коли підпис той самий, минулий прогін чистий і свіжий (< 7 днів), не понеділок; запис/помилка — завжди наступний прогін',
    {skip:[Q.skip(last, 'a', now, false), Q.skip(last, 'b', now, false), Q.skip(last, 'a', now, true), Q.skip({sig:'a', clean:false, at:now}, 'a', now, false), Q.skip({sig:'a', clean:true, at:0}, 'a', now, false), Q.skip(null, 'a', now, false)],
     clean:[Q.clean({ok:true, cellsWritten:0}), Q.clean({ok:true, cellsWritten:3}), Q.clean({ok:false}), Q.clean({ok:true, notFound:['x']}), Q.clean({ok:true, delegated:true})],
     groups:Object.keys(Q.groups([['Дата', 'Локація', 'x'], ['2027-01-05', 'Бігова', 1], ['2027-01-09', 'Бігова', 2], ['2026-12-30', 'Бігова', 3], ['2027-01-05', 'Кругла', 4]])).sort(),
     audit:/_guardCanSkip\(_gl\[_ak\], _as, Date\.now\(\), st\.full\)/.test(fn('_auditExpRun')) && /full:_guardFullDay\(now\), sigs:_auditExpSigs/.test(fn('_auditExpPiggy')) && /return \{\};   \/\/ відмітки не прочитано/.test(fn('_auditExpSigs')),
     notes:/var NOTES_TICK_EVERY_MS = 8 \* 3600 \* 1000/.test(src) || /NOTES_TICK_EVERY_MS = 8 \*/.test(src), warm:!/DSNAP_WARM_HOUR|_dsWarm/.test(src)},
    {skip:[true, false, false, false, false, false], clean:[true, false, false, false, true], groups:['Бігова|2026|12', 'Бігова|2027|1', 'Кругла|2027|1'], audit:true, notes:true, warm:true});
}

// ── v7.759: усі вбудовані скрипти сторінок компілюються (захист від «проковтнутого» коментарем коду) ──
{
  const root = path.join(__dirname, '..', '..'), bad = [];
  fs.readdirSync(root).filter((f) => f.endsWith('.html')).forEach((f) => {
    const t = fs.readFileSync(path.join(root, f), 'utf8'), re = /<script(?![^>]*src)[^>]*>([\s\S]*?)<\/script>/g; let m, i = 0;
    while ((m = re.exec(t))){ i++; try { new Function(m[1]); } catch(e){ bad.push(f + ' #' + i + ': ' + e.message); } }
  });
  ['locswitch.js', 'fin_dash.js', 'growth.js', 'pl_reconcile.js', 'dev_report.js', 'sw.js'].forEach((f) => { try { new Function(fs.readFileSync(path.join(root, f), 'utf8')); } catch(e){ if (!/import|export/.test(e.message)) bad.push(f + ': ' + e.message); } });
  check('Фронт v7.759: синтаксис усіх сторінок', 'кожен вбудований <script> і спільні .js компілюються', bad, []);
}

// ── v7.758: «Помилки» з браузерів, dry-run сум для деплою ──
if (src.indexOf('\nfunction _clientErrRow(') >= 0){
  const E = new Function([varLine('DEPLOY_SUM_KEYS'), ...['_clientErrRow', '_deploySumDigest', '_deploySigHash'].map(fn), 'return {_clientErrRow, _deploySumDigest};'].join('\n'))();
  const row = E._clientErrRow({page:'index.html', msg:'=HYPERLINK("x")', src:'fin_dash.js', line:12, col:5, stack:'a\u0001b', actorId:'69', role:'founder', ver:'7.758', ua:'UA'}, 'T');
  const d1 = E._deploySumDigest({ok:true, ms:120, items:[{name:'А', sum:100, was:50}, {name:'Б', sum:25.5}]}), d2 = E._deploySumDigest({ok:true, ms:999, items:[{name:'А', sum:100, was:50}, {name:'Б', sum:25.5}]}), d3 = E._deploySumDigest({ok:true, items:[{name:'А', sum:101, was:50}, {name:'Б', sum:25.5}]});
  const lsw = fs.readFileSync(path.join(__dirname, '..', '..', 'locswitch.js'), 'utf8');
  check('Помилки v7.758: рядок аркуша і перехоплення в браузері', 'текст як значення (не формула), керівні символи прибрано, порожня помилка — нічого; locswitch.js ловить error і unhandledrejection',
    {row:[row[1], row[2], row[3], row[4], row[5], row[6]], empty:E._clientErrRow({msg:'  '}, 'T'), front:[/addEventListener\('error'/.test(lsw), /unhandledrejection/.test(lsw), /action=logClientError/.test(lsw)],
     route:/action === 'logClientError'\) return jsonOut\(logClientError\(e\)\)/.test(src) && src.indexOf("action === 'logClientError'") < src.indexOf("_authGate(body.action")},
    {row:['index.html', "'=HYPERLINK(\"x\")", 'fin_dash.js:12:5', 'a b', 69, 'founder'], empty:null, front:[true, true, true], route:true});
  check('Деплой v7.758: відбиток dry-run сум', 'час (ms) не впливає; зміна суми — інший підпис і сума',
    {same:d1.sig === d2.sig && d1.sum === d2.sum, n:d1.n, sum:d1.sum, diff:d1.sig !== d3.sig && d3.sum === 176.5},
    {same:true, n:3, sum:175.5, diff:true});
}

// ── v7.736: нова дитина в Payment 2027+ — перший порожній рядок групи ──
if (src.indexOf('\nfunction _payFirstEmptyRow(') >= 0){
  const P = new Function('trim', [varLine('PAY_BASE_YEAR'), fn('_payInsertPlan'), fn('_payFirstEmptyRow'), fn('_payPlaceFor'), fn('_payPlanText'), 'return {_payInsertPlan, _payFirstEmptyRow, _payPlaceFor, _payPlanText};'].join('\n'))((x) => String(x).trim());
  // рядки 1–3 шапка, 4 заголовок, 5–9 блок, 10 наступний заголовок
  const D = [[''], [''], [''], ['Findi-Ki', 0, 100], ['Аня', 0, 20000], ['', '', 0, ''], ['Борис', 0, 20000], ['', 0, ''], ['', '', ''], ['Study-ki']];
  const blk = {hdr:4, next:10, title:'Findi-Ki'};
  const full = [[''], [''], [''], ['Findi-Ki'], ['Аня', 1], ['Борис', 1], ['Віра', 1], ['Study-ki']], bf = {hdr:4, next:8, title:'Findi-Ki'};
  check('Payment 2027+ v7.736: місце нової дитини', '2027 — перший порожній рядок (не вставка); порожніх немає — у кінець групи з повідомленням; 2026 — як було',
    {y27:P._payPlaceFor(D, blk, 2027), y26:P._payPlaceFor(D, blk, 2026), full27:P._payPlaceFor(full, bf, 2027), full26:P._payPlaceFor(full, bf, 2026),
     zeroNotEmpty:P._payFirstEmptyRow([[''], [''], [''], ['G'], ['', 0, 5]], {hdr:4, next:6}), txt:P._payPlanText({empty:6})},
    {y27:{empty:6}, y26:{after:7}, full27:{after:7, full:true}, full26:{before:7}, zeroNotEmpty:0, txt:'у порожній рядок 6'});
  check('Payment 2027+ v7.736: виклики', 'новий договір і перехід беруть _payPlaceFor; ручне addPaymentRow (файли 2026) — без змін',
    {nc:/_payPlaceFor\(data, blk, y\)/.test(src), tr:/_payPlaceFor\(data, tgt, y\)/.test(src), notify:/_payGroupFullNotify\(blk\.title/.test(src) && /_payGroupFullNotify\(tgt\.title/.test(src),
     add26:/var _plan = _blk \? _payInsertPlan\(data, _blk\)/.test(src)},
    {nc:true, tr:true, notify:true, add26:true});
  check('Payment 2027+ v7.737: перехід не лишає пропуску', 'очищений рядок старої групи — одразу в кінець групи ядром pay27Compact (лише ця група, контроль і відкат); pay27Compact — те саме ядро',
    {tr:/_payCompactCore\(f\.ss, f\.sh, f\.cpm, \{dryRun:false, onlyHdr:sHdr\}\)/.test(src), only:/if \(opt\.onlyHdr && b\.hdr !== opt\.onlyHdr\) return;/.test(src),
     api:/var res = _payCompactCore\(ss, sh, reg\.colsPerMonth \|\| 5, \{dryRun:dryRun\}\);/.test(src), rollback:/res\.rolledBack = true/.test(fn('_payCompactCore'))},
    {tr:true, only:true, api:true, rollback:true});
}

// ── v7.738: харчування → Payment у файл року цільового місяця ──
{
  const ex = fn('exportMealToPayments');
  check('Харчування v7.738: файл року', 'рік ≠ 2026 — файл року (_payRegFor), не реєстр 2026; грудень → січень наступного року тим самим викликом, без рекурсії',
    {reg:/var reg = \(year === PAY_BASE_YEAR\) \? _getLocationPaymentRegistry\(loc\) : _payRegFor\(loc, year\);/.test(ex),
     next:/if \(!params\._next && \(!srcMonthOne \|\| srcMonthOne === 12\) && _payRegFor\(loc, year \+ 1\)\)/.test(ex),
     once:/_next:true/.test(ex), filt:/if \(t\.year !== year\) continue;/.test(ex)},
    {reg:true, next:true, once:true, filt:true});
}

// ── v7.739: рік ≠ 2026 — не писати у файл 2026; харчування в рахунку — з файлу року ──
{
  const g = /if \(year !== PAY_BASE_YEAR\) return \{ok:false, code:'OTHER_YEAR'/;
  const sb = fn('setLocPaymentBudget'), sd = fn('addLocPaymentStudyDiscount'), ad = fn('addLocPaymentDop'), im = fn('_invMealData');
  const before = (src, a, b) => src.indexOf(a) >= 0 && src.indexOf(a) < src.indexOf(b);
  check('Рік файлу v7.739: ручні інструменти', 'setLocPaymentBudget / addLocPaymentStudyDiscount / addLocPaymentDop — відмова для року ≠ 2026 ДО відкриття реєстру 2026',
    {sb:g.test(sb) && before(sb, "code:'OTHER_YEAR'", '_getLocationPaymentRegistry(loc)'),
     sd:g.test(sd) && before(sd, "code:'OTHER_YEAR'", '_getLocationPaymentRegistry(loc)'),
     ad:g.test(ad) && before(ad, "code:'OTHER_YEAR'", '_getLocationPaymentRegistry(loc)')},
    {sb:true, sd:true, ad:true});
  check('Рік файлу v7.739: харчування в рахунку', '_invMealData: рік рахунку ≠ 2026 → _payRegFor(loc, рік), інакше реєстр',
    /var reg = \(!payYear \|\| Number\(payYear\) === PAY_BASE_YEAR\) \? _getLocationPaymentRegistry\(loc\) : _payRegFor\(loc, Number\(payYear\)\);/.test(im), true);
}

// ── v7.740: передоплата в Payment (228) — не борг; автобюджет не пише; бот / дашборд пропускають «covered» ──
{
  const PS = new Function('PREPAY_LUMP_MIN', 'PREPAY_LUMP_X', fn('_prepayScan') + '\nreturn _prepayScan;')(60000, 5);
  const z = () => [0,0,0,0,0,0,0,0,0,0,0,0];
  const B1 = z(), F1 = z(); B1[2] = 136620; F1[2] = 136620; B1[7] = 1600; F1[7] = 1600; B1[11] = 16500;   // Гончаренко Марк 2026
  const B2 = z(), F2 = z(); B2[6] = 140760; F2[6] = 140760;                                              // Шихов Ігор: липень, далі порожньо
  const B3 = z(), F3 = z(); for (let i = 0; i < 12; i++){ B3[i] = 17000; F3[i] = 17000; } B3[4] = 51000; F3[4] = 51000;   // погашення 3 міс — не передоплата
  const B4 = z(), F4 = z(); B4[0] = 102000; F4[0] = 102000; for (let i = 1; i < 12; i++) B4[i] = 17000;     // 102 000 = 6 міс, із серпня — борг
  const g = PS(B1, F1), sh = PS(B2, F2), d = PS(B3, F3), x = PS(B4, F4);
  check('Передоплата v7.740: виявлення', 'Гончаренко: березень 136 620 покриває грудень 16 500; Шихов — без бюджетів нема чого покривати; 51 000 при 17 000/міс — не передоплата; 102 000 у січні покриває лютий–липень (6×17 000), серпень — уже борг; оплачений серпень Гончаренка — не «covered»',
    {g: g && {credit: g.credit, cov: Object.keys(g.cov), from: g.from}, sh: sh && Object.keys(sh.cov).length, d: d, x: x && Object.keys(x.cov)},
    {g: {credit: 136620, cov: ['12'], from: 3}, sh: 0, d: null, x: ['2', '3', '4', '5', '6', '7']});
  const KR = fn('_bankKidsFromRows');
  check('Передоплата v7.740: бот', '_bankKidsFromRows: статус місяця «covered» — навчання не в bs/fs і не в overN; допи — як були',
    {cur: /var cvM = String\(row\[b \+ 5\] \|\| ''\) === 'covered';/.test(KR) && /if \(!cvM\)\{ x\.fs \+= toNum\(row\[b\]\); x\.bs \+=/.test(KR), prev: /dn0 = String\(row\[pb \+ 5\] \|\| ''\) === 'covered' \? 0 :/.test(KR)},
    {cur: true, prev: true});
  const cf = fn('_coverFor'), ag = fn('_aggYearLocRows');
  check('Передоплата v7.740: покриття', '_coverFor: реєстр, інакше передоплата в Payment року ym; агрегатор сіє карту з уже прочитаних даних і бере рік ФАЙЛУ',
    {fb: /_prepayDetMap\(loc, y\)/.test(cf), seed: /_prepayDetSeed\(loc, _promoFileYear\(ss\), data, cpm\)/.test(ag), yr: /_yY = _promoFileYear\(ss\)/.test(ag)}, {fb: true, seed: true, yr: true});
  const ab = fn('_autoCreatePaymentForNewCard'), fe = src.slice(src.indexOf("trigger:'fee-added'") - 3000, src.indexOf("trigger:'fee-added'") + 200);
  check('Передоплата v7.740: автобюджет зупинено', 'нова картка й «сума договору дописана» — місяці, які покриває передоплата, пропускаються',
    {a: /if \(_skip0\[m\]\) continue;/.test(ab), b: /if \(_skip1\[m\]\)\{ prepaid\.push\(m\); continue; \}/.test(fe)}, {a: true, b: true});
  const pd = (f) => { const h = fs.readFileSync(path.join(__dirname, '..', '..', f), 'utf8'); return /if\(String\(r\[M\+'-Статус'\]\|\|''\)==='covered'\) continue;/.test(h); };
  if (fs.existsSync(path.join(__dirname, '..', '..', 'index.html')))
    check('Передоплата v7.740: дашборд / «Борги та оплати»', 'борги минулих місяців без місяців «covered»', {i: pd('index.html'), c: pd('clients.html')}, {i: true, c: true});
}

check('pay27Compact v7.740: блоки без назви', 'резерв місць («Вільних 8» у 228_27) не ущільнюється — мітка не підіймається',
  /if \(!b\.title\)\{ plan\.push\(\{group:'\(без назви, рядок ' \+ b\.hdr \+ '\)', rows:b\.a \+ '–' \+ b\.b, moved:0, skipped:/.test(fn('_payCompactCore')), true);

{
  const fe = fs.existsSync(path.join(__dirname, '..', '..', 'clients.html')) ? fs.readFileSync(path.join(__dirname, '..', '..', 'clients.html'), 'utf8') : '';
  const be = src.slice(src.indexOf('var _VAC_EXCEPTIONS'), src.indexOf('];', src.indexOf('var _VAC_EXCEPTIONS')));
  check('Виняток відпустки v7.741: Сапогов Рінат', 'Осокорки, Preschool 1 — «Стандарт» як Волошина; у бекенді й дзеркалі фронту',
    {b: be.indexOf("'сапогов рінат'") >= 0, f: !fe || /VAC_EXCEPTIONS[\s\S]*?'сапогов рінат'[\s\S]*?\];/.test(fe)}, {b: true, f: true});
}

// ── v7.743: ставка на дату (HR AB «Зміни ставки (JSON)») ──
if (src.indexOf('\nfunction _empRateAt(') >= 0){
  const R = new Function(['_empRateHistParse', '_empBaseRate', '_empRateAtIso', '_empRateAt', '_empRateNext'].map(fn).join('\n') + '\nreturn {_empRateHistParse, _empRateAt, _empRateNext, _empBaseRate};')();
  const h = R._empRateHistParse('[{"date":"2027-03-15","rate":31000},{"date":"2027-01-01","rate":25000,"oldRate":15000,"note":"ставка 2027 за Salary 2027 (CFO)"},{"date":"bad","rate":1},{"date":"2027-05-01","rate":0}]');
  const e1 = {rate:'15 000', rateHist:h}, e2 = {rate:'2016', rateHist:R._empRateHistParse('[{"date":"2027-01-01","rate":25000}]')}, e3 = {rate:'18000'};
  check('ставка на дату v7.743', 'історія AB: грудень 2026 — стара ставка, січень 2027 — нова; зміна з 15.03 — з квітня; рік у полі «Ставка» = 0; без історії — поле',
    {n: h.length, first: h[0].date, dec: R._empRateAt(e1, 2026, 12), jan: R._empRateAt(e1, 2027, 1), mar: R._empRateAt(e1, 2027, 3), apr: R._empRateAt(e1, 2027, 4),
     yearDec: R._empRateAt(e2, 2026, 12), yearJan: R._empRateAt(e2, 2027, 1), plain: R._empRateAt(e3, 2027, 6), next: JSON.stringify(R._empRateNext(e1, '2026-12-16')),
     junk: R._empRateHistParse('не json').length},
    {n: 2, first: '2027-01-01', dec: 15000, jan: 25000, mar: 25000, apr: 31000, yearDec: 0, yearJan: 25000, plain: 18000, next: '{"date":"2027-01-01","rate":25000}', junk: 0});
  check('ставка v7.743: колонка і використання', 'AB (28) ≠ UID (AA); рядок Salary, примітки, звірка ЗП беруть ставку на місяць; «Salary_січень_2027» у білому списку',
    {col: /\nvar HR_RATE_HIST_COL  = 28;/.test(src) && /\nvar HR_UID_COL        = 27;/.test(src), ensure: /var rateB = _empRateAt\(emp, Y, B\)/.test(fn('_salaryEnsureEmpRow')),
     notes: /_empRateAt\(rate\[nk\]\.emp/.test(fn('_notesSalary')), recon: /rate: _empRateAt\(emp, _sy, _sm\)/.test(fn('salaryReconcilePreview')),
     emps: /emp\.rateEff = _empRateAtIso/.test(fn('getEmployees')), wl: /'Salary_січень_2027':1/.test(src)},
    {col: true, ensure: true, notes: true, recon: true, emps: true, wl: true});
}

// ── v7.744: предметники — без занять і без рядка Salary рядок не створюється (P7 лише з фактом) ──
{
  const f = fn('exportPredmetnykyToSalary');
  const i0 = f.indexOf('_findPredmetnySalaryRow(salaryRows, a.subject_raw, a.rate)'), iG = f.indexOf('if (!found && !(fact > 0))'), iP = f.indexOf('stats.p7++');
  check('предметники v7.744: P7 без занять', 'гард «рядка немає, занять нуль» стоїть між пошуком рядка і P7 та виходить без вставки рядка',
    {guard: i0 > 0 && iG > i0 && iP > iG, ret: /if \(!found && !\(fact > 0\)\)\{[\s\S]{0,300}?status:'not-in-salary'[\s\S]{0,200}?return;\s*\}/.test(f)},
    {guard: true, ret: true});
  // поведінка: імітація гілки
  const decide = (found, fact) => (!found && !(fact > 0)) ? 'skip' : (!found ? 'p7' : 'row');
  check('предметники v7.744: рішення', 'немає рядка+0 → пропуск; немає рядка+факт → P7; рядок є → запис',
    {a: decide(null, 0), b: decide(null, 2000), c: decide({row:5}, 0)}, {a: 'skip', b: 'p7', c: 'row'});
}

// ── v7.745: експорти у файли 2027+ не перезаписують клітинки CFO ──
{
  const X = new Function('PAY_BASE_YEAR', '_journalNormName', [ '_xProtOn', '_xProtForeign', '_predJournalOwns' ].map(fn).join('\n') + '\nreturn {_xProtOn, _xProtForeign, _predJournalOwns};')(2026, s => String(s).toLowerCase().replace(/\s+/g, ''));
  const J = {byNormName: {'муз.керівник280': {sum: 3360}, 'психологдіана700': {sum: 7000}, 'психолог300': {sum: 900}}};
  check('захист CFO v7.745: рішення', '2027 — так, 2026 — ні; формула чи число ≠ журнал — чуже; порожньо чи = журнал — своє; журнал предмета з іншою ставкою — своє',
    {on27: X._xProtOn(2027), on26: X._xProtOn(2026), formula: X._xProtForeign(4000, 4000, true), diana: X._xProtForeign(16800, 7000, false),
     own: X._xProtForeign(5800, 5800, false), empty: X._xProtForeign(0, 0, false), kalug: X._xProtForeign(10040, 5020, false),
     musicOwn: X._predJournalOwns(J, 'Муз.керівник', 3360), dianaOwn: X._predJournalOwns(J, 'Психолог Діана', 16800), genericNotDiana: X._predJournalOwns(J, 'Психолог', 7000)},
    {on27: true, on26: false, formula: true, diana: true, own: false, empty: false, kalug: true, musicOwn: true, dianaOwn: false, genericNotDiana: false});
  const fp = fn('_exportAttendanceToPaymentsCore'), fx = fn('_exportToSalaryExtrasCore'), fpr = fn('exportPredmetnykyToSalary');
  check('захист CFO v7.745: три експорти', 'гард стоїть ПЕРЕД записом setValue у Payment, Salary допи й предметники; формули CFO 2027 — status protected; Telegram лише не в dryRun',
    {pay: fp.indexOf("_xProtOn(year) && newValue !== currentValue") > 0 && fp.indexOf("_xProtOn(year) && newValue") < fp.indexOf("paySh.getRange(rowIdx0 + 1, budgetDopCol1).setValue(newValue)"),
     sal: fx.indexOf("_xProtOn(nextM.year) && newValue !== currentValue") > 0 && fx.indexOf("_xProtOn(nextM.year) && newValue !== currentValue") < fx.indexOf("sheet.getRange(rowFound, budgetCol).setValue(newValue)"),
     salF: /factF !== lastF && _xProtOn\(nextM\.year\)/.test(fx),
     pred: fpr.indexOf("!_ownX && _xProtForeign") > 0 && fpr.indexOf("!_ownX && _xProtForeign") < fpr.indexOf("var newValue    = fact;") + 2000,
     predF: /fact !== lastP && _pred27/.test(fpr),
     notify: /if \(dryRun \|\| !items \|\| !items\.length\) return/.test(fn('_xProtNotify'))},
    {pay: true, sal: true, salF: true, pred: true, predF: true, notify: true});
}

// v7.746: бот «Кадри» — чисті перевірки (дати, дні, перетин заявок, залишок відпустки, ролі, ПІБ, оклад)
{
  const src = HSRC, fn = fnFrom(HSRC), varBlock = varBlockFrom(HSRC), varLine = varLineFrom(HSRC);   // v7.749: код бота — _hrbot/Code.js
  const names = ['_hrParseDate','_hrIsoToDmy','_hrDays','_hrAddDays','_hrOverlap','_hrConflicts','_hrVacLeft','_hrReviewerRole','_hrSubmitRole','_hrPibOk','_hrSalary','_hrKindOf'];
  const H = new Function('Utilities', [varBlock('HR_ST'), varBlock('HR_KINDS'), ...names.map(fn), 'return {' + names.join(',') + '};'].join('\n'))({formatDate: () => ''});
  check('кадри v7.746: дати', 'ДД.ММ.РРРР / ДД.ММ (рік сьогодні) / ДД.ММ.РР; 31.02 і сміття — порожньо',
    {a: H._hrParseDate('05.01.2027', '2026-12-17'), b: H._hrParseDate('5.1', '2026-12-17'), c: H._hrParseDate('05.01.27', '2026-12-17'),
     d: H._hrParseDate('31.02.2027', '2026-12-17'), e: H._hrParseDate('завтра', '2026-12-17'), f: H._hrIsoToDmy('2027-01-05')},
    {a: '2027-01-05', b: '2026-01-05', c: '2027-01-05', d: '', e: '', f: '05.01.2027'});
  check('кадри v7.746: календарні дні', 'включно; через Новий рік і лютий; кінець раніше — 0',
    {a: H._hrDays('2027-01-01', '2027-01-14'), b: H._hrDays('2026-12-28', '2027-01-03'), c: H._hrDays('2027-02-27', '2027-03-01'), d: H._hrDays('2027-01-02', '2027-01-01'), e: H._hrAddDays('2026-12-31', 1)},
    {a: 14, b: 7, c: 3, d: 0, e: '2027-01-01'});
  const rows = [
    {id: 'K-1', type: 'Відпустка · щорічна', loc: 'Позняки', emp: 'Коваль Марта', from: '2027-01-05', to: '2027-01-18', status: 'нова'},
    {id: 'K-2', type: 'Лікарняний', loc: 'Позняки', emp: 'Іваненко Олена', from: '2027-01-10', to: '', status: 'прийнято'},
    {id: 'K-3', type: 'Відпустка · щорічна', loc: 'Позняки', emp: 'Коваль Марта', from: '2027-02-01', to: '2027-02-05', status: 'відхилено'},
    {id: 'K-4', type: 'Прийом', loc: 'Позняки', emp: 'Коваль Марта', from: '2027-01-01', to: '', status: 'нова'}];
  const ids = (r) => r.map((x) => x.id);
  check('кадри v7.746: перетин заявок', 'той самий працівник і локація; відхилені й прийом не рахуються; відкритий лікарняний блокує все після початку',
    {overlap: ids(H._hrConflicts(rows, 'Позняки', 'Коваль  Марта', '2027-01-18', '2027-01-20')), edge: ids(H._hrConflicts(rows, 'Позняки', 'Коваль Марта', '2027-01-19', '2027-01-25')),
     rejected: ids(H._hrConflicts(rows, 'Позняки', 'Коваль Марта', '2027-02-02', '2027-02-03')), otherLoc: ids(H._hrConflicts(rows, 'Оранж', 'Коваль Марта', '2027-01-06', '2027-01-07')),
     openSick: ids(H._hrConflicts(rows, 'Позняки', 'Іваненко Олена', '2027-03-01', '2027-03-02')), beforeSick: ids(H._hrConflicts(rows, 'Позняки', 'Іваненко Олена', '2027-01-01', '2027-01-09')),
     closeSelf: ids(H._hrConflicts(rows, 'Позняки', 'Іваненко Олена', '2027-01-10', '2027-01-15', 'K-2'))},
    {overlap: ['K-1'], edge: [], rejected: [], otherLoc: [], openSick: ['K-2'], beforeSick: [], closeSelf: []});
  const vr = [['Коваль Марта Іванівна', 'ФОП Мельніченко', '12', '01.12.2026'], ['Коваль Марта', 'ЗО Мандаринка', '20', '01.12.2026'], ['Петренко Ія', '', '', '']];
  check('кадри v7.746: залишок відпустки', 'ПІБ з по батькові збігається; за юрособою точніше; порожній залишок = не внесено',
    {any: H._hrVacLeft(vr, 'Коваль Марта', '').left, legal: H._hrVacLeft(vr, 'Коваль Марта', 'ЗО Мандаринка').left, none: H._hrVacLeft(vr, 'Петренко Ія', ''), miss: H._hrVacLeft(vr, 'Сидоренко Ольга', '')},
    {any: 12, legal: 20, none: null, miss: null});
  check('кадри v7.746: ролі, ПІБ, оклад, тип', 'рішення — CFO і hr*; подача — директор/CFO/HR; ПІБ 2–4 слова; оклад > 0',
    {rv: [H._hrReviewerRole('CFO'), H._hrReviewerRole('hr_trainer'), H._hrReviewerRole('director'), H._hrReviewerRole('cco'), H._hrReviewerRole('Legal'), H._hrSubmitRole('Legal', 7)],
     sub: [H._hrSubmitRole('director', 7), H._hrSubmitRole('nurse', 9), H._hrSubmitRole('ceo', 1)],
     pib: [H._hrPibOk("Шевченко Олена Петрівна"), H._hrPibOk("Ім'я"), H._hrPibOk('Коваль 123')],
     sal: [H._hrSalary('18 000'), H._hrSalary('-5'), H._hrSalary('abc'), H._hrSalary('12500,5')],
     kind: [H._hrKindOf('Відпустка · без збереження ЗП'), H._hrKindOf('Лікарняний'), H._hrKindOf('Інше')]},
    {rv: [true, true, false, false, true, true], sub: [true, false, true], pib: [true, false, false], sal: [18000, 0, 0, 12500.5], kind: ['vac', 'sick', null]});
  const wh = fn('tgHrWebhook'), txt = fn('_hrOnPrivateText'), sub = fn('_hrSubmit'), cb = fn('_hrOnCallback'), bind = fn('_hrOnGroupMessage');
  check('кадри v7.746: безпека', 'секрет перед розбором; антидубль; пароль видаляється і не потрапляє в журнал; запис під замком; кнопки лише hr/CFO; /bind лише CFO і лише з темами',
    {secret: wh.indexOf("String(e.parameter.s) !== secret") > 0 && wh.indexOf("String(e.parameter.s) !== secret") < wh.indexOf('JSON.parse'),
     dedup: wh.indexOf('_hrSeen(up.update_id)') > 0, noBodyLog: !/_tgErr\([^)]*(up|contents|text)/.test(wh),
     delPass: txt.indexOf("'deleteMessage'") > 0 && txt.indexOf("'deleteMessage'") < txt.indexOf('_hrCrmAuth(login, text)'),
     lock: sub.indexOf('LockService.getScriptLock()') >= 0 && sub.indexOf('tryLock') < sub.indexOf('setValues'),
     rvOnly: /_hrReviewerRole\(rv\.role\)/.test(cb), forum: bind.indexOf('is_forum') > 0 && bind.indexOf("Увімкніть Теми в налаштуваннях групи") > 0 && bind.indexOf('is_forum') < bind.indexOf("_hrSetProp('HR_GROUP_CHAT_ID'"),
     noTabel: !/SHEET_ATTENDANCE|saveAttendance|Оплати-Рік/.test(['_hrSubmit','_hrDecide','_hrCloseSick'].map(fn).join(''))},
    {secret: true, dedup: true, noBodyLog: true, delPass: true, lock: true, rvOnly: true, forum: true, noTabel: true});
}

// v7.747: бот «Кадри» — причина відхилення наступним повідомленням, один запит на заявку, прибирання запитів
{
  const src = HSRC, fn = fnFrom(HSRC), varBlock = varBlockFrom(HSRC), varLine = varLineFrom(HSRC);   // v7.749: код бота — _hrbot/Code.js
  const R = new Function([varLine('HR_REJ_TTL_MS'), fn('_hrRejFresh'), fn('_hrRejMatch')].join('\n') + '\nreturn {_hrRejFresh, _hrRejMatch};')();
  const t0 = 1797500000000, p = {id: 'K-1', chat: '-100565', thread: 6, at: t0};
  check('кадри v7.747: наступне повідомлення = причина', 'та сама група і гілка, до 10 хв; інша гілка / загальна / прострочено — ні',
    {same: R._hrRejMatch(p, '-100565', 6, t0 + 60000), strThread: R._hrRejMatch(p, '-100565', '6', t0 + 1000), otherThread: R._hrRejMatch(p, '-100565', 8, t0 + 1000),
     general: R._hrRejMatch(p, '-100565', undefined, t0 + 1000), otherChat: R._hrRejMatch(p, '-100999', 6, t0 + 1000), late: R._hrRejMatch(p, '-100565', 6, t0 + 10 * 60000 + 1),
     fresh9: R._hrRejFresh(p, t0 + 9 * 60000), none: R._hrRejFresh(null, t0)},
    {same: true, strThread: true, otherThread: false, general: false, otherChat: false, late: false, fresh9: true, none: false});
  const cb = fn('_hrOnCallback'), gm = fn('_hrOnGroupMessage'), dc = fn('_hrDecide'), pg = fn('hrPurgeRequest');
  const noBranch = cb.slice(cb.indexOf("if (parts[1] === 'no'){"));
  check('кадри v7.747: один запит, прибирання, видалення тесту', 'повторне «Відхилити» — без нового запиту; reply і наступне повідомлення; після рішення запити видаляються; purge лише CFO, теми не чіпає',
    {oneAsk: noBranch.indexOf("_hrRejFresh(prev, now)") > 0 && noBranch.indexOf("_hrRejFresh(prev, now)") < noBranch.indexOf('_hrSend('),
     userKey: noBranch.indexOf("'HRREJU_' + from.id") > 0, reply: gm.indexOf("'HRREJ_' + rt.message_id") > 0, next: gm.indexOf('_hrRejMatch(pu') > 0,
     noCmd: gm.indexOf("text.charAt(0) !== '/'") > 0, cleanup: dc.indexOf('_hrRejCleanup(id)') > dc.indexOf('_hrRefreshGroupMsg(o)'),
     cfo: /if \(!key \|\| String\(b\.key \|\| ''\) !== key\) return/.test(fn('doPost')) && fn('doPost').indexOf('hrBootstrap(b)') < fn('doPost').indexOf("'hrPurgeRequest'"), keepTopics: pg.indexOf('keep[m]') > 0 && pg.indexOf('HR_TOPIC_ORDER') > 0,
     noTabel: !/SHEET_ATTENDANCE|saveAttendance|Оплати-Рік|Salary/.test(pg + dc)},
    {oneAsk: true, userKey: true, reply: true, next: true, noCmd: true, cleanup: true, cfo: true, keepTopics: true, noTabel: true});
}

// v7.748: бот «Кадри» — швидкість: відповідь на кнопку першою, кеш, один запис
{
  const src = HSRC, fn = fnFrom(HSRC), varBlock = varBlockFrom(HSRC), varLine = varLineFrom(HSRC);   // v7.749: код бота — _hrbot/Code.js
  const cb = fn('_hrOnCallback'), sub = fn('_hrSubmit'), rs = fn('_hrReqSet'), seen = fn('_hrSeen'), ub = fn('_hrUserByTg'), bind = fn('_hrBindUser'), rg = fn('_hrReqGet');
  const firstWork = Math.min(...['_hrUserByTg', '_hrReqGet', '_hrOnPrivateCb', "_hrProp('HR_GROUP_CHAT_ID')"].map((x) => cb.indexOf(x)).filter((i) => i >= 0));
  // _hrReqSet: діапазон із пропуском — одна setValues, решта значень збережена
  const calls = [];
  const fake = {getRange: (r, c, h, w) => ({getValues: () => [Array.from({length: w}, (_, i) => 'old' + (c + i))], setNumberFormat() { return this; }, setValues: (v) => calls.push({c, w, v: v[0]})})};
  const RS = new Function('_hrSheet', 'HR_REQ_SHEET', 'HR_REQ_HEADER', rs + '\nreturn _hrReqSet;')(() => fake, '', []);
  RS(5, ['A', 'B', 'C', 'D', 'E'], {B: 'x', D: 'y'}); RS(5, ['A', 'B', 'C'], {B: 1, C: null});
  check('кадри v7.748: швидкість', 'answerCallbackQuery до читання аркушів; кеш прив\'язок скидається при /start; рядок заявки одним setValues разом з id картки; антидубль без ScriptLock; рішення — один запис',
    {answerFirst: cb.indexOf("'answerCallbackQuery'") > 0 && cb.indexOf("'answerCallbackQuery'") < firstWork,
     cachedUsers: ub.indexOf("_hrCached('tg'") >= 0 && ub.indexOf("_hrCached('actors'") > 0, dropOnBind: bind.indexOf("_hrCacheDrop('tg')") > 0,
     oneWrite: (sub.match(/\.setValues\(/g) || []).length === 1 && sub.indexOf('_hrReqSet') < 0 && sub.indexOf('_hrPost(') < sub.indexOf('.setValues('),
     seenNoLock: seen.indexOf('LockService') < 0, findByColA: rg.indexOf('getRange(2, 1, n, 1)') > 0 && rg.indexOf('getDataRange') < 0,
     reqSet: calls},
    {answerFirst: true, cachedUsers: true, dropOnBind: true, oneWrite: true, seenNoLock: true, findByColA: true,
     reqSet: [{c: 2, w: 3, v: ['x', 'old3', 'y']}, {c: 2, w: 2, v: ['1', '']}]});
}

// v7.748: релей /hr — миттєва відповідь у відповіді на вебхук (без токена)
{
  const src = HSRC, fn = fnFrom(HSRC), varBlock = varBlockFrom(HSRC), varLine = varLineFrom(HSRC);   // v7.749: код бота — _hrbot/Code.js
  const RL = path.join(__dirname, '..', '..', '_worker', 'tg-relay.js');
  if (fs.existsSync(RL)){
    const w = fs.readFileSync(RL, 'utf8'), i = w.indexOf('export function hrInstant(');
    const HI = new Function(w.slice(i + 7) + '\nreturn hrInstant;')();
    const g = (data, type) => JSON.stringify({update_id: 1, callback_query: {id: 'q1', data, message: {chat: {id: -100, type}}}});
    check('реле v7.748: миттєва відповідь «Кадри»', 'кнопка → answerCallbackQuery (у групі — підказка), приват-текст → «друкує», група-текст — нічого; лише маршрут /hr; бекенду acq=1; інші боти — як було',
      {no: HI(g('h|no|K-1', 'supergroup')), ok: HI(g('h|ok|K-1', 'supergroup')).text, priv: HI(g('h|m|vac', 'private')), txt: HI(JSON.stringify({message: {chat: {id: 5, type: 'private'}, text: 'x'}})),
       grp: HI(JSON.stringify({message: {chat: {id: -100, type: 'supergroup'}, text: 'тест'}})), bad: HI('{'),
       onlyHr: /if \(action === 'tgHrWebhook'\) instant = hrInstant\(body\)/.test(w), acq: /'&acq=1'/.test(w), skip: /_HR_ACQ\) \{/.test(fn('_hrOnCallback'))},
      {no: {method: 'answerCallbackQuery', callback_query_id: 'q1', text: 'Напишіть причину наступним повідомленням у гілці'}, ok: 'Приймаю…', priv: {method: 'answerCallbackQuery', callback_query_id: 'q1'},
       txt: {method: 'sendChatAction', chat_id: 5, action: 'typing'}, grp: null, bad: null, onlyHr: true, acq: true, skip: true});
  }
}

// v7.749: бот «Кадри» винесено — у CRM лише заглушки; новий проєкт не ходить у CRM, крім логіну
{
  const H = fnFrom(HSRC);
  const crmHr = ['_hrOnCallback', '_hrSubmit', '_hrDecide', '_hrApi'].filter((n) => src.indexOf('\nfunction ' + n + '(') >= 0);
  const sub = ['_hrOnCallback', '_hrOnPrivateCb', '_hrSubmit', '_hrDecide', '_hrOnGroupMessage', '_hrAskLoc', '_hrAskEmp', '_hrEmployees', '_hrUserByTg'].map(H).join('\n');
  const boot = H('hrBootstrap');
  check('кадри v7.749: окремий проєкт', 'у CRM — лише заглушки (вебхук не падає); у боті кроки заявки без CRM_EXEC_URL; логін — authenticate CRM; одноразовий bootstrap не повертає токен; адмін-маршрути лише з ключем; локації без getLocations CRM',
    {crmHr, stub: new Function(fn('tgHrWebhook') + '\nreturn tgHrWebhook;')()({}), noCrmInSteps: !/CRM_EXEC_URL|_hrCrmAuth/.test(sub),
     login: /_hrCrmAuth\(login, text\)/.test(H('_hrOnPrivateText')) && /action:'authenticate'/.test(H('_hrCrmAuth')),
     bootOnce: /getProperty\('HR_BOT_TOKEN'\) \|\| P\.getProperty\('HR_ADMIN_KEY'\)/.test(boot), noTokenOut: !/token:tok\b|tok\s*}/.test(boot.slice(boot.lastIndexOf('return'))),
     noGetLoc: !/getLocations|_dirCanonLoc/.test(HSRC), size: HSRC.length < 300000,
     canon: new Function(['trim', '_nameFold', '_hrCanonLoc'].map(H).join('\n') + '\nvar _APOSTROPHES = /[\'"]/g; return _hrCanonLoc;')()('позняки', ['Позняки', 'Оранж'])},
    {crmHr: [], stub: {ok: true, moved: true, note: 'hrbot'}, noCrmInSteps: true, login: true, bootOnce: true, noTokenOut: true, noGetLoc: true, size: true, canon: 'Позняки'});
}

// hrbot v1.2: папки Диска — лише з «Кадри_Налаштування»
{
  const H = fnFrom(HSRC), A = 'A'.repeat(33), B = 'B'.repeat(33);
  const mk = (F) => new Function('_hrFolders', 'HR_SET_SHEET', '_hrDrive', [varLineFrom(HSRC)('HR_FOLDER_KEYS'), varLineFrom(HSRC)('HR_FOLDER_MIME'), H('_hrFoldersFrom'), H('_hrFolderId'), H('hrTrashEmptyFolder'), 'return {from:_hrFoldersFrom, id:_hrFolderId, trash:hrTrashEmptyFolder};'].join('\n'))(() => F, 'S',
    (m, u) => (m === 'patch' ? {} : /[?]pageSize/.test(u) ? {files: u.indexOf('C'.repeat(33)) > 0 ? [{id: 'x'}] : []} : {id: 'x', name: 'n', mimeType: 'application/vnd.google-apps.folder'}));
  const M = mk({root: A, files: ''}); let err = ''; try { M.id('files'); } catch (e){ err = e.message; }
  check('кадри hrbot v1.2: папки', 'ID лише з аркуша; немає ID → помилка, а не нова папка в корені; прибирання не чіпає папок із налаштувань і непорожніх; у коді ID папок немає',
    {from: M.from([['HR_DRIVE_ROOT_ID', ' ' + A + ' '], ['HR_DRIVE_FILES_ID', B], ['HR_DRIVE_TEMPLATES_ID', 'сміття'], ['', 'x']]), err: /HR_DRIVE_FILES_ID/.test(err),
     keep: M.trash({id: A}).ok, full: M.trash({id: 'C'.repeat(33)}).ok, empty: M.trash({id: B}).ok,
     noRoot: !/_hrFindOrMakeFolder\('root'|_hrDriveRoot|_hrProp\('HR_DRIVE/.test(HSRC), files: /_hrFolderId\('files'\)/.test(H('_hrEmpFolder')), selfTest: /keepF\[n\] === id/.test(H('hrSelfTest')),
     noIds: !/['"]1[A-Za-z0-9_-]{32}['"]/.test(HSRC)},
    {from: {root: A, templates: '', files: B, buh: ''}, err: true, keep: false, full: false, empty: true, noRoot: true, files: true, selfTest: true, noIds: true});
}

// v7.810 / hrbot v1.3: «Кадри_Налаштування» — лише бот; тест файлів не може писати в групу
{
  const H = fnFrom(HSRC), ft = H('hrFileTest'), api = H('_hrApi');
  const run = (chat) => new Function('_hrProp', 'UrlFetchApp', "var _HR_NO_GROUP = '555', _HR_GROUP_BLOCKED = 0, _HR_STUB = null, _HR_PRIV_STUB = '', _HR_PRIV_LOG = null, _HR_GROUP_SENT = null;\n" + api + '\nreturn _hrApi;')(() => 't', {fetch: () => ({getContentText: () => '{"ok":true}'})})('sendMessage', {chat_id: chat, text: 'x'}).ok;
  check('кадри hrbot v1.3: тест файлів', 'у режимі тесту — лише приват CFO, група відмовляє; заявка не подається; CRM цього аркуша не читає',
    {group: run('-100565'), priv: run('555'), noSubmit: !/_hrSubmit\(|_hrPost\(/.test(ft), off: /_HR_NO_GROUP = false/.test(ft.slice(ft.indexOf('finally'))),
     crm: src.split('\n').filter((l) => l.indexOf('Кадри_Налаштування') >= 0 && !/^\s*\/\//.test(l)).length},
    {group: false, priv: true, noSubmit: true, off: true, crm: 1});
}

// hrbot v1.4: наказ лише з готового шаблону; без нього — причина, без жодного повідомлення
{
  const H = fnFrom(HSRC), V = varLineFrom(HSRC);
  const names = ['_hrDocDone', '_hrTplKey', '_hrTplNorm', '_hrPosFull', '_hrTplVars', '_hrTplPick', '_hrTplProblem', '_hrDocxFill', '_hrA4', '_hrDocBuild', '_hrDocMake', '_hrKindOf', '_hrReqKb'];
  const mk = (tpl, row, calls) => new Function('E', [varBlockFrom(HSRC)('HR_KINDS'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('HR_ST'), V('HR_DOC_WAIT'), V('HR_TPL_NAMES'), V('HR_TPL_FIELDS')].concat(names.map(H)).join('\n')
    + `\nvar LockService = {getScriptLock:function(){ return {tryLock:function(){ return true; }, releaseLock:function(){}}; }}, HR_DOCX_MIME = 'docx', Utilities = {unzip:function(b){ return b; }, zip:function(p){ return {getBytes:function(){ return p[0].x; }}; }, newBlob:function(x){ return {x:x}; }};
    function _hrExport(id){ var b = {getName:function(){ return 'word/document.xml'; }, getDataAsString:function(){ return '<w:p><w:r><w:t>' + E.tpl.text + '</w:t></w:r></w:p>'; }, setContentType:function(){ return [b]; }}; return {getBlob:function(){ return b; }}; }
    function _hrUploadDoc(n, x){ E.calls.push('create'); E.text = x; return {id:'C', webViewLink:'https://d/C'}; }
    function _hrIsoToDmy(x){ return x; } function _hrToday(){ return '24.12.2026'; } function _hrEmpFolder(){ return 'F'; } function _hrTplFiles(){ return E.tpl ? E.tpl.files || [{id:'T', name:E.tpl.name}] : []; }
    function _hrDocText(id){ return id === 'T' ? E.tpl.text : E.text; } function _hrDrive(m, u){ E.calls.push(m + (/copy/.test(u) ? ' copy' : ' trash')); return {id:'C', webViewLink:'https://d/C'}; }
    function _hrReqGet(){ return {row:2, status:E.row['Статус'], H:[]}; } function _hrReqObj(){ return Object.assign({}, E.row); } function _hrReqSet(a, b, p){ Object.assign(E.row, p); } function _hrRefreshGroupMsg(){ E.calls.push('card'); } function _hrMaking(){} function _hrSetProp(k, v){ E.row.mark = v; } var PropertiesService = {getScriptProperties:function(){ return {getProperty:function(){ return E.row.mark || null; }}; }};
    function _hrPdfSave(){ E.calls.push('pdf'); if (E.row.badPdf) throw new Error('PDF не сформовано'); return {id:'P', webViewLink:'https://d/P.pdf'}; } function _hrSendPdf(to, id){ E.calls.push('приват ' + to + ' ' + id); } function _hrLogErr(){}
    function _hrOrg(){ return {}; } function _hrCodes(){ return []; } function _hrFullName(l, e){ return e; } function _hrReqRows(){ return []; } function _hrNextNum(){ return '1-кб/2026'; }
    function _hrSend(){ E.calls.push('SEND'); } return {fill:_hrDocxFill, make:_hrDocMake, kb:_hrReqKb, key:_hrTplKey, vars:_hrTplVars};`)({tpl, row, calls});
  const base = (x) => Object.assign({ID: 'K-1', 'Тип': 'Прийом', 'Працівник': 'Тест Особа', 'Юрособа': 'ТЕСТ ЮО', 'Посада': 'вихователь', 'Дата з': '01.02.2027', 'Дата по': '', 'Днів': '', 'Оклад': '1', 'Статус': 'прийнято', 'Наказ': 'очікує шаблон', DirTgId: '77'}, x);
  const run = (tpl, x) => { const row = base(x), calls = [], m = mk(tpl, row, calls), r = m.make('K-1'); return [r.ok, row['Наказ'], calls.join(',')]; };
  const T = (text, name) => ({name: name || 'Наказ — Прийом', text});
  const row2 = base(), c2 = [], m2 = mk(T('{{PIB}}'), row2, c2); m2.make('K-1'); const again = m2.make('K-1'); row2['Наказ'] = 'очікує шаблон'; const stale = m2.make('K-1');
  check('кадри hrbot v1.4: наказ із шаблону', 'є готовий шаблон → копія й посилання; немає, порожній бланк, невідоме чи порожнє поле → відмова з причиною без копії; надсилань немає; двічі не створює; кнопка — лише прийнятим без наказу',
    {none: run(null), stub: run(T('ШАБЛОН НЕ ЗАПОВНЕНО\n{{PIB}}')), ok: run(T('{{PIB}} з {{DATE_FROM}}', 'наказ - прийом')), badPdf: run(T('{{PIB}}'), {badPdf: 1}), pos: ['помічник', 'Помічник', 'помічник кухаря', 'вихователь'].map((x) => { const m = mk(T('{{PIB}} {{POSADA}}'), base({'Посада': x}), []); return m.vars(base({'Посада': x})).POSADA; }), unknown: run(T('{{PIB}} {{ПІБ}}')), empty: run(T('{{PIB}} по {{DATE_TO}}')), noPib: run(T('текст')),
     dup: run({text: '{{PIB}}', files: [{id: 'T', name: 'Наказ — Прийом'}, {id: 'U', name: 'Наказ — Прийом'}]})[0], legal: run(T('{{PIB}}'), {'Юрособа': 'не внесено'})[1], notOk: run(T('{{PIB}}'), {'Статус': 'нова'}),
     again: [again.already && stale.already, c2.filter((x) => x === 'create').length], keys: ['Відпустка · щорічна', 'Відпустка · без збереження ЗП', 'Відпустка · без збереження ЗП, воєнний стан', 'Лікарняний', 'Звільнення · за угодою сторін', 'Звільнення'].map((t) => m2.key({'Тип': t})),
     kb: [['нова', ''], ['прийнято', 'не сформовано: x'], ['прийнято', 'https://d/C'], ['відхилено', '']].map((x) => m2.kb({ID: 'K-1', 'Статус': x[0], 'Наказ': x[1]}).inline_keyboard.length && m2.kb({ID: 'K-1', 'Статус': x[0], 'Наказ': x[1]}).inline_keyboard[0].length),
     split: m2.fill('<w:p a="1"><w:r><w:t>Я {{P</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">IB}} з </w:t></w:r><w:r><w:t>{{ID}}.</w:t></w:r></w:p><w:p><w:pPr/><w:r><w:t>без</w:t></w:r></w:p>', {PIB: 'А & Б', ID: 'K-1'}).replace(/<[^>]*>/g, '|').replace(/\|+/g, '|'),
     noSend: !/_hrSend\(|_hrPost\(|_hrNotifyCfo\(/.test(['_hrDocMake', '_hrA4', '_hrDocBuild', 'hrTplSetup'].map(H).join('\n'))},
    {none: [false, 'не сформовано: немає шаблону «Наказ — Прийом» у «Шаблони»', 'card'], stub: [false, 'не сформовано: шаблон «Наказ — Прийом» ще не заповнено', 'card'], ok: [true, 'https://d/P.pdf', 'create,pdf,card,приват 77 P'], badPdf: [false, 'не сформовано: PDF не сформовано', 'create,pdf,patch trash,card'],
     pos: ['помічник вихователя', 'помічник вихователя', 'помічник кухаря', 'вихователь'],
     unknown: [false, 'не сформовано: у шаблоні «Наказ — Прийом» невідомі поля: ПІБ', 'card'], empty: [false, 'не сформовано: у заявці немає даних: дата по', 'card'], noPib: [false, 'не сформовано: у шаблоні «Наказ — Прийом» немає поля {{PIB}}', 'card'],
     dup: false, legal: 'не сформовано: не знаю, у якій компанії оформлено працівника. Внесіть його, будь ласка, в таблицю «Кадри – працівники»', notOk: [false, 'очікує шаблон', ''], again: [true, 1], keys: ['vac_a', 'vac_u', 'vac_m', 'sick', 'fire_a', ''], kb: [2, 1, 1, 0], split: '|Я А &amp; Б| з |K-1.|без|', noSend: true});
}

// hrbot v1.10: вхід за номером — роль лише з m.kids; чужий контакт, спільний номер, CFO — відмова
{
  const H = fnFrom(HSRC), V = varLineFrom(HSRC);
  const api = new Function('E', [V('_APOSTROPHES'), V('HR_PHONE_KB')].concat(['_nameFold', '_roleKey', '_actorLocList', '_hrPhoneKey', '_hrPersonKey', '_hrPhoneUser', '_hrReviewerRole', '_hrSubmitRole', '_hrOnContact'].map(H)).join('\n')
    + `\nfunction _hrE(x){ return x; } function _hrUserByTg(){ return null; } function _hrStateSet(){} function _hrSend(c, t){ E.push(t.slice(0, 9)); } function _hrShowMenu(c, u){ E.push('меню'); } function _hrBindUser(t, u){ E.push('bind ' + u.id + ' ' + u.role); }
    function _hrPhoneRows(){ return [{last:'Тестова ', first:'Юлия', phone:'670000001'}, {last:'Перша', first:'Анна', phone:'670000002'}, {last:'Друга', first:'Ольга', phone:'670000002'}, {last:'Головна', first:'Ірина', phone:'670000003'}, {last:'Тестова', first:'Юлия', phone:'670000001'}, {last:'Без', first:'Доступу', phone:'670000004', loc:'Пуща', pos:'вихователь'}, {last:'Нова', first:'Дир', phone:'670000005', loc:'Пуща', pos:'директор'}, {last:'Інша', first:'Дир', phone:'670000006', loc:'Оранж', pos:'директор'}]; } function trim(x){ return String(x).trim(); }
    function _hrActorsLoad(){ return {7:{name:'Тестова Юлія', role:'Legal', loc:''}, 1:{name:'Головна Ірина', role:'CFO', loc:''}, 8:{name:'Перша Анна', role:'director', loc:''}, 9:{name:'Директор Пуща', role:'director', loc:'Пуща, Школа Пуща'}}; }
    return {u:function(p){ var r = _hrPhoneUser(p, _hrPhoneRows(), _hrActorsLoad()); return r.user ? r.user.id : r.error; }, on:function(id, p){ E.length = 0; _hrOnContact({contact:{user_id:id, phone_number:p}}, 'c', '55'); return E.join('|'); }};`)([]);
  check('кадри hrbot v1.10: вхід за номером', 'номер працівника → його користувач m.kids; спільний номер, CFO, без користувача, невідомий, порожній чи чужий контакт — без прив\'язки',
    {dir: api.u('670000005'), dirNo: api.u('670000006'), ok: api.u('+380 67 000-00-01'), many: api.u('380670000002'), cfo: api.u('0670000003'), none: api.u('0670000004'), unk: api.u('0679999999'), bad: api.u(''), on: api.on(55, '380670000001'), alien: /bind/.test(api.on(56, '380670000001')), noId: /bind/.test(api.on(undefined, '380670000001'))},
    {dir: 9, dirNo: 'у вас немає доступу до кадрових заявок', ok: 7, many: 'цей номер записано за кількома працівниками', cfo: 'CFO входить лише за логіном', none: 'у вас немає доступу до кадрових заявок', unk: 'цього номера немає серед працівників у кадровій таблиці', bad: 'номер не розпізнано', on: 'bind 7 Legal|✅ Дякую! |меню', alien: false, noId: false});
}

// hrbot v1.6: реквізити, номер наказу, ПІБ, заповнення шаблонів, діалог звільнення
{
  const H = fnFrom(HSRC), B = varBlockFrom(HSRC), V = varLineFrom(HSRC); const ASKV = [V('HR_ASK_RE'), V('HR_ASK_NAME'), H('_hrAskKinds'), H('_hrNotAsk'), H('_hrKeyAt'), H('_hrYesNo'), H('_hrSumSig'), V('HR_NO_TXT')].join('\n');
  const P = new Function([V('_APOSTROPHES'), ASKV].concat(['_nameFold', '_nameFoldTight', '_hrOrgFrom', '_hrNextNum', '_hrFullNameFrom'].map(H)).join('\n') + '\nreturn {org:_hrOrgFrom, num:_hrNextNum, full:_hrFullNameFrom};')();
  const codes = [['ТЕСТ  Садок ', '12345678'], ['ФОП Тест Особа Іванівна', '1234567890'], ['Без коду', '']], sets = [['HR_LEGAL_NAME_12345678', 'ПЗДО «Тест»']];
  const HD = ['Юрособа', 'Номер наказу'], q = (l, n) => ({H: HD, raw: [l, n]});
  const rows = [q('А', '1-кб/2026'), q('А ', '12-кб/2026'), q('Б', '40-кб/2026'), q('А', '99-кб/2025'), q('А', '')];
  check('кадри hrbot v1.6: реквізити й номер', 'код і підпис — за юрособою, ФОП підписує сам; без коду — порожньо (наказ не сформується); номер — свій ряд у юрособи й року; по батькові — лише внесене',
    {org: P.org('ТЕСТ Садок', codes, sets), fop: P.org('ФОП Тест Особа Іванівна', codes, sets), none: P.org('Без коду', codes, sets).CODE, num: [P.num(rows, 'А', '2026'), P.num(rows, 'Б', '2026'), P.num(rows, 'В', '2026'), P.num(rows, 'А', '2027')],
     full: [P.full([['Пуща', 'Тест Особа', 'Тест Особа Іванівна']], 'Пуща', 'Тест Особа'), P.full([['Пуща', 'Тест Особа', 'Тест Особа Іванівна']], 'Оранж', 'Тест Особа'), P.full([], 'Пуща', 'Тест Особа Іванівна')]},
    {org: {ORG: 'ПЗДО «Тест»', CODE: 'Код ЄДРПОУ 12345678', SIGN_POS: 'Директор', SIGN_NAME: '______________________'}, fop: {ORG: 'Фізична особа-підприємець Тест Особа Іванівна', CODE: 'РНОКПП 1234567890', SIGN_POS: 'Фізична особа-підприємець', SIGN_NAME: 'Тест Особа Іванівна'}, none: '',
     num: ['13-кб/2026', '41-кб/2026', '1-кб/2026', '1-кб/2027'], full: ['Тест Особа Іванівна', '', 'Тест Особа Іванівна']});

  const fill = (files, text, p) => { const c = []; const f = new Function('E', [V('HR_TPL_NAMES'), V('HR_TPL_FIELDS'), "var HR_TPL_STUB = 'ШАБЛОН НЕ ЗАПОВНЕНО', Utilities = {newBlob:function(x){ return {getBytes:function(){ return x; }}; }};", H('_hrTplNorm'), H('_hrTplProblem'), H('hrTplFill')].join('\n')
    + '\nfunction _hrTplFiles(){ return E.files; } function _hrDocText(){ return E.text; } function _hrFolderId(){ return "T"; } function _hrUploadDoc(n){ E.c.push("new " + n); return {id:"N"}; } function _hrDrive(m, u, b){ E.c.push(/upload/.test(u) ? "text" : b); return {}; } return hrTplFill;')({files, text, c})(p); return [f.ok, c.join('|')]; };
  const F = [{id: 'x', name: 'Наказ — Прийом'}], G = '<p>{{PIB}}</p>';
  check('кадри hrbot v1.6: заповнення шаблону', 'порожній бланк заповнює; правлений людьми не чіпає без force; стару назву міняє лише в порожнього; помилковий текст не приймає',
    {stub: fill(F, 'ШАБЛОН НЕ ЗАПОВНЕНО', {tpl: 'hire', html: G}), edited: fill(F, 'текст', {tpl: 'hire', html: G}), force: fill(F, 'текст', {tpl: 'hire', html: G, force: 1}), made: fill([], '', {tpl: 'hire', html: G}),
     ren: fill([{id: 'x', name: 'Наказ — Звільнення'}], 'ШАБЛОН НЕ ЗАПОВНЕНО', {tpl: 'fire_v', html: G, from: 'Наказ — Звільнення'}), renEdited: fill([{id: 'x', name: 'Наказ — Звільнення'}], 'текст', {tpl: 'fire_v', html: G, from: 'Наказ — Звільнення', force: 1}), bad: fill(F, 'ШАБЛОН НЕ ЗАПОВНЕНО', {tpl: 'hire', html: '<p>{{PIB}} {{ХТО}}</p>'}), key: fill(F, '', {tpl: 'fire', html: G}), noLeak: !/p\.key/.test(H('hrTplFill').replace(/\/\/.*/g, ''))},
    {stub: [true, 'text'], edited: [false, ''], force: [true, 'text'], made: [true, 'new Наказ — Прийом'], ren: [true, 'text|{"name":"Наказ — Звільнення за власним бажанням"}'], renEdited: [false, ''], bad: [false, ''], key: [false, ''], noLeak: true});

  const dir = path.join(__dirname, '..', '..', '_hrbot_tpl'), prob = new Function([V('HR_TPL_FIELDS'), V('HR_TPL_NAMES'), "var HR_TPL_STUB = 'ШАБЛОН НЕ ЗАПОВНЕНО';", H('_hrTplProblem'), 'return {p:_hrTplProblem, n:HR_TPL_NAMES};'].join('\n'))();
  const names = fs.readdirSync(dir).filter((f) => /\.html$/.test(f)).sort();
  check('кадри hrbot v1.6: тексти наказів', 'шість наказів, п’ять заяв і шість бланків, усі поля відомі; у наказі є номер, дата, код і підпис, у заяві — кому, від кого, посада; роду «ознайомлена / отримала» немає',
    names.map((f) => { const t = fs.readFileSync(path.join(dir, f), 'utf8'); return [f, !!prob.n[f.replace('.html', '')], prob.p(t, f, null), (/^pk_/.test(f) ? ['PIB', 'ORG'].concat(/list/.test(f) ? ['SURNAME', 'PATR'] : []).filter((k) => !(k === 'ORG' && /list/.test(f))) : /^app_/.test(f) ? ['PIB', 'ORG', 'POSADA', 'DATE_FROM'] : ['PIB', 'ORG', 'CODE', 'NUM', 'DATE_DOC', 'SIGN_POS', 'SIGN_NAME']).every((k) => t.indexOf('{{' + k + '}}') >= 0), /ознайомлена|отримала/.test(t)]; }),
    ['app_fire_a', 'app_fire_v', 'app_vac_a', 'app_vac_m', 'app_vac_u', 'fire_a', 'fire_v', 'hire', 'pk_dog', 'pk_dogf', 'pk_list', 'pk_opys', 'pk_p2', 'pk_zgoda', 'vac_a', 'vac_m', 'vac_u'].map((k) => [k + '.html', true, '', true, false]));

  const rt = (reply, on) => { const log = [], f = new Function('X', ['var _HR_RD = {};', H('_hrReadText'), H('_hrReadText2'), "var HR_OCR_LANGS = ['uk'], Utilities = {base64Encode:function(){ return 'b'; }}, UrlFetchApp = {fetch:function(u, o){ X.push(JSON.parse(o.payload).action); return {getContentText:function(){ if (X.r === null) throw new Error('мережа'); return X.r; }}; }};", 'function _hrProp(k){ return X.on ? k : ""; } function _hrLogErr(m){ X.push("log"); } function _hrOcr(){ return ["ocr"]; } return _hrReadText;'].join('\n')); log.r = reply; log.on = on; return [f(log)([1], 'image/jpeg')[0], log.join()]; };
  check('кадри hrbot v1.19: рукопис читає ШІ', 'є текст від ШІ — береться він; відмова, обрив або немає ключа — Google OCR, як раніше', [rt('{"ok":true,"text":"т"}', 1), rt('{"ok":false,"error":"x"}', 1), rt(null, 1), rt('<html>', 1), rt('', 0)],
    [['т', 'hrAiRead'], ['¦\nocr', 'hrAiRead,log'], ['¦\nocr', 'hrAiRead,log'], ['¦\nocr', 'hrAiRead,log'], ['¦\nocr', '']]);
  const E = {st: null, sent: [], saved: [], full: ''};
  const D = new Function('E', [B('HR_KINDS'), V('HR_NAME_SAME'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('HR_ST'), V('_APOSTROPHES'), ASKV, V('HR_ORG_COMMON'), V('HR_FIRE_WHY')].concat([V('HR_APP_BTN'), V('HR_OCR_LANGS')].concat(['_nameFold', '_nameFoldTight', '_hrAddDays', '_hrFindEmp', '_hrByName', '_hrPickEmp', '_hrChoose', '_hrKindOf', '_hrFireDup', '_hrFireWhat', '_hrFireSame', '_hrFireNext', '_hrNameKey', '_hrFirstKey', '_hrLegalWarn', '_hrLegalFromApp', '_hrLegalByCode', '_hrPatrOk', '_hrNameParts', '_hrNameFromApp', '_hrAppMerge', '_hrOrgIss', '_hrGen', '_hrPosCase', '_hrSpell', '_hrHeadCheck', '_hrHeadIssues', '_hrAppIssues', '_hrFireLaw', '_hrReadFire', '_hrPh', '_hrDatesIn', '_hrPosClean', '_hrPosAsk', '_hrPosPick', '_hrPosMiss', '_hrPosFull', '_hrLev', '_hrOther', '_hrReadApp', '_hrOnPrivateFile', '_hrSubmitRole', '_hrReviewerRole', '_hrAppParse', '_hrAppDate', '_hrEmpName', '_hrAfterEmp', '_hrOnPrivateCb', '_hrOnPrivateText'].map(H))).join('\n')
    + `\nfunction _hrState(){ return E.st && JSON.parse(JSON.stringify(E.st)); } function _hrStateSet(t, s){ E.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrUserByTg(){ return {id:9, name:'Директор', role:'director'}; }
    function _hrSend(c, t){ E.sent.push(t); } function _hrAsk(c, t, k){ E.kb = (k || []).map(function(r){ return r[0].callback_data; }); } function _hrToday(){ return '2026-12-28'; } function _hrParseDate(){ return '2027-01-15'; } function _hrIsoToDmy(x){ return x; }
    function _hrEmployees(){ return [{rowNum:5, last:'Тест', first:'Особа', loc:'Пуща', legal:'ЮО', reg:1, pos:'няня'}, {rowNum:6, last:'Двійник', first:'Анна', loc:'Пуща', legal:'ЮО', reg:1, pos:'няня'}, {rowNum:7, last:'Двійник', first:'Ольга', loc:'Оранж', legal:'ЮО', reg:1, pos:'няня'}, {rowNum:8, last:'Чужий', first:'Іван', loc:'Кругла', legal:'ЮО', reg:1, pos:'няня'}]; } function _hrFullName(){ return E.full; } function _hrFullNameSave(l, e, f){ E.saved.push(f); return true; } function _hrFullBy(){ return E.by || ''; } function _hrSummary(c, st){ st.step = 'confirm'; E.st = JSON.parse(JSON.stringify(st)); } function _hrTgBlob(){ return {getBytes:function(){ return 1; }}; } function _hrReadText(b, m){ return _hrOcr(b, m); } function _hrOcr(){ return [].concat(E.ocr); } function _hrOrg(){ return {}; } function _hrTrashFiles(){ E.trash = (E.trash || 0) + 1; } function _hrDraft(st, x){ (E.dr = E.dr || []).push(x.slice(0, 2)); st.dc = {m:1}; } function _hrDraftEnd(st, x){ if (st && st.dc){ E.dr.push('end ' + x.slice(0, 2)); } } function _hrDraftLink(st){ st.kl = 'K'; E.kl = (E.kl || 0) + 1; } function _hrReqRows(){ return E.rows || []; } function _hrCodes(){ return E.codes || []; } function _hrFolderUrl(x){ return x; } function _hrLogErr(x){ E.sent.push('ERR ' + x); } function _hrUserLocs(){ return ['Пуща', 'Оранж']; } function _hrSaveTgFile(){ return {id:'F1', folderUrl:'u'}; }
    return {photo:function(){ return _hrOnPrivateFile({photo:[{file_id:'P'}]}, 'c', 't'); }, parse:_hrAppParse, miss:_hrPosMiss, cb:function(){ return _hrOnPrivateCb({}, 'c', 't', ['h'].concat([].slice.call(arguments))); }, tx:function(t){ return _hrOnPrivateText({text:t}, 'c', 't'); }};`)(E);
  const go = (kind) => { E.st = {tg: 't', kind, loc: 'Пуща', step: 'emp'}; D.cb('e', '5'); return E.st.step; }, o = {};
  o.fire = [go('fire')]; D.tx('два слова'); o.fire.push(E.st.step); D.tx('іванівна'); o.fire.push(E.st.step, E.kb.join()); D.cb('fr', 'zzz'); o.fire.push(E.st.step); D.cb('fr', 'a'); o.fire.push(E.st.step, E.st.ftype); D.tx('15.01.2027'); o.fire.push(E.st.step);
  o.vac = [go('vac')]; D.cb('np', ''); o.vac.push(E.st.step, E.kb.join()); D.cb('t', 'm'); o.vac.push(E.st.step, E.st.vtype);
  o.sick = go('sick'); E.full = 'Тест Особа Іванівна'; o.known = go('fire'); o.saved = E.saved;
  const by = (x) => { E.st = {tg: 't', kind: 'fire', step: 'loc', locs: ['Пуща', 'Оранж']}; D.tx(x); return [E.st.step, E.st.loc || '']; };
  o.name = [by('тест'), by('Чужий'), by('двійник')]; D.cb('e', '8'); o.name.push(E.st.step); D.cb('e', '7'); o.name.push([E.st.step, E.st.loc]); D.cb('fr', 'a'); D.cb('ld', '2026-12-28'); o.name.push([E.st.step, E.st.from]);
  D.photo(); o.name.push([E.st.step, E.st.docs.length]);
  o.ph = ['від Двіник 9.0 няня\nЗаява\nПрошу звільнити мене з посади няні з 2.8. грудня, 2026 р. за згодою сторон', 'Довідка про доходи', 'від Нечитко А.\nЗаява\nПрошу звільнити мене 28.12.2026 за власним бажанням'].map((x) => { E.st = null; E.ocr = x; D.photo(); return E.st && [E.st.step, E.st.emp || '', E.st.ftype || '', E.st.from || '', (E.st.found || []).length]; });
  D.tx('Тест'); o.ph.push([E.st.step, E.st.loc, E.st.docs.length, E.st.warns.map((w) => w.split(' → ')[0])]);
  E.ocr = 'Довідка'; D.photo(); const keep = E.st.emp; E.ocr = 'від Тест Особа Іванівна\nпосада няня\nЗаява\nПрошу звільнити мене 15.01.2027 за угодою сторін'; D.photo(); o.redo = [keep, E.trash, E.st.step, E.st.bad, E.st.warns.length]; o.dr = E.dr.slice(-2); D.cb('x', ''); o.dr.push(E.dr.pop());
  E.st = {tg: 't', kind: 'fire', step: 'fdoc', loc: 'Пуща', emp: 'Тест Особа', legal: 'ЮО', legalHr: 'ЮО', pos: 'няня', from: '2026-12-28', ftype: 'a'}; E.ocr = 'від Тест Особа Іванівна\nпосада няня\nЗаява\nПрошу звільнити мене 15.01.2027 за угодою сторін'; D.photo(); o.menu = [E.st.step, E.st.fd, E.st.kl, E.st.docs.length];
  E.st = null; E.ocr = 'від Тест Особа Іванівна\nпосада няня\nЗаява\nПрошу звільнити мене з 30.12.2026 за угодою сторін\n28.12.2026'; D.photo(); o.fd = [E.st.from, E.st.fd]; D.cb('ed', ''); o.fd.push(E.kb.join()); E.st.ftype || D.cb('fr', 'a'); o.fd.push(E.kb.join()); D.cb('ld', '2026-12-28'); o.fd.push(E.st.fd, E.st.bad, E.kb.join()); D.cb('fd', ''); o.fd.push(E.st.from, E.st.fd, E.st.bad);
  check('кадри hrbot v1.6: діалог', 'по батькові питає раз і лише для наказу; звільнення — з підставою; відпустка має третій вид', o,
    {menu: ['confirm', '2027-01-15', 'K', 1], fd: ['2027-01-15', '', 'h|fr|v,h|fr|a', 'h|ld|2027-01-15', '2027-01-15', 2, 'h|ld|2027-01-15', '2027-01-15', '', 1], fire: ['patr', 'patr', 'ftype', 'h|fr|v,h|fr|a', 'ftype', 'last', 'a', 'fdoc'], vac: ['patr', 'vtype', 'h|t|a,h|t|u,h|t|m', 'from', 'm'], sick: 'start', known: 'ftype', saved: ['Тест Особа Іванівна', 'Тест Особа'], name: [['ftype', 'Пуща'], ['loc', ''], ['emp', ''], 'emp', ['ftype', 'Оранж'], ['fdoc', '2026-12-28'], ['confirm', 1]], ph: [['emp', '', 'a', '2027-01-15', 2], null, ['loc', '', 'v', '2027-01-15', 0], ['confirm', 'Пуща', 1, ['Розрахунок, компенсація відпустки й копія наказу — у день звільнення, 2027-01-15 (КЗпП, ст. 47, 83, 116)', '👀 почерк не розібрано, звірити очима: ПІБ повністю, підпис працівника, дата написання заяви']]], redo: ['Тест Особа', 1, 'confirm', 1, 3], dr: ['end 🔁', '⏳ ', 'end ✖️']});

  { // v1.32: журнал дій, розпочате й не подане, короткий рік у відпустці, подвійний натиск
    const J = {log: [], rows: [], locks: 0, sent: '', err: [], props: {}}, reqs = [{'ID': 'K-1', 'Коли': '30.12.2026 09:00', 'Директор': 'Директор А', 'Тип': 'Прийом', 'Працівник': 'Савка Марта', 'Локація': 'Альфа', 'Статус': 'прийнято', 'Ким опрацьовано': 'Кадри Б', 'Коли опрацьовано': '30.12.2026 10:00', 'DirTgId': '7'}];
    const L = new Function('J', 'R', [V('HR_LOG_SHEET'), V('HR_LOG_HEADER'), V('HR_ST'), B('HR_KINDS'), V('_APOSTROPHES')].concat(['_nameFold', '_hrDmyToIso', '_hrJ', '_hrIsReq', '_hrJSeed', '_hrJFlush', '_hrJPick', '_hrJShow', '_hrUnsent'].map(H)).join('\n') + `
      var _HR_J = [], _HR_FAKE_FILE = false, _HR_PRIV_STUB = '', _HR_STUB = null, LockService = {getScriptLock:function(){ return {tryLock:function(){ return !J.busy; }, releaseLock:function(){ J.locks++; }}; }};
      var PropertiesService = {getScriptProperties:function(){ return {getProperties:function(){ return J.props; }, setProperty:function(k, v){ J.props[k] = v; }, deleteProperty:function(k){ delete J.props[k]; }}; }}, Utilities = {formatDate:function(){ return '30.12 12:00'; }};
      function _hrNow(){ return '30.12.2026 12:00'; } function _hrUserByTg(t){ return {7:{name:'Директор А'}}[t]; } function _hrE(x){ return String(x).replace(/</g, '&lt;'); } function _hrLogErr(x){ J.err.push(x); } function _hrReviewerRole(x){ return x === 'hr'; } function _hrEmployees(){ return []; } function _hrUserLocs(){ return ['Альфа']; } function _hrSend(c, t){ J.sent = t; }
      function _hrReqRows(){ return R; } function _hrReqObj(x){ return x; }
      function _hrSheet(){ return {getLastRow:function(){ return J.rows.length + 1; }, getMaxRows:function(){ return 3; }, insertRowsAfter:function(x, n){ J.ins = (J.ins || 0) + 1; }, getRange:function(){ var g = {setNumberFormat:function(){ return g; }, setValues:function(v){ J.rows = J.rows.concat(v); return g; }}; return g; }, getDataRange:function(){ return {getValues:function(){ return [HR_LOG_HEADER].concat(J.rows); }}; }}; }
      return {j:_hrJ, f:_hrJFlush, p:_hrJPick, s:_hrJShow, u:_hrUnsent, stub:function(x){ _HR_STUB = x; }};`)(J, reqs), o = {};
    L.f(); o.none = J.rows.length; L.j('7', '', 'Бот просить виправити заяву', {kind: 'fire', emp: 'Гнатюк Олег', loc: 'Бета'}, 'посада'); L.f(); L.f(); o.seed = J.rows.map((x) => [x[1], x[2], x[3], x[6]].join('|')); o.locks = J.locks;
    L.stub([]); L.j('7', '', 'тест', {}); L.stub(null); L.f(); o.stub = J.rows.length;
    o.pick = [L.p(J.rows, '', null).length, L.p(J.rows, 'к-1', null).length, L.p(J.rows, 'гнатюк', null).length, L.p(J.rows, '', ['Гамма'], '7').length, L.p(J.rows, '', ['Гамма'], '9').length, L.p(J.rows, '', null)[0][4]];
    L.s('c', '7', {role: 'hr', id: 5}, ''); o.show = [/30\.12\.2026/.test(J.sent), /Кадри Б<\/b> — Прийнято: прийом, Савка Марта, Альфа · № K-1/.test(J.sent)]; L.s('c', '7', {role: 'hr', id: 5}, 'нема'); o.show.push(/Поки записів немає/.test(J.sent));
    J.busy = 1; L.j('', 'бот', 'Наказ сформовано', reqs[0]); L.f(); o.busy = [J.rows.length, J.err.length, Object.keys(J.props).length]; J.busy = 0; L.j('', 'бот', 'Далі', reqs[0]); L.f(); o.late = [J.rows.slice(-2).map((x) => x[2]).join(), Object.keys(J.props).length, J.ins > 0];
    J.props = {HRST_7_fire: JSON.stringify({kind: 'fire', emp: 'Гнатюк Олег', loc: 'Бета', step: 'confirm', bad: 1, at: 5}), HRST_7: '{"step":"login"}', HRST_8_docs: '{"kind":"docs"}', HRST_9_vac: 'зіпсовано'}; o.un = L.u().map((x) => [x.who, x.emp, x.wait]);
    check('кадри hrbot v1.32: журнал', 'хто, що й коли; перший запис — з історією заявок; директор бачить свої локації й свої дії; збій журналу не спиняє', o,
      {none: 0, seed: ['Директор А|Подано|Прийом|K-1', 'Кадри Б|Прийнято|Прийом|K-1', 'Директор А|Бот просить виправити заяву|Звільнення|'], locks: 1, stub: 3, pick: [3, 2, 1, 2, 0, 'Гнатюк Олег'], show: [true, true, true], busy: [3, 1, 1], late: ['Наказ сформовано,Далі', 0, true], un: [['Директор А', 'Гнатюк Олег', 'бот чекає виправлену заяву']]});
  }
  { // v1.32: друга заява на ту саму дату — одразу; інша дата — попередження; відхилена не рахується
    const app = 'від Тест Особа Іванівна\nпосада няня\nЗаява\nПрошу звільнити мене 15.01.2027 за власним бажанням\n', q = (rows, wr) => { E.rows = rows; E.st = null; E.sent = []; E.ocr = app + wr; D.photo(); return [E.st && E.st.step, E.sent.filter((x) => /уже оформлюємо/.test(x)).length, E.st ? E.st.warns.filter((w) => /одна$|заднім/.test(w)).length : 0]; };
    const R = (from, status) => [{id: 'K-7', type: 'Звільнення · за угодою сторін', loc: 'Пуща', emp: 'Тест Особа', from, status}], d2 = [q(R('2027-01-15', 'прийнято'), '28.12.2026'), q(R('2027-01-20', 'прийнято'), '28.12.2026'), q(R('2027-01-15', 'відхилено'), '28.12.2026'), q([], '28.12.26')]; E.rows = [];
    const DI = new Function(H('_hrDatesIn') + '\nreturn _hrDatesIn;')(), OI = new Function([V('_APOSTROPHES'), ASKV, V('HR_ORG_COMMON'), H('_nameFold'), H('_hrLev'), H('_hrOrgIss')].join('\n') + '\nreturn _hrOrgIss;')();
    const AD = new Function([H('_hrParseDate'), H('_hrAddDays'), H('_hrAppDate')].join('\n') + '\nreturn _hrAppDate;')();
    check('кадри hrbot v1.32: дубль звільнення, рік двома цифрами, юрособи немає', 'та сама дата й інша підстава — заміна, не стоп (v1.34); інша дата — теж заміна (v1.34.1); «не внесено» — не назва закладу',
      {d2, y: [DI('05.01.2027 року 30.12.26', '2026-12-30'), DI('30.12.261', '2026-12-30')], ad: AD('з 05.01.27', '2026-12-30'), oi: OI('директору дитячий садок мрія заява прошу', {}, 'не внесено')},
      {d2: [['confirm', 0, 0], ['confirm', 0, 0], ['confirm', 0, 0], ['confirm', 0, 0]], y: [['2027-01-05', '2026-12-30'], []], ad: '2027-01-05', oi: {bad: [], eye: []}});
  }
  { // v1.34: інша підстава на ту саму дату — заміна; та сама — стоп
    const app = (w) => 'від Тест Особа Іванівна\nпосада няня\nЗаява\nПрошу звільнити мене 15.01.2027 ' + w + '\n28.12.2026', R = (id, w, status, from) => ({id, type: 'Звільнення · ' + w, loc: 'Пуща', emp: 'Тест Особа', from: from || '2027-01-15', status});
    const q = (rows, w) => { E.rows = rows; E.st = null; E.sent = []; E.ocr = app(w); D.photo(); return E.st ? [E.st.repl || '', E.st.warns.filter((x) => /^🔄|лишити має одна/.test(x)).map((x) => x.slice(0, 60)).join('|')] : E.sent.filter((x) => /уже оформлюємо/.test(x)).length; }, A = 'за угодою сторін', W = 'за власним бажанням';
    const got = {a2v: q([R('K-2', A, 'прийнято')], W), v2a: q([R('K-2', W, 'нова')], A), same: q([R('K-2', W, 'прийнято')], W), back: q([R('K-2', A, 'відхилено'), R('K-5', W, 'прийнято')], A), both: q([R('K-2', A, 'прийнято'), R('K-5', W, 'нова')], A), other: q([R('K-2', A, 'прийнято', '2027-01-20')], W), past: q([R('K-2', A, 'прийнято', '2026-11-20')], W), none: q([], W)}; E.rows = [];
    check('кадри hrbot v1.34: заміна підстави', 'інша підстава — нова заява замінює стару; та сама — «уже оформлюємо»; закрита не заважає; інша дата — теж заміна; минуле звільнення не чіпає', got,
      {a2v: [['K-2'], '🔄 Замінює заявку № K-2 (за угодою сторін, прийнято). Попере'], v2a: [['K-2'], '🔄 Замінює заявку № K-2 (за власним бажанням, нова). Поперед'], same: 1, back: [['K-5'], '🔄 Замінює заявку № K-5 (за власним бажанням, прийнято). Поп'], both: 1, other: [['K-2'], '🔄 Замінює заявку № K-2 (за угодою сторін, з 2027-01-20, при'], past: ['', '⚠️ на цю людину вже є заявка № K-2 на звільнення 2026-11-20 '], none: ['', '']});
    const T = {}, mkO = (id, type, st, w) => ({'ID': id, 'Тип': type, 'Статус': st, 'Попередження': w || '', 'Наказ': id === 'K-2' ? 'https://d/x' : 'очікує', 'Номер наказу': '2-кб/2026'});
    const X = new Function('T', [B('HR_KINDS'), V('HR_ST'), V('_APOSTROPHES')].concat(['_nameFold', '_nameFoldTight', '_hrKindOf', '_hrFireWhat', '_hrFireDup', '_hrFireSame', '_hrReplIds', '_hrReplClose', '_hrDocDone'].map(H)).join('\n') + "function _hrNow(){ return 'зараз'; } function _hrReqGet(id){ return T.db[id] || null; } function _hrReqObj(r){ return Object.assign({}, r.o); } function _hrReqSet(row, H, p){ T.set.push([row, p['Статус'], p['Причина відхилення']]); } return function(id){ T.set = []; var r = T.db[id]; return [_hrReplClose(r, r.o, {name:'К'}).map(function(x){ return x.o.ID + ' ' + x.was; }).join(), T.set]; };")(T);
    const row = (id, w, st, n, warn, emp, from) => ({id, row: n, H: [], type: 'Звільнення · ' + w, loc: 'Пуща', emp: emp || 'Тест Особа', from: from || '2027-01-15', status: st, o: mkO(id, 'Звільнення · ' + w, st, warn)}), rep = '⚠️ щось\n🔄 Замінює заявку № K-2 (за угодою сторін, прийнято), № K-9 (за угодою сторін, нова). Попередню закрию, коли кадри приймуть цю';
    T.db = {'K-2': row('K-2', A, 'прийнято', 3), 'K-9': row('K-9', A, 'нова', 4, '', 'Інша Людина'), 'K-6': row('K-6', W, 'прийнято', 7, rep), 'K-7': row('K-7', W, 'прийнято', 8, 'текст № K-2')};
    check('кадри hrbot v1.34: стара заявка закривається', 'лише названа в заміні, лише та сама людина й дата; наказ позначено недійсним', [X('K-6'), X('K-7')], [['K-2 прийнято', [[3, 'відхилено', 'замінено заявкою № K-6 (за власним бажанням). Наказ № 2-кб/2026 за цією заявкою не використовувати']]], ['', []]]);
  }
  { // v1.34: «Кадри – працівники»
    const F = ['_nameFold', '_nameFoldTight', '_hrLev', '_hrNameKey', '_hrFirstKey', '_hrRegHit', '_hrRegFind', '_hrRegMerge', '_hrEmpName', '_hrRegStr', '_hrRegPos'].map(H).join('\n'), G = new Function(V('_APOSTROPHES') + V('HR_NAME_SAME') + F + '\nreturn {hit:_hrRegHit, merge:_hrRegMerge, pos:_hrRegPos};')();
    const P = (row, pib, legal, loc, pos) => ({row, pib, legal, loc, pos: pos || ''}), e = (n, last, first, loc, legal) => ({rowNum: n, last, first, loc, legal: legal || '', pos: 'охоронець'});
    const reg = [P(2, 'Савка Юлія Іванівна', 'Садок', 'Офіс', 'юрист'), P(3, 'Гнатюк Ольга Іванівна', 'А', 'Пуща', 'вихователь'), P(4, 'Гнатюк Тетяна Іванівна', 'Б', 'Пуща'), P(5, 'Директорко Ірина Олегівна', 'А', 'Офіс'), P(6, 'Директорко Ірина Олегівна', 'Б', 'Офіс'), P(7, 'Новенька Анна Олегівна', 'Б', 'Кругла', 'кухар')];
    const m = G.merge([e(1, 'Савка', 'Юлия', 'Менеджмент'), e(2, 'Гнатюк', 'Таня', 'Пуща', 'НеТа'), e(3, 'Директорко', 'Ірина', 'Менеджмент', 'А'), e(4, 'Чужинець', 'Іван', 'Пуща', 'А')], reg).map((x) => [x.last, x.legal, x.opos || '', x.reg || 0, (x.many || []).join(), x.loc].join('|'));
    check('кадри hrbot v1.34: компанія з таблиці працівників', 'за прізвищем та ім’ям; «Юлия» = «Юлія»; компанія й посада — з нової таблиці, а не за локацією; кілька компаній — не вгадує; кого немає в старій — додає', [m, G.hit('Савка', 'Марта', 'Савка Юлія Іванівна'), G.hit('Зразиченко', 'Марина', 'Зразіченко Марина П'), G.hit('Зразиченко', 'Марина', 'Зразиченко Карина П'), G.merge([e(1, 'Зразиченко', 'Марина', 'Пуща', 'А')], [P(2, 'Зразиченко Карина П', 'Б', 'Пуща')]).map((x) => [x.first, x.legal, x.near || '', x.pib || ''].join('|')), G.hit('Зразюк', 'Ірина', 'Зразик Ірина П'), G.pos('завідувач госопдраством'), G.pos('заступник дир. з економ.питань')],
      [['Савка|Садок|юрист|1||Менеджмент', 'Гнатюк|Б||1||Пуща', 'Директорко|||1|А,Б|Менеджмент', 'Чужинець|А||0||Пуща', 'Гнатюк|А|вихователь|1||Пуща', 'Новенька|Б|кухар|1||Кругла'], 0, 2, 1, ['Марина|А|Зразиченко Карина П|', 'Карина|Б||Зразиченко Карина П'], 0, 'завідувач господарством', 'заступник директора з економічних питань']);
    // запис подій: справжній _hrRegPut на аркушах у пам’яті
    const sh = (rows) => ({rows, getLastRow() { return rows.length; }, deleteRow(n) { rows.splice(n - 1, 1); }, getRange(r, c, n, w) { const g = {setNumberFormat: () => g, setValues(v) { v.forEach((x, i) => { rows[r - 1 + i] = x.slice(); }); return g; }, getValues: () => rows.slice(r - 1, r - 1 + n).map((x) => x.slice(c - 1, c - 1 + w))}; return g; }});
    const S = {}, put = new Function('S', [B('HR_KINDS'), V('_APOSTROPHES'), V('HR_NAME_SAME'), V('HR_REG_HEADER'), V('HR_EV_HEADER')].join('\n') + F + ['_hrKindOf', '_hrDocDone', '_hrFiredPast', '_hrRegPut'].map(H).join('\n') + "var _HR_FAKE_FILE = false, _HR_STUB = null, HR_EV_TAB = 'e', HR_REG_TAB = 'p', LockService = {getScriptLock:function(){ return {tryLock:function(){ return true; }, releaseLock:function(){}}; }}, Utilities = {formatDate:function(d){ return '2026-12-31'; }}; function _hrRegTab(n){ return S[n]; } function _hrFullName(l, x){ return x + ' Іванівна'; } function _hrOrg(){ return {CODE:'Код ЄДРПОУ 123'}; } function _hrNow(){ return 'зараз'; } function _hrToday(){ return '2026-12-31'; } function _hrRegDrop(){} function _hrLogErr(m){ S.err = m; } return _hrRegPut;")(S);
    const HD = ['ПІБ'], per = (n, c) => [n, c, '1', 'Пуща', 'няня', '1', '9600', '', '', 'працює', '', '', '', '']; S.e = sh([HD]); S.p = sh([HD, per('Савка Юлія Іванівна', 'Садок'), per('Савка Юлія Іванівна', 'Школа'), per('Савка Юлія Петрівна', 'Садок')]);
    const ob = (id, t, x) => Object.assign({'ID': id, 'Тип': t, 'Працівник': 'Савка Юлія', 'Юрособа': 'Садок', 'Локація': 'Пуща', 'Дата з': '05.01.2027', 'Наказ': '', 'Ким опрацьовано': 'К'}, x), see = () => S.p.rows.slice(1).map((x) => [x[8], x[9], x[11]].join('|')), o = {};
    put(ob('K-2', 'Звільнення · за угодою сторін')); o.fire = see(); put(ob('K-2', 'Звільнення · за угодою сторін'), 'замінено заявкою № K-6'); o.back = see(); put(ob('K-6', 'Звільнення · за власним бажанням')); put(ob('K-6', 'Звільнення · за власним бажанням', {'Наказ': 'https://d/1', 'Номер наказу': '3-кб/2027'})); o.again = see(); o.ev = S.e.rows.slice(1).map((x) => [x[0], x[10], x[14]].join('|'));
    put(ob('K-8', 'Прийом', {'Працівник': 'Нова Ганна Олегівна', 'Оклад': '9600', 'Посада': 'кухар'})); put(ob('K-8', 'Прийом', {'Працівник': 'Нова Ганна Олегівна', 'Оклад': '9600'})); o.hire = [S.p.rows.length, S.p.rows[4].slice(0, 12).join('|')]; put(ob('K-8', 'Прийом', {'Працівник': 'Нова Ганна Олегівна'}), 'видалено'); put(ob('K-6', 'Звільнення · за власним бажанням'), 'видалено'); put(ob('K-9', 'Відпустка · щорічна')); o.del = [S.p.rows.length, see(), S.e.rows.length, S.err || ''];
    check('кадри hrbot v1.34: бот пише в таблицю', 'звільнення — лише в тій компанії й тій людині; заміна й видалення повертають як було; прийом — новий рядок один раз; кожна подія один рядок', o,
      {fire: ['05.01.2027|звільнено з 05.01.2027|K-2', '|працює|', '|працює|'], back: ['|працює|', '|працює|', '|працює|'], again: ['05.01.2027|звільнено з 05.01.2027|K-6', '|працює|', '|працює|'], ev: ['K-2||замінено заявкою № K-6', 'K-6|3-кб/2027|прийнято'], hire: [5, 'Нова Ганна Олегівна|Садок|123|Пуща|кухар|1|9600|05.01.2027||працює|K-8|'], del: [4, ['|працює|', '|працює|', '|працює|'], 3, '']});
    S.p = sh([HD, per('Савка Юлія Іванівна', 'Садок'), per('Савка Юлія Петрівна', 'Садок')]); const two = {'Працівник': 'Савка Юлія'}, S2 = {};
    { const pt2 = new Function('S', [B('HR_KINDS'), V('_APOSTROPHES'), V('HR_NAME_SAME'), V('HR_REG_HEADER'), V('HR_EV_HEADER')].join('\n') + F + ['_hrKindOf', '_hrDocDone', '_hrFiredPast', '_hrRegPut'].map(H).join('\n') + "var _HR_FAKE_FILE = false, _HR_STUB = null, HR_EV_TAB = 'e', HR_REG_TAB = 'p', LockService = {getScriptLock:function(){ return {tryLock:function(){ return true; }, releaseLock:function(){}}; }}; function _hrRegTab(n){ return S[n]; } function _hrFullName(l, x){ return x; } function _hrNow(){ return 'зараз'; } function _hrToday(){ return '2026-12-31'; } function _hrRegDrop(){} function _hrLogErr(){} return _hrRegPut;")(S);
      S2.two = /кілька людей/.test(pt2(ob('K-20', 'Звільнення · за угодою сторін', two))); S2.none = /не знайшов рядка/.test(pt2(ob('K-21', 'Звільнення · за угодою сторін', {'Працівник': 'Чужинець Іван'}))); S2.rows = see(); }
    check('кадри hrbot v1.34: не вгадує, кого звільнити', 'двоє з одним іменем або нікого — рядки не чіпає, каже кадрам', S2, {two: true, none: true, rows: ['|працює|', '|працює|']});
    const LF = new Function([V('_APOSTROPHES'), H('_nameFold'), H('_hrRegStr'), H('_hrLegalByCode'), H('_hrLegalFromApp')].join('\n') + "function _hrCodes(){ return [['Садок', '12345678'], ['ФОП Зразок', '1234567890'], ['Чужа', '87654321']]; } return function(st, t){ return [_hrLegalFromApp(st, t), st.legal]; };")();
    check('кадри hrbot v1.34: компанія за кодом', 'кілька компаній — код ФОП теж читає; чужу не бере; відому не міняє', [LF({many: ['Садок', 'ФОП Зразок'], legal: 'не внесено'}, 'код 1234567890'), LF({many: ['Садок', 'ФОП Зразок'], legal: 'не внесено'}, 'код 87654321'), LF({reg: 1, legalHr: 'Садок', legal: 'Садок'}, 'код 87654321')], [[true, 'ФОП Зразок'], [false, 'не внесено'], [false, 'Садок']]);
    const FX = {}, LX = new Function('E', [B('HR_KINDS'), H('_hrKindOf'), H('_hrLegalWarn'), H('_hrLegalFix')].join('\n') + "function _hrEmpFind(){ return E.em; } function _hrReqSet(a, b, p){ E.set = p; } return _hrLegalFix;")(FX), fx = (em, legal, w, type) => { FX.em = em; FX.set = null; const q = {'Тип': type || 'Звільнення · за угодою сторін', 'Юрособа': legal, 'Попередження': w}; LX(q, {}); return [q['Юрособа'], q['Попередження'].slice(0, 45), !!FX.set]; }, lw = '⚠️ немає. Компанію «А» взято за локацією, звірте\nінше';
    check('кадри hrbot v1.34: компанію уточнює перед рішенням', 'за локацією → справжня; кілька → не вгадує; відому не чіпає', [fx({reg: 1, legal: 'Б'}, 'А', lw), fx({reg: 1, legal: '', many: ['А', 'Б']}, 'А', lw), fx({reg: 1, legal: 'Б'}, 'А', 'інше'), fx({reg: 1, legal: 'Б'}, 'не внесено', ''), fx(null, 'А', lw), fx({reg: 1, legal: 'Б'}, 'А', lw, 'Прийом')].map((x) => [x[0], x[2]].join()), ['Б,true', 'не внесено,true', 'А,false', 'Б,true', 'А,false', 'А,false']);
    check('кадри hrbot v1.34.3: накази заявки', 'лише накази саме цієї заявки', new Function(H('_hrOrdersOf') + '\nreturn _hrOrdersOf;')()(['Наказ — Прийом_Тест_K-1', 'Наказ — Прийом_Тест_K-1.pdf', 'Наказ — Прийом_Тест_K-11', 'Паспорт_Тест_K-1.jpg', 'Бланк — Згода_K-1'].map((name) => ({name})), 'K-1').length, 2);
    const CF = new Function([B('HR_KINDS'), V('HR_ST'), V('_APOSTROPHES'), H('_nameFold'), H('_nameFoldTight'), H('_hrKindOf'), H('_hrOverlap'), H('_hrConflicts'), H('_hrFireDup'), H('_hrFireSame')].join('\n') + "function _hrToday(){ return '2026-12-31'; } return {c:_hrConflicts, f:_hrFireSame};")(), cr = [{id: 'K-1', type: 'Відпустка · щорічна', loc: 'Л', emp: 'А Б', from: '2027-01-05', to: '2027-01-10', status: 'нова', legal: 'Садок'}, {id: 'K-2', type: 'Звільнення · за угодою сторін', loc: 'Л', emp: 'А Б', from: '2027-01-05', status: 'нова', legal: 'Садок'}], cq = (l) => [CF.c(cr, 'Л', 'А Б', '2027-01-06', '2027-01-07', '', l).length, CF.f(cr, {loc: 'Л', emp: 'А Б', from: '2027-01-05', legal: l}).length];
    check('кадри hrbot v1.34: дві компанії — дві заявки', 'інша компанія — не дубль і не перетин; невідома — перевіряємо', [cq('Школа'), cq('Садок'), cq('не внесено')], [[0, 0], [1, 1], [1, 1]]);
    // компанія на двох рядках, коротка дата: заява не має «помилок»
    const AK = new Function([V('_APOSTROPHES'), ASKV, V('HR_ORG_COMMON'), H('_nameFold'), H('_hrLev'), H('_hrOrgIss')].join('\n') + '\nreturn _hrOrgIss;')(), tx = 'директору приватного закладу дошкільної освіти\n зразок - дитячий\nсадок\nшевченку тарасу григоровичу\nсавки юлії іванівни\nзаява\nпрошу надати відпустку без збереження заробітної плати з 05.01.2027 по 10.01.2027 року за сімейними обставинами\n30.12.26';
    check('кадри hrbot v1.34: назва закладу на двох рядках', 'переніс рядка — не помилка', AK(tx, {ORG: 'ПЗДО «Зразок – дитячий садок»', CODE: ''}, 'ЗО Зразок Дитячий Садок'), {bad: [], eye: []});
    const AQ = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrParseDate'), H('_hrAddDays'), H('_hrDatesIn'), H('_hrAskParse')].join('\n') + '\nreturn _hrAskParse;')(), aw = (d) => { const a = AQ(tx.replace('30.12.26', d), 'vac', '2026-12-31'); return [a.from, a.to, a.wr].join(); };
    check('кадри hrbot v1.34: дата написання', '«30.12.26», «30.12 26», «30. 12. 26» читаються; «24 дні» — не рік', [aw('30.12.26'), aw('30.12 26'), aw('30. 12. 26 підпис'), aw(''), AQ('заява прошу надати щорічну відпустку з 11.01 24 дні', 'vac', '2026-12-31').from.slice(0, 4) === '2024'], ['2027-01-05,2027-01-10,2026-12-30', '2027-01-05,2027-01-10,2026-12-30', '2027-01-05,2027-01-10,2026-12-30', '2027-01-05,2027-01-10,', false]);
    const RR = {log: []}, rr = new Function('L', H('_hrReread') + "function _hrReadOnce(m, c, t, fn){ return L.busy ? L.log.push('зайнято') : fn(); } function _hrState(){ return L.now; } function _hrSend(){ L.log.push('s'); } function _hrEmployees(){} function _hrUserLocs(){ return []; } function _hrReadApp(c, t, st, u, fid, ext, auto, old, pic){ L.log.push('fire' + fid + auto + (old ? 'old' : '')); } function _hrCtxFile(m, c, t, k){ L.log.push(k + m.photo[0].file_id); } function _hrTrashFiles(){ L.log.push('trash'); } return _hrReread;")(RR);
    rr('c', 't', {kind: 'fire', ph: {fid: '1', ext: 'jpg', pic: 1}}, {}); rr('c', 't', {kind: 'vac', docs: [{fid: 'a'}], ph: {fid: '2', ext: 'jpg', pic: 1}}, {}); RR.now = {kind: 'vac', docs: [{fid: 'a'}]}; rr('c', 't', {kind: 'vac', docs: [{fid: 'a'}], ph: {fid: '3', ext: 'jpg', pic: 1}}, {}); RR.now = {kind: 'vac', docs: []}; rr('c', 't', {kind: 'vac', docs: [{fid: 'a'}], ph: {fid: '4', ext: 'jpg', pic: 1}}, {}); RR.busy = 1; rr('c', 't', {kind: 'vac', ph: {fid: '5'}}, {});
    check('кадри hrbot v1.34: стара чернетка', 'читаємо фото заново; старий файл прибираємо, лише коли є новий', RR.log.join(), 's,fire1trueold,s,vac2,s,vac3,s,vac4,trash,зайнято');
  }
  const AP = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrParseDate'), H('_hrAppDate'), H('_hrDatesIn'), H('_hrAddDays'), V('HR_ASK_RE'), H('_hrAskKinds'), H('_hrKeyAt'), H('_hrAppParse')].join('\n') + '\nreturn _hrAppParse;')(), LC = new Function(H('_hrLegalByCode') + '\nreturn _hrLegalByCode;')();
  const AE = [{rowNum: 1, last: 'Савка', first: 'Юлия', loc: 'Л'}, {rowNum: 2, last: 'Петренко', first: 'Марія', loc: 'Л'}], nv = (x) => { const p = AP(x, AE, '2026-12-29'); return p.emps.map((e) => e.last).join() + '|' + p.sure; };
  check('кадри hrbot v1.20: заява без «від»', 'прізвище — перед словом «Заява», навіть після довгої назви закладу; керівника з шапки не беремо; «Юлия» в таблиці = «Юлії»; юрособа — за кодом', [
    nv('Директору приватного закладу дошкільної освіти "Зразок - дитячий садок" ЄДРПОУ 12345678 Савки Юлії Сергіївни\nЗаява\nПрошу звільнити мене з посади юриста 30.12.2026 р за угодою сторін. 23.12.2026 р.'),
    nv('Директору ПЗДО Зразок Петренко Марії Іванівні Савки Юлії Сергіївни Заява Прошу звільнити мене 30.12.2026'), nv('Директору Петренко Марії Іванівні Заява Прошу звільнити мене 30.12.2026'), nv('Директору Петренко М. І. Заява Прошу звільнити мене 30.12.2026'), nv('від Савки Юлії Заява Прошу звільнити мене 30.12.2026'), nv('Директору ПЗДО Зразок Марії Іванівні Петренко Заява Прошу звільнити мене 30.12.2026'),
    LC('садок єдрпоу 12345678 савки', [['ТОВ А', '12345678'], ['ТОВ  А', '12345678']]), LC('123456789', [['ТОВ А', '12345678']]), LC('12345678 87654321', [['А', '12345678'], ['Б', '87654321']])],
    ['Савка|true', 'Савка|true', '|false', '|false', 'Савка|true', 'Петренко|false', 'ТОВ А', '', '']);
  const PT = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrPatrOk'), H('_hrNameParts')].join('\n') + '\nreturn function(t, e){ var r = _hrNameParts(t, e); return r.name + "|" + r.patr; };')();
  check('кадри hrbot v1.20.2: по батькові із заяви', 'бере лише поруч із прізвищем та ім’ям працівника, у називному відмінку; керівника, чужого й нечіткого не бере', [
    PT('садок єдрпоу 12345678 савки юлії сергіївни заява', 'Савка Юлия'), PT('від юлії сергіївни савки', 'Савка Юлія'), PT('від коваленка петра сергійовича заява', 'Коваленко Петро'), PT('директору петренко марії іванівні савки юлії заява', 'Савка Юлія'), PT('від савки юлії вихователя', 'Савка Юлія'), PT('', 'Савка Юлія'), PT('від савки ірини петрівни', 'Савка Ирина'), PT('від савки катеріни петрівни', 'Савка Катерина')],
    ['Юлія|Сергіївна', '|Сергіївна', '|Сергійович', '|', '|', '|', 'Ірина|Петрівна', '|Петрівна']);
  { // v1.21: гілки в чаті з ботом
    const G = (o) => { const E = Object.assign({props: {HR_PT: '1', HR_GROUP_CHAT_ID: '-5', HR_TOPIC_FIRE: '5', HR_TOPIC_VAC: '6', HR_BOT_NAME: 'b'}, api: [], file: [], dec: [], n: 100}, o);
      E.f = new Function('E', [B('HR_KINDS'), B('HR_PT_HINT'), V('HR_TOPIC_ORDER'), V('HR_VAC_TYPES'), V('HR_ST'), V('HR_VAC_BTN'), V('HR_CANCEL_BTN'), V('_APOSTROPHES'), ASKV, V('HR_REJ_TTL_MS')].concat(['_hrCtx', '_hrPTon', '_hrStKey', '_hrPTopics', '_hrPtIn', '_hrThX', '_hrPay', '_hrReviewers', '_hrRejPend', '_hrRejDrop', '_hrReadOnce', '_hrLoginSt', '_hrSane', '_hrRejFresh', '_hrRejMatch', '_hrCtxFile', '_hrReadVac', '_hrVacWarn', '_hrVacNext', '_hrGroupFile', '_hrPost', '_hrRefreshGroupMsg', '_hrMenuKb', '_hrState', '_hrStateSet', '_hrPickEmp', '_hrAfterEmp', '_hrEmpName', '_hrAsk', '_hrAskKinds', '_hrNotAsk', '_hrKeyAt', '_hrAskParse', '_hrAskIssues', '_hrAskChk', '_hrOrgIss', '_hrGen', '_hrPosCase', '_hrSpell', '_hrHeadCheck', '_hrHeadIssues', '_hrAppParse', '_hrAppDate', '_hrParseDate', '_hrDatesIn', '_hrAddDays', '_hrDays', '_hrLev', '_hrPatrOk', '_hrNameParts', '_hrNameFromApp', '_nameFold', '_hrReviewerRole', '_hrSubmitRole', '_hrOnCallback', '_hrSend'].map(H)).join('\n') + `
        var _HR_PT = null, _HR_PRIV_STUB = '', _HR_ACQ = false, HR_USERS_SHEET = '', HR_USERS_HEADER = [], C = {};
        var CacheService = {getScriptCache:function(){ return {get:function(k){ return C[k]; }, put:function(k, v){ C[k] = v; }, remove:function(k){ delete C[k]; }}; }};
        function _hrProp(k){ return E.props[k] || ''; } function _hrSetProp(k, v){ E.props[k] = String(v); } function _hrDelProp(k){ delete E.props[k]; } function _hrJsonProp(k){ return JSON.parse(E.props[k] || 'null'); }
        function _hrApi(m, p){ p = _hrPay(m, p); E.api.push([m, p.chat_id, p.message_thread_id || 0, String(p.text || p.name || '').split('\\n')[0].slice(0, 40)]); return {ok:true, result:{message_id:++E.n, message_thread_id:E.n}}; } function _hrApiAll(c){ c.forEach(function(x){ _hrApi(x[0], x[1]); }); }
        function _hrSheet(){ return {getDataRange:function(){ return {getValues:function(){ return [['h'], ['11'], ['12'], ['13']]; }}; }}; } function _hrUserByTg(t){ return {11:{id:1, name:'А', role:'CFO'}, 12:{id:7, name:'Б', role:'Legal'}, 13:{id:9, name:'В', role:'director'}}[t] || null; }
        function _hrE(x){ return x; } function _hrLogErr(x){ E.api.push(['ERR', x]); } function _hrOnPrivateFile(m, c, t){ E.file.push([c, t, _hrCtx(), _HR_PT.th]); } function _hrOnPrivateCb(){ E.dec.push('priv'); } function _hrReqGet(id){ return {id:id, status:HR_ST.NEW}; } function _hrDecide(id, rv, st){ E.dec.push(id + rv.name + st); return {ok:true}; } function _hrDocMake(){} function _hrRejCleanup(){} function _hrReqObj(r){ return r; } function _hrReqText(o){ return o.T; } function _hrReqKb(){ return {}; }
        function _hrToday(){ return '2026-12-29'; } function _hrIsoToDmy(x){ return x.split('-').reverse().join('.'); } function _hrTgBlob(){ return {getBytes:function(){ return 1; }}; } function _hrReadText(){ return [E.ocr]; } function _hrUserLocs(){ return ['Л']; } function _hrEmployees(){ return [{rowNum:1, last:'Савка', first:'Марта', loc:'Л', legal:'ЮО', pos:'няня'}]; }
        function _hrFullName(){ return E.full || ''; } function _hrFullBy(){ return ''; } function _hrFullNameSave(l, e, f){ E.full = f; return true; } function _hrSaveTgFile(){ return {id:'F', folderUrl:'u'}; } function _hrDraftLink(){} function _hrVacChecks(){ return E.block ? {block:'x'} : {warns:['W']}; } function _hrSummary(c, st){ st.step = 'confirm'; _hrStateSet(st.tg, st); }
        return {in:function(th, mk){ _hrPtIn({chat:{id:13, type:'private'}, message_thread_id:th}, mk); return _hrCtx(); }, send:_hrSend, key:_hrStKey, post:_hrPost, ref:_hrRefreshGroupMsg, grp:_hrGroupFile, vac:function(){ return _hrCtxFile({photo:[{file_id:'P'}]}, '13', '13', 'vac'); }, st:_hrState, cb:_hrOnCallback, pend:_hrRejPend, kb:_hrMenuKb, set:_hrStateSet, drop:_hrRejDrop, once:_hrReadOnce, C:C};`)(E); return E; };
    const a = G(); a.f.in(undefined, true); const made = a.api.filter((x) => x[0] === 'createForumTopic').map((x) => x[3]), T = JSON.parse(a.props.HRPT_13), hints = a.api.filter((x) => x[0] === 'sendMessage').map((x) => x[2]).sort().join() === Object.values(T).sort().join(), k0 = a.f.key('13'); a.api.length = 0; const again = [a.f.in(T.vac, true), a.api.length]; a.f.send('13', 'x'); a.f.send('11', 'y');
    check('кадри hrbot v1.21: гілки в боті', 'чотири гілки один раз, у кожній підказка; відповідь — у ту саму гілку; чернетка в кожній гілці своя; чужому — без гілки', [made, hints, again, a.api.map((x) => [x[1], x[2] === T.vac]), k0, a.f.key('13'), a.f.key('11'), a.f.kb().inline_keyboard.length], [['Лікарняні', 'Відпустки', 'Звільнення', 'Прийом'], true, ['vac', 0], [['13', true], ['11', false]], 'HRST_13', 'HRST_13_vac', 'HRST_11', 1]);
    const b = G({props: {HR_PT: '1', HR_GROUP_CHAT_ID: '-5', HRPT_11: '{"hire":1,"fire":2,"vac":3,"sick":4}', HRPT_12: '{"hire":5,"fire":6,"vac":7,"sick":8}'}}), p = b.f.post('fire', 'К', {}); b.props['HRMSG_K-1'] = JSON.stringify(p.list); b.f.ref({ID: 'K-1', T: 'нова'});
    const cq = (d, th, id) => b.f.cb({id: 'q', data: d, from: {id: id}, message: {message_id: 9, message_thread_id: th, chat: {id: id, type: 'private'}}}); cq('h|ok|K-1', 6, 12); cq('h|no|K-1', 6, 12); const pd = (th) => (b.f.pend({message_thread_id: th}, '12', '12') || {}).id; cq('h|ok|K-1', 1, 13); cq('h|m|fire', 6, 12);
    check('кадри hrbot v1.21: приймають у боті', 'картка — кожному, хто приймає, у гілку «Звільнення», не в групу; рішення оновлює всі; причина — лише в тій самій гілці; директор не приймає', [b.api.slice(0, 4).map((x) => x.slice(0, 3)), b.api.some((x) => x[1] === '-5'), [pd(6), pd(7)], b.dec], [[['sendMessage', '11', 2], ['sendMessage', '12', 6], ['editMessageText', '11', 0], ['editMessageText', '12', 0]], false, ['K-1', undefined], ['K-1Бприйнято', 'priv']]);
    const r = G({props: {HR_PT: '1', HRPT_13: '{"hire":1,"fire":2,"vac":3,"sick":4}', HRREJU_13: JSON.stringify({id: 'K-9', chat: '13', thread: 3, at: Date.now(), qmid: 50}), HRREJ_50: JSON.stringify({id: 'K-9', chat: '13'}), HRREJQ_K: '1'}}), pm = (st, rt) => (r.f.pend({message_thread_id: 3, reply_to_message: rt && {message_id: rt}}, '13', '13', st) || {}).id; const pr = [pm(null), pm({kind: 'vac'}), pm({kind: 'vac'}, 50), pm({kind: 'vac'}, 51)]; r.f.drop('13', '13'); pr.push(pm(null), r.props.HRREJ_50);
    check('кадри hrbot v1.21: причина не переплутується із заявкою', 'є своя чернетка — лише відповіддю на запит; /cancel знімає запит', pr, ['K-9', undefined, 'K-9', undefined, undefined, undefined]);
    r.f.in(3); r.f.set('13', {step: 'login'}); const ln = [r.props.HRST_13, r.props.HRST_13_vac]; r.f.in(2); ln.push(r.f.st('13').step); r.f.set('13', null); ln.push(r.props.HRST_13); let cnt = 0; r.f.once({media_group_id: 'z'}, '13', '13', () => { cnt++; r.f.once({}, '13', '13', () => cnt++); }); r.f.once({media_group_id: 'z'}, '13', '13', () => cnt++); r.f.once({}, '13', '13', () => cnt++);
    check('кадри hrbot v1.21: вхід і читання', 'логін спільний для гілок; альбом і друге фото під час читання — один раз', [ln, cnt], [['{"step":"login"}', undefined, 'login', undefined], 2]);
    const g = G({props: {HR_PT: '1', HR_TOPIC_FIRE: '5', HR_BOT_NAME: 'b', HRPT_13: '{"hire":1,"fire":2,"vac":3,"sick":4}'}}), gm = (id, th, x) => g.f.grp(Object.assign({message_id: 1, message_thread_id: th, from: {id}, photo: [1]}, x), '-5');
    check('кадри hrbot v1.21: фото в групі', 'забираємо в гілку бота; стороннього — посилання на бот; бот, інша гілка, другий кадр альбому — ні', [gm(13, 5, {media_group_id: 'm'}).taken, gm(13, 5, {media_group_id: 'm'}).ignored, gm(99, 5).taken, gm(13, 77).ignored, gm(13, 5, {from: {id: 13, is_bot: true}}).ignored, g.file, g.api.length], [true, 'album', false, 'group-file', 'group-file', [['13', '13', 'fire', 2]], 2]);
    const vq = (ocr, o) => { const e = G(Object.assign({ocr, props: {HR_PT: '1', HRPT_13: '{"hire":1,"fire":2,"vac":3,"sick":4}'}}, o)); e.f.in(3); e.f.vac(); const s = e.f.st('13'); return s && [s.step, s.emp || '', s.vtype || '', s.from || '', s.to || '', (s.docs || []).length, (s.warns || []).join()]; }, ok = 'від Савки Марти Іванівни\nЗаява\nПрошу надати щорічну відпустку з 11.01.2027 по 24.01.2027\n29.12.2026 [підпис]';
    check('кадри hrbot v1.21: фото заяви про відпустку в гілці', 'людина, вид і дати — із заяви; питає лише нерозібране; перетин — дати знову', [vq(ok), vq(ok.replace('щорічну ', '')), vq(ok.replace('Савки Марти Іванівни', 'Нечитко')), vq(ok, {block: 1}), vq('Довідка про доходи'), vq(ok.replace('11.01.2027', '05.13.2027')), vq(ok.replace('24.01.2027', '31.04.2027'))],
      [['confirm', 'Савка Марта', 'a', '2027-01-11', '2027-01-24', 1, 'W'], ['vtype', 'Савка Марта', '', '', '', 1, ''], ['loc', '', '', '', '', 0, ''], ['from', 'Савка Марта', 'a', '', '', 1, ''], null, ['from', 'Савка Марта', 'a', '', '', 1, ''], ['to', 'Савка Марта', 'a', '2027-01-11', '', 1, '']]);
  }
  { // v1.22: шапка заяви
    const HI = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrGen'), V('HR_APP_WORDS'), H('_hrSpell'), H('_hrHeadCheck'), H('_hrHeadIssues')].join('\n') + '\nreturn function(x, full, dat){ return _hrHeadIssues(_nameFold(x), full, {HEAD_DAT: dat === undefined ? "Марченку Петру Олеговичу" : dat}); };')();
    const F = 'Савка Юлія Сергіївна', tl = '\nЗаява\nПрошу звільнити мене 30.12.2026 за угодою сторін\n29.12.2026 [підпис]', b = (x, full, d) => HI(x + tl, full || F, d).bad.map((y) => y.split(' → ')[1]);
    const ok22 = 'Директору ПЗДО «Мрія» Марченку Петру Савки Юлії Сергіївни\nЗаява\n', sp = (x) => HI(ok22 + x + ' 29.12.2026 [підпис]', F).eye.filter((y) => /^написано/.test(y));
    check('кадри hrbot v1.22: написання в проханні', 'помилка в слові — з правильним варіантом; правильний текст і посада — без зауважень', [sp('Прошу звільнити мене з посади юриста 30.12.2026 р. за угодою сторін.'), sp('Прошу надати мені щорічну основну відпустку з 11 січня по 24 січня 2027 року, тривалістю 14 календарних днів'), sp('Прошу прийняти мене на роботу на посаду помічника вихователя з 5 січня 2027 року за основним місцем роботи'), sp('Прошу надати мені відпустку без збереження заробітної плати за сімейними обставинами на період дії воєнного стану'), sp('Прошу прийняти мене до роботі з основного місця на період згоди сторін'), sp('Прошу звільныти мене за власним бажаням')],
      [[], [], [], [], [], ['написано «звільныти» → має бути «звільнити»', 'написано «бажаням» → має бути «бажанням»']]);
    const b4 = (x, full) => b('Директору ПЗДО «Мрія» ' + x, full);
    check('кадри hrbot v1.22: шапка — складні випадки', '4 слова; ініціали злито; ім’я працівника, схоже на керівника; Дар’я, Любов, подвійне й неоднозначне прізвище; нерозібране — лише очима', [
      b4('Марченку П. О. Алієвої Лейли Ахмед кизи', 'Алієва Лейла Ахмед кизи'), b4('П.О. Марченку Савки Юлії Сергіївни'), b4('Марченку П. О. Коваля Петра Олеговича', 'Коваль Петро Олегович'), b4('Марченко Петру Марченко Юлії Сергіївни', 'Марченко Юлія Сергіївна'),
      b4("Марченку Петру Савка Дар'я Сергіївна", "Савка Дар'я Сергіївна"), b4('Марченку Петру Савка Любов Сергіївна', 'Савка Любов Сергіївна'), b4('Марченку Петру Іванова-Петрова Зоя Сергіївна', 'Іванова-Петрова Зоя Сергіївна'), b4('Марченку Петру Біла Юлія Сергіївна', 'Біла Юлія Сергіївна'),
      b('ФОП Коваль Іван від Савка Юлія Сергіївна', F, ''), HI('Директору ПЗДО [?] Петру Савки Юлії Сергіївни' + tl, F), HI('¦\nДиректор ПЗДО Марченко Петру Савки Юлії Сергіївни' + tl, F).bad],
      [[], [], [], ['має бути «Марченку Петру Олеговичу»'], ["має бути «Савки Дар'ї Сергіївни»"], ['має бути «Савки Любові Сергіївни»'], ['має бути «Іванової-Петрової Зої Сергіївни»'], ['має бути в родовому відмінку, напр. «Юлії Сергіївни»'], ['має бути «Савки Юлії Сергіївни»'], {bad: [], eye: ['у шапці немає керівника']}, []]);
    const HN = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrPatrOk'), H('_hrGen'), H('_hrHireName')].join('\n') + '\nreturn function(x){ return _hrHireName(_nameFold(x + " заява прошу"), [{first:"Юлія"}, {first:"Наталія"}, {first:"Петро"}, {first:"Андрій"}]); };')();
    check('кадри hrbot v1.22: ПІБ нового працівника із заяви', 'родовий → називний; називний — як є; без по батькові — не вгадує', ['директору марченку петру олеговичу савки юлії сергіївни', 'від іванової наталії петрівни', 'від коваленка петра сергійовича', 'від ковальчука андрія івановича', 'від кого: савка марта іванівна', 'від лісовської олени ігорівни', 'від савки юлії'].map(HN), ['Савка Юлія Сергіївна', 'Іванова Наталія Петрівна', 'Коваленко Петро Сергійович', 'Ковальчук Андрій Іванович', 'Савка Марта Іванівна', 'Лісовська Олена Ігорівна', '']);
    const PC = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrPosClean'), H('_hrPosCase')].join('\n') + '\nreturn _hrPosCase;')();
    check('кадри hrbot v1.22: посада у відмінку', '«з посади юриста»', [PC('з посади юристи 30', 'юрист'), PC('з посади юриста 30', 'юрист'), PC('з посади вихователь', 'вихователь'), PC('з посади няні', 'няня'), PC('з посади помічника', 'помічник')], ['посада: «юристи» → «юриста»', '', 'посада: «вихователь» → «вихователя»', '', '']);
    check('кадри hrbot v1.22: шапка заяви', 'керівник — давальний, від кого — родовий; -ові й ініціали — правильно; без керівника, посади чи слова «Заява» — помилка; бланк «Від кого:» — називний', [
      b('Директору ПЗДО «Мрія» Марченку Петру Олеговичу Савки Юлії Сергіївни'), b('Директору ПЗДО «Мрія» Марченко Петру Савки Юлії Сергіївни'), b('Директорові ПЗДО «Мрія» Марченкові П. О. від Савки Юлії Сергіївни'), b('Директор ПЗДО «Мрія» Марченку Петру Савки Юлії Сергіївни'),
      b('Директору ПЗДО «Мрія» Савки Юлії Сергіївни'), b('Директору ПЗДО «Мрія» Марченку Петру від Савка Юлія Сергіївна'), b('Директору ПЗДО «Мрія» Марченку Петру Савки Юлії Сергіївні'), b('Кому: Директору ПЗДО «Мрія» Марченку Петру Олеговичу Від кого: Савка Юлія Сергіївна'),
      b('Директору ПЗДО «Мрія» Марченку Петру Коваленка Івана Сергійовича', 'Коваленко Іван Сергійович'), b('Директору ПЗДО «Мрія» Марченку Петру Коваленко Іван Сергійович', 'Коваленко Іван Сергійович'), b('Директор Марченко', F, ''), b('Директору Марченку Савки Юлії Сергіївни'),
      HI('Директору ПЗДО Марченку Петру Савки Юлії Сергіївни Прошу звільнити мене', F), HI('Директору ПЗДО Марченко Петру Савки Юлії' + tl + '\n¦\nінше', F)],
      [[], ['має бути «Марченку Петру Олеговичу»'], [], ['має бути «Директору»'], ['«Марченку Петру Олеговичу»'], ['має бути «Савки Юлії Сергіївни»'], ['має бути «Савки Юлії Сергіївни»'], [], [], ['має бути «Сергійовича»'], ['вгорі праворуч: «Директору», назва закладу, нижче — ПІБ працівника в родовому відмінку'], ['має бути «Марченку Петру Олеговичу»'],
       {bad: ['немає слова «Заява» → його пишуть окремим рядком під шапкою'], eye: ['підпис працівника']}, {bad: [], eye: ['керівник у шапці «Марченко Петру»']}]);
  }
  { // v1.22: прийом із фото заяви
    const E = {st: null, asks: [], saved: 0, props: {}, cur: ''};
    const D = new Function('E', [B('HR_KINDS'), B('HR_PT_HINT'), B('HR_HIRE_DOCS'), V('HR_HIRE_EARLY'), V('HR_ID_RE'), V('HR_OCR_FAIL'), V('HR_APP_WORDS'), V('_APOSTROPHES'), ASKV, 'var _HR_MV = 0, _HR_RD = {}, HR_OCR_LANGS = []; function _hrOcr(){ return [E.ocr]; }', H('_hrOcrOnly'), H('_hrAppTxt'), H('_hrIsDoc'), 'var HR_VAC_TYPES = {}, HR_DPS_WARN = "", HR_SET_SHEET = "", HR_SET_HEADER = [], _HR_PT = null;'].concat(['_nameFold', '_hrLev', '_hrPatrOk', '_hrGen', '_hrSpell', '_hrHeadCheck', '_hrHeadIssues', '_hrOrgIss', '_hrPosFull', '_hrPosClean', '_hrPosAsk', '_hrPosPick', '_hrPosMiss', '_hrAskChk', '_hrAskKinds', '_hrNotAsk', '_hrKeyAt', '_hrAskParse', '_hrAskIssues', '_hrDays', '_hrAddDays', '_hrDatesIn', '_hrParseDate', '_hrSane', '_hrLegalByCode', '_hrPositions', '_hrPibOk', '_hrSalary', '_hrGrid', '_hrAskLoc', '_hrAfterLoc', '_hrHirePhoto', '_hrHireName', '_hrHirePib', '_hrHireLocs', '_hrHireNext', '_hrHireLaw', '_hrDocSkip', '_hrNextDoc', '_hrCtxFile', '_hrSubmitRole', '_hrReviewerRole', '_hrOnPrivateFile', '_hrOnPrivateText', '_hrOnPrivateCb'].map(H)).join('\n') + `
      function _hrState(){ return E.st && JSON.parse(JSON.stringify(E.st)); } function _hrStateSet(t, s){ E.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrSend(c, t){ E.asks.push(t); } function _hrAsk(c, t, k){ E.asks.push(t); E.kb = [].concat.apply([], k || []).map(function(x){ return x.callback_data; }); } function _hrLogErr(x){ E.asks.push('ERR ' + x); }
      function _hrToday(){ return '2026-12-29'; } function _hrIsoToDmy(x){ return x.split('-').reverse().join('.'); } function _hrUserByTg(){ return {id:9, name:'В', role:'director'}; } function _hrUserLocs(){ return ['Альфа', 'Бета', 'Закрита']; } function _hrEmployees(){ return [{first:'Юлія', pos:'Вихователь'}, {first:'Анна', pos:'Помічник'}]; }
      function _hrSheet(){ return {getDataRange:function(){ return {getValues:function(){ return [['HR_LOC_HIDE', 'Закрита; Інша']]; }}; }}; } function _hrLegalsForLoc(l){ return l === 'Альфа' ? ['ЮО1', 'ЮО2'] : ['ЮО1']; } function _hrCodes(){ return [['ЮО2', '12345678']]; } function _hrOrg(){ return {ORG:'ПЗДО «Мрія»', HEAD_DAT:'Марченку Петру Олеговичу'}; }
      function _hrTgBlob(){ return {getBytes:function(){ return 1; }}; } function _hrReadText(){ return [E.ocr]; } function _hrSaveTgFile(){ return {id:'F' + (++E.saved), folderUrl:'u'}; } function _hrSetProp(k, v){ E.props[k] = v; } function _hrSummary(c, st){ st.step = 'confirm'; E.st = st; } function _hrProp(){ return ''; } function _hrDraftEnd(){} function _hrTrashFiles(){}
      return {photo:function(){ return _hrOnPrivateFile({photo:[{file_id:'P'}]}, 'c', 't'); }, tx:function(t){ return _hrOnPrivateText({text:t}, 'c', 't'); }, cb:function(){ return _hrOnPrivateCb({}, 'c', 't', ['h'].concat([].slice.call(arguments))); }};`)(E);
    const app = 'Директору ПЗДО «Мрія» код 12345678\nМарченко Петру Олеговичу\nСавки Юлії Сергіївни\nЗаява\nПрошу прийняти мене на роботу на посаду вихователя з 05.01.2027\n29.12.2026 [підпис]', o = [];
    D.cb('m', 'hire'); o.push(E.st.step); E.ocr = 'Довідка'; D.photo(); o.push(E.st.step); E.ocr = app; D.photo(); o.push([E.st.step, E.st.guess, E.st.pos, E.st.from, E.st.legal]); D.cb('hn', ''); o.push([E.st.step, E.st.loc, /Марченко Петру Олеговичу» → має бути/.test(E.asks.slice(-1)[0])]);
    E.ocr = app.replace('Марченко', 'Марченку'); D.photo(); o.push([E.st.step, /написана правильно/.test(E.asks.slice(-1)[0])]); D.tx('15000'); o.push(E.st.step); D.photo(); D.photo(); o.push([E.st.docs.map((x) => x.n).join(), E.saved, !!E.st.ha]);
    E.st = null; D.cb('m', 'hire'); D.tx('Коваль Анна Іванівна'); o.push([E.st.step, E.kb.join()]); D.tx('бет'); o.push([E.st.step, E.st.loc]); D.cb('o', '1'); o.push([E.st.step, E.st.legal]); D.tx('06.01.2027'); o.push(E.st.step);
    check('кадри hrbot v1.22: прийом із фото', 'без списку локацій: ПІБ, посада, дата, юрособа й локація — із заяви; помилка шапки одразу, нове фото знімає; заява стає третім документом; закриті локації сховано', o, ['hstart', 'hstart', ['pib', 'Савка Юлія Сергіївна', 'Вихователь', '2027-01-05', 'ЮО2'], ['salary', 'Альфа', true], ['salary', true], 'doc', ['Паспорт/ID,ІПН,Заява про прийом', 3, false], ['loc', 'h|l|0,h|l|1'], ['pos', 'Бета'], ['hdate', 'ЮО1'], 'salary']);
  }
  { // v1.22: гілка без кнопок — увесь бот наскрізь
    const E = {api: [], rows: [], ocr: '', props: {HR_PT: '1', HRPT_11: '{"hire":1,"fire":2,"vac":3,"sick":4}'}, n: 100, pdf: 0, full: {}};
    const N = new Function('E', HSRC + `
      ; var PropertiesService = {getScriptProperties:function(){ return {getProperties:function(){ return E.props; }}; }}, Utilities = {formatDate:function(){ return '29.12 12:00'; }};
      ; function _hrProp(k){ return E.props[k] || ''; } function _hrSetProp(k, v){ E.props[k] = String(v); } function _hrDelProp(k){ delete E.props[k]; } function _hrRaw(k){ return E.props[k] || ''; } function _hrJsonProp(k){ return JSON.parse(E.props[k] || 'null'); }
      function _hrApi(m, p){ p = _hrPay(m, p); E.api.push({m:m, c:p.chat_id, th:p.message_thread_id, t:String(p.text || ''), kb:JSON.stringify(p.reply_markup || '')}); return {ok:true, result:{message_id:++E.n}}; }
      function _hrUserByTg(t){ return String(t) === '11' ? {id:1, name:'А', role:'CFO'} : null; } function _hrUserLocs(){ return ['Альфа', 'Бета']; } function _hrToday(){ return '2026-12-29'; } function _hrNow(){ return 'зараз'; }
      function _hrEmployees(){ return E.emps || [{rowNum:1, last:'Савка', first:'Марта', loc:'Альфа', legal:'ЮО1', pos:'вихователь'}, {rowNum:2, last:'Коваль', first:'Анна', loc:'Бета', legal:'ЮО1', pos:'няня'}, {rowNum:3, last:'Коваль', first:'Олена', loc:'Бета', legal:'ЮО1', pos:'няня'}]; }
      function _hrFullName(l, e){ return E.full[e] || ''; } function _hrFullNameSave(l, e, f){ E.full[e] = f; return true; } function _hrFullBy(){ return ''; } function _hrOrg(){ return {ORG:'ПЗДО «Мрія»', HEAD_DAT:'Марченку Петру Олеговичу'}; } function _hrCodes(){ return []; } function _hrLegalsForLoc(l){ return E.legals ? E.legals(l) : ['ЮО1']; }
      function _hrTgBlob(){ return {getBytes:function(){ return 1; }}; } function _hrReadText(){ if (E.mid){ var g = E.mid; E.mid = null; g(); } E.ai = (E.ai || 0) + 1; return E.ocr ? [E.ocr] : []; } function _hrOcr(){ if (E.gerr) throw new Error('Диск'); return [E.goc == null ? E.ocr : E.goc]; } function _hrSaveTgFile(){ return {id:'F' + (++E.n), folderUrl:'u'}; } function _hrTrashFiles(){} function _hrDraftLink(){} function _hrDraftUnlink(){} function _hrKindLink(){} function _hrSendApp(){ E.pdf++; return true; } function _hrLogErr(x){ E.err = x; }
      function _hrVacChecks(){ return {warns:[]}; } function _hrConflicts(){ return []; } function _hrReqRows(){ return E.rows; } function _hrPost(){ return {ok:true, chat:'11', mid:1}; } function _hrReqText(){ return ''; }
      function _hrSheet(n){ return {getDataRange:function(){ return {getValues:function(){ return n === HR_REQ_SHEET ? [HR_REQ_HEADER].concat(E.sheet || []) : [['h']]; }}; }, getLastRow:function(){ return 1; }, getRange:function(){ return {setNumberFormat:function(){ return this; }, setValues:function(v){ (E.sheet = E.sheet || []).push(v[0]); }}; }}; }
      var CC = {}; CacheService = {getScriptCache:function(){ return {get:function(k){ return CC[k]; }, put:function(k, v){ CC[k] = v; }, remove:function(k){ delete CC[k]; }}; }}; LockService = {getScriptLock:function(){ return {tryLock:function(){ return true; }, releaseLock:function(){}}; }};
      return function(th, x){ var m = {chat:{id:11, type:'private'}, message_thread_id:th}, pt = _HR_PT, rw = _HR_RAW, back = E.nest; _HR_MEMO = {}; _HR_RD = {}; if (x.photo) m.photo = [{file_id:'P'}]; else if (!x.cb) m.text = x; _hrPtIn(m, !th); if (back){ m.text = x; _hrOnPrivateText(m, '11', '11'); _HR_PT = pt; _HR_RAW = rw; return; } if (x.cb){ _hrOnPrivateCb({}, '11', '11', x.cb.split('|')); } else if (x.photo){ m.photo = [{file_id:'P'}]; _hrOnPrivateFile(m, '11', '11'); } else { m.text = x; _hrOnPrivateText(m, '11', '11'); } var s = _hrState('11'); return s && s.step; };`.replace('CacheService =', 'var CacheService =').replace('LockService =', 'var LockService ='))(E);
    const ph = {photo: 1}, last = () => { const x = E.api.filter((y) => y.m === 'sendMessage').slice(-1)[0], k = JSON.parse(x.kb || '""'); return x.t + ((k && k.inline_keyboard) || []).flat().map((b, i) => '\n' + (i + 1) + ' — ' + b.text).join(''); }, head = 'Директору ПЗДО «Мрія»\nМарченку Петру Олеговичу\n', o = {}, cnt = () => (E.sheet || []).length;
    E.ocr = head + 'Савки Марти Іванівни\nЗаява\nПрошу звільнити мене з посади вихователя 30.12.2026 за угодою сторін.\n29.12.2026 [підпис]'; o.good = [N(2, ph), cnt(), /усе правильно[^]*K-1/.test(last()), E.pdf];
    E.ocr = E.ocr.replace('Марченку Петру', 'Марченко Петру'); o.bad = [N(2, ph), cnt(), E.pdf, /поки не подаю[^]*Треба дещо виправити[^]*«Марченко Петру Олеговичу» → має бути «Марченку Петру Олеговичу»/.test(last()), /Я все правильно помітив\?[^]*1 — Так\n2 — Ні/.test(last())];
    E.ocr = E.ocr.replace('Марченко Петру', 'Марченку Петру'); o.fixed = [N(2, ph), cnt()];
    E.ocr = 'Нечитко\nЗаява\nПрошу надати відпустку з 11.01.2027 по 24.01.2027'; o.vac = [N(3, ph), N(3, 'коваль'), /1 — Коваль Анна[^]*2 — Коваль Олена/.test(last()), N(3, '2'), N(3, 'Петрівна'), /1 — щорічна/.test(last()), N(3, '1'), /немає керівника|звірити|шапк/.test(last()), N(3, 'ні'), cnt()];
    o.sick = [N(4, 'Савка'), N(4, '28.12.2026'), cnt()]; o.none = [N(2, 'Савка'), N(2, '2'), N(2, '30.12.2026'), E.pdf, N(2, 'скасувати')];
    E.ocr = head + 'Гнатюк Олени Петрівни\nЗаява\nПрошу прийняти мене на роботу на посаду вихователя з 05.01.2027\n29.12.2026 [підпис]'; o.hire = [N(1, ph), /Гнатюк Олена Петрівна[^]*1 — /.test(last()), N(1, 'так'), N(1, 'бета'), N(1, '15000')];
    const docs = []; for (let i = 0; i < 20 && docs.slice(-1)[0] !== null; i++) docs.push(N(1, /«немає»/.test(last()) ? 'немає' : ph)); o.docs = [docs.length, docs.slice(-1)[0], cnt(), /1 — 🖨 Бланки/.test(last())];
    { // v1.32: працівник без юрособи, садок у назві, короткий рік: бот не вигадує помилок, а журнал відповідає
      const y = {}, c0 = cnt(); E.emps = [{rowNum: 1, last: 'Савка', first: 'Марта', loc: 'Альфа', legal: '', pos: 'вихователь'}]; N(2, 'скасувати');
      const a = (dt, wr) => 'Директору приватного закладу дошкільної освіти «Мрія дитячий садок»\nМарченку Петру Олеговичу\nСавки Марти Іванівни\nЗаява\nПрошу звільнити мене з посади вихователя за власним бажанням ' + dt + ' року\n' + wr + ' [підпис]';
      E.ocr = a('05.01.2027', '28.12.26'); y.early = [N(2, ph), cnt() - c0, /садок|не внесено»/.test(last().replace(/⚠️[^\n]*/g, '')), /не раніше ніж 11\.01\.2027/.test(last()), /не пізніше ніж/.test(last())];
      N(2, 'контроль'); y.ctl = /Почато, але не подано[^]*звільнення, Савка Марта, Альфа[^]*чекає виправлену заяву/.test(last());
      E.ocr = a('12.01.2027', '28.12.26'); y.fixed = [N(2, ph), cnt() - c0]; N(2, 'журнал Савка'); y.log = /Журнал кадрів[^]*савка[^]*Записів немає/i.test(last()); E.emps = null;
      check('кадри hrbot v1.32: звільнення без юрособи — наскрізь', 'назву закладу не чіпає, строк рахує від дати заяви, правильну заяву подає сам; «контроль» показує розпочате', y, {early: ['confirm', 0, false, true, false], ctl: true, fixed: [null, 1], log: true});
    }
    const x = {}, fire = head + 'Савки Марти Іванівни\nЗаява\nПрошу звільнити мене з посади вихователя 30.12.2026 за угодою сторін.\n29.12.2026 [підпис]', C0 = () => { N(2, 'скасувати'); const c = cnt(); return () => cnt() - c; }; E.full['Савка Марта'] = 'Савка Марта Іванівна';
    let d = C0(); N(2, 'Савка'); N(2, '2'); N(2, '30.12.2026'); E.ocr = 'Паспорт громадянина'; x.pass = [N(2, ph), d(), /не видно заяви|не прочитав/.test(last())]; N(2, 'ок'); x.pass.push(d()); N(2, '1'); x.pass.push(d());
    d = C0(); N(2, 'Савка'); N(2, '2'); N(2, '30.12.2026'); E.ocr = ''; x.blank = [N(2, ph), d()];
    d = C0(); N(2, 'Савка'); N(2, '2'); N(2, '30.12.2026'); E.ocr = fire.replace('Савки Марти', 'Чужої Марти'); x.other = [N(2, ph), d(), /не знайшов «Савка Марта»/.test(last())];
    d = C0(); E.ocr = fire.replace(' [підпис]', ''); x.sign = [N(2, ph), d(), /не бачу підпису/.test(last())];
    d = C0(); E.ocr = fire.replace('Марченку', 'Марченко'); N(2, ph); E.ocr = fire; E.mid = () => { E.nest = 1; N(2, 'скасувати'); E.nest = 0; }; x.cancel = [N(2, ph), d(), /заявку змінили/.test(last())];
    d = C0(); E.ocr = fire; E.mid = () => { E.nest = 1; N(2, 'скасувати'); E.nest = 0; }; x.first = [N(2, ph), d()]; x.first.push(N(2, ph), d());
    d = C0(); E.ocr = fire.replace('Марченку', 'Марченко'); N(2, ph); E.ocr = fire; E.mid = () => { E.nest = 1; N(2, '1'); E.nest = 0; }; x.busy = [N(2, ph), d()];
    d = C0(); E.rows = [{id: 'K-7', type: 'Звільнення · за угодою сторін', loc: 'Альфа', emp: 'Савка Марта', from: '2026-12-30', status: 'нова'}]; x.dup = [N(2, ph), d(), /№ K-7/.test(last())]; E.rows = []; N(2, 'скасувати');
    E.ocr = head + 'Савки Марти Іванівни\nЗаява\nПрошу надати щорічну відпустку з 11.01.2027 по 24.01.2027 на 10 календарних днів\n29.12.2026 [підпис]'; d = C0(); x.vac = [N(3, ph), d()]; E.ocr = E.ocr.replace('24.01', '20.01'); x.vac.push(N(3, ph), d());
    E.props.HRREJU_11 = JSON.stringify({id: 'K-9', chat: '11', thread: 3, at: Date.now()}); N(3, 'скасувати'); x.rej = [E.props.HRREJU_11, /не відхилено/.test(last())];
    { // формулювання: та сама гілка має прийняти будь-який звичайний текст заяви
      const say = (th, who, txt) => { N(th, 'скасувати'); E.ocr = head + who + '\nЗаява\n' + txt + '\n29.12.2026 [підпис]'; const c = cnt(), r = N(th, ph); return [r, cnt() - c, last()]; }, bad = [];
      ['Прошу призначити мене на посаду вихователя з 30.12.2026 з окладом згідно штатного розпису.', 'Прошу прийняти мене на посаду вихователя з 5 січня 2027 року', 'Прошу зарахувати мене на посаду вихователя з 05.01.2027', 'Прошу працевлаштувати мене вихователем з 05.01.2027 р.', 'Прошу оформити мене на роботу на посаду вихователя з 05.01.2027', 'Прошу взяти мене на роботу вихователем з 05.01.2027 на повний робочий день', 'Прошу прийняти мене на роботу на посаду вихователя на 0,5 ставки за сумісництвом з 05.01.2027 року'].forEach((t) => { const r = say(1, 'Гнатюк Олени Петрівни', t); if (r[0] !== 'pib' || !/Гнатюк Олена Петрівна/.test(r[2])) bad.push(['прийом', t, r]); });
      ['Прошу звільнити мене з посади вихователя 30.12.2026 за угодою сторін', 'Прошу звільнити мене із займаної посади вихователя за угодою сторін з 30 грудня 2026 року', 'Прошу Вас звільнити мене 30.12.2026 р. з посади вихователя за угодою сторін, п. 1 ст. 36 КЗпП України', 'Прошу розірвати зі мною трудовий договір за угодою сторін 30.12.2026, посада вихователь', 'Прошу припинити трудовий договір за угодою сторін 30.12.2026, посада вихователь', 'Прошу звільнити мене з посади вихователя 30.12.2026 за угодою сторін та виплатити компенсацію за невикористану відпустку'].forEach((t) => { const r = say(2, 'Савки Марти Іванівни', t); if (r[0] !== null || r[1] !== 1) bad.push(['звільнення', t, r]); });
      ['Прошу надати мені щорічну основну відпустку з 11.01.2027 по 24.01.2027', 'Прошу надати мені чергову оплачувану відпустку з 11 січня 2027 року тривалістю 14 календарних днів', 'Прошу надати відпустку без збереження заробітної плати з 11.01.2027 по 15.01.2027 за сімейними обставинами', 'Прошу надати мені частину щорічної відпустки на 7 календарних днів з 11.01.2027', 'Прошу надати мені щорічну відпустку на 14 календарних днів з 11 січня по 24 січня 2027 року'].forEach((t) => { const r = say(3, 'Савки Марти Іванівни', t); if (r[0] !== null || r[1] !== 1) bad.push(['відпустка', t, r]); });
      const w = (th, t) => say(th, 'Савки Марти Іванівни', t)[2].replace(/<[^>]+>/g, '');
      { // «Так» / «Ні»
        const key = () => { const k = JSON.parse(E.api.filter((y) => y.m === 'sendMessage').slice(-1)[0].kb || '""'); return ((k && k.inline_keyboard) || []).flat().map((b) => [b.text, b.callback_data]); }, bad1 = fire.replace('Марченку', 'Марченко'), y = {}; let c;
        N(2, 'скасувати'); E.ocr = bad1; c = cnt(); N(2, ph); const old = key(); y.ask = old.map((b) => b[0]); y.yes = [N(2, {cb: old[0][1]}), cnt() - c, /переписаної/.test(last())];
        E.ocr = bad1.replace('30.12.2026', '31.12.2026'); N(2, ph); y.stale = [N(2, {cb: old[1][1]}), cnt() - c, /не актуально/.test(last())]; N(2, {cb: 'h|w|re'}); E.ocr = bad1; N(2, ph); y.no = [N(2, {cb: key()[1][1]}), cnt() - c];
        N(1, 'скасувати'); E.ocr = head + 'Гнатюк Олени Петрівни\nЗаява\nПрошу призначити мене на посаду вихователя з 05.01.2027\n29.12.2026 [підпис]'; N(1, ph); y.pib = [key().map((b) => b[0]), N(1, 'ні'), /ПІБ/.test(last()), N(1, 'Гнатюк Оксана Петрівна')]; N(1, 'скасувати');
        E.ocr = 'Паспорт'; N(2, 'Савка'); N(2, '2'); N(2, '30.12.2026'); c = cnt(); N(2, ph); y.ok = [N(2, 'ок'), cnt() - c, N(2, 'ні'), cnt() - c, N(2, 'так'), cnt() - c];
        check('кадри hrbot v1.24: кнопки «Так» і «Ні»', 'помилки: «Так» — чекаємо переписану, «Ні» — подаємо; кнопка старого повідомлення іншої заявки не подає; «ок» не подає', y, {ask: ['Так', 'Ні'], yes: ['confirm', 0, true], stale: ['confirm', 0, true], no: [null, 1], pib: [['Так', 'Ні'], 'pib', true, 'loc'], ok: ['confirm', 0, 'confirm', 0, null, 1]});
      }
      check('кадри hrbot v1.23: формулювання заяв', 'прийом, звільнення, відпустка — різними словами', bad, []);
{ // v1.25: зауваження з живої перевірки 29.12.2026
        const reset = () => { [1, 2, 3, 4].forEach((k) => N(k, 'скасувати')); E.ocr = ''; }, msgs = (n) => E.api.filter((y) => y.m === 'sendMessage').slice(-n).map((y) => [y.th || 0, y.t.replace(/<[^>]+>/g, '').split('\n')[0]]), state = () => ['hire', 'fire', 'vac', 'sick'].map((k) => (JSON.parse(E.props['HRST_11_' + k] || 'null') || {}).step || '').join('|'), H1 = head + 'Гнатюк Олени Петрівни\nЗаява\nПрошу прийняти мене на роботу на посаду вихователя з 05.01.2027\n29.12.2026 [підпис]', y = {}, age = (k, h) => { const s = JSON.parse(E.props['HRST_11_' + k]); s.at = Date.now() - h * 3600000; E.props['HRST_11_' + k] = JSON.stringify(s); };
        reset(); E.ocr = H1; N(1, ph); N(1, 'так'); y.home = [state()]; N(0, 'бета'); y.home.push(state(), msgs(1)[0][0]); N(0, '15000'); y.home.push(state()); N(0, 'скасувати'); y.home.push(state()); N(0, 'добрий день'); y.home.push(/відкрийте потрібну/.test(last()));
        reset(); E.ocr = H1; N(0, ph); y.photo = [state(), msgs(4)]; let c = cnt(); reset(); E.ocr = fire; N(0, ph); y.photoFire = [cnt() - c, state()];
        reset(); E.ocr = fire; c = cnt(); N(1, ph); y.moved = [cnt() - c, state(), msgs(9).some((z) => z[0] === 1 && z[1] === '📂 Це заява про звільнення, тож я переніс її в гілку «Звільнення». Продовжимо там.')]; reset(); E.ocr = 'Паспорт'; N(1, ph); y.none = [state(), /Це документ, а не заява/.test(last())]; E.ocr = 'Рахунок'; N(1, ph); y.none.push(/не бачу заяви про прийом/.test(last()));
        reset(); N(1, 'Гнатюк Олена Петрівна'); N(2, 'Савка'); N(0, 'бета'); y.many = [state(), last().replace(/<[^>]+>/g, '')]; age('fire', 2); N(0, 'бета'); y.many.push(state()); age('hire', 30); age('fire', 30); N(0, 'привіт'); y.many.push(state(), /відкрийте потрібну/.test(last()));
        reset(); N(3, 'Савка'); N(1, 'Гнатюк Олена Петрівна'); N(1, 'бета'); N(1, 'вихователь'); N(1, '05.01.2027'); N(1, '15000'); E.ocr = H1; N(2, ph); y.busy = [state(), /незавершена заявка «Гнатюк Олена Петрівна»/.test(last())];
        const rej = (ago) => { E.props.HRREJU_11 = JSON.stringify({id: 'K-9', chat: '11', thread: 3, qmid: 77, at: Date.now() - ago}); E.props.HRREJ_77 = JSON.stringify({id: 'K-9', chat: '11'}); };
        reset(); N(1, 'Гнатюк Олена Петрівна'); rej(-5); const s1 = state(); N(0, 'скасувати'); y.rej = [s1 === state(), E.props.HRREJU_11, /не відхилено/.test(last())]; rej(60000); N(0, 'бета'); y.rej.push(state(), !!E.props.HRREJU_11); delete E.props.HRREJU_11; delete E.props.HRREJ_77;
        const dn = (k) => ((JSON.parse(E.props['HRST_11_' + k] || 'null') || {}).docs || []).length, up = () => { reset(); N(1, 'Гнатюк Олена Петрівна'); N(1, 'бета'); N(1, 'вихователь'); N(1, '05.01.2027'); N(1, '15000'); };
        up(); E.ocr = 'Паспорт громадянина'; N(0, ph); y.doc = [dn('hire')]; E.ocr = fire; c = cnt(); N(0, ph); y.doc.push(dn('hire'), cnt() - c); E.ocr = H1.replace('Гнатюк', 'Лісовської'); N(0, ph); y.doc.push(dn('hire'), /іншої людини/.test(last()));
        const mk = () => { reset(); N(2, 'Савка'); N(2, '2'); N(2, '30.12.2026'); }; mk(); E.ocr = fire.replace('Савки Марти', 'Коваль Анни'); N(2, ph); y.fdoc = [state(), dn('fire'), /іншої людини/.test(last())]; E.ocr = fire.replace('звільнити мене з посади вихователя 30.12.2026 за угодою сторін', 'надати щорічну відпустку з 11.01.2027 по 24.01.2027'); c = cnt(); N(2, ph); y.fdoc.push(state(), dn('fire'), cnt() - c);
        reset(); E.ocr = fire.replace('звільнити мене з посади вихователя 30.12.2026 за угодою сторін', 'надати щорічну відпустку з 11.01.2027 по 24.01.2027').replace(' [підпис]', ''); N(3, ph); const d0 = dn('vac'); E.ocr = fire; c = cnt(); N(3, ph); y.vacDoc = [d0, dn('vac'), state(), cnt() - c];
        const leave = fire.replace('звільнити мене з посади вихователя 30.12.2026 за угодою сторін', 'надати щорічну відпустку з 11.01.2027 по 24.01.2027'); reset(); E.ocr = 'Нечитко\nЗаява\nПрошу звільнити мене 30.12.2026 за угодою сторін'; N(2, ph); const p0 = JSON.parse(E.props.HRST_11_fire).ph.text; E.ocr = leave; c = cnt(); N(2, ph); y.keep = [JSON.parse(E.props.HRST_11_fire).ph.text === p0, cnt() - c];
        up(); E.ocr = fire.replace('звільнити мене з посади вихователя 30.12.2026 за угодою сторін', 'надати щорічну відпустку з 11.01.2027 по 24.01.2027').replace(' [підпис]', ''); N(3, ph); E.ocr = 'Паспорт громадянина'; N(0, ph); y.two = [dn('hire'), /кілька[^]*«Прийом»/.test(last())];
        reset(); E.ocr = H1.replace('Марченку', 'Марченко'); N(1, ph); N(1, 'так'); N(1, 'бета'); const t1 = last(); E.ocr = H1; N(1, ph); const t2 = last(); reset(); E.ocr = H1.replace('29.12.2026 ', ''); N(1, ph); N(1, 'так'); N(1, 'бета'); const t3 = last();
        y.hire = [/треба дещо виправити/.test(t1), /оклад у гривнях/.test(t1), /написана правильно[^]*оклад у гривнях/.test(t2), /треба дещо виправити/.test(t3), /Переписувати не треба[^]*оклад у гривнях/.test(t3)]; reset();
        // v1.30: «#K-1» у Телеграмі — хештег, натискання вело в пошук по чужих каналах
        check('кадри hrbot v1.30: без хештегів', 'номер заявки ніде не пишемо через #', (HSRC.replace(/\/\/.*$/gm, '').match(/#(?=<\/?b>|' \+|K-)/g) || []).length, 0);
        { // v1.31: після «Прийнято» картка кілька секунд мала «Сформувати наказ» — натиск робив другий наказ
          const z = {}, ord = [], K = {ID: 'K-1', 'Статус': 'нова', 'Тип': 'Звільнення · за угодою сторін', 'Дата з': '05.01.2027', 'Наказ': 'очікує шаблон', 'Працівник': 'П', 'Локація': 'Бета', DirTgId: ''};
          const F = new Function('ord', 'K', 'dm', V('HR_ST') + V('HR_DOC_WAIT') + 'var _HR_FAKE_FILE = null, LockService = {getScriptLock:function(){ return {tryLock:function(){ return true; }, releaseLock:function(){}}; }}; function _hrE(x){ return x; } function _hrReqGet(){ return {status:K["Статус"], row:2, H:[]}; } function _hrReqObj(){ return Object.assign({}, K); } function _hrNow(){ return "зараз"; } function _hrToday(){ return "2026-12-30"; } function _hrKindOf(){ return "fire"; } function _hrReqSet(){} function _hrRejCleanup(){} function _hrThX(){} function _hrSend(){} function _hrTellCfo(){} function _hrLogErr(){} function _hrKindLink(){} var mk = 0; function _hrMaking(id, on){ if (on == null) return mk; mk = on; } function _hrRefreshGroupMsg(o){ if (mk) o._make = 1; else delete o._make; ord.push(_hrReqKb(o).inline_keyboard.length); } function _hrDocMake(){ ord.push("наказ"); if (dm === "x") throw new Error("x"); return dm; }'
            + H('_hrDmyToIso') + H('_hrIsoToDmy') + H('_hrDocDone') + H('_hrReqKb') + H('_hrNextStep') + H('_hrDecide') + 'return {go:function(){ return _hrDecide("K-1", {id:7, name:"Р"}, HR_ST.OK, "", "11"); }, step:_hrNextStep};');
          const run = (dm) => { ord.length = 0; F(ord, K, dm).go(); return ord.join(); }; z.ok = run({ok: true}); z.lock = run({ok: false, error: 'lock'}); z.err = run('x');
          const S = F(ord, K, null).step, D = (t, n) => S(Object.assign({}, K, {'Тип': t, 'Наказ': n == null ? 'https://d/x' : n}), false); z.fire = [/день звільнення, 05\.01\.2027/.test(D('Звільнення').t), D('Звільнення').kb, D('Звільнення', 'не сформовано: x')]; z.late = /минув \(05\.01\.2026\)[^]*Одразу працівник/.test(S(Object.assign({}, K, {'Дата з': '05.01.2026', 'Наказ': 'https://d/x'}), false).t); z.flush = /setValues\(\[vals\]\); SpreadsheetApp\.flush\(\)/.test(H('_hrReqSet'));
          check('кадри hrbot v1.31: наказ один', 'поки наказ формується, кнопки «Сформувати» немає; не вийшло — з’являється; після наказу про звільнення — розрахунок у день звільнення', z, {ok: '0,наказ', lock: '0,наказ,1', err: '0,наказ,1', fire: [true, null, null], late: true, flush: true});
        }
        { // v1.30: CFO бачить чужі рішення й «контроль»
          const H0 = ['ID', 'Коли', 'Тип', 'Локація', 'Працівник', 'Директор', 'Статус', 'Ким опрацьовано', 'Коли опрацьовано', 'Наказ', 'Дата з', 'DirTgId', 'Попередження', 'Причина відхилення'], z = {}, txt = () => last().replace(/<[^>]+>/g, '');
          const R = (id, st, by, at, ord, w) => ({id, type: 'Прийом', loc: 'Бета', emp: 'Гнатюк Олена Петрівна', status: st, H: H0, raw: [id, '28.12.2026 10:00', 'Прийом', 'Бета', 'Гнатюк Олена Петрівна', 'Рада Ніна', st, by, at, ord, '05.01.2027', '12', w || '', '']});
          reset(); E.rows = [R('K-1', 'нова', '', '', 'очікує шаблон'), R('K-2', 'прийнято', 'Рада Ніна', '29.12.2026 09:00', 'https://d/x'), R('K-3', 'прийнято', 'А', '01.12.2026 09:00', 'не сформовано: x')]; N(1, 'Контроль'); const c = txt();
          z.ctl = [/Чекають рішення\n• № K-1 Прийом: Гнатюк[^]*наказу немає\n• № K-3[^]*немає підписаних\n• № K-2[^\n]*Трудовий договір/.test(c), /за 7 днів\n• № K-2[^\n]*та сама людина й подала · наказ/.test(c) && /h\|doc\|K-3/.test(E.api.map((y) => y.kb).join()) && !/h\|doc\|K-[12]\b/.test(E.api.map((y) => y.kb).join()), state()];
          { const now = Date.now(); reset(); E.rows = [R('K-1', 'нова', '', '', '')]; E.props.HRREJU_11 = JSON.stringify({id: 'K-1', by: 1, chat: '11', thread: 1, at: now}); N(1, 'контроль'); z.rej = [!!E.props.HRREJU_11, /Контроль кадрів/.test(last())]; }
          { reset(); E.rows = []; for (let i = 1; i < 60; i++) E.rows.push(R('K-' + i, i % 2 ? 'нова' : 'прийнято', i % 2 ? '' : 'Рада Ніна', '29.12.2026 09:00', i % 4 ? '' : 'https://d/' + 'x'.repeat(60))); const n0 = E.api.length; N(1, 'контроль'); const mm = E.api.slice(n0).filter((y) => y.m === 'sendMessage'); z.long = [mm.length > 1, mm.every((y) => y.t.length < 4096)]; reset(); }
          E.rows = []; N(1, 'контроль'); z.empty = /нічого не чекає/.test(last());
          const T = (rv, o) => { const s = []; new Function('S', V('HR_ST') + V('HR_REQ_SHEET') + 'var _HR_FAKE_FILE = null, _HR_PRIV_STUB = null, _HR_STUB = null; function _hrE(x){ return x; } function _nameFoldTight(x){ return String(x); } function _hrCfoTgIds(){ return ["11"]; } function _hrReqGet(){ return null; } function _hrThX(){ return 1; } function _hrKindOf(){ return "hire"; } function _hrSend(c, t, x){ S.push([c, t, x]); }' + H('_hrDocDone') + H('_hrReqKb') + H('_hrOneHand') + H('_hrTellCfo') + 'return _hrTellCfo;')(s)('K-1', o, rv); return s; };
          const o = {ID: 'K-1', 'Тип': 'Прийом', 'Працівник': 'П', 'Локація': 'Бета', 'Директор': 'Рада Ніна', 'Ким опрацьовано': 'Рада Ніна', 'Статус': 'прийнято', 'Наказ': 'https://d/x', 'Попередження': 'текст\n⚠️ увага', 'Папка документів': 'https://d/f'}, m = T({id: 7, role: 'legal'}, o);
          z.tell = [m.length, m[0][0], /одна людина[^]*⚠️ увага[^]*відкрити/.test(m[0][1]), T({id: 7, role: 'legal'}, Object.assign({}, o, {'Директор': 'Інша'}))[0][1].indexOf('одна людина'), T({id: 1, role: 'CFO'}, o).length];
          z.btn = m[0][2].reply_markup.inline_keyboard;
          reset(); check('кадри hrbot v1.30: контроль для CFO', 'чуже рішення — окремим повідомленням, своє — ні; подав і прийняв один — видно; «контроль» — що висить і що вирішено за тиждень', z, {ctl: [true, true, '|||'], rej: [true, true], long: [true, true], empty: true, tell: [1, '11', true, -1, 0], btn: [[{text: '📁 Документи', url: 'https://d/f'}, {text: '📄 Наказ', url: 'https://d/x'}]]});
        }
        { // v1.29: після «Готово» бот не вів далі
          const H0 = ['ID', 'Тип', 'Локація', 'Працівник', 'Статус', 'Наказ', 'Дата з', 'DirTgId'], z = {}, plain = () => last().replace(/<[^>]+>/g, ''), kb = () => (E.api.filter((y) => y.m === 'sendMessage').slice(-1)[0].kb.match(/h\|[a-z]+\|[^"\\]*/g) || []).join();
          const dd = (st, ord) => { reset(); const v = ['K-1', 'Прийом', 'Бета', 'Гнатюк Олена Петрівна', st, ord, '05.01.2027', '11']; E.rows = st ? [{id: 'K-1', type: 'Прийом', loc: 'Бета', emp: v[3], status: st, raw: v, H: H0}] : []; E.props.HRST_11_hire = JSON.stringify({tg: '11', kind: 'docs', step: 'form', loc: 'Бета', emp: v[3], legal: 'ЮО1', legalHr: 'ЮО1', at: Date.now()}); N(1, {cb: 'h|dd|'}); return [state(), plain(), kb()]; };
          const a = dd('нова', 'очікує шаблон'); z.fresh = [a[0], /додати підписані: Внутрішній опис, Трудовий договір[^]*Що далі: перевірте, будь ласка, заявку № K-1 і натисніть «Прийнято»/.test(a[1]), a[2]];
          const b = dd('прийнято', 'https://d/x'); z.ok = [/Наказ про прийом[^]*1\. Роздрукуйте[^]*До 05\.01\.2027 бухгалтер/.test(b[1]), b[2]];
          const c1 = dd('прийнято', 'не сформовано: шаблон'); z.fail = [/наказу ще немає \(не сформовано: шаблон\)[^]*Сформувати наказ/.test(c1[1]), c1[2]];
          z.none = /^✅ Готово: [^]*«документи»/.test(dd('', '')[1]); z.no = /^✅ Готово/.test(dd('відхилено', '')[1]); E.rows = []; reset();
          const HS = new Function(V('HR_ST') + V('HR_DOC_WAIT') + 'function _hrE(x){ return x; }' + 'function _hrToday(){ return "2026-12-29"; }' + H('_hrDmyToIso') + H('_hrDocDone') + H('_hrReqKb') + H('_hrHireStep') + 'return _hrHireStep;')();
          z.dir = [/перевірять кадри/.test(HS({ID: 'K-1', 'Статус': 'нова'}, false).t), HS({ID: 'K-1', 'Статус': 'нова'}, false).kb];
          const D1 = (d, sg) => HS({ID: 'K-1', 'Статус': 'прийнято', 'Наказ': 'https://d/x', 'Дата з': d}, true, sg); 
          z.signed = [/^👉 <b>Що далі:<\/b> До 05\.01\.2027/.test(D1('05.01.2027', true).t), D1('05.01.2027', true).kb, /3\. Перевірте, будь ласка, що повідомлення в податкову подано до 01\.12\.2026/.test(D1('01.12.2026').t)];
          const SE = new Function(V('_APOSTROPHES') + H('_nameFold') + H('_hrSameEmp') + 'return _hrSameEmp;')(); z.same = [SE('Гнатюк Олена', 'Гнатюк Олена Петрівна'), SE('Гнатюк Олена Іванівна', 'Гнатюк Олена Петрівна'), SE('Гнатюк Ольга', 'Гнатюк Олена Петрівна'), SE('Гнатюк', 'Гнатюк Олена')];
          reset(); E.ocr = H1; N(1, ph); N(1, 'так'); const s0 = E.props.HRST_11_hire; N(1, {cb: 'h|hf|K-1'}); z.keep = [E.props.HRST_11_hire === s0, /Спершу завершіть, будь ласка, заявку «Гнатюк Олена Петрівна»/.test(last())]; reset();
          const PF = new Function('var Utilities = {getUuid:function(){ return "a-b"; }};' + H('_hrPdfForm') + 'return _hrPdfForm;')()({chat_id: '1', message_thread_id: ''}, 'Наказ "1"'); z.pdf = [PF.bd, PF.head.split('\r\n').join('|'), PF.tail.split('\r\n').join('|')];
          check('кадри hrbot v1.29: що далі', 'після «Готово» — чого бракує й наступний крок: нова → «Прийнято», прийнято → підписи й ДПС; без наказу — чому; директору кнопок рішення не даємо; назва PDF кирилицею', z,
            {fresh: ['|||', true, 'h|ok|K-1,h|no|K-1'], ok: [true, 'h|hf|K-1'], fail: [true, 'h|doc|K-1'], none: true, no: true, pdf: ['hrpab', '--hrpab|Content-Disposition: form-data; name="chat_id"||1|--hrpab|Content-Disposition: form-data; name="document"; filename="Наказ 1.pdf"|Content-Type: application/pdf||', '|--hrpab--|'], dir: [true, null], signed: [true, null, true], same: [true, false, false, false], keep: [true, true]});
        }
        { // v1.28: паспорт і код кинули, коли бот чекав оклад
          const PAS = 'ГНАТЮК\nОЛЕНА\nПЕТРІВНА\n1 січня 1990 року\nВигаданої області', IPN = 'КАРТКА ФІЗИЧНОЇ ОСОБИ — ПЛАТНИКА ПОДАТКІВ', z = {}, ai = (o) => { const a = E.ai; E.ocr = o; const s = N(1, ph); return [s, E.ai - a, last().replace(/<[^>]+>/g, '').split('\n')[0]]; }, SAL = '📎 Дякую, документи прийму після окладу. Напишіть, будь ласка, оклад числом, наприклад 18000.';
          const go = (h) => { reset(); E.ocr = h; N(1, ph); N(1, 'так'); N(1, 'бета'); }; go(H1); z.pas = ai(PAS); z.ipn = ai(IPN); z.blank = ai('')[1]; E.gerr = 1; z.err = ai(PAS)[1]; E.gerr = 0; delete E.err;
          z.next = [N(1, '15000'), ai(PAS), dn('hire')]; const a0 = E.ai; E.ocr = PAS; N(0, ph); z.home = [dn('hire') - z.next[2], E.ai - a0];
          go(H1); z.app = ai(H1.replace('вихователя', 'юриста')); go(H1); E.ocr = fire; c = cnt(); N(1, ph); z.fire = cnt() - c;
          go(H1.replace('Марченку', 'Марченко')); z.badDoc = ai(PAS); E.goc = 'каракулі'; z.badApp = ai(H1); E.goc = null;
          reset(); E.ocr = H1; N(1, ph); N(1, 'так'); z.loc = ai(PAS); reset();
          E.ocr = H1; N(1, ph); z.pib = ai(PAS); reset(); z.first = ai(PAS).slice(1); go(H1); age('hire', 20); z.old = ai(PAS); go(H1.replace('Марченку', 'Марченко')); E.goc = 'заява медичної сестри області'; z.nurse = ai(H1).slice(0, 2); E.gerr = 1; z.fail = ai(H1); E.gerr = 0; E.goc = null; delete E.err;
          up(); E.goc = 'каракулі'; const n0 = dn('hire'); E.ocr = fire; const a1 = E.ai; N(0, ph); z.murky = [dn('hire') - n0, E.ai - a1, /Не розібрав, що на фото/.test(last())]; E.goc = null; reset();
          check('кадри hrbot v1.28: документи до окладу', 'паспорт і код на кроці «оклад» — не нова заява й до ШІ не йдуть; переписана заява читається; чужа заява переноситься', z,
            {pas: ['salary', 0, SAL], ipn: ['salary', 0, SAL], blank: 0, err: 0, next: ['doc', ['doc', 0, '📎 Документ 2/11: надішліть, будь ласка, фото або файл — ІПН'], 1], home: [2, 0], app: ['pos', 1, '✏️ У заяві посада «юриста». Напишіть, будь ласка, посаду для наказу, наприклад «юрист».'], fire: 1, badDoc: ['salary', 0, SAL], badApp: ['salary', 1, '🆕 Гнатюк Олена Петрівна'], loc: ['loc', 0, '📎 Дякую, документи прийму трохи згодом. Спершу дайте, будь ласка, відповідь на запитання вище.'],
             pib: ['pib', 0, '📎 Дякую, документи прийму трохи згодом. Спершу дайте, будь ласка, відповідь на запитання вище.'], first: [0, '📎 Це документ, а не заява. Почніть, будь ласка, з фото заяви про прийом або напишіть ПІБ нового працівника. Документи попрошу після окладу.'], old: ['salary', 0, SAL], nurse: ['salary', 1], fail: ['salary', 0, '📷 Не вдалося відкрити фото. Надішліть його, будь ласка, ще раз за хвилину.'], murky: [0, 0, true]});
        }
        { // v1.26: заява 30.12.2026 — юрист, а бот узяв «Вихователь 1\\2» і вчорашню локацію
          const PP = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrPosFull'), H('_hrPosClean'), H('_hrPosAsk'), H('_hrPosPick'), H('_hrPosMiss')].join('\n') + '\nreturn {p:function(x, l){ return _hrPosPick(_hrPosAsk(_nameFold(x)), l); }, m:function(x, q){ return _hrPosMiss(_nameFold(x), q); }};')();
          const PL = ['вихователь 1\\2', 'вихователь', 'помічник', 'помічник кухара', 'помічник на кухні', 'вчитель', 'англійська', 'медсестра', 'юрист', 'логопед', 'няня', 'директор', 'водій', 'вихователь\\підмінний'], P1 = (x) => PP.p('Прошу прийняти мене ' + x, PL);
          check('кадри hrbot v1.26: посада із заяви', 'лише та, що названа; «1\\2» — не посада; невідому чи неповну — питає', ['на посаду юриста з 05.01.2027 р. з окладом згідно штатного розпису', 'на посаду помічника вихователя з 5 січня', 'на роботу вихователем з 05.01.2027', 'на роботу на посаду вихователя на 0,5 ставки', 'на посаду вчителя англійської мови з 05.01.2027', 'на посаду помічника кухаря', 'на посаду помічника на кухні з 05.01', 'на посаду медичної сестри', 'на роботу з 05.01.2027', 'на посаду няні', 'на посаду економіста з 05.01', 'на посаду логопеда в ПЗДО «Мрія»', 'на посаду заступника директора з 05.01', 'на посаду водія', 'на посаду вчителя з англійської мови з 05.01.2027'].map(P1).concat([PP.p('Прошу прийняти мене на посаду юриста з 05.01', ['вихователь 1\\2']), PP.m('Прошу прийняти мене на посаду юриста', 'Вихователь 1\\2'), PP.m('на посаду вихователя', 'Вихователь 1\\2')]),
            ['Юрист', 'Помічник', 'Вихователь', 'Вихователь', '', 'Помічник кухара', 'Помічник на кухні', '', '', 'Няня', '', 'Логопед', '', 'Водій', '', '', true, false]);
          const hs = () => { const s = JSON.parse(E.props.HRST_11_hire || 'null') || {}; return [s.step, s.pos || '', s.loc || '']; }, z = {}, U = H1.replace('вихователя', 'юриста');
          reset(); E.ocr = H1; N(1, ph); N(1, 'так'); N(1, 'бета'); E.ocr = U; N(1, ph); z.newPos = [hs(), /У заяві посада «юриста»/.test(last())]; N(1, 'юрист'); z.typed = [hs(), /написана правильно/.test(last())]; N(1, ph); z.keep = hs();
          N(1, 'локація'); z.loc = hs(); N(1, 'альфа'); N(1, 'посада'); z.pos = hs(); N(1, 'юрист'); z.back = hs();
          age('hire', 20); E.ocr = H1; N(1, ph); z.old = hs(); reset();
          E.legals = (l) => l === 'Альфа' ? ['ЮО1'] : ['ЮО2']; E.ocr = H1; N(1, ph); N(1, 'так'); N(1, 'альфа'); N(1, 'локація'); N(1, 'бета'); z.legal = [hs(), JSON.parse(E.props.HRST_11_hire).legal]; E.legals = null; reset();
          E.ocr = H1; N(1, ph); E.ocr = H1.replace('Гнатюк Олени', 'Лісовської Ірини').replace('05.01.2027', 'нерозбірливо'); N(1, ph); const s2 = JSON.parse(E.props.HRST_11_hire); z.other = [s2.guess, s2.from || '']; reset();
          check('кадри hrbot v1.26: нова заява — нові дані', 'посада — з нового фото; локацію й посаду можна змінити словом; учорашня чернетка — спочатку', z, {newPos: [['pos', '', 'Бета'], true], typed: [['salary', 'Юрист', 'Бета'], true], keep: ['salary', 'Юрист', 'Бета'], loc: ['loc', 'Юрист', ''], pos: ['pos', '', 'Альфа'], back: ['salary', 'Юрист', 'Альфа'], old: ['pib', 'Вихователь', ''], legal: [['salary', 'Юрист', 'Бета'].map((v, i) => i === 1 ? 'Вихователь' : v), 'ЮО2'], other: ['Лісовська Ірина Петрівна', '']});
        }
        { // v1.27: код навмисно не написано
          const OI = new Function([V('_APOSTROPHES'), ASKV, V('HR_ORG_COMMON'), H('_nameFold'), H('_hrLev'), H('_hrOrgIss')].join('\n') + '\nreturn function(h, c){ return _hrOrgIss(_nameFold("Директору ПЗДО Мрія " + h + " Марченку Петру Заява Прошу прийняти мене з 05.01.2027 29.12.2026"), {ORG:"ПЗДО «Мрія»", CODE:c === undefined ? "Код ЄДРПОУ 12345678" : c}, "ЮО"); };')(), oi = (h, c) => { const x = OI(h, c); return x.bad.concat(x.eye).join(); };
          check('кадри hrbot v1.27: код ЄДРПОУ', 'немає — кажемо; є, зокрема з пробілами, — мовчимо; інший чи нерозібраний — звірити; код ФОП не вимагаємо', [oi(''), oi('код ЄДРПОУ 12345678'), oi('1234 5678'), oi('код ЄДРПОУ 87654321'), oi('код ЄДРПОУ 1234567'), oi('', 'РНОКПП 1234567890'), oi('', '')], ['немає коду ЄДРПОУ 12345678', '', '', 'код: 12345678', 'код: 12345678', '', '']);
        }
        check('кадри hrbot v1.25: відповідь і фото поза гілкою', 'відповідь іде до незавершеної заявки; фото — у свою гілку без повторного надсилання; кілька заявок — каже, де писати; причина відхилення не губиться; переписати — лише за помилки, а не за почерк', y,
          {home: ['loc|||', 'salary|||', 1, 'doc|||', '|||', true], photo: ['pib|||', [[2, '🔎 Дякую, читаю заяву. Це займе кілька секунд.'], [2, '📂 Це заява про прийом, тож я переніс її в гілку «Прийом». Продовжимо там.'], [1, '🔎 Дякую, читаю заяву. Це займе кілька секунд.'], [1, '🆕 Новий працівник: Гнатюк Олена Петрівна']]], photoFire: [1, '|||'], moved: [1, '|||', true], none: ['|||', true, true],
            many: ['loc|ftype||', '🙂 У вас кілька незавершених заявок. Надішліть це, будь ласка, в потрібну гілку: «Прийом», «Звільнення».', 'pos|ftype||', 'pos|ftype||', true], busy: ['doc||vtype|', true], rej: [true, undefined, true, 'pos|||', true], doc: [1, 1, 1, 1, true], fdoc: ['|fdoc||', 0, true, '|fdoc||', 0, 1], vacDoc: [1, 1, '||confirm|', 1], two: [0, true], keep: [true, 1], hire: [true, false, true, false, true]});
      }
      { const NK = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrAskKinds'), H('_hrNotAsk')].join('\n') + '\nreturn _hrNotAsk;')(); check('кадри hrbot v1.23: не та гілка', 'немає куди перенести — каже, куди кинути', [NK('Прошу звільнити мене з посади вихователя', 'hire'), NK('Прошу надати щорічну відпустку', 'fire'), NK('Прошу призначити мене на посаду', 'vac')], ['📂 Це заява про звільнення. Надішліть її, будь ласка, в гілку «Звільнення».', '📂 Це заява про відпустку. Надішліть її, будь ласка, в гілку «Відпустки».', '📂 Це заява про прийом. Надішліть її, будь ласка, в гілку «Прийом».']); }
      N(1, 'скасувати'); N(2, 'скасувати'); N(3, 'скасувати');
    }
    const HN2 = new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrHasName')].join('\n') + '\nreturn _hrHasName;')(), hn = (t, e) => HN2('директору марченку петру ' + t + ' заява прошу', e);
    check('кадри hrbot v1.22: та сама людина', 'усі відмінки — так; схожі прізвища й імена — ні', [
      [['савки юлії сергіївни', 'Савка Юлия'], ['гнатюка олега', 'Гнатюк Олег'], ['коваленка петра', 'Коваленко Петро'], ['лісовської олени', 'Лісовська Олена'], ['ковальського андрія', 'Ковальський Андрій'], ['кравця ігоря', 'Кравець Ігор'], ['білої марії', 'Біла Марія'], ['іванової наталії', 'Іванова Наталія'], ['савка марта', 'Савка Марта'], ['ткача федора', 'Ткач Федір'], ['марії петрівни коваль', 'Коваль Марія'], ['мельник любові', 'Мельник Любов'], ['гончар дарини', 'Гончар Дарина'], ["зозулі дар'ї", "Зозуля Дар'я"], ['шевчук іллі', 'Шевчук Ілля'], ['бондаря василя', 'Бондар Василь']].filter((q) => !hn(q[0], q[1])).map((q) => q[1]),
      [['шевченко олени', 'Шевчук Олена'], ['кравченко анни', 'Кравчук Анна'], ['мельничук анни', 'Мельник Анна'], ['ткачук анни', 'Ткач Анна'], ['бондарук анни', 'Бондар Анна'], ['савки марини', 'Савка Марія'], ['савки дарини', 'Савка Дарія'], ['савки ольги', 'Савка Олена'], ['савченко юлії', 'Савка Юлія']].filter((q) => hn(q[0], q[1])).map((q) => q[1])], [[], []]);
    check('кадри hrbot v1.22: сам подає лише звірене', 'паспорт, нечитане, чужа заява, без підпису — чекає «1», «ок» не подає; скасували під час читання — не подає; дубль — ні; нові дати в новій заяві — беремо; «скасувати» не відхиляє', x,
      {pass: ['confirm', 0, true, 0, 1], blank: ['confirm', 0], other: ['confirm', 0, true], sign: ['confirm', 0, true], cancel: [null, 0, true], first: [null, 0, null, 1], busy: [null, 1], dup: [null, 0, true], vac: ['confirm', 0, null, 1], rej: [undefined, true]});
    check('кадри hrbot v1.22: гілка без кнопок', 'правильна заява подається одразу після фото; помилка — працівник переписує, бот заяви за нього не робить і не подає; нове фото подається; вибір кнопкою, без «напишіть цифру», без меню', [o, E.api.filter((x) => /Напишіть цифру/.test(x.t) || /h\|(x|m)\|/.test(x.kb)).length, E.err],
      [{good: [null, 1, true, 0], bad: ['confirm', 1, 0, true, true], fixed: [null, 2], vac: ['loc', 'emp', true, 'patr', 'vtype', true, 'confirm', true, null, 3], sick: ['start', null, 4], none: ['ftype', 'last', 'fdoc', 1, null], hire: ['pib', true, 'loc', 'salary', 'doc'], docs: [10, null, 5, true]}, 0, undefined]);
    check('кадри hrbot v1.22: запасне читання', '«¦» спереду не заважає розібрати заяву', new Function([V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrParseDate'), H('_hrAppDate'), H('_hrDatesIn'), H('_hrAddDays'), V('HR_ASK_RE'), H('_hrAskKinds'), H('_hrKeyAt'), H('_hrAppParse')].join('\n') + '\nreturn function(x){ var p = _hrAppParse(x, [{rowNum:1, last:"Савка", first:"Марта", loc:"Л"}], "2026-12-29"); return [p.fire, p.from, p.ftype, p.emps.length]; };')()('¦\n' + head + 'Савки Марти Іванівни\nЗаява\nПрошу звільнити мене 30.12.2026 за угодою сторін'), [true, '2026-12-30', 'a', 1]);
  }
  const NA = (full, by, text) => { const O = []; new Function('O', [V('_APOSTROPHES'), ASKV, H('_nameFold'), H('_hrLev'), H('_hrPatrOk'), H('_hrNameParts'), H('_hrNameFromApp')].join('\n') + '\nfunction _hrFullName(){ return O.full; } function _hrFullBy(){ return O.by; } function _hrFullNameSave(l, e, f){ O.push(f); }\nreturn _hrNameFromApp;')(Object.assign(O, {full, by}))({kind: 'fire', loc: 'Л', emp: 'Савка Юлия', ph: {text}}); return O.join(); };
  check('кадри hrbot v1.20.3: ПІБ для наказу', 'внесене бухгалтером не перебивається (лише російське ім’я); «із заяви» уточнює нове фото; давальний — керівник', [NA('', '', 'савки юлії сергіївни'), NA('Савко Юлія Петрівна', 'список бухгалтера', 'савки юлії сергіївни'), NA('Савка Юлія Сергівна', 'із заяви', 'савки юлії сергіївни'), NA('Савка Юлия Сергіївна', 'Директор', 'савки юлії сергіївни'), NA('', '', 'юлії іванівні савки юлії')],
    ['Савка Юлія Сергіївна', '', 'Савка Юлія Сергіївна', 'Савка Юлія Сергіївна', '']);
  const VP = (st0, texts, mid) => { const O = {st: st0, trash: [], n: 0, sum: null, link: 0, props: {}, said: 0}; const f = new Function('O', ['function _hrOcrOnly(){ return ""; }', V('HR_ID_RE'), V('HR_OCR_FAIL'), H('_hrAppTxt'), H('_hrIsDoc'), B('HR_KINDS'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('_APOSTROPHES'), ASKV].concat(['_hrOnPrivateFile', '_hrOther', '_hrReadVac', '_hrAppParse', '_hrAppDate', '_hrParseDate', '_hrEmpName', '_hrHireApp', '_hrReadAsk', '_hrAskKinds', '_hrNotAsk', '_hrKeyAt', '_hrAskParse', '_hrAskIssues', '_hrAskChk', '_hrOrgIss', '_hrGen', '_hrPosCase', '_hrSpell', '_hrHeadCheck', '_hrHeadIssues', '_hrDays', '_hrAddDays', '_hrDatesIn', '_hrLev', '_nameFold'].map(H)).join('\n') + `
    var HR_HIRE_DOCS = [{n:'Паспорт'}, {n:'Заява про прийом'}, {n:'Диплом'}];
    function _hrState(){ return O.st && JSON.parse(JSON.stringify(O.st)); } function _hrStateSet(t, s){ O.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrSend(c, t){ O.said++; } function _hrIsoToDmy(x){ return x.split('-').reverse().join('.'); }
    function _hrToday(){ return '2026-12-29'; } function _hrSaveTgFile(){ return {id:'F' + (++O.n), folderUrl:'u'}; } function _hrTrashFiles(s){ s.docs.forEach(function(d){ O.trash.push(d.fid); }); } function _hrDraftLink(){ O.link++; } function _hrFullName(){ return 'Савка Марта Іванівна'; } function _hrLogErr(m){ O.err = m; }
    function _hrEmployees(){ return [{last:'Савка', first:'Марта', loc:'Л'}, {last:'Чужинець', first:'Іван', loc:'Л'}]; } function _hrTgBlob(){ return {getBytes:function(){ return 1; }}; } function _hrReadText(){ if (O.mid) O.mid(O); return [O.texts.shift()]; } function _hrProp(k){ return O.props[k]; } function _hrSetProp(k, v){ O.props[k] = v; } function _hrDelProp(k){ delete O.props[k]; }
    function _hrSummary(c, st){ if (st.kind === 'hire') _hrHireApp(st); st.step = 'confirm'; _hrStateSet('t', st); O.sum = st.warns; } function _hrNextDoc(c, st){ if (st.docs.length >= 3) return _hrSummary(c, st); st.step = 'doc'; _hrStateSet('t', st); }
    return function(){ return _hrOnPrivateFile({photo:[{file_id:'P'}]}, 'c', 't'); };`)(O); O.texts = texts; O.mid = mid; while (O.texts.length + (st0.kind === 'hire' ? 0 : 0) > 0){ const b = O.n; f(); if (O.n === b) break; } O.go = f; return O; };
  const V0 = (x) => Object.assign({tg: 't', kind: 'vac', step: 'confirm', loc: 'Л', emp: 'Савка Марта', legal: 'ЮО', vtype: 'a', from: '2027-01-11', to: '2027-01-24', warns: ['Відпускні']}, x), okv = 'від Савки Марти Іванівни Заява Прошу надати щорічну відпустку з 11.01.2027 по 24.01.2027 29.12.2026 [підпис]', bv = okv.replace('24.01', '25.01');
  const v1 = VP(V0(), [bv, okv]), v2 = VP(V0(), [okv], (O) => { O.st = null; }), v3 = VP(V0({step: 'read', rt: Date.now(), docs: [{fid: 'Z'}]}), [okv]), v4 = VP(V0({step: 'read', rt: 1, docs: [{fid: 'Z'}]}), [okv]);
  const v5 = VP(V0(), [okv, 'від Чужинець Івана Петровича Прошу надати щорічну відпустку з 11.01.2027 по 24.01.2027 29.12.2026']);
  check('кадри hrbot v1.21: друга заява не затирає першу', 'фото іншої людини: перша заявка й файл лишаються', [v5.st.step, v5.st.emp, v5.st.docs.map((d) => d.fid), v5.trash], ['confirm', 'Савка Марта', ['F1'], []]);
  const h1 = VP({tg: 't', kind: 'hire', step: 'doc', loc: 'Л', emp: 'Савка Марта Іванівна', legal: 'ЮО', from: '2027-01-05', docs: [{n: 'Паспорт', fid: 'A'}], warns: ['ДПС']}, ['від Савки Марти Іванівни Заява Прошу прийняти мене на посаду няні з 06.01.2027 29.12.2026 [підпис]']); h1.go();
  check('кадри hrbot v1.20: фото заяви в діалозі', 'нове фото замінює попереднє; скасування під час читання не відновлює чернетку; друге фото під час читання не береться; обірване читання — фото знову; прийом — зауваження в підсумку, документи цілі', [
    [v1.st.step, v1.st.docs.length, v1.trash, v1.sum], [v2.st, v2.sum], [v3.n, v3.st.step], [v4.n, v4.st.step, v4.trash], [h1.st.step, h1.st.docs.map((d) => d.n), h1.trash, h1.sum, Object.keys(h1.props).length]],
    [['confirm', 1, ['F1'], ['Відпускні']], [null, null], [0, 'read'], [1, 'confirm', ['Z']], ['confirm', ['Паспорт', 'Заява про прийом', 'Диплом'], [], ['ДПС', '⚠️ заява: дата початку 06.01.2027 → у заявці 05.01.2027'], 0]]);

  const SU = (st) => { const O = {}; new Function('O', [B('HR_KINDS'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('HR_APP_BTN'), H('_hrSummary')].join('\n') + '\nfunction _hrFullName(){ return ""; } function _hrE(x){ return x; } function _hrIsoToDmy(x){ return x; } function _hrDraft(){} function _hrStateSet(){} function _hrAsk(c, t, k){ O.t = t; O.k = k.map(function(r){ return r[0].callback_data; }).join(); } return _hrSummary;')(O)('c', Object.assign({tg: 't', kind: 'fire', loc: 'Л', emp: 'Т', ftype: 'a', from: '2026-12-29', ph: {}}, st)); return [O.k, /Взяти дату із заяви/.test(O.t), /Правильна заява в PDF/.test(O.t), /Якщо все так/.test(O.t)]; };
  check('кадри hrbot v1.19: дата не як у заяві', 'розбіжність дати — помилка з кнопкою «взяти дату із заяви»; без розбіжностей — просто «Надіслати»', [SU({bad: 1, fd: '2026-12-30', eye: ['код: 1']}), SU({bad: 2, badT: 1, fd: '2026-12-30'}), SU({bad: 1, badT: 1, fd: ''}), SU({bad: 1, badT: 0, fd: ''}), SU({bad: 0, fd: '', eye: ['код: 1']})],
    [['h|fd|,h|s|,h|ed|', true, false, false], ['h|fd|,h|ap|,h|s|,h|ed|', true, true, false], ['h|ap|,h|s|,h|ed|', false, true, false], ['h|s|,h|ed|', false, false, false], ['h|s|,h|ed|', false, false, true]]);

  const DG = {log: [], fail: false}, DR = new Function('DG', [B('HR_KINDS'), V('HR_FIRE_TYPES'), H('_hrDraftText'), H('_hrDraft'), H('_hrDraftEnd')].join('\n') + `\nfunction _hrProp(k){ return k === 'HR_GROUP_CHAT_ID' ? '-1' : '5'; } function _hrUserByTg(){ return {name:'Юрист'}; } function _hrIsoToDmy(x){ return x; } function _hrLogErr(x){ DG.log.push('ERR'); }
    function _hrApi(m, p){ DG.log.push([m, p.message_thread_id || p.message_id, p.photo || p.document || '', (p.caption || p.text).split('\\n').pop()]); if (DG.fail) throw new Error('x'); return {ok:true, result:{message_id:77}}; } return {d:_hrDraft, e:_hrDraftEnd};`)(DG);
  const s1 = {tg: 't', kind: 'fire', emp: 'Тест', ph: {fid: 'P', pic: 1}, warns: ['w'.repeat(3000)]}, s2 = {tg: 't', kind: 'vac', from: '1'}, s3 = {tg: 't', kind: 'fire', ph: {fid: 'D'}};
  DR.d(s1, 'раз'); s1.warns = []; DR.d(s1, 'два'); DR.e(s1, 'кінець'); DR.e(s1, 'ще'); DR.d(s2, 'раз'); DG.fail = true; DR.d(s3, 'раз'); DR.d({kind: 'docs'}, 'раз');
  check('кадри hrbot v1.17: чернетка в гілці', 'перше фото — у гілку; далі той самий допис оновлюється; після кінця не чіпає; збій подачу не спиняє', [DG.log.map((x) => x[0] === 'sendPhoto' ? x.slice(0, 3) : x), s1.who, !!s1.dc, !!s3.dc],
    [[['sendPhoto', 5, 'P'], ['editMessageCaption', 77, '', 'Етап: два'], ['editMessageCaption', 77, '', 'Етап: кінець'], ['sendMessage', 5, '', 'Етап: раз'], ['sendDocument', 5, 'D', 'Етап: раз'], 'ERR'], 'Юрист', false, false]);

  // v1.12: читання заяви з фото — тексти такі, як їх віддає розпізнавання рукопису
  const PD = new Function([V('_APOSTROPHES'), ASKV].concat(['_nameFold', '_hrLev', '_hrPosFull', '_hrPosClean', '_hrPosAsk', '_hrPosPick', '_hrPosMiss', '_hrAppMerge', '_hrAppIssues', '_hrFireLaw', '_hrVacLaw', '_hrSickLaw', '_hrHireLaw', '_hrAskKinds', '_hrNotAsk', '_hrKeyAt', '_hrAskParse', '_hrAskIssues', '_hrAskChk', '_hrOrgIss', '_hrGen', '_hrPosCase', '_hrSpell', '_hrHeadCheck', '_hrHeadIssues', '_hrDays', '_hrDatesIn', '_hrIsoToDmy', '_hrAppDate', '_hrAppParse', '_hrParseDate', '_hrAddDays'].map(H)).join('\n') + '\n' + V('HR_FIRE_TYPES') + '\n' + V('HR_ORG_COMMON') + '\n' + V('HR_FIRE_WHY') + '\n' + V('HR_VAC_TYPES') + '\nreturn {s:_hrSickLaw, hl:_hrHireLaw, ap:_hrAskParse, ai:_hrAskIssues, l:_hrFireLaw, v:_hrVacLaw, g:_hrAppMerge, i:_hrAppIssues, p:_hrAppParse, m:_hrPosMiss, d:_hrAppDate};')();
  { const q = (x) => { const d = PD.ap('Заява Прошу надати щорічну відпустку ' + x, 'vac', '2026-12-28'); return [d.from, d.to]; };
    check('кадри hrbot v1.32: відпустка з роком двома цифрами', 'кінець не стає початком; робочий рік не стає відпусткою', [q('з 11.01 по 24.01.27 28.12.26'), q('за робочий рік з 01.09.25 по 31.08.26, з 11.01.2027 по 24.01.2027'), q('з 11.01.27 по 24.01.27')], [['2027-01-11', '2027-01-24'], ['2027-01-11', '2027-01-24'], ['2027-01-11', '2027-01-24']]); }
  const EM = [['Гнатюк', 'Ірина'], ['Гнатюк', 'Олег'], ['Корній', 'Аріна'], ['Савка', 'Марта'], ['Шевченко', 'Олена']].map((x, i) => ({rowNum: i, last: x[0], first: x[1]})), T0 = '2026-12-28';
  const TD = '2026-12-29', ask = (k, x) => { const p = PD.ap(x, k, TD); return [p.ok, p.from, p.to, p.wr, p.days, p.vt].join('|'); };
  check('кадри hrbot v1.20: дати в заявах', 'відпустка: «з … по», «з 11 по 24 січня», «на 14 днів з»; прийом; дата написання — окремо; чуже фото — не заява', [
    ask('vac', 'від Савка Марта ЗАЯВА Прошу надати мені щорічну відпустку з 11.01.2027 по 24.01.2027. Тривалість, календарних днів: 14. «29» грудня 2026 р.'),
    ask('vac', 'Прошу надати щорічну відпустку з 11 по 24 січня 2027 року\n29.12.2026'), ask('vac', 'Прошу надати щорічну основну відпустку на 14 календарних днів з 11.01.2027\n29.12.2026'),
    ask('vac', 'Прошу надати відпустку без збереження заробітної плати на період дії воєнного стану з 04.01.2027 по 05.01.2027'), ask('vac', 'Прошу надати відпустку без збереження заробітної плати з 11.01 по 15.01.2027 29.12.2026'),
    ask('hire', 'Прошу прийняти мене на посаду вихователя з 05 січня 2027 року. 29.12.2026'), ask('hire', 'Прошу прийняти мене на роботу няні. 29.12.2026'), ask('hire', 'Довідка від лікаря'),
    ask('vac', 'Прошу надати щорічну відпустку з 11 січня по 24 січня 2027 року. 29.12.2026'), ask('vac', 'Прошу надати щорічну відпустку з 11 по 24 січня. 29 грудня 2026'), ask('hire', 'Прошу прийняти мене на роботу з 5 січня. 29.12.2026'),
    ask('vac', 'Прошу надати щорічну відпустку за період роботи з 01.09.2025 по 31.08.2026 з 11.01.2027 по 24.01.2027. 29.12.2026'), ask('vac', 'Прошу надати щорічну відпустку з 11.01.2027 по [?]. 29.12.2026'),
    ask('vac', 'Прошу надати щорічну відпустку з 28 грудня по 10 січня 2027 року. 25.12.2026'), ask('vac', 'Прошу надати щорічну відпустку з 28.12 по 10.01.2027. 25.12.2026'), ask('vac', 'Прошу надати щорічну відпустку з 30 грудня по 10 січня. 29.12.2026'),
    ask('vac', 'Прошу надати щорічну відпустку з [?] по [?], 14 календарних днів. 29.12.2026'), ask('vac', 'Прошу надати щорічну відпустку за робочий рік з 11.01.2027 по 24.01.2027. 29.12.2026'), ask('vac', 'Прошу надати щорічну відпустку з 11.01.2027 по 24.01.2027 за період роботи з 01.09.2025 по 31.08.2026. 29.12.2026')],
    ['true|2027-01-11|2027-01-24|2026-12-29|14|a', 'true|2027-01-11|2027-01-24|2026-12-29|0|a', 'true|2027-01-11|2027-01-24|2026-12-29|14|a', 'true|2027-01-04|2027-01-05||0|m', 'true|2027-01-11|2027-01-15|2026-12-29|0|u', 'true|2027-01-05||2026-12-29|0|', 'true||||0|', 'false||||0|', 'true|2027-01-11|2027-01-24|2026-12-29|0|a', 'true|2027-01-11|2027-01-24|2026-12-29|0|a', 'true|2027-01-05||2026-12-29|0|', 'true|2027-01-11|2027-01-24|2026-12-29|0|a', 'true|2027-01-11||2026-12-29|0|a',
    'true|2026-12-28|2027-01-10|2026-12-25|0|a', 'true|2026-12-28|2027-01-10|2026-12-25|0|a', 'true|2026-12-30|2027-01-10|2026-12-29|0|a', 'true||||14|a', 'true|2027-01-11|2027-01-24|2026-12-29|0|a', 'true|2027-01-11|2027-01-24|2026-12-29|0|a']);
  const iv = (x, st) => PD.ai(x && PD.ap(x, st.kind, TD), Object.assign({emp: 'Савка Марта'}, st), 'Савка Марта Іванівна', TD), OKV = 'від Савка Марти Іванівни Прошу надати щорічну відпустку з 11.01.2027 по 24.01.2027 29.12.2026', VS = {kind: 'vac', vtype: 'a', from: '2027-01-11', to: '2027-01-24'};
  check('кадри hrbot v1.20: заява й заявка', 'правильна — без зауважень; інші дати, вид, пізнє написання — помилка; непрочитане — очима', [iv(OKV, VS), iv(OKV, Object.assign({}, VS, {from: '2027-01-12', vtype: 'u'})), iv(OKV.replace('29.12.2026', '12.01.2027'), VS).length, iv('від Савка Марти Прошу прийняти мене на роботу няні', {kind: 'hire', from: '2027-01-05'}), iv(null, VS).length],
    [[], ['⚠️ заява: дата початку 11.01.2027 → у заявці 12.01.2027', '⚠️ заява: вид «щорічна» → у заявці «без збереження ЗП»'], 2, ['👀 почерк не розібрано, звірити очима: дата початку, дата написання'], 1]);
  check('кадри hrbot v1.20: лікарняний і прийом за законом', 'щорічну відпустку продовжують (ст. 80 КЗпП), без збереження — лікарняний не платять; 5 днів — роботодавець; прийом — документи до виходу; 30 днів на рік', [
    PD.s('2026-12-20', '2026-12-28', TD, [{id: 'K-1', type: 'Відпустка · щорічна', from: '2026-12-24', to: '2027-01-05'}]), PD.s('2026-12-27', '', TD, [{id: 'K-2', type: 'Відпустка · без збереження ЗП', from: '2026-12-01', to: '2026-12-31'}]), PD.s('2026-12-30', '', TD, []).length, PD.s('2026-12-24', '2026-12-28', TD, []),
    PD.hl('2026-12-29', TD)[0].slice(0, 25), PD.hl('2027-01-05', TD)[0].slice(0, 25), PD.v('u', '2027-06-01', '2027-06-10', TD, 20).length, PD.v('u', '2027-06-01', '2027-06-10', TD, 21).length],
    [['Якщо хворіє працівник: перші 5 дн. платить роботодавець, 4 дн. — Пенсійний фонд', '⚠️ збіг із відпусткою № K-1 на 5 дн.: її продовжити або перенести (КЗпП, ст. 80)'], ['⚠️ збіг із відпусткою без збереження № K-2: ці дні лікарняним не оплачуються (Закон № 1105, ст. 16)'], 1, ['Якщо хворіє працівник: 5 дн. платить роботодавець'], '⚠️ дата виходу 29.12.2026', '⚠️ До 05.01.2027: договір', 0, 1]);
  const pp = (x) => { const d = PD.p(x, EM, T0); return [d.fire, d.emps.map((e) => e.last + ' ' + e.first).join('+'), d.ftype, d.from]; };
  check('кадри hrbot v1.12: заява з фото', 'людина — після «від» або «Я», а не директор у шапці; дата — та, що після «звільнити»; нечитке — порожньо, а не вигадане; посаду не звіряє (v1.34.2)', {
    hand: pp('Директору школи\nКорнію Ф.Я\nвід Гатюк 9.0 помічник\nStukingara\nЗаява\nЯ Гнатюки У.О. Прошу звільнити мене з посади помічник викладача з 2.8. грудня, 2026 р. за згодою сторон\n28. грудня 2016 р'),
    pdf: pp('Кому: ПЗО «Школа»\nВід кого: Шевченко Олена Іванівна\nПосада: вихователь\nЗАЯВА\nПрошу звільнити мене з займаної посади 15.01.2027 за власним бажанням.'), first: pp('від Гнатюк Олега\nЗаява\nПрошу звільнити мене 5 січня 2027 року'), other: pp('Довідка від Савка Марта'), far: pp('від Савка М.\nЗаява\nпрошу звільнити мене 3 травня 2016 р'), bad: PD.d('звільнити з 283 грудня 2026', T0),
    iss: (() => { const F = 'Шевченко Олена Іванівна', O = {ORG: 'ПЗО «Початкова школа – заклад освіти І ступеня «Зразок»', CODE: 'Код ЄДРПОУ 12345678', SIGN_NAME: 'Петренко П.П.'}, S = (text, from, ftype, x) => Object.assign({ph: {text, from, ftype}, pos: 'помічник', legal: 'Л', from: '2026-12-28', ftype: 'a'}, x), q = (s) => { const x = PD.i(s, F, O, T0); return [x.bad.map((y) => y.split(' → ')[0]), x.eye.map((y) => y.split(':')[0])]; };
      const good = 'директору пзо початкова школа - заклад освіти і ступеня зразок код 12345678 петренку п.п. від шевченко олени іванівни, помічника вихователя заява прошу звільнити мене 28.12.2026 за угодою сторін 28.12.2026';
      return [q(S(good, '2026-12-28', 'a')), q(S(good.replace('12345678', '12345679').replace('петренку', 'іваненку').replace('зразок', 'інший').replace('угодою', 'згодою').replace(/28\.12\.2026$/, '28.12.2016'), '2026-12-28', 'a')), q(S('дитячий садок зразок від шевченко о.і помічник викладача заява прошу звільнити', '', '')), PD.i({ph: {text: ''}}, '').eye.length, PD.i({}, '').eye.length]; })(),
    two: (() => { const P = (x) => PD.p(x, EM, T0), g = (...a) => { const d = PD.g(a.map(P), T0); return [d.fire, d.emps.map((e) => e.last).join('+'), d.ftype, d.from, d.days.join()]; };
      return [g('fig Hnat. заява прошу звільнити мене з 24 грудня хозе року за grogoro\n2.8. грудня 20', 'від Савка М. заява прошу звільнити мене з 24 грудня за угодою сторін'), g('від Савка заява прошу звільнити мене 15.01.2027 за угодою сторін', 'від Савка заява прошу звільнити мене 13.01.2027'), g('від Савка заява прошу звільнити мене 15.01.2027 за власним бажанням', 'довідка'), g('довідка')]; })(),
    day: (() => { const d = PD.g([PD.p('від Савка Марта\nЗаява\nПрошу звільнити мене за згодою сторін з 30.12.2026 року.\n29.12.2026 р.', EM, T0)], T0), q = (from, ph) => { const x = PD.i({ph: ph || d, pos: '', from, ftype: 'a'}, 'Савка Марта', {}, '2026-12-29'); return [x.bad.filter((y) => /^дата/.test(y)).join(), x.eye.some((y) => /^дата звіл/.test(y))]; };
      return [d.read, q('2026-12-30'), q('2026-12-29'), q('2026-12-29', Object.assign({}, d, {read: '', from: ''}))]; })(),
    law: (() => { const q = (...a) => { const x = PD.l(...a, T0); return [x.bad.map((y) => y.slice(0, 24)).join('|'), x.eye.length]; };
      return [q('a', '2026-12-30', '2026-12-28', ''), q('a', '2026-12-28', '2026-12-28', ''), q('v', '2027-01-11', '2026-12-28', ''), q('v', '2027-01-10', '2026-12-28', ''), q('v', '2026-12-30', '2026-12-28', 'у зв’язку з переїздом'), q('a', '2026-12-27', '2026-12-20', ''), q('a', '2026-12-29', '2026-12-30', ''), q('v', '2027-01-20', '', '')]; })(),
    vac: [PD.v('a', '2027-01-11', '2027-01-24', T0), PD.v('a', '2026-12-28', '2026-12-30', T0), PD.v('u', '2027-01-04', '2027-02-03', T0).length, PD.v('m', '2027-01-04', '2027-03-03', T0).length, PD.v('u', '2026-12-20', '2026-12-25', T0).length],
    wrote: ['звільнити мене з [?] за угодою сторін. 28.12.2026', 'звільнити мене 15.01.2027 за власним бажанням 28.12.26', 'звільнити мене 28.12.2026 за власним бажанням', 'звільнити з посади няні 30.12.2026 за угодою сторін 28.12.2026'].map((x) => { const d = PD.p('від Савка Марта Заява Прошу ' + x, EM, T0); return [d.from, d.wr]; }),
    sure: ['від Савка заява прошу звільнити', 'від Шевчук заява прошу звільнити', 'від Шевчинко Олени заява прошу звільнити', 'від Шевчинко Ганни заява прошу звільнити'].map((x) => !!PD.p(x, EM, T0).sure),
    miss: [PD.m('звільнити з посади помічник викладача', 'помічник'), PD.m('з посади помічника вихователя', 'помічник'), PD.m('з посади вихователя', 'вихователь'), PD.m('', 'вихователь 1\\2')]},
    {hand: [true, 'Гнатюк Ірина+Гнатюк Олег', 'a', '2026-12-28'], pdf: [true, 'Шевченко Олена', 'v', '2027-01-15'], first: [true, 'Гнатюк Олег', '', '2027-01-05'], other: [false, '', '', ''], far: [true, 'Савка Марта', '', ''], bad: '', iss: [[[], ['підпис працівника']], [['написано «за згодою сторін»'], ['підпис працівника', 'назва закладу', 'код', 'кому']], [['ПІБ не повністю, лише ініціали', 'у назві закладу зайве «садок»'], ['підпис працівника', 'немає коду ЄДРПОУ 12345678', 'кому', 'дата звільнення', 'підстава', 'дата написання заяви']], 2, 0], law: [['', 0], ['', 0], ['', 0], ['дата: за власним бажання', 0], ['', 1], ['дата звільнення вже мину', 0], ['дата написання ще не нас|дата написання 30.12.202', 0], ['', 0]],
      vac: [['Відпускні виплатити не пізніше 10.01.2027'], ['⚠️ дата: відпускні мають бути виплачені до початку відпустки (ст. 21 Закону «Про відпустки»)'], 1, 0, 1], wrote: [['', '2026-12-28'], ['2027-01-15', '2026-12-28'], ['2026-12-28', ''], ['2026-12-30', '2026-12-28']], day: ['2026-12-30', ['', false], ['дата звільнення в заяві 30.12.2026 → у заявці 29.12.2026', false], ['', true]], sure: [false, false, true, false], two: [[true, 'Савка', 'a', '', '2026-12-28,2026-12-24'], [true, 'Савка', 'a', '', '2027-01-15,2027-01-13'], [true, 'Савка', 'v', '2027-01-15', '2027-01-15'], [false, '', '', '', '']], miss: [true, false, false, true]});
}

// hrbot v1.8: заява на підпис
{
  const H = fnFrom(HSRC), B = varBlockFrom(HSRC), V = varLineFrom(HSRC), E = {};
  const api = new Function('E', [B('HR_KINDS'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('HR_ST'), V('HR_APP_BTN')].concat(['_hrSendApp', '_hrOnPrivateCb', '_hrTrashFiles', '_hrDraftUnlink'].map(H)).join('\n')
    + `\nfunction _hrDraft(){} function _hrDraftEnd(){} function _hrState(){ return E.st && JSON.parse(JSON.stringify(E.st)); } function _hrStateSet(t, s){ E.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrLogErr(){} function _hrIsoToDmy(x){ return x; } function _hrDays(){ return 5; }
    function _hrUserByTg(){ return {id:9, name:'Д', role:'director'}; } function _hrSend(c, t){ E.log.push('text ' + t.split('\\n')[0]); } function _hrDrive(m, u){ E.log.push('кошик ' + /files.([A-Z]+)/.exec(u)[1]); }
    function _hrDocBuild(o, app){ E.log.push('build ' + app + ' ' + o['Тип'] + ' ' + o['Днів']); if (E.gone) E.st = null; return E.err ? {error:E.err} : {url:'https://d/P', id:'DOC', pdf:'PDF', name:'n'}; } function _hrSendPdf(c, f){ E.log.push('pdf ' + f); return !E.noTg; }
    return function(){ return _hrOnPrivateCb({}, 'c', 't', ['h'].concat([].slice.call(arguments))); };`)(E);
  const run = (st, x, twice) => { Object.assign(E, {log: [], err: '', gone: false, noTg: false}, x); E.st = Object.assign({tg: 't', emp: 'Тест', loc: 'Пуща', legal: 'ЮО', from: 'A'}, st); api('ap', ''); if (twice) api('ap', ''); return E.log.slice(); };
  const vac = {kind: 'vac', step: 'confirm', vtype: 'u', to: 'B'}, fire = {kind: 'fire', step: 'fdoc', ftype: 'v'};
  const out = {vac: run(vac, {}, true), fire: run(fire, {}), err: run(vac, {err: 'посада'}), noTg: run(vac, {noTg: true}), wrong: run({kind: 'vac', step: 'to', vtype: 'u'}, {}).length};
  run(vac, {gone: true}); out.gone = E.st; run(fire, {}); E.log = []; api('x', ''); out.cancel = [E.log.join(), E.st];
  check('кадри hrbot v1.8: заява на підпис', 'формує раз і вдруге шле той самий файл; помилка — причина й порада від руки; без Telegram — посилання; надіслану чи скасовану чернетку не відновлює; «Скасувати» прибирає заяву', out,
    {vac: ['build true Відпустка · без збереження ЗП 5', 'pdf PDF', 'pdf PDF'], fire: ['build true Звільнення · за власним бажанням ', 'pdf PDF'], err: ['build true Відпустка · без збереження ЗП 5', 'text 🙏 Не вдалося підготувати заяву: посада.'],
     noTg: ['build true Відпустка · без збереження ЗП 5', 'pdf PDF', 'text 📝 Заява · Тест'], wrong: 1, gone: null, cancel: ['кошик PDF,кошик DOC,text 👌 Добре, скасував. Нічого не подано.', null]});
}

// hrbot v1.9: бланки особової справи
{
  const H = fnFrom(HSRC), B = varBlockFrom(HSRC), V = varLineFrom(HSRC), E = {};
  const api = new Function('E', [B('HR_KINDS'), V('HR_VAC_TYPES'), V('HR_FIRE_TYPES'), V('HR_ST'), V('HR_FORMS'), V('HR_FORM_SET'), V('HR_FORM_BTN')].concat(['_hrGrid', '_hrReviewerRole', '_hrSubmitRole', '_hrKindOf', '_hrReqObj', '_hrAfterEmp', '_hrAskForms', '_hrSendForms', '_hrFormsByReq', '_hrOnPrivateCb'].map(H)).join('\n')
    + `\nvar CacheService = {getScriptCache:function(){ return {get:function(k){ return E.c[k]; }, put:function(k){ E.c[k] = 1; }, remove:function(k){ delete E.c[k]; }}; }};
    function _hrDraft(){} function _hrDraftEnd(){} function _hrState(){ return E.st && JSON.parse(JSON.stringify(E.st)); } function _hrStateSet(t, s){ E.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrLogErr(){} function _hrIsoToDmy(x){ return x; } function _hrToday(){ return 'D'; }
    function _hrUserByTg(){ return {id:9, name:'Д', role:E.role || 'director'}; } function _hrSend(c, t){ E.log.push('T ' + t.split('\\n')[0].slice(0, 40)); } function _hrAsk(c, t){ E.log.push('A ' + t.split('\\n')[0].slice(0, 40)); } function _hrTrashFiles(){ E.log.push('кошик'); }
    function _hrFullName(){ return E.full; } function _hrFullNameSave(l, e){ E.full = e; return true; } function _hrLegalsForLoc(){ return ['ЮО-1', 'ФОП Х']; }
    function _hrReqGet(id){ return id === 'K-1' || id === 'K-2' || id === 'K-3' ? {H:['Тип','DirTgId','Статус','Юрособа','Посада','Локація','Працівник'], raw:[id === 'K-2' ? 'Лікарняний' : 'Прийом', 't', id === 'K-3' ? 'відхилено' : 'нова', 'ЮО-1', 'няня', 'Пуща', 'Нова Особа Іванівна'], row:2} : null; }
    function _hrDocBuild(o, k){ E.log.push('build ' + k + ' ' + o['Юрособа']); if (E.gone) E.st = null; return E.bad === k ? {error:'причина'} : {url:'u', id:'D' + k, pdf:'P' + k, name:'n'}; } function _hrSendPdf(c, f){ E.log.push('pdf ' + f); return true; }
    return function(tg, a){ return _hrOnPrivateCb({}, 'c', tg, ['h'].concat(a)); };`)(E);
  const go = (st, x, acts, tg) => { Object.assign(E, {log: [], c: {}, bad: '', gone: false, role: '', full: 'Тест Особа Іванівна'}, x); E.st = st && Object.assign({tg: 't', kind: 'docs', emp: 'Тест Особа', loc: 'Пуща', legal: 'не внесено', step: 'dpick'}, st); acts.forEach((a) => api(tg || 't', a)); return E.log.slice(); };
  const out = {};
  go({}, {full: ''}, [['dp', '']]); out.patr = E.st.step; api('t', ['np', '']); out.legal = E.st.step; api('t', ['fj', '7']); out.badLegal = E.st.step; api('t', ['fj', '0']); out.form = [E.st.step, E.st.legal, E.st.legalHr];
  out.all = go({legal: 'ЮО-1', step: 'form'}, {bad: 'pk_dog'}, [['df', 'all']]).filter((x) => /^build|🙏/.test(x));
  out.twice = go({legal: 'ЮО-1', step: 'form'}, {}, [['df', 'pk_p2'], ['df', 'pk_p2'], ['df', 'pk_psp']]).filter((x) => /^build|^pdf/.test(x));
  out.busy = go({legal: 'ЮО-1', step: 'form'}, {c: {hrform_t: 1}}, [['df', 'all']]).filter((x) => /^build/.test(x)).length;
  go({legal: 'ЮО-1', step: 'form'}, {gone: true}, [['df', 'pk_p2']]); out.gone = E.st;
  go(null, {}, [['hf', 'K-1']]); out.req = [E.st.step, E.st.legal, E.st.pos, E.st.kind];
  out.deny = [['K-1', 'x'], ['K-2', 't'], ['K-3', 't'], ['K-9', 't']].map(([id, tg]) => { go(null, {}, [['hf', id]], tg); return E.st; }); go(null, {role: 'teacher'}, [['hf', 'K-1']]); out.deny.push(E.st);
  check('кадри hrbot v1.9: бланки', 'по батькові й юрособа — якщо бракує; «усі» = п’ять, помилка одного решти не спиняє; повторно — той самий файл; одночасно не формує; закриту сесію не відновлює; за заявкою — лише прийом, свій, не відхилений', out,
    {patr: 'patr', legal: 'flegal', badLegal: 'flegal', form: ['form', 'ЮО-1', 'ЮО-1'], all: ['build pk_opys ЮО-1', 'build pk_dog ЮО-1', 'build pk_list ЮО-1', 'build pk_p2 ЮО-1', 'build pk_zgoda ЮО-1', 'T 🙏 Ці бланки не вдалося підготувати:'], twice: ['build pk_p2 ЮО-1', 'pdf Ppk_p2', 'pdf Ppk_p2'], busy: 0, gone: null,
     req: ['form', 'ЮО-1', 'няня', 'docs'], deny: [null, null, null, null, null]});

  const a4 = new Function(H('_hrA4') + '\nreturn _hrA4;')(), sec = (h, w, l) => `<w:sectPr><w:pgSz w:h="${h}" w:w="${w}" w:orient="portrait"/><w:pgMar w:bottom="1440" w:top="1440" w:left="${l}" w:right="1440" w:header="720" w:footer="720"/></w:sectPr>`;
  const df = new Function([V('HR_TPL_FIELDS'), H('_hrDocxFill'), 'return _hrDocxFill;'].join('\n'))();
  check('кадри hrbot v1.9: нова сторінка', 'позначка зникає, абзац отримує розрив; інші абзаци не змінені', [df('<w:p><w:pPr><w:pageBreakBefore w:val="0"/><w:jc/></w:pPr><w:r><w:t>[[нова сторінка]]13. {{PIB}}</w:t></w:r></w:p><w:p><w:r><w:t>а</w:t></w:r></w:p>', {PIB: 'Тест'}), df('<w:p><w:r><w:t>[[нова сторінка]]а</w:t></w:r></w:p>', {})],
    ['<w:p><w:pPr><w:pageBreakBefore w:val="1"/><w:jc/></w:pPr><w:r><w:t xml:space="preserve">13. Тест</w:t></w:r></w:p><w:p><w:r><w:t>а</w:t></w:r></w:p>', '<w:p><w:pPr><w:pageBreakBefore w:val="1"/></w:pPr><w:r><w:t>а</w:t></w:r></w:p>']);
  const need = new Function([B('HR_HIRE_DOCS'), H('_hrDocSkip'), 'return function(pos){ return HR_HIRE_DOCS.filter(function(d){ return !_hrDocSkip(d, {pos:pos}); }).map(function(d){ return d.k; }).join(" "); };'].join('\n'))();
  check('кадри hrbot v1.15: документи при прийомі', 'довідка з поліції — всі, крім охоронця; ВПО та інвалідність — лише за наявності', [need('вихователь'), need('Охоронець'), need('')], ['pass ipn app pol crim psy med card', 'pass ipn app crim psy med card', 'pass ipn app pol crim psy med card']);
  const pick = new Function([V('HR_TPL_NAMES'), H('_hrTplNorm'), H('_hrTplPick'), 'return _hrTplPick;'].join('\n'))(), F = [{id: 'c', name: 'Бланк — Трудовий договір'}], F2 = F.concat([{id: 'f', name: 'Бланк — Трудовий договір — ФОП Х'}]);
  check('кадри hrbot v1.9: A4 і договір ФОП', 'Letter стає A4, інший розмір не чіпає; для ФОП договору компаній не дає, лише власний', {a: a4(sec(15840, 12240, 1440)), same: a4(sec(16838, 11906, 1440)) === sec(16838, 11906, 1440), co: pick(F, 'pk_dog', 'ТОВ').id, fop: !!pick(F, 'pk_dog', 'ФОП Х').error, fopT: pick(F.concat([{id: 'g', name: 'Бланк — Трудовий договір (ФОП)'}]), 'pk_dog', 'ФОП Х').id, own: pick(F2, 'pk_dog', 'ФОП Х').id},
    {a: '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:bottom="1000" w:top="1000" w:left="1300" w:right="1000" w:header="720" w:footer="720"/></w:sectPr>', same: true, co: 'c', fop: true, fopT: 'g', own: 'f'});
}

// hrbot v1.7: заміна ключа
{
  const H = fnFrom(HSRC), set = [], f = new Function('PropertiesService', 'var _HR_PROPS = {};\n' + H('hrRotateKey') + '\nreturn hrRotateKey;')({getScriptProperties: () => ({setProperty: (k, v) => set.push(k + v.length)})});
  const k = 'hra_' + 'a1'.repeat(20), good = f({key: 'old', newKey: k});
  check('кадри hrbot v1.7: заміна ключа', 'лише правильний формат і не той самий; значення не повертається; виклик — після перевірки старого ключа',
    {good, bad: [f({key: 'old', newKey: 'x'}).ok, f({key: k, newKey: k}).ok, f({key: 'old'}).ok], set, order: HSRC.indexOf("'PERM_DENIED'") < HSRC.indexOf("b.action === 'hrRotateKey'")},
    {good: {ok: true}, bad: [false, false, false], set: ['HR_ADMIN_KEY44'], order: true});
}

// hrbot v1.5: документи працівника, який уже працює
{
  const H = fnFrom(HSRC), B = varBlockFrom(HSRC), V = varLineFrom(HSRC);
  const E = {st: null, rows: [], sent: [], trash: 0, saveErr: '', sheetErr: false, role: 'director'};
  const api = new Function('E', [B('HR_KINDS'), B('HR_HIRE_DOCS'), V('HR_EMP_DOCS'), V('HR_VAC_TYPES'), V('HR_ST'), V('HR_FORM_BTN'), V('HR_DOCS_KB'), V('_APOSTROPHES')].concat(['_nameFold', '_nameFoldTight', '_hrPickEmp', '_hrEmpName', '_hrGrid', '_hrReviewerRole', '_hrSubmitRole', '_hrSameEmp', '_hrDocsHave', '_hrAskEmpDoc', '_hrNoSave', '_hrOnEmpDocFile', '_hrOnPrivateFile', '_hrOnPrivateCb'].map(H)).join('\n')
    + `\nvar HR_DOCS_SHEET = 'D', HR_DOCS_HEADER = ['Коли','Локація','Юрособа','Працівник','Документ','Файл','Хто додав','ID файлу'], SpreadsheetApp = {flush:function(){}}, LockService = {getScriptLock:function(){ return {waitLock:function(){}, releaseLock:function(){}}; }};
    function _hrDraft(){} function _hrDraftEnd(){} function _hrState(){ return E.st && JSON.parse(JSON.stringify(E.st)); } function _hrStateSet(t, s){ E.st = s ? JSON.parse(JSON.stringify(s)) : null; } function _hrE(x){ return x; } function _hrNow(){ return '28.12.2026 12:00'; } function _hrLogErr(){} function _hrMenuKb(){ return {menu:1}; }
    function _hrSend(c, t, x){ E.sent.push(t); E.kb = x && x.reply_markup; } function _hrUserByTg(){ return {id:9, name:'Директор', role:E.role}; } function _hrEmpFolder(l, p){ E.folder = p; return 'F'; } function _hrTrashFiles(s){ E.trash += ((s && s.docs) || []).length; }
    function _hrEmployees(){ return [{rowNum:5, last:'Тест', first:'Особа', loc:'Пуща', legal:'', pos:''}, {rowNum:6, last:'Чужа', first:'Особа', loc:'Оранж', legal:'', pos:''}]; }
    function _hrSaveTgFile(f, e, d, l, p){ return E.saveErr ? {error:E.saveErr} : {id:'f' + E.rows.length, url:'https://d/' + d}; }
    function _hrSheet(){ return {getDataRange:function(){ return {getValues:function(){ return [HR_DOCS_HEADER].concat(E.rows); }}; }, getLastRow:function(){ return E.rows.length + 1; }, getRange:function(){ return {setNumberFormat:function(){ return this; }, setValues:function(v){ if (E.sheetErr) throw new Error('x'); E.rows.push(v[0]); }}; }}; }
    return {cb:function(){ return _hrOnPrivateCb({}, 'c', 't', ['h'].concat([].slice.call(arguments))); }, file:function(){ return _hrOnPrivateFile({photo:[{file_id:'x'}]}, 'c', 't'); }};`)(E);
  const start = () => { E.st = {tg: 't', kind: 'docs', loc: 'Пуща', step: 'emp'}; };
  const out = {};
  start(); api.cb('e', '6'); out.foreign = [E.st.step, E.st.emp || ''];
  start(); api.cb('e', '5'); out.pick = E.st.step; api.cb('dt', '0'); out.file = [E.st.step, E.st.dn, E.folder];
  api.file(); api.file(); out.rows = E.rows.map((r) => [r[1], r[3], r[4], r[6]].join('/')); out.still = E.st.step;
  api.cb('dl', ''); out.tick = E.kb.inline_keyboard[1].map((b) => b.text);
  api.cb('dt', '1'); E.saveErr = 'Диск'; api.file(); E.saveErr = ''; E.sheetErr = true; api.file(); E.sheetErr = false; out.failed = [E.rows.length, E.trash];
  E.role = 'teacher'; api.file(); out.noRole = [E.rows.length, E.st]; E.role = 'director';
  start(); api.cb('e', '5'); api.cb('dt', '1'); api.file(); api.cb('x', ''); out.cancelKeeps = [E.rows.length, E.trash, E.st];
  check('кадри hrbot v1.5: документи працівника', 'лише працівник обраної локації; кілька фото; галочка, коли документ є; збій Диска чи аркуша → не записано, файл прибрано; без ролі — ні; «Скасувати» збереженого не видаляє', out,
    {foreign: ['emp', ''], pick: 'dpick', file: ['dfile', 'Паспорт/ID', 'Тест Особа'], rows: ['Пуща/Тест Особа/Паспорт/ID/Директор', 'Пуща/Тест Особа/Паспорт/ID/Директор'], still: 'dfile', tick: ['✅ Паспорт/ID', '▫️ ІПН'],
     failed: [2, 1], noRole: [2, null], cancelKeeps: [3, 1, null]});
}

// v7.750: прибирання старих ключів бота «Кадри» в CRM
{
  const L = new Function(varLine('HR_LEGACY_KEYS') + '\n' + fn('_hrLegacyKey') + '\nreturn _hrLegacyKey;')();
  const keys = ['HR_BOT_TOKEN', 'HR_WEBHOOK_SECRET', 'HR_TOPIC_VAC', 'HRST_525469018', 'HRREJ_18', 'HRREJU_525469018', 'HRREJQ_K-1', 'HR_SHEET_X', 'INVOICE_BOT_TOKEN', 'BANK_LIVE_Оранж', 'HRSTAT'];
  check('кадри v7.750: старі ключі', 'лише ключі бота «Кадри» (точні імена + стани HRST_/HRREJ*); інших ботів і чужі HR* не чіпає; лише CFO; dryRun за замовч.; значення не повертає',
    {del: keys.filter(L), cfo: /'hrLegacyCleanup'\)\s+result = _bankCfo\(body\.actorId\)/.test(src), dry: /dry = !\(p && \(p\.dryRun === false/.test(fn('hrLegacyCleanup')), noVals: !/getProperty\(k\)|\[k\]/.test(fn('hrLegacyCleanup'))},
    {del: ['HR_BOT_TOKEN', 'HR_WEBHOOK_SECRET', 'HR_TOPIC_VAC', 'HRST_525469018', 'HRREJ_18', 'HRREJU_525469018', 'HRREJQ_K-1'], cfo: true, dry: true, noVals: true});
}

// v7.751: розбиття з референсом-ЄДРПОУ блокувало нові платежі того ж контрагента; запис перевіряється, невдалий — «не застосовано»
{
  const H = new Function(varLine('OPEX_LOG_NOT_APPLIED') + '\n' + ['_opexLogNotApplied', '_opexRefLegacy', '_opexWriteOk'].map(fn).join('\n') + '\nreturn {na:_opexLogNotApplied, leg:_opexRefLegacy, ok:_opexWriteOk, NA:OPEX_LOG_NOT_APPLIED};')();
  const add = fn('opexAddExpenses'), hist = fn('_opxHistBuild');
  const rc = fs.readFileSync(path.join(__dirname, '..', '..', 'reconcile.html'), 'utf8');
  const m = rc.match(/function _rcSplitBase\(g\)\{[^\n]*\}/);
  const base = m ? new Function(m[0] + '\nreturn _rcSplitBase;')() : () => '';
  check('звірка v7.751: референс розбиття', 'старі «ЄДРПОУ-split-N» не блокують; клітинка не змінилась → «не застосовано», повтор дозволений; нове розбиття — від референсу банку',
    {leg: ['43890867-split-0', '3484413826-salsplit-1', 'JBKLQCHOFF9DNO.1-split-0', '43890867', ''].map(H.leg), na: [H.NA, 'внесено', 'пропущено', ''].map(H.na),
     ok: [H.ok(10312.91, 10312.91), H.ok(10312.91, 7768.7), H.ok(229, null), H.ok(229, 229.004)],
     guard: /ref && !_opexRefLegacy\(ref\) && seenRef\[ref\]/.test(add) && /_opexLogNotApplied\(lst\)\) continue/.test(add) && /if \(lref && !_opexRefLegacy\(lref\)\) seenRef/.test(add),
     verify: /SpreadsheetApp\.flush\(\); got = _opexNum\(cell\.getValue\(\)\)/.test(add) && /logRow\[10\] = OPEX_LOG_NOT_APPLIED/.test(add) && add.indexOf('_opexWriteOk(after, got)') < add.indexOf('_noteEntryCell(cell, [_noteEntryLine(logRow)])'),
     hist: /if \(_opexLogNotApplied\(r\[10\]\)\) continue/.test(hist),
     ui: [base({pays: [{ref: 'JBKLQCHOFF9DNO.1', date: '17.12.2026'}], edrpou: '43890867', sum: 2928.21}), base({pays: [{ref: '', date: '17.12.2026'}], edrpou: '43890867', sum: 2928.21})],
     noEdrSplit: !/\(g\.edrpou\|\|g\.key\)\)?\+'-(?:sal)?split-'/.test(rc)},
    {leg: [true, true, false, false, false], na: [true, false, false, false], ok: [true, false, false, true], guard: true, verify: true, hist: true,
     ui: ['JBKLQCHOFF9DNO.1', '43890867|17.12.2026|2928.21'], noEdrSplit: true});
}

// v7.752: засновник — перегляд усього (залишки банку, стан автовнесень, прев'ю звірок); запис — ні
{
  const mk = (auth, actors) => new Function('_CURRENT_AUTH', '_getActor', '_roleKey', [varLine('FOUNDER_POST_READ'), varLine('FOUNDER_READONLY'),
    fn('_founderPostAllowed'), fn('_isFounderReq'), fn('_isCeoReq'), fn('_founderView'), fn('_bankCfo'), fn('_bankBalOk'), fn('_bankBalView'), fn('_rcAutoAdmin'),
    'return {post:_founderPostAllowed, view:_bankBalView, ok:_bankBalOk, auto:function(p){ return _rcAutoAdmin(p.actorId) || _founderView(p); }};'].join('\n'))(
    auth, (id) => { const a = actors[String(id)]; if (!a) throw new Error('no'); return Object.assign({}, a); }, (r) => String(r || '').toLowerCase());
  const A = {'1': {id: 1, role: 'cfo'}, '69': {id: 69, role: 'cfo', founder: true}, '7': {id: 7, role: 'director'}};
  const F = mk({id: 69, role: 'cfo', founder: true}, A), C = mk({id: 1, role: 'cfo'}, A), D = mk({id: 7, role: 'director'}, A), N = mk(null, A);
  const fd = fs.readFileSync(path.join(__dirname, '..', '..', 'fin_dash.js'), 'utf8'), rc = fs.readFileSync(path.join(__dirname, '..', '..', 'reconcile.html'), 'utf8');
  const pages = fs.readdirSync(path.join(__dirname, '..', '..')).filter((f) => /\.html$/.test(f)).map((f) => fs.readFileSync(path.join(__dirname, '..', '..', f), 'utf8')).filter((h) => /_roUser\(\) && \(\(init/.test(h));
  check('засновник v7.752: перегляд', 'залишки банку й стан автовнесень — CFO і засновник (директор — ні); запит до банку — лише CFO; прев\'ю звірок дозволені, запис — ні; у фронті кнопки сховані',
    {bal: [F.view({}), C.view({}), D.view({}), N.view({actorId: 69}), N.view({actorId: 7})], refresh: [F.ok({}), C.ok({})], auto: [F.auto({}), C.auto({actorId: 1}), D.auto({actorId: 7})],
     post: ['reconcilePreview', 'salaryReconcilePreview', 'getX', 'reconcileApply', 'salaryReconcileApply', 'bankBalancesRefresh', 'opexAutoSet'].map((a) => F.post({action: a})),
     gate: /function getBankBalances\(p\)\{\s*if \(_isCeoReq\(p\)\) return CEO_BAL_DENY;[^\n]*\n\s*if \(!_bankBalView\(p\)\)/.test(src) && /function bankBalancesRefresh\(body\)\{\s*if \(_isCeoReq\(body\)\) return CEO_BAL_DENY;[^\n]*\n\s*if \(!_bankBalOk\(body\)\)/.test(src) && /function getOpexAutoStatus\(p\)\{\s*if \(!_rcAutoAdmin\(\(p \|\| \{\}\)\.actorId\) && !_founderView\(p\)\)/.test(src) && /function opexAutoSet\(body\)\{\s*body = body \|\| \{\};\s*if \(!_rcAutoAdmin\(body\.actorId\)\)/.test(src),
     fd: /j\.who === 'cfo' \|\| j\.who === 'founder'/.test(fd) && /j\.who !== 'cfo' && j\.who !== 'founder'\)\{ \['reb', 'balRef'\]/.test(fd),   // v7.790: засновник = CFO, кнопки є
     rc: /\(RCS\.on == null \|\| !_rcAutoSwitchEdit\(\)/.test(rc) && /s\.on == null \|\| !_rcAutoSwitchEdit\(\)/.test(rc) && /function _rcAutoSwitchEdit\(\)\{[^\n]*\|\| !!\(S\.user && S\.user\.founder\)/.test(rc),
     pages: pages.length >= 21 && pages.every((h) => h.indexOf("(!_roLegal() && (_ra === 'reconcilePreview' || _ra === 'salaryReconcilePreview'))") >= 0)},
    {bal: [true, true, false, true, false], refresh: [false, true], auto: [true, true, false], post: [true, true, true, false, false, false, false], gate: true, fd: true, rc: true, pages: true});
}

// v7.790: засновник = CFO повністю; синхронізація не віддає «Користувачі» / «Лист1»
{
  const FA = new Function(fn('_founderAsCfo') + '\nreturn _founderAsCfo;')();
  const u = FA({id: 69, role: 'founder', name: 'Ф'}), c = FA({id: 1, role: 'cfo'});
  const DENY = new Function(varLine('SYNC_DENY_RE') + '\nreturn SYNC_DENY_RE;')();
  check('засновник v7.790: права CFO', 'роль cfo, без ознаки «лише перегляд», ознака owner для журналу; CFO без змін; експорт не віддає Користувачі/Лист1 у list, hashesAll і rows',
    {u: [u.role, u.founder, u.owner], c: [c.role, !!c.owner], deny: ['Користувачі', 'Лист1', ' Лист1 ', 'Клієнти', 'Лист2', 'Кадри_Налаштування', 'ГХЗД_Налаштування', 'Кадри_Заявки'].map((x) => DENY.test(x)),
     src: /getSheets\(\)\.filter\(function\(sh\)\{ return !SYNC_DENY_RE\.test/.test(src) && /SYNC_SKIP_RE\.test\(name\) \|\| SYNC_DENY_RE\.test\(name\)/.test(src) && /if \(SYNC_DENY_RE\.test\(String\(p\.sheet/.test(src),
     author: /u\.owner \? ' \(FOUNDER\)'/.test(src)},
    {u: ['cfo', false, true], c: ['cfo', false], deny: [true, true, true, false, false, true, false, false], src: true, author: true});
}

// v7.791: допи грудня після межі CFO 17.12
{
  const _fxParseArith = (f) => /[A-Za-z]/.test(String(f).slice(1)) ? 'ref' : [{}];
  const M = new Function('_fxParseArith', varLine('DOP_CFO_CUTOFF_MS') + '\n' + fn('_dopMarkedMs') + '\n' + fn('_dopAfterCutoffOk') + '\nreturn {ms:_dopMarkedMs, ok:_dopAfterCutoffOk, cut:DOP_CFO_CUTOFF_MS};')(_fxParseArith);
  check('допи v7.791: межа CFO 17.12', 'відмітка 17.12 23:59 — до межі, 18.12 00:00 — після; формула без посилань і ручна частина ≥0 — пишемо; IMPORTRANGE, від\'ємна частина, без нових відміток — ні',
    {t: ['17.12.2026 23:59:00', '18.12.2026 00:00:01', '08.12.2026 12:24:14', '20.12.2026 23:03:27'].map((x) => M.ms(x) > M.cut),
     ok: [M.ok(2310, 1560, '=1560+750', true), M.ok(0, 0, '=IMPORTRANGE("x";"B1")', true), M.ok(1000, 1560, '', true), M.ok(2310, 1560, '=1560+750', false), M.ok(1560, 1560, '', true), M.ok(7980, 1560, '=1560+750+5670', true, 5670), M.ok(6420, 5670, '=750+5670', true, 6060)],
     src: /\(m === 1 && srcYear === year - 1\) && _dopAfterCutoffOk/.test(src) && /_mY === year - 1 && _mM === 12\) _mM = 0/.test(src)},
    {t: [false, true, false, true], ok: [true, false, false, false, true, false, true], src: true});
}

// v7.792: примітки 2027 — журнал пояснює клітинку, примітки людини не чіпаємо
{
  const N = new Function([varLine('NOTE_TAG'), varLine('NOTE_USER_SEP'), varLine('NOTE_ENTRY_HDR'), fn('_noteRound'), fn('_noteMoney'), fn('_noteCompose'), fn('_noteParts'), fn('_noteBuild'), fn('_noteMerge'), fn('_noteWriteColumn')].join('\n') + '\nreturn {c:_noteCompose, w:_noteWriteColumn};')();
  const cells = [['Моя примітка CFO'], [''], ['ⓘ стара системна']]; let set = null;
  const sh = {getRange: () => ({getNotes: () => cells, setNotes: (v) => { set = v; }})};
  const w = N.w(sh, 6, {1: 'ⓘ A', 2: 'ⓘ B', 3: 'ⓘ C'}, false, true);
  check('примітки v7.792', 'розірвання в журналі — без «− вручну»; без журналу «вручну» лишається; примітку CFO не змінено; порожню — додано; системну — оновлено',
    {j: N.c('Х, бюджет навчання, січень', [{text: 'договір: 25 500', amount: 25500}, {text: '• розірвання', tail: true, noSum: true, explains: true}], 0).indexOf('вручну') < 0,
     m: N.c('Х, бюджет навчання, січень', [{text: 'договір: 25 500', amount: 25500}], 0).indexOf('− вручну 25 500') > 0,
     w: [w.added, w.keptUser, w.changed], set: set && set.map((x) => x[0])},
    {j: true, m: true, w: [1, 1, 2], set: ['Моя примітка CFO', 'ⓘ B', 'ⓘ C']});
}

// v7.793: примітки харчування 2027+
{
  const np = fn('_notesPayment'), em = fn('exportMealToPayments');
  check('примітки харчування v7.793', 'лише файли 2027+ і 7 колонок; грудень попереднього року → січень; без формул у харчуванні; експорт харчування 2027 ставить примітки в чергу',
    {on: /_harch = Number\(year\) > PAY_BASE_YEAR && cpm === 7 && LO\.budHarch != null/.test(np), dec: /my === year - 1 && mmo === 12\) mmo = 0/.test(np),
     nofx: !/fx\.budHarch/.test(np), dirty: /year > PAY_BASE_YEAR\)\{ try \{ _notesMarkDirty/.test(em)},
    {on: true, dec: true, nofx: true, dirty: true});
}

// v7.795: місяць коментаря банку
{
  const B = new Function('Utilities', fn('_bankCmtYm') + '\nreturn _bankCmtYm;')({formatDate: (d) => d.toISOString().slice(0, 7)});
  check('коментарі банку v7.795', 'місяць — текст або дата', [B('2026-12'), B(new Date('2026-12-01T10:00:00Z')), B(''), B('2026-1')], ['2026-12', '2026-12', '', '2026-01']);
}

// v7.795: відкликання токенів і props
{
  const R = new Function([varLine('SYNC_PROPS_RE'), fn('_tokRevokedBy')].join('\n') + '\nreturn {re:SYNC_PROPS_RE, by:_tokRevokedBy};')();
  check('токени v7.795', 'відкликано за хешем або тестовий до межі; props — лише борг/вступний',
    {w1:R.by({list:[], minIat:0, ids:{'69':[0, 8e8]}}, '', {id:69, exp:6e8 + 7 * 24 * 3600 * 1000}), w2:R.by({list:[], minIat:0, ids:{'69':[0, 8e8]}}, '', {id:69, t:1, iat:9e8, exp:6e8 + 7 * 24 * 3600 * 1000}), w3:R.by({list:[], minIat:0, ids:{'69':[0, 8e8]}}, '', {id:1, exp:6e8 + 7 * 24 * 3600 * 1000}),
     a:R.by({list:['h1'], minIat:0}, 'h1', {}), b:R.by({list:['h1'], minIat:0}, 'h2', {}), c:R.by({list:[], minIat:100}, '', {t:1, iat:50}), d:R.by({list:[], minIat:100}, '', {iat:50}), e:R.by({list:[], minIat:100}, '', {t:1, iat:150}),
     p:[R.re.test('BANK_DEBT_HOLD_Позняки'), R.re.test('BANK_ENTRY_ADJ_Кар\'єрна'), R.re.test('AUTH_TOKEN_SECRET'), R.re.test('PB_TOKENS'), R.re.test('HR_BOT_TOKEN'), R.re.test('RC_AUTO_STATE'), R.re.test('FIN_SNAP_FILE')]},
    {w1:true, w2:false, w3:false, a:true, b:false, c:true, d:false, e:false, p:[true, true, false, false, false, true, true]});
}

// v7.813: ghzdNotify — нагадування ГХЗД з нової системи
{
  const mk = (o) => { o = o || {}; const st = {}, out = []; let ans = o.ans || (() => ({ok: true})), auth = 'auth' in o ? o.auth : {id: 1, t: 1};
    const F = new Function('_CURRENT_AUTH', '_bankCfo', 'LockService', 'PropertiesService', '_invProp', '_ghzdSettings', '_promoJSON', '_guardHash', '_htmlEsc', '_invSend',
      ['GHZD_NTF_KEY'].map(varLine).join('\n') + '\n' + ['_ghzdNtfTrim', '_ghzdTgRoute', 'ghzdNotify'].map(fn).join('\n') + '\nreturn ghzdNotify;')(
      auth, (id) => Number(id) === 1, {getScriptLock: () => ({waitLock: () => { if (o.busy) throw new Error('x'); }, releaseLock: () => {}})}, {getScriptProperties: () => ({getProperty: (k) => st[k] || null, setProperty: (k, v) => { st[k] = v; }})},
      () => ('cfo' in o ? o.cfo : '777'), () => ({'Загальні': {TG_TEST_CHAT: 'test' in o ? o.test : 'CFO'}}), (x, d) => { try { return x ? JSON.parse(x) : d; } catch (e) { return d; } }, (t) => { let h = 7; for (const c of t) h = (h * 31 + c.charCodeAt(0)) >>> 0; return ('0000000' + h.toString(16)).slice(-8); }, (x) => x,
      (to, t) => { out.push([to, t]); return ans(out.length); });
    return {go: (items, dry) => F({items, dryRun: dry}), out, st, set: (f) => { ans = f; }}; };
  const I = (id, chat, text) => ({id, who: 'юрист', chat, text: text || 'т'}), S = (r) => r.results ? r.results.map((x) => x.status + (x.to ? ':' + x.to : '')) : r.code || 'err';
  const a = mk(), dry = S(a.go([I(1, '-100555'), I(2, 'CFO')], true)), d0 = [a.out.length, Object.keys(a.st).length], s1 = S(a.go([I(1, '-100555'), I(2, 'CFO'), I(1, '-100555')])), s2 = S(a.go([I(1, '-100555'), I(1, 'CFO', 'інший')]));
  const live = mk({test: ''}); live.go([I(1, '-100555'), I(2, 'CFO')]);
  const f = mk({ans: () => ({ok: false, error_code: 429})}), f1 = S(f.go([I(1, 'CFO')])); f.set(() => ({ok: true})); const f2 = S(f.go([I(1, 'CFO')]));
  const g = mk({ans: () => ({ok: false, description: 'timeout'})}), g1 = S(g.go([I(1, 'CFO')])), g2 = S(g.go([I(1, 'CFO')])), h = mk({ans: () => ({ok: false, error_code: 403})});
  const T = new Function(varLine('GHZD_NTF_KEY') + '\n' + fn('_ghzdNtfTrim') + '\nreturn _ghzdNtfTrim;')();
  check('ghzdNotify v7.813', 'тестовий режим — усе лише CFO; пробний нічого не надсилає і не запам’ятовує; повтор не дублює; 429 — повторити, без відповіді — ні',
    {dry, d0, s1, s2, to: a.out.map((x) => x[0]), mark: a.out.every((x) => x[1].indexOf('🧪') === 0), live: live.out, f: [f1, f2], g: [g1, g2, g.out.length], h: S(h.go([I(1, 'CFO')])), noCfo: S(mk({cfo: ''}).go([I(1, '-100555')])),
     trim: Object.keys(T({a: 1000, b: 1000 - 4 * 86400}, 1000 * 1000))},
    {dry: ['dry:CFO', 'dry:CFO'], d0: [0, 0], s1: ['sent:CFO', 'sent:CFO', 'dup:CFO'], s2: ['dup:CFO', 'sent:CFO'], to: ['777', '777', '777'], mark: true, live: [['-100555', 'т'], ['777', 'т']], f: [['retry:CFO'], ['sent:CFO']], g: [['failed:CFO'], ['dup:CFO'], 1], h: ['failed:CFO'], noCfo: ['failed'], trim: ['a']});
  const deny = [null, {id: 10}].map((x) => mk({auth: x})), m = mk();
  check('ghzdNotify v7.813: доступ і межі', 'без токена або не CFO — відмова; порожньо, понад 20, зайнято — нічого не надіслано',
    {d: deny.map((x) => [S(x.go([I(1, 'CFO')])), x.out.length]), e: [S(m.go([])), S(m.go(Array.from({length: 21}, (_, i) => I(i, 'CFO')))), S(mk({busy: true}).go([I(1, 'CFO')]))], bad: S(m.go([{id: '', text: 'x'}, I(3, 'абв'), I(4, 'CFO', 'x'.repeat(4097))])), n: m.out.length},
    {d: [['PERM_DENIED', 0], ['PERM_DENIED', 0]], e: ['err', 'err', 'TRY_AGAIN'], bad: ['failed', 'sent:CFO', 'failed'], n: 1});
}

// v7.811: квота — гарантії, боржники; перехід — журнал вибуття, кнопка «Захист CFO»
{
  const G = new Function(['var GUARD_SIG_MAX_AGE_MS = 7 * 86400000;', varLine('GUARD_SOFT_AGE_MS'), fn('_guardCanSkip'), fn('_guardClean'), fn('_guardSoft'), fn('_guardMonthDue'), fn('_guardOrder'),
    'return {skip:_guardCanSkip, soft:_guardSoft, due:_guardMonthDue, ord:_guardOrder};'].join('\n'))();
  const H = 3600000, now = 100 * 86400000, sf = (h) => G.skip({sig: 'a', clean: false, soft: true, at: now - h * H}, 'a', now, false);
  const wk = (loc, mm) => [0, 1, 2, 3, 4, 5, 6].filter((k) => G.due(mm, loc, 2026, 12, 15, 700 + k)).length;
  check('квота v7.811: гарантії', 'поточний місяць щоночі, сусідній — рівно раз на 7 днів на локацію, на межі місяців — щоночі; без рядка в Payment — раз на 3 ночі; незакінчене — першим',
    {cur: wk('Пуща', {y: 2026, m: 12}), next: ['Пуща', 'Бігова', 'Кругла'].map((l) => wk(l, {y: 2027, m: 1})), edge: [1, 5, 6, 27, 28, 31].map((d) => [0, 1, 2, 3, 4, 5, 6].filter((k) => G.due({y: 2027, m: 1}, 'Пуща', 2026, 12, d, 700 + k)).length),
     soft: [sf(24), sf(48), sf(72), G.skip({sig: 'b', soft: true, at: now}, 'a', now, false)], s: [{ok: true, notFound: ['x']}, {ok: true, cellsWritten: 2, notFound: ['x']}, {ok: false, notFound: ['x']}, null].map(G.soft),
     ord: [G.ord(['А', 'Б', 'В'], JSON.stringify({locs: ['А', 'Б', 'В'], pos: 2})), G.ord(['А', 'Б'], JSON.stringify({locs: ['А', 'Б'], pos: 2})), G.ord(['А', 'Б'], null), G.ord(['А'], '{')]},
    {cur: 7, next: [1, 1, 1], edge: [7, 7, 1, 1, 7, 7], soft: [true, true, false, false], s: [true, false, false, false], ord: [['В', 'А', 'Б'], ['А', 'Б'], ['А', 'Б'], ['А']]});

  const B = (st, hm, o) => { o = o || {}; const sent = [], calc = [], bs = {}, cache = {}; let ver = 1, t = 0;
    const F = new Function('PropertiesService', 'Utilities', 'LockService', 'CacheService', '_rcAutoOn', '_rcAutoLoad', '_invBankDayKyiv', '_rcAutoCanStart', '_bankGroups', '_bankLive', '_bankState', '_bankStateSave', '_bankDaily__impl', '_bankSend', '_cacheVer', '_guardHash',
      'var _EXEC_T0 = 0, _XM = null, BANK_DEBT_TICK_MS = 170000;\n' + varLine('BANK_DEBT_HOUR') + '\n' + fn('_hourlyOk') + fn('_bankDebtDue') + '\n' + fn('_bankDebtKey') + '\n' + fn('_bankDebtPiggy') + '\nreturn _bankDebtPiggy;')(
      {getScriptProperties: () => ({getProperty: (k) => st[k] || null, setProperty: (k, v) => { st[k] = v; }})}, {formatDate: (d, z, f) => f === 'H' ? String(hm[0]) : f === 'm' ? String(hm[1]) : f === 'd' ? '24' : '2026-12-24'},
      {getUserLock: () => ({tryLock: () => true, releaseLock: () => {}})}, {getScriptCache: () => ({get: (k) => cache[k] || null, put: (k, v) => { cache[k] = v; }})}, () => false, () => null, () => o.workday !== false, () => true, () => { t++; return {А: 1, Б: 1}; }, () => true,
      (l) => bs[l] || {}, (l, x) => { bs[l] = x; }, (q) => { calc.push(q.loc); if (q.dryRun) return {locs: {[q.loc]: q.loc === o.calcFail ? {error: 'x'} : {texts: {debt: ['T']}, debtNames: ['д']}}}; sent.push(q.loc + hm.join(':')); if (q.loc !== o.calcFail) bs[q.loc] = {debtSent: '2026-12-24'}; return {}; },
      (l) => { sent.push(l + hm.join(':')); return {ok: l !== o.sendFail}; }, () => ver, (x) => x);
    return {at: (h, m) => { hm = [h, m]; F(); }, sent, calc, st, reads: () => t, bump: () => { ver++; }, later: () => { const y = JSON.parse(st.BANK_DEBT_TRY); Object.keys(y.at).forEach((k) => { y.at[k] -= 2 * H; }); st.BANK_DEBT_TRY = JSON.stringify(y); }}; };
  const a = B({}, [0, 0]); [[12, 35], [12, 40], [12, 45], [12, 59]].forEach((x) => a.at(...x)); const early = a.sent.length, c1 = a.calc.length; [[13, 0], [13, 5]].forEach((x) => a.at(...x)); const rd = a.reads(); a.at(13, 10); a.at(19, 0);
  const b = B({}, [0, 0], {sendFail: 'Б'}); b.at(12, 40); b.at(13, 0); b.at(13, 5); const n1 = b.sent.length; b.later(); b.at(14, 5);
  const c = B({}, [0, 0], {calcFail: 'Б'}); c.at(12, 40); c.at(12, 45); c.at(13, 0); const d = B({}, [0, 0]); d.at(12, 40); d.bump(); d.at(13, 0); const e = B({}, [0, 0]); e.at(13, 2); const w = B({}, [0, 0], {workday: false}); w.at(12, 45); w.at(13, 0);
  check('«Боржники» v7.812: рівно о 13:00', 'до 13:00 лише розрахунок, надсилання з кешу о 13:00 без перерахунку; збій — повтор за годину; нова оплата після розрахунку — перерахунок; вихідний — ні',
    {early, c1, sent: a.sent, calc: a.calc.length, idle: a.reads() - rd, done: a.st.BANK_DEBT_DONE, n1, retry: b.sent, cf: [c.calc, c.sent], fresh: [d.calc.length, d.sent], noPrep: e.sent, wk: w.sent.length + w.calc.length},
    {early: 0, c1: 2, sent: ['А13:0', 'Б13:0'], calc: 2, idle: 0, done: '2026-12-24', n1: 2, retry: ['А13:0', 'Б13:0', 'Б14:5'], cf: [['А', 'Б', 'Б'], ['А13:0', 'Б13:0']], fresh: [4, ['А13:0', 'Б13:0']], noPrep: ['А13:2', 'Б13:2'], wk: 0});

  const own = (f, args, v) => { let touched = 0; const T = () => { touched++; throw new Error('TOUCH'); };
    const X = new Function('_ownerNew', '_ownerOff', 'LockService', 'getCRMSpreadsheet', 'Logger', '_tgErr', fn('snapshotPaymentRosterAndLogDepartures') + '\n' + (/function _nightlyDepartureSnapshot__impl\(.*/.exec(src)[0]) + '\n' + fn('_xProtApply') + '\nreturn ' + f + ';')(
      (k) => v && k === 'EXPORT_OWNER', () => ({ok: false, code: 'OWNER_NEW'}), {getScriptLock: T}, T, {log: () => {}}, () => {});
    let r; try { r = X(...args); } catch (e) { r = {}; } return [r && r.code === 'OWNER_NEW', touched]; };
  check('перехід v7.811', 'EXPORT_OWNER=new: журнал вибуття і кнопка «Захист CFO» нічого не чіпають; =old — працюють; перегляд (dryRun) доступний',
    {n: [own('_nightlyDepartureSnapshot__impl', [], true), own('_xProtApply', ['x', ''], true)], o: [own('_nightlyDepartureSnapshot__impl', [], false)[1], own('_xProtApply', ['x', ''], false)[1]], dry: own('snapshotPaymentRosterAndLogDepartures', [{}], true)[1]},
    {n: [[true, 0], [true, 0]], o: [1, 1], dry: 1});
}

// v7.794: квота ≤50 хв
{
  const tz = (d, f) => { const k = new Date(d.getTime() + 2 * 3600000); return f === 'u' ? String(k.getUTCDay() || 7) : String(k.getUTCHours()); };
  const Q = new Function('Utilities', [varLine('DSNAP_SLOT_MS'), fn('_dsnapSlotOk'), fn('_hourlyOk'), fn('_auditNewBank'), varLine('GUARD_NIGHT_END_HOUR'), fn('_guardNight')].join('\n') + '\nreturn {ds:_dsnapSlotOk, h:_hourlyOk, nb:_auditNewBank, gn:_guardNight};')({formatDate: (d, z, f) => tz(d, f)});
  const at = (iso) => new Date(iso);
  check('квота v7.794', 'dashSnapshot — пн–пт 08–20 раз на 4 год; гарантії — лише 00–07; раз на годину; звірка — лише після нової виписки',
    {ds: [Q.ds(at('2026-12-23T08:00:00Z'), 0), Q.ds(at('2026-12-23T04:00:00Z'), 0), Q.ds(at('2026-12-26T08:00:00Z'), 0), Q.ds(at('2026-12-23T08:00:00Z'), at('2026-12-23T07:00:00Z').getTime())],
     h: [Q.h(0, 3600000), Q.h(1, 3600000)], nb: [Q.nb('', null), Q.nb('1000', {started: '1970-01-01T00:00:02Z'}), Q.nb('5000', {started: '1970-01-01T00:00:02Z'})],
     gn: [Q.gn(at('2026-12-23T01:00:00Z')), Q.gn(at('2026-12-23T06:00:00Z'))],
     q: /var QUOTA_WARN_MIN = 50/.test(src) && /function _guardFullDay\(d\)\{ return false; \}/.test(src)},
    {ds: [true, false, false, false], h: [true, false], nb: [false, false, true], gn: [true, false], q: true});
}

// v7.773: банк — усі токени паралельно, сторінки раундами, повтор разової помилки, частота → по черзі
{
  const mk = (code, body) => ({getResponseCode: () => code, getContentText: () => JSON.stringify(body)});
  let calls = [];
  const F = new Function('UrlFetchApp', 'Utilities', '_pbTransactions', 'var PB_BASE = "B/", _PB_LAST_CALL = 0;\n' + fn('_pbParse') + '\n' + fn('_pbDmy') + '\n' + fn('_pbTransactionsMulti') + '\nreturn _pbTransactionsMulti;');
  const plan = {a: [mk(200, {status:'SUCCESS', transactions:[{ID:1}], exist_next_page:true, next_page_id:'p2'}), mk(200, {status:'SUCCESS', transactions:[{ID:2}], exist_next_page:false})],
                b: [mk(500, {status:'ERROR'}), mk(200, {status:'SUCCESS', transactions:[{ID:3}]})],
                c: [mk(429, {status:'ERROR', message:'Too many requests'})], d: [mk(400, {status:'ERROR', message:'bad token'})]};
  const U = {fetchAll: (reqs) => { calls.push(reqs.length); return reqs.map((r) => plan[r.headers.token].shift()); }};
  const M = F(U, {sleep: () => {}}, () => ({ok:true, items:[{ID:9}], seq:true}));
  const o = M([{k:'a', token:'a'}, {k:'b', token:'b'}, {k:'c', token:'c'}, {k:'d', token:'d'}], '2026-12-01', '2026-12-02');
  check('банк v7.781: паралельне читання виписки', 'усі юрособи одним fetchAll на раунд; друга сторінка — наступний раунд; 5xx — повтор; 429 — по черзі; погана відповідь — помилка цього токена',
    {a: o.a.items.map((x) => x.ID), b: o.b.items.map((x) => x.ID), c: o.c.seq === true, d: o.d.ok, rounds: calls},
    {a: [1, 2], b: [3], c: true, d: false, rounds: [4, 2]});
}

// v7.777: кеш похідних журналу звірок — після JSON (кеш) і відновлення те саме, що прямий підрахунок
{
  const Ut = {formatDate: (d) => 'F' + d.getTime()};
  const Z = new Function('Utilities', 'trim', [varLine('RC_SPLIT_COL'), fn('_rcSplitBase'), fn('_rcLazyAt'), fn('_rcAppliedByRef'), fn('_rcLogBuild'), fn('_rcLogHydrate')].join('\n') + '\nreturn {ab:_rcAppliedByRef, build:_rcLogBuild, hyd:_rcLogHydrate};')(Ut, (x) => String(x == null ? '' : x).trim());
  const row = (at, ref, child, key, split) => { const r = [at, 'CFO', 'Бігова', 'UA 11', '22.12.2026', ref, 'П', child, 5, 12, 'BA', 100, 0, 100, key]; while (r.length < 40) r.push(''); if (split) r[Number((src.match(/RC_SPLIT_COL = (\d+)/) || [0, 17])[1]) - 1] = split; return r; };
  const lv = [['h'], row(new Date(1000), 'R1', 'Аня', 'REF|R1'), row('12.12.2026 10:00', 'R2', 'Боря', 'REF|R2', '1/2'), row(new Date(2000), 'R3', 'Віка', 'UNDO|R3')];
  const direct = JSON.stringify(Z.ab(lv)), cached = Z.hyd(JSON.parse(JSON.stringify(Z.build(lv))));
  check('прев\'ю звірки v7.781: кеш журналу = прямий підрахунок', 'референси, дні рахунку і «на кого внесено» (з датою) однакові після кешу; дата лінива',
    {by: JSON.stringify(cached.by) === direct, refs: Object.keys(cached.refs).sort(), proc: cached.proc['Бігова|UA11']},
    {by: true, refs: Object.keys(Z.build(lv).refs).sort(), proc: ['22.12.2026']});
}

// v7.781: серверне прев'ю рахунків локації у bankFetch — ті самі рядки, що й сторінка (без фонової черги)
{
  const rcH = fs.readFileSync(path.join(__dirname, '..', '..', 'reconcile.html'), 'utf8');
  const pg = (name) => { const i = rcH.indexOf('function ' + name + '('); let d = 0, j = rcH.indexOf('{', i); for (; j < rcH.length; j++){ if (rcH[j] === '{') d++; else if (rcH[j] === '}' && !--d) break; } return rcH.slice(i, j + 1); };
  const reLine = (rcH.match(/var _RC_INTERNAL_RE=[^\n]*/) || [''])[0];
  const P = new Function(reLine + '\n' + pg('_rcIsInternal') + '\n' + pg('_rcPvSig') + '\nreturn {isInt:_rcIsInternal, sig:_rcPvSig};')();
  const S2 = new Function((src.match(/var _RC_INTERNAL_RE_S = [^\n]*/) || [''])[0] + '\n' + fn('_rcPvPays') + '\n' + fn('_rcPvSig') + '\nreturn {pays:_rcPvPays, sig:_rcPvSig};')();
  const own = {UA1: 1, UA2: 1};
  const g = {payments: [{ref:'a', amount:100, date:'22.12.2026', time:'10:00', account:'UA9'}, {ref:'b', amount:5, date:'22.12.2026', account:'UA2'}, {ref:'c', amount:7, date:'22.12.2026', internal:true},
                        {ref:'d', amount:9, date:'22.12.2026', purpose:'Переказ власних коштів'}, {ref:'e', amount:1.5, date:'22.12.2026', purpose:'за навчання'}]};
  const pageKeep = g.payments.filter((x) => !P.isInt(x, own));
  check('виписка v7.781: прев\'ю сервер = сторінка', 'надходження без внутрішніх переказів і підпис рядків однакові; облік синхронно (без черги), прев\'ю з кешем запуску',
    {same: S2.sig(S2.pays(g, own)) === P.sig(pageKeep), keep: S2.pays(g, own).map((x) => x.ref), re: !!reLine,
     page: /&pv=1/.test(rcH) && /_rcPvSig\(pr\.payments\)/.test(rcH) && /j\.own/.test(rcH), xm: /_XM = \{\};[\s\S]*finally \{ _XM = null; \}/.test(fn('_bankLocPreviews')),
     sync: /_bankCoverWrite\(cover\)/.test(fn('_bankFetchCore')) && /_bankPurposeUpsert\(r\.groups\)/.test(fn('bankFetch'))},
    {same: true, keep: ['a', 'e'], re: true, page: true, xm: true, sync: true});
}

// v7.764 ГХЗД: розрахунок суми, пропис, чинний тристоронній договір, план синхронізації з таблицею УО, склад пакета
{
  const G = new Function('Utilities', [fn('trim'), varLine('_APOSTROPHES'), fn('_nameFold'), varLine('GHZD_UO_OK'), varLine('_GHZD_U'), varLine('_GHZD_UF'), varLine('_GHZD_T'), varLine('_GHZD_D'), varLine('_GHZD_H'),
    fn('_ghzdWorkDays'), fn('_ghzdCalc'), fn('_ghzdTri3'), fn('_ghzdForm'), fn('_ghzdWords'), fn('_ghzdMoney'), fn('_ghzdTriFor'), fn('_ghzdIsoOf'), fn('_ghzdDmy'),
    fn('_ghzdCertKey'), fn('_ghzdCertParse'), fn('_ghzdUoPlan'), fn('_ghzdCompDiff'), fn('_ghzdFlagsOf'), fn('_ghzdPurpose'), fn('_ghzdStartYm'), fn('_ghzdRateOwn'), fn('_ghzdRate'), fn('_ghzdRateNote'), fn('_ghzdRateErr'),
    'return {wd:_ghzdWorkDays, calc:_ghzdCalc, words:_ghzdWords, money:_ghzdMoney, tri:_ghzdTriFor, ck:_ghzdCertKey, cp:_ghzdCertParse, plan:_ghzdUoPlan, comp:_ghzdCompDiff, flags:_ghzdFlagsOf, purp:_ghzdPurpose, start:_ghzdStartYm, rate:_ghzdRate, rateNote:_ghzdRateNote, rateErr:_ghzdRateErr};'].join('\n'))({formatDate: () => ''});
  const wd = G.wd(2026, 10), c = (f, fee, ok) => G.calc(f, fee, 7852, wd, ok);
  // 12а (Осокорки, жовтень 2026): 34 повних + неповні 15/5/5/10/10 днів × 357 = 283 033
  const part = [15, 5, 5, 10, 10].map((d) => G.calc(12750, 25500, 7852, 22, true, d).sum);   // v7.765: дні — з табеля, не з частки оплати
  check('ГХЗД v7.765: сума', 'повний = норматив; неповний (Дарницький) = round(норматив / робочі дні) × дні відвідування з табеля; Тичини/Кар\'єрна — неповний не оплачується; пропис і тисячі',
    {wd, full: c(25500, 25500, true), over: c(26000, 25500, false).status, part, total: 34 * 7852 + part.reduce((a, b) => a + b, 0), no: c(12750, 25500, false).status, nopay: c(0, 25500, true).status,
     spec: [15, 10, 5].map((d) => G.calc(1, 2, 7852, 22, true, d).sum), noAtt: G.calc(1, 2, 7852, 22, true, null), cap: G.calc(1, 2, 7852, 22, true, 30).sum,
     w: [G.words(283033), G.words(7852), G.words(1), G.words(2021000), G.words(329784)], m: G.money(353340)},
    {wd: 22, full: {status: 'full', days: 22, sum: 7852}, over: 'full', part: [5355, 1785, 1785, 3570, 3570], total: 283033, no: 'partialNo', nopay: 'nopay', spec: [5355, 3570, 1785], noAtt: {status: 'partial', days: 0, sum: 0, noAtt: true}, cap: 7852,
     w: ['двісті вісімдесят три тисячі тридцять три', 'сім тисяч вісімсот п\'ятдесят дві', 'одна', 'два мільйони двадцять одна тисяча', 'триста двадцять дев\'ять тисяч сімсот вісімдесят чотири'], m: '353 340'});
  const H = [{no: 'ОП-1', date: '2026-09-01', from: '2026-09'}, {no: 'ОП-2', date: '2027-01-05', from: '2027-01'}];
  const uo = [['1', 'Іваненко Марія Петрівна', '01.02.2021', 'І-БК', '123456', '01.09.2026', 'видалена', 'Іваненко О.', '', '03.12.2026'],
              ['2', 'Петренко Іван', '05.05.2021', '1-БК', '654321', '', 'дитина оформлена ЗДО № 5 вибув', '', '', ''], ['', '', '', '', '', '', '', '', '', '']];
  const P = G.plan(uo, [{id: 'a', name: 'Іваненко Марія', dob: '2021-02-01', series: 'І-БК', no: '123456'}, {id: 'b', name: 'Петренко Іван', dob: '2021-05-06', series: 'I-БК', no: '654321'},
    {id: 'c', name: 'Новенький Олег', dob: '2022-03-03', series: 'І-БК', no: '777777', parent: 'Новенька Ольга'}, {id: 'd', name: 'Без Свідоцтва', series: '', no: ''}]);
  check('ГХЗД v7.764: договори й таблиця УО', 'чинний тристоронній — за місяцем; ключ свідоцтва стійкий до 1-/I-/І-; нові — у кінець з наступним №; наявні не перезаписуються, лише розбіжності',
    {t: [G.tri(H, '2026-08'), (G.tri(H, '2026-12') || {}).no, (G.tri(H, '2027-03') || {}).no], ck: [G.ck('1-БК', '№ 123456'), G.ck('I-БK', '123456'), G.ck('', '1')], cp: G.cp('1-БК № 757597'),
     add: P.add.map((a) => [a.values.join('|'), a.h]), diffs: P.diffs.map((d) => d.id + ':' + d.diffs.length), matched: P.matched.map((m) => m.row + ':' + m.status), noCert: P.noCert,
     comp: G.comp(['a', 'b', 'c'], ['b', 'c', 'd']), same: G.comp(['a'], ['a']).changed,
     purp: [G.purp('Оплата за 11.2026 акт №Ч/2-26/13-11 зг. дог. № Ч/2-26/13', '2026-12-05'), G.purp('ГХЗД акт № 11-12', '2027-01-10')]},
    {t: [null, 'ОП-1', 'ОП-2'], ck: ['І-БК|123456', 'І-БК|123456', ''], cp: {series: 'І-БК', no: '757597'},
     add: [['3|Новенький Олег|03.03.2022|І-БК|777777', 'Новенька Ольга']], diffs: ['b:1'], matched: ['4:видалена', '5:дитина оформлена ЗДО № 5 вибув'], noCert: ['d'],
     comp: {changed: true, added: ['d'], left: ['a']}, same: false, purp: [{ym: '2026-11', tri: 'Ч/2-26/13'}, {ym: '2026-12', tri: ''}]});
  check('ГХЗД v7.765: початок роботи', 'поле CFO у будь-якому вигляді → рррр-мм; порожнє — модуль не формує документів і позначок',
    ['2027-01', '01.2027', '1/2027', '01.01.2027', '', 'хз'].map((v) => G.start({'Загальні': {GHZD_START: v}})), ['2027-01', '2027-01', '2027-01', '2027-01', '', '']);
  const k = {calc: {status: 'full', sum: 7852}, tri: null, parentDate: '', gen: '', rep: {name: 'X'}, series: 'І-БК', certNo: '1', uo: {status: 'дитина оформлена ЗДО', diffs: []}, inPack: true, signed: false};
  check('ГХЗД v7.764: позначки', 'немає тристороннього / дати договору / родового; Тичини — потрібні паспорт, РНОКПП, адреса представника; статус УО; не підписано',
    {d: G.flags(k, 'Кар\'єрна', true), o: G.flags(k, 'Осокорки', true), t: G.flags(Object.assign({}, k, {uo: null, tri: {no: 'Ч'}, parentDate: '2026-09-01', gen: 'Г'}), 'Тичини', false)},
    {d: ['немає № тристороннього договору', 'немає дати договору з батьками', 'немає ПІБ у родовому відмінку', 'статус УО: дитина оформлена ЗДО', 'не підписано'], o: ['немає дати договору з батьками', 'статус УО: дитина оформлена ЗДО', 'не підписано'], t: ['немає даних представника']});
  const RS = {'Загальні': {RATE_2026: '7852', RATE_2027: ''}};
  check('ГХЗД v7.796: норматив лише з документів УО', 'немає на рік — за попереднім роком з позначкою; немає обох — помилка й пакет не формується; внесено — без позначки; суми 2027 у коді немає',
    {r26: G.rate(RS, 2026), e26: G.rateErr(RS, 2026), r27: G.rate(RS, 2027), e27: G.rateErr(RS, 2027), e28: G.rateErr(RS, 2028), n26: G.rateNote(RS, 2026), n27: G.rateNote(RS, 2027), set: [G.rate({'Загальні': {RATE_2026: '7852', RATE_2027: '9 100'}}, 2027), G.rateNote({'Загальні': {RATE_2026: '7852', RATE_2027: '9 100'}}, 2027)],
     pack: /errs\.push\(_ghzdRateErr\(b\.S, y\)\)/.test(src), save: /function ghzdSaveDoc[\s\S]{0,900}_ghzdRateErr\(/.test(src), blocked: /if \(r\.errors\.length\) return \{ok:false/.test(src),
     no9000: !/\['Загальні','RATE_2027','\d/.test(src), noOk: src.indexOf("'RATE_' + y + '_OK'") < 0},
    {r26: 7852, e26: '', r27: 7852, e27: '', e28: 'Немає нормативу УО на 2028 — заповніть у Налаштуваннях', n26: '', n27: 'норматив 2027 не підтверджено УО', set: [9100, ''], pack: true, save: true, blocked: true, no9000: true, noOk: true});
  const rt = src.indexOf("result = GHZD_POST[body.action](body)") > 0, gw = /function ghzdUoSync\(b\)\{[\s\S]*?var dry = b\.dryRun !== false/.test(src);
  const noPay = !/ghzd[\s\S]*?(_payWriteCell|setPaymentCell|_rcApply)\(/.test(src.slice(src.indexOf('// v7.764 ГХЗД — гарантована')));
  check('ГХЗД v7.764: межі', 'маршрути запису — лише через білий список; синхронізація з УО — dryRun за замовчуванням; модуль не пише в Payment', {rt, gw, noPay}, {rt: true, gw: true, noPay: true});
}

// v7.770 ГХЗД — місячний цикл: готовність локації, дати з налаштувань, світлофор, переходи, Telegram лише в тест-чат
{
  const G = new Function('Utilities', [fn('trim'), varLine('_APOSTROPHES'), fn('_nameFold'), varLine('GHZD_ST'), varLine('GHZD_REQ_LABEL'), varLine('GHZD_LOCS'), fn('_ghzdPrevYm'), fn('_ghzdNextYm'), fn('_ghzdReqList'), fn('_ghzdMissing'),
    fn('_ghzdPayReason'), fn('_ghzdUnitEval'), fn('_ghzdCycleDates'), fn('_ghzdCycleYmFor'), fn('_ghzdLight'), fn('_ghzdCanMove'), fn('_ghzdTgRoute'), fn('_ghzdPackFor'), fn('_ghzdNoSums'),
    'return {req:_ghzdReqList, miss:_ghzdMissing, pay:_ghzdPayReason, ev:_ghzdUnitEval, dates:_ghzdCycleDates, cym:_ghzdCycleYmFor, light:_ghzdLight, can:_ghzdCanMove, tg:_ghzdTgRoute, packFor:_ghzdPackFor, nosum:_ghzdNoSums};'].join('\n'))({formatDate: () => ''});
  const full = {id: 'a', name: 'А', inPack: true, calc: {status: 'full', sum: 7852}, series: 'І-БК', certNo: '1', gen: 'Г', rep: {name: 'Р', passport: 'П', rnokpp: '1', addr: 'А'}, parentDate: '2026-09-01', tri: {no: 'Ч/1'}};
  const noGen = Object.assign({}, full, {id: 'b', name: 'Б', gen: '', parentDate: ''});
  const nopay = Object.assign({}, full, {id: 'c', name: 'В', inPack: false, calc: {status: 'nopay', sum: 0}, series: ''});
  const noAtt = Object.assign({}, full, {id: 'd', name: 'Г', inPack: false, calc: {status: 'partial', sum: 0, noAtt: true}});
  const T = {reqFields: 'cert,gen,rep,repPassport,repRnokpp,repAddr,parentDate,tri', scanMode: 'kid'}, D = {reqFields: 'cert,rep,parentDate', scanMode: 'dodatok'};
  const eT = G.ev([full, noGen, nopay], T, {a: {scan: 'u'}, b: {scan: 'u'}}, 'Тичини', true), eT2 = G.ev([full], T, {}, 'Тичини', true);
  const eD = G.ev([full, nopay], D, {}, 'Осокорки', true), eD2 = G.ev([full, nopay], D, {'ДОДАТОК|Осокорки': {scan: 'x'}}, 'Осокорки', true), eA = G.ev([full, noAtt], D, {'ДОДАТОК|Осокорки': {scan: 'x'}}, 'Осокорки', false);
  check('ГХЗД v7.770: готовність локації', 'обов\'язкові дані — з налаштувань (reqFields); скан — по дитині або один Додаток; не оплатив — окремим списком, «Готово» не блокує; немає табеля або нормативу — блокує',
    {req: G.req({reqFields: 'cert, gen;xx'}), dflt: G.req({}), miss: G.miss(noGen, G.req(T)), t: [eT.canReady, eT.blockN, eT.kids.map((k) => k.block)], tWhy: eT.kids[1].why, cWhy: eT.kids[2].why,
     t2: [eT2.canReady, eT2.kids[0].why], d: [eD.canReady, eD.needDod, eD.reasons], d2: eD2.canReady, att: [eA.canReady, eA.blockN, eA.reasons]},
    {req: ['cert', 'gen'], dflt: ['cert', 'rep', 'parentDate'], miss: ['ПІБ дитини в родовому відмінку', 'дата договору з батьками'],
     t: [false, 1, [false, true, false]], tWhy: ['немає: ПІБ дитини в родовому відмінку', 'немає: дата договору з батьками'], cWhy: ['немає: свідоцтво про народження', 'не оплачено за місяць — у пакет не йде'],
     t2: [false, ['немає скану підписаного документа']], d: [false, true, ['немає скану підписаного Додатку']], d2: true,
     att: [false, 1, ['дітей з неповними даними / без скану: 1', 'немає нормативу УО на рік']]});
  const today = '2027-01-12';
  check('ГХЗД v7.770: графік і світлофор', 'Тичини (prev) — формування 1-го, подача до 8-го наступного місяця; Дарницький/Солом\'янський (current) — 11-го і до 20-го; день > кінця місяця → останній; 🔴 прострочено або не почато, 🟡 у роботі, 🟢 подано',
    {t: G.dates('2026-12', {payMode: 'prev', formDay: '1', submitDay: '8'}), d: G.dates('2027-01', {payMode: 'current', formDay: '11', submitDay: '20'}), feb: G.dates('2027-02', {formDay: 31, submitDay: 31}).deadline,
     ym: [G.cym({payMode: 'prev'}, '2027-01'), G.cym({payMode: 'current'}, '2027-01')],
     l: [G.light('Подано в УО', '2027-01-08', today), G.light('Звірено юристом', '2027-01-08', today), G.light('Директор готує', '2027-01-20', today), G.light('Сформовано', '2027-01-20', today), G.light('', '2027-01-20', today)]},
    {t: {submitYm: '2027-01', form: '2027-01-01', deadline: '2027-01-08'}, d: {submitYm: '2027-01', form: '2027-01-11', deadline: '2027-01-20'}, feb: '2027-02-28', ym: ['2026-12', '2027-01'],
     l: ['green', 'red', 'yellow', 'red', 'red']});
  check('ГХЗД v7.770: переходи статусів', 'директор — до «Готово директором»; «Звірено» й «Подано» — лише юрист/CFO і по черзі; повернути директору — юрист; система формує й ставить «Директор готує»',
    [G.can('', 'Сформовано', 'system'), G.can('', 'Сформовано', 'director'), G.can('Сформовано', 'Директор готує', 'director'), G.can('Директор готує', 'Готово директором', 'director'),
     G.can('Готово директором', 'Звірено юристом', 'director'), G.can('Готово директором', 'Звірено юристом', 'lawyer'), G.can('Директор готує', 'Звірено юристом', 'cfo'),
     G.can('Звірено юристом', 'Подано в УО', 'lawyer'), G.can('Готово директором', 'Подано в УО', 'cfo'), G.can('Готово директором', 'Директор готує', 'lawyer'), G.can('Готово директором', 'Директор готує', 'director'), G.can('Подано в УО', 'Директор готує', 'cfo')],
    [true, false, true, true, false, true, false, true, false, true, false, false]);
  check('ГХЗД v7.770: Telegram і пакети без хардкоду', 'тестовий режим (CFO) — усе в особистий чат CFO, навіть якщо chat_id адресата порожній; порожній режим — адресату; Голосієво → пакет Кар\'єрна з alsoLocs; директору — без сум',
    {tg: [G.tg('CFO', '555', '111'), G.tg('cfo', '', '111'), G.tg('', '555', '111'), G.tg('', '', '111'), G.tg('-100777', '555', '111')],
     pk: ['Голосієво', 'Осокорки', 'Бровари', 'кар\'єрна'].map((l) => G.packFor(l, {'Кар\'єрна': {alsoLocs: 'Голосієво'}}, ['Осокорки', 'Позняки', 'Тичини', 'Кар\'єрна'])),
     ns: G.nosum({id: 'a', fact: 1, fee: 2, budget: 3, pays: [1], calc: {status: 'full', sum: 7852, days: 22}})},
    {tg: [{to: '111', test: true}, {to: '111', test: true}, {to: '555', test: false}, {to: '', test: false}, {to: '-100777', test: true}],
     pk: ['Кар\'єрна', 'Осокорки', '', 'Кар\'єрна'], ns: {id: 'a', calc: {status: 'full', days: 22, noAtt: undefined}}});
  const cyc = src.slice(src.indexOf('// v7.770 ГХЗД — МІСЯЧНИЙ ЦИКЛ'));
  check('ГХЗД v7.770: межі циклу', 'цикл не пише в Payment і таблицю УО; усі повідомлення — через _ghzdTgTo; знімати позначку й міняти пакет — лише юрист/CFO',
    {noPay: !/(_payWriteCell|setPaymentCell|_rcApply|GHZD_UO_SHEET_ID|_ghzdUoRead)/.test(cyc), noDirect: !/_invSend\(/.test(cyc), unset: /Зняти позначку ГХЗД можуть лише юрист і CFO/.test(src), pack: /Пакет змінюють лише юрист і CFO/.test(src),
     route: /result = GHZD_POST\[body\.action\]\(body\)/.test(src) && /CycleAct\|SaveMerged\|TestCleanup/.test(src)},
    {noPay: true, noDirect: true, unset: true, pack: true, route: true});
  const up = src.slice(src.indexOf('function ghzdDriveUpload'), src.indexOf('// POST ghzdTrashEmpty'));
  check('ГХЗД v7.772: завантаження на Диск', 'лише CFO, лише всередині папки ГХЗД, файл з такою назвою не перезаписується; дія в білому списку POST',
    {cfo: /au\.role !== 'cfo'/.test(up), root: /_ghzdUnderRoot\(fo\)/.test(up), noOverwrite: /getFilesByName\(name\)[\s\S]*skipped:true/.test(up), noTrash: !/setTrashed|removeFile|setContent/.test(up), route: /TestCleanup\|DriveUpload\)\$/.test(src)},
    {cfo: true, root: true, noOverwrite: true, noTrash: true, route: true});
}

// v7.782: CEO читає як CFO, крім залишків; записи — справжня роль
{
  const C = new Function([varLine('FOUNDER_POST_READ'), varLine('CEO_GET_WRITE_RE'), varLine('CEO_WRITE_DENY_RE'), 'var _CEO_READ = false;', fn('_ceoReadAction'), fn('_ceoAsCfo'),
    'return {rd:_ceoReadAction, as:function(u, r){ _CEO_READ = r; return _ceoAsCfo(u); }, deny:CEO_WRITE_DENY_RE};'].join('\n'))();
  check('CEO v7.782: читання як CFO', 'GET читання і POST get*/прев\'ю → CFO з ознакою ceo; записи (GET bankFetch/sync, POST save*) — роль CEO; CFO-дії заборонені; звичайні записи — ні',
    {r: [C.rd('getClients', 'GET'), C.rd('bankStatus', 'GET'), C.rd('bankFetch', 'GET'), C.rd('syncX', 'GET'), C.rd('getX', 'POST'), C.rd('reconcilePreview', 'POST'), C.rd('saveClient', 'POST')],
     m: [C.as({role:'CEO'}, true).role, !!C.as({role:'CEO'}, true).ceo, C.as({role:'CEO'}, false).role, C.as({role:'director'}, true).role],
     d: [C.deny.test('bankBalancesRefresh'), C.deny.test('reconcileApply'), C.deny.test('invoicePatch'), C.deny.test('promoSave'), C.deny.test('saveClient'), C.deny.test('saveEmployee'), C.deny.test('addOpex'), C.deny.test('cfoNotify')],
     bal: /function getBankBalances\(p\)\{\n  if \(_isCeoReq\(p\)\) return CEO_BAL_DENY;/.test(src)},
    {r: [true, true, false, false, true, true, false], m: ['cfo', true, 'CEO', 'director'], d: [true, true, true, true, false, false, false, true], bal: true});
}

// v7.783: звіт здоров'я — «Нерознесені» без «Лише фінанси», Борщагівки; ГХЗД від УО окремо
{
  const H = new Function([fn('_healthGhzdUo'), fn('_healthBankSplit'), 'return _healthBankSplit;'].join('\n'))();
  const r = H([{iban:'UA813052990000026006016208600', loc:'Осокорки', purpose:'Оплата за освітні послуги ЗДО за листопад 2026', amount:12000.5},
               {iban:'UA293052990000026006000110737', loc:'Позняки', purpose:'освітні послуги ЗДО за грудень', amount:9000},
               {iban:'UA263052990000026002026232251', loc:'Тичини', purpose:'Оплата за 11.2026 акт №Ч/2-26/13-11 зг. дог. № Ч/2-26/13', amount:3000},
               {iban:'UA263052990000026002026232251', loc:'Тичини', purpose:'Оплата за навчання Іванов', amount:5000},
               {iban:'UA111', loc:'Борщагівка', purpose:'x', amount:1}, {iban:'UA FIN 1', loc:'Пуща', purpose:'x', amount:2},
               {iban:'UA813052990000026006016208600', loc:'Осокорки', purpose:'Оплата за харчування', amount:700}], {'UAFIN1':1});
  check('Здоров\'я v7.783: нерознесені', 'ГХЗД від УО (Осокорки 8600 / Позняки 0737 «освітні послуги ЗДО», Тичини 2251 «дог. №Ч/2-26/…») — одним рядком; «Лише фінанси» і Борщагівка — ні',
    {n:r.ghzd.n, sum:r.ghzd.sum, rest:r.rest.map((x) => x.amount)}, {n:3, sum:24000.5, rest:[5000, 700]});
}

// v7.797: перехід — «лише читання» для старого фронту
{
  const mk = (flag, auth) => { const st = Object.assign({}, flag ? {SYSTEM_READONLY: '1'} : {});
    const P = {getProperty: (k) => (k in st ? st[k] : null), setProperty: (k, v) => { st[k] = v; }, deleteProperty: (k) => { delete st[k]; }};
    return Object.assign(new Function('PropertiesService', '_CURRENT_AUTH', '_syncTokenOk', [varLine('FOUNDER_POST_READ'), varLine('CEO_GET_WRITE_RE'), varLine('NEW_SYSTEM_URL'), fn('_ownerNew'), fn('_roleKey'), fn('_isNewSysToken'), fn('_sysReadonlyOn'), fn('_sysMoved'), fn('_sysIsWrite'), fn('_sysService'), fn('_sysReadonlyGate'), fn('getSystemMode'), fn('setSystemReadonly'),
      'return {gate:_sysReadonlyGate, mode:getSystemMode, set:setSystemReadonly, w:_sysIsWrite};'].join('\n'))({getScriptProperties: () => P}, auth || null, (t) => t === 'SYNC'), {st}); };
  const on = mk(true, {id: 5, role: 'director'}), off = mk(false, {id: 5, role: 'director'}), code = (r) => (r ? r.code : null);
  check('Перехід v7.797: шлюз', 'увімкнено — записи старого фронту (з токеном і без, POST і GET) → MOVED з адресою; читання, вхід і прев\'ю — ні; вимкнено — усе як було',
    {w: [code(on.gate('saveClient', 'a.b', 'POST', {})), code(on.gate('saveAttendance', '', 'POST', {})), code(on.gate('syncPayments', 'a.b', 'GET', {})), code(on.gate('updatePassword', 'a.b', 'POST', {})), code(on.gate('saveClient', 'a.b', 'POST', {dryRun: true})), code(on.gate('', 'a.b', 'POST', {}))],
     r: [on.gate('getClients', '', 'GET', {}), on.gate('getInvoicePrecheck', '', 'POST', {}), on.gate('authenticate', '', 'POST', {}), on.gate('reconcilePreview', 'a.b', 'POST', {}), on.gate('ping', '', 'GET', {})],
     off: [off.gate('saveClient', '', 'POST', {}), off.gate('syncPayments', '', 'GET', {})], msg: on.gate('save', '', 'POST', {}).error, mode: [on.mode(), off.mode()]},
    {w: ['MOVED', 'MOVED', 'MOVED', 'MOVED', 'MOVED', 'MOVED'], r: [null, null, null, null, null], off: [null, null], msg: 'Система переїхала: https://mkids-system.vercel.app',
     mode: [{ok: true, readOnly: true, url: 'https://mkids-system.vercel.app', RC_OWNER: 'old', EXPORT_OWNER: 'old'}, {ok: true, readOnly: false, url: '', RC_OWNER: 'old', EXPORT_OWNER: 'old'}]});
  check('Перехід v7.797: нова система й термінал', 'токен синхронізації, видані новій t:1 і термінал — пишуть далі; n2. без обміну — ні',
    [code(on.gate('saveClient', 'n2.abc.def', 'POST', {})), on.gate('saveClient', 'SYNC', 'POST', {}), mk(true, {id: 1, role: 'cfo', t: 1}).gate('patchClientCell', 'a.b', 'POST', {}), mk(true, {id: 1, role: 'cfo', cli: true}).gate('saveClient', 'x', 'POST', {}), mk(true, {id: 10, role: 'director', t: 1}).gate('saveClient', 'a.b', 'POST', {})],
    ['MOVED', null, null, null, null]);
  const cfo = mk(false, {id: 1, role: 'cfo'}), s1 = cfo.set({on: true}), k1 = cfo.st.SYSTEM_READONLY, s2 = cfo.set({on: false});
  check('Перехід v7.797: перемикає лише CFO', 'CFO (id 1) за токеном — так; без токена (навіть з actorId 1), засновник, CEO, директор, службовий t:1 — ні; on — лише true/false',
    {on: [s1.readOnly, k1], off: [s2.readOnly, 'SYSTEM_READONLY' in cfo.st], no: [null, {id: 69, role: 'cfo', owner: true}, {id: 2, role: 'cfo', ceo: true}, {id: 10, role: 'director'}, {id: 1, role: 'cfo', t: 1}].map((a) => { const x = mk(true, a); return [x.set({on: false, actorId: 1}).code, x.st.SYSTEM_READONLY]; }), bad: cfo.set({on: 'true'}).ok},
    {on: [true, '1'], off: [false, false], no: [['PERM_DENIED', '1'], ['PERM_DENIED', '1'], ['PERM_DENIED', '1'], ['PERM_DENIED', '1'], ['PERM_DENIED', '1']], bad: false});
  const dp = fn('doPost'), dg = fn('doGet'), ag = fn('_authGate');
  check('Перехід v7.797: місце у маршрутах', 'вебхуки ботів, форма сайту — до шлюзу; шлюз — одразу після входу і до будь-якого запису; прапорець читає лише шлюз (тригери не залежать); n2. — без authStale',
    {post: ['tgWebhook', 'tgInvoiceWebhook', 'tgHrWebhook', 'webLead'].every((a) => dp.indexOf("'" + a + "'") >= 0 && dp.indexOf("'" + a + "'") < dp.indexOf('_sysReadonlyGate')) && dp.indexOf('_authGate(') < dp.indexOf('_sysReadonlyGate') && dp.indexOf('_sysReadonlyGate') < dp.indexOf('_gcBumpFor('),
     get: dg.indexOf('_authGate(') < dg.indexOf('_sysReadonlyGate') && dg.indexOf('_sysReadonlyGate') < dg.indexOf('_cacheBump'), uses: (src.match(/_sysReadonlyOn\(\)/g) || []).length, gate: (src.match(/_sysReadonlyGate\(/g) || []).length,
     stale: ag.indexOf('_isNewSysToken(token)) return null') > 0 && ag.indexOf('_isNewSysToken(token)') < ag.indexOf('_AUTH_STALE = why')},
    {post: true, get: true, uses: 4, gate: 3, stale: true});
}

// v7.798: issueUserToken і налаштування лікарняних у дзеркалі
{
  const rows = [['id'], [1, 'А', 'a', 'pw1', 'CFO', '', '', true], [10, 'Б', 'b', 'pw2', 'director', 'Позняки', '', true], [11, 'В', 'c', 'pw3', 'director', 'Осокорки', '', false], [12, 'Г', 'd', 'pw4', 'coo', '', '', true]];
  const I = new Function('_syncTokenOk', '_getUsersSheet', '_issueToken', '_roleRetired', [fn('_roleKey'), fn('_parseUserRow'), fn('issueUserToken'), 'return issueUserToken;'].join('\n'))((t) => t === 'SYNC', () => ({getDataRange: () => ({getValues: () => rows})}), (u, t) => 'T' + u.id + '|' + u.role + '|' + u.loc + '|' + t, (r) => r === 'coo');
  const c = (r) => r.token || r.code || r.error;
  check('Перехід v7.798: issueUserToken', 'лише токен синхронізації; активний — токен з роллю й локацією з «Користувачів», без пароля; неактивний, скасована роль, чужий id, порожній id — відмова',
    {ok: [I({token: 'SYNC', id: '10'}), I({token: 'SYNC', id: 1})], no: [c(I({token: 'x', id: 10})), c(I({id: 10})), c(I({token: 'SYNC', id: 11})), c(I({token: 'SYNC', id: 12})), c(I({token: 'SYNC', id: 99})), c(I({token: 'SYNC', id: ''})), c(I({token: 'SYNC', id: '10 OR 1'})), c(I({token: 'SYNC', id: 0}))],
     route: /action === 'issueUserToken'\)\s+result = issueUserToken\(e\.parameter/.test(fn('doGet')), post: /issueUserToken/.test(fn('doPost'))},
    {ok: [{ok: true, token: 'T10|director|Позняки|true'}, {ok: true, token: 'T1|CFO||true'}], no: ['PERM_DENIED', 'PERM_DENIED', 'INACTIVE', 'INACTIVE', 'NOT_FOUND', 'Потрібен id користувача', 'Потрібен id користувача', 'Потрібен id користувача'], route: true, post: false});
  const X = new Function([varLine('SYNC_PROPS_RE'), varLine('SYNC_PROPS_DENY_RE'), 'return function(k){ return SYNC_PROPS_RE.test(k) && !SYNC_PROPS_DENY_RE.test(k); };'].join('\n'))();
  check('Дзеркало v7.798: налаштування лікарняних', 'SICK_SPLIT_KEEP, SICK_ONE_ROW і локації з пробілом віддаються; секрети й схожі назви — ні',
    ['BANK_DEBT_HOLD_Школа 228', 'BANK_ENTRY_ADJ_Школа Осокорки', 'BANK_DEBT_HOLD_Пуща', 'BANK_DEBT_HOLD_', 'BANK_DEBT_HOLD_ ', 'BANK_DEBT_HOLD_А\nCLI_TOKEN', 'OPX_PEND_FILE', 'LOC_GEO', 'OPX_PEND_X', 'SICK_SPLIT_KEEP', 'SICK_ONE_ROW', 'RC_AUTO_APPLY', 'SICK_ONE_ROW_X', 'XSICK_ONE_ROW', 'CLI_TOKEN', 'AUTH_SECRET', 'SYSTEM_READONLY_LAST'].map(X), [true, true, true, false, false, false, true, true, false, true, true, true, false, false, false, false, false]);
}

// v7.799: доступи сервісним акаунтам нової системи
{
  const Sh = (owner, eds) => { const log = [], E = new Set(eds || []), V = new Set(), u = (s) => [...s].map((e) => ({getEmail: () => e}));
    const f = {getOwner: () => (owner ? {getEmail: () => owner} : null), getName: () => 'n', addEditor: (e) => { log.push('E ' + e.split('@')[0]); E.add(e); }, addViewer: (e) => { log.push('V ' + e.split('@')[0]); V.add(e); }, getEditors: () => u(E), getViewers: () => u(V)};
    const A = new Function('DriveApp', [varLine('SYNC_SA_EMAIL'), varLine('SYNC_SA_MORE'), fn('_shareSaPlan'), fn('_shareSaOne'), 'return {plan:_shareSaPlan, one:_shareSaOne};'].join('\n'))({getFileById: () => f}); return {A, log}; };
  const pl = Sh('me@x').A.plan({FIN_SNAP_FILE: 'a', RC_PEND_FILE: 'b', OPX_PEND_FILE: 'c'}, 'k'), run = (i, owner, eds) => { const s = Sh(owner, eds), r = s.A.one(pl[i], 'me@x'); return [typeof r === 'string' ? r : 'ok', s.log]; };
  check('Дзеркало v7.799: shareSa', 'головний — редактор на три черги; черга OPEX — ще два на перегляд; «Комплектація» — трьом перегляд; чужий або невідомий власник — не чіпаємо; редактора не знижуємо',
    {k: pl.map((x) => [x.key, x.id]), fin: run(0, 'me@x'), rc: run(1, 'me@x'), opx: run(2, 'me@x'), km: run(3, 'Me@x'), alien: run(3, 'other@x'), none: run(3, ''), ed: run(3, 'me@x', ['mkids-system@mkids-system.iam.gserviceaccount.com'])[1], noId: Sh('me@x').A.one({id: null, edit: [], view: []}, 'me@x')},
    {k: [['FIN_SNAP_FILE', 'a'], ['RC_PEND_FILE', 'b'], ['OPX_PEND_FILE', 'c'], ['KOMPLEKTACIYA', 'k']], fin: ['ok', ['E mkids-system']], rc: ['ok', ['E mkids-system']], opx: ['ok', ['E mkids-system', 'V mkids-system-2', 'V mkids-system-3']],
     km: ['ok', ['V mkids-system', 'V mkids-system-2', 'V mkids-system-3']], alien: ['пропущено: власник інший', []], none: ['пропущено: власник інший', []], ed: ['V mkids-system-2', 'V mkids-system-3'], noId: 'немає'});
}

// v7.800: «Оплати-Рік» без тимчасового аркуша; перемикачі RC_OWNER / EXPORT_OWNER; дзеркало
{
  const Y = new Function([fn('_yrStampKey'), fn('_yearlyMergeAll'), 'return {k:_yrStampKey, m:_yearlyMergeAll};'].join('\n'))();
  const row = (l, n, st) => [l, n, st], many = (l, n, st) => Array.from({length: n}, (_, i) => row(l, i, st)), O = '17.12.2026 07:12', N = '24.12.2026 09:00', st = Y.k(N);
  const cnt = (r) => r.rows.reduce((a, x) => { const k = x[0] + ' ' + x[2]; a[k] = (a[k] || 0) + 1; return a; }, {});
  const r = Y.m([].concat(many('А', 3, O), many('Б', 2, O), many('В', 2, '24.12.2026 09:01'), many('Г', 20, O), many('Д', 4, O), many('Стара', 5, O)),
    [{loc: 'А', rows: many('А', 4, N)}, {loc: 'Б', rows: [], error: 'немає доступу'}, {loc: 'В', rows: many('В', 2, N)}, {loc: 'Г', rows: many('Г', 5, N)}, {loc: 'Д', rows: []}, {loc: 'Нова', rows: many('Нова', 1, N)}], st, 2, 4);
  check('Оплати-Рік v7.800: перезбір по локаціях', 'свіжі рядки замінюють; файл не прочитався / 0 / менше половини — лишаються попередні з попередженням; оновлене під час перезбору не затирається; локації поза реєстром зникають',
    {c: cnt(r), kept: r.kept, w: r.warn.length, pad: r.rows.every((x) => x.length === 4)}, {c: {['А ' + N]: 4, ['Б ' + O]: 2, 'В 24.12.2026 09:01': 2, ['Г ' + O]: 20, ['Д ' + O]: 4, ['Нова ' + N]: 1}, kept: ['Б', 'В', 'Г', 'Д'], w: 3, pad: true});
  check('Оплати-Рік v7.800: новий рік', 'у січні файл нового року менший — приймаємо; мітка часу порівнюється правильно',
    {n: Y.m(many('Г', 20, '31.12.2026 09:00'), [{loc: 'Г', rows: many('Г', 5, '01.01.2027 09:00')}], Y.k('01.01.2027 09:00'), 2, 3).rows.length, k: [Y.k('5'), Y.k('01.02.2026 7:05')]}, {n: 5, k: ['', '202602010705']});
  const im = fn('_aggregatePaymentsYearlyImpl');
  check('Оплати-Рік v7.800: збій видно', 'без _publishAggregate; помилка й попередження — у TG_Err; запис під локом', [/_publishAggregate\(/.test(im), (im.match(/_tgErr\(/g) || []).length, im.indexOf('waitLock') < im.indexOf('setValues'), /_tgErr\('aggregatePayments'/.test(fn('_aggregatePayments__impl'))], [false, 2, true, true]);

  const names = ['_ownerNew', '_ownerOff', '_ownerGate', 'setOwnerSwitch', '_rcAutoPiggy', '_rcPendPiggy', '_opxAutoPiggy', '_rcAutoQueue', '_rcPendIngest', '_opxPendIngest', 'syncCardGroupsFromPayment', '_dopExpLocked', 'dopExportQueueRun', '_dopExportQueueRun__impl', 'exportMealToPayments', 'exportVacationDiscountToPayments', 'exportPredmetnykyToSalary', 'exportPredmetnyToSalary', '_nightlyVacExportGuarantee__impl', '_nightlyExportGuarantee__impl', '_vacGuardRunBatch', '_expGuardRunBatch', '_guardPiggy', '_auditExpPiggy', '_promoNightly__impl', '_aggregatePayments__impl', '_aggregateOneLoc'];
  // будь-яке звернення далі перемикача → TOUCH (усі інші імена — пастки)
  const mk = (st0, auth) => { const s0 = Object.assign({}, st0), P = {getProperty: (k) => (k in s0 ? s0[k] : null), setProperty: (k, v) => { s0[k] = v; }};
    const own = new Set(names.concat(['env', 'OWNER_KEYS', 'RC_OWNER_ACT_RE', 'NEW_SYSTEM_URL', '_roleKey', 'PropertiesService', '_CURRENT_AUTH', 'String', 'Number', 'Object', 'JSON', 'Date', 'RegExp', 'Array', 'Math', 'undefined']));
    const env = new Proxy({PropertiesService: {getScriptProperties: () => P}, _CURRENT_AUTH: auth || null, String, Number, Object, JSON, Date, RegExp, Array, Math, undefined},
      {has: (t, k) => typeof k === 'string' && k !== 'arguments', get: (t, k) => { if (k === Symbol.unscopables) return undefined; if (k in t || own.has(k)) return t[k]; throw new Error('TOUCH ' + String(k)); }, set: (t, k, v) => { t[k] = v; return true; }});
    env.env = env;
    const F = new Function('env', 'with(env){ ' + [varLine('OWNER_KEYS'), varLine('RC_OWNER_ACT_RE'), varLine('NEW_SYSTEM_URL'), fn('_roleKey')].concat(names.map(fn)).map((x) => x.replace(/^\s*function (\w+)\(/, 'env.$1 = function $1(').replace(/^\s*var (\w+) =/, 'env.$1 =')).join(';\n') + '; return env; }')(env);
    return {F, s0}; };
  const go = (st0, f, a) => { const m = mk(st0); try { const r = m.F[f](...(a || [])); return r === undefined ? 'off' : (r && r.code) || (r && r.off ? 'off' : r); } catch (e) { return /TOUCH|is not|Cannot/.test(String(e.message)) ? 'працює' : 'помилка ' + e.message; } };
  const RC = {RC_OWNER: 'new'}, EX = {EXPORT_OWNER: 'new'}, L = [{loc: 'А', month: 12, year: 2026}], rcF = [['_rcAutoPiggy'], ['_rcPendPiggy'], ['_opxAutoPiggy'], ['_rcAutoQueue', [{}]], ['_rcPendIngest', [[]]], ['_opxPendIngest', [[]]], ['syncCardGroupsFromPayment', [{dryRun: false}]], ['syncCardGroupsFromPayment', [{dryRun: true}]]];
  const exF = [['_dopExpLocked', [L[0], () => { throw new Error('TOUCH'); }]], ['dopExportQueueRun'], ['exportMealToPayments', [{loc: 'А', dryRun: false}]], ['exportVacationDiscountToPayments', L], ['exportPredmetnykyToSalary', L], ['exportPredmetnyToSalary', L], ['_nightlyVacExportGuarantee__impl'], ['_nightlyExportGuarantee__impl'], ['_vacGuardRunBatch'], ['_expGuardRunBatch'], ['_guardPiggy'], ['_auditExpPiggy'], ['_promoNightly__impl'], ['_aggregatePayments__impl'], ['_aggregateOneLoc', ['А']]];
  check('Перемикач RC_OWNER v7.800', '=new — рознесення, автовнесення й групи карток нічого не роблять; експорти працюють',
    {rc: rcF.map((x) => go(RC, x[0], x[1])), other: go(RC, 'dopExportQueueRun')}, {rc: ['off', 'off', 'off', 'off', 0, 0, 'OWNER_NEW', 'off'], other: 'працює'});
  check('Перемикач EXPORT_OWNER v7.800', '=new — жодного запису експортів (тригери, черга, гарантії, веб); рознесення працює',
    {ex: exF.map((x) => go(EX, x[0], x[1])), other: go(EX, '_rcPendIngest', [[]])}, {ex: ['OWNER_NEW', 'off', 'OWNER_NEW', 'OWNER_NEW', 'OWNER_NEW', 'OWNER_NEW', 'off', 'off', 'off', 'off', 'off', 'off', 'off', 'OWNER_NEW', 'OWNER_NEW'], other: 'працює'});
  const def = (st0) => rcF.concat(exF).map((x) => { const v = go(st0, x[0], x[1]); return v === 'off' || v === 'OWNER_NEW' ? x[0] : null; }).filter(Boolean);
  const src0 = (f) => /_ownerNew\('(RC|EXPORT)_OWNER'\)/.test(fn(f));
  const D = [{}, {RC_OWNER: 'old', EXPORT_OWNER: 'old'}, {RC_OWNER: 'NEW', EXPORT_OWNER: '1'}].map((x) => { const m = mk(x).F; return [m._ownerNew('RC_OWNER'), m._ownerNew('EXPORT_OWNER'), m._ownerGate('rcPendApply')]; });
  check('Перемикачі v7.800: за замовчуванням old', 'немає властивості / old / будь-що, крім new — стара працює; кожна функція має перевірку; нічого не зупиняється саме',
    {D, all: names.slice(4).filter((f) => f !== 'dopExportQueueRun').every(src0), def: def({}).filter((f) => ['_vacGuardRunBatch', '_expGuardRunBatch', '_guardPiggy', '_auditExpPiggy', '_rcAutoPiggy', '_rcPendPiggy', '_opxAutoPiggy', '_rcAutoQueue'].indexOf(f) < 0)},
    {D: [[false, false, null], [false, false, null], [false, false, null]], all: true, def: []});
  const g = mk(RC).F._ownerGate, dry = mk(EX);
  let dr = ''; try { dry.F._dopExpLocked({dryRun: true}, () => { dr = 'прев\'ю'; return {ok: true}; }); } catch (e) { dr = e.message; }
  check('Перемикачі v7.800: дії', 'rcPend*/opexPend*/rcAutoSet/opexAutoSet — відмова; читання й інші дії — ні; dryRun експорту працює',
    {no: ['rcPendApply', 'rcPendSkip', 'rcPendUnskip', 'rcPendRefresh', 'opexPendApply', 'opexPendSkip', 'opexPendUnskip', 'opexPendRefresh', 'rcAutoSet', 'opexAutoSet'].every((a) => (g(a) || {}).code === 'OWNER_NEW'), yes: ['getRcPending', 'reconcileApply', 'saveClient', '', 'setOwnerSwitch'].map((a) => g(a)), dr, route: fn('doPost').indexOf('_ownerGate(') < fn('doPost').indexOf('var result;')},
    {no: true, yes: [null, null, null, null, null], dr: 'прев\'ю', route: true});
  const c = mk({RC_AUTO_APPLY: 'on'}, {id: 1, role: 'cfo'}), a1 = c.F.setOwnerSwitch({key: 'RC_OWNER', to: 'new'}), a2 = c.F.setOwnerSwitch({key: 'RC_OWNER', to: 'old'}), a3 = c.F.setOwnerSwitch({});
  check('Перемикачі v7.800: лише CFO', 'CFO за токеном — так; без токена, засновник, директор, службовий t:1 — ні; чужий ключ або значення — ні; RC_AUTO_APPLY не чіпаємо',
    {a: [a1.RC_OWNER, a1.EXPORT_OWNER, a2.RC_OWNER, a3.ok], auto: c.s0.RC_AUTO_APPLY, bad: [c.F.setOwnerSwitch({key: 'CLI_TOKEN', to: 'new'}).ok, c.F.setOwnerSwitch({key: 'RC_OWNER', to: 'x'}).ok], no: [null, {id: 69, role: 'cfo'}, {id: 10, role: 'director'}, {id: 1, role: 'cfo', t: 1}].map((x) => mk({}, x).F.setOwnerSwitch({key: 'RC_OWNER', to: 'new', actorId: 1}).code)},
    {a: ['new', 'old', 'old', true], auto: 'on', bad: [false, false], no: ['PERM_DENIED', 'PERM_DENIED', 'PERM_DENIED', 'PERM_DENIED']});
  const PX = new Function([varLine('SYNC_PROPS_RE'), varLine('SYNC_PROPS_DENY_RE'), 'return function(k){ return SYNC_PROPS_RE.test(k) && !SYNC_PROPS_DENY_RE.test(k); };'].join('\n'))();
  const so = (a, b) => new Function('DriveApp', fn('_sameOwner') + '\nreturn _sameOwner;')({getFileById: (i) => { const o = {l: a, own: b}[i]; if (o === undefined) throw new Error('x'); return {getOwner: () => (o ? {getEmail: () => o} : null)}; }})('l', 'own');
  check('Дзеркало v7.800', 'нові налаштування — так; LEADS_MIRROR_ID — лише за власником (маркетолог / не визначено — ні); перемикачі переходу й секрети — ні',
    {yes: ['BANK_STATE_Кар\'єрна', 'BANK_STATE_Нац.Гвардії (Благо)', 'NOTES_DIRTY', 'INV_AUTO_LAST', 'expguard_state', 'OPX_SUG_GREEN', 'OPX_AUTO_LAST'].map(PX), no: ['BANK_STATE_', 'BANK_STATE_А\nCLI_TOKEN', 'LEADS_MIRROR_ID', 'RC_OWNER', 'EXPORT_OWNER', 'CLI_TOKEN', 'NOTES_DIRTY2'].map(PX), own: [so('me@x', 'Me@x'), so('other@x', 'me@x'), so('', 'me@x'), so(null, null)]},
    {yes: [true, true, true, true, true, true, true], no: [false, false, false, false, false, false, false], own: [true, false, false, false]});
}

// ── v7.801: журнал експорту при злитті карток і перейменуванні рядка Payment (імена вигадані) ──
{
  const base = {_nameFoldTight: (x) => String(x == null ? '' : x).toLowerCase().replace(/\s+/g, ''), trim: (x) => String(x == null ? '' : x).trim()};
  const kl = {_dopAnKid: (x) => String(x || '').toLowerCase().replace(/\s+/g, ' ').trim(), _INV_HOMOGLYPH: {}, _levSalary: (a, b) => { const d = Array.from({length: a.length + 1}, (_, i) => [i]);
    for (let j = 1; j <= b.length; j++) d[0][j] = j; for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i-1][j] + 1, d[i][j-1] + 1, d[i-1][j-1] + (a[i-1] === b[j-1] ? 0 : 1)); return d[a.length][b.length]; }};
  const env = Object.assign({}, base, kl);
  const J = new Function(...Object.keys(env), varLine('_JOURNAL_KID_KINDS') + '\n' + ['_journalNormName', '_kidLoose', '_kidIdName', '_kidSurname', '_kidLinkMap', '_journalMergePlan', '_journalAdopt'].map(fn).join('\n') +
    '\nreturn {plan:_journalMergePlan, adopt:_journalAdopt};')(...Object.values(env));
  const S = 'Тестенко Марко', T = 'Тестенко Марко Іванович', nk = base._nameFoldTight, only = (...n) => () => Object.fromEntries(n.map((x) => [nk(x), x]));
  const rows = [['h'], ['Сад', 'payment', S, 2027, 1, 100], ['Сад', 'vacation', S, 2027, 1, -50], ['Сад', 'salary', S, 2027, 1, 70], ['Інший', 'payment', S, 2027, 1, 5], ['Сад', 'payment', T, 2026, 12, 30], ['Сад', 'payment', S, 2026, 12, 30]];
  const sh = (p) => ({r: p.rename.map((x) => x.row + '→' + x.to), w: p.warn.map((x) => x.row)});
  check('злиття карток: журнал під ім\'я рядка Payment', 'у Payment нове ім\'я — рядки старого перейменовано; працівники й інша локація — ні; є запис за той самий місяць — лише попередження',
    sh(J.plan(rows, 'Сад', S, T, only(T))), {r: ['2→' + T, '3→' + T], w: [7]});
  check('злиття карток: у Payment ще старе ім\'я', 'рядки старого імені лишаються (експорт шукає саме їх); рядок файлу не прочитано / два рядки — не чіпаємо',
    {old: sh(J.plan(rows.slice(0, 3), 'Сад', S, T, only(S))), back: sh(J.plan([['h'], ['Сад', 'payment', T, 2027, 1, 9]], 'Сад', S, T, only(S))), none: sh(J.plan(rows.slice(0, 3), 'Сад', S, T, () => null)), both: sh(J.plan(rows.slice(0, 3), 'Сад', S, T, only(S, T))), gone: sh(J.plan(rows.slice(0, 2), 'Сад', S, T, only()))},
    {old: {r: [], w: []}, back: {r: ['2→' + S], w: []}, none: {r: [], w: [2, 3]}, both: {r: [], w: [2, 3]}, gone: {r: ['2→' + T], w: []}});
  const ad = (jr, pay, cards) => { const j = {byNormName: {}}; jr.forEach(([n, sum], i) => { j.byNormName[nk(n)] = {sum, row: i + 2, nameInJournal: n}; }); const p = {}; pay.forEach(([n, cur, sum]) => { p[nk(n)] = {name: n, cur, sum}; });
    const r = J.adopt(j, p, () => cards || []); return {r: r.map((x) => x.from + '→' + x.to + ':' + x.sum), last: pay.map(([n]) => (j.byNormName[nk(n)] || {sum: 0}).sum)}; };
  check('рядок Payment перейменовано після експорту', 'клітинка 2550 = записаному під старим ім\'ям → запис підхоплено (без приросту); інша сума, інша дитина, дві підходящі — ні',
    {ok: ad([[S, 2550]], [[T, 2550, 2550]]), num: ad([[S, 450]], [[S + ' 716', 450, 450]]), cfo: ad([[S, 2550]], [[T, 3000, 2550]]), other: ad([[S, 400]], [['Іншенко Олег', 400, 400]]), noMarks: ad([[S, 400]], [[T, 400, 0]]), has: ad([[S, 400], [T, 400]], [[T, 400, 400]])},
    {ok: {r: [S + '→' + T + ':2550'], last: [2550]}, num: {r: [S + '→' + S + ' 716:450'], last: [450]}, cfo: {r: [], last: [0]}, other: {r: [], last: [0]}, noMarks: {r: [], last: [0]}, has: {r: [], last: [400]}});
  check('журнал: підключено', 'злиття пише журнал і показує в dryRun; експорт допів і харчування підхоплюють старе ім\'я',
    {m: /journalRename = jPlan\.rename[\s\S]*if \(dryRun\) return[\s\S]*jSh\.getRange\(x\.row, 3\)\.setValue\(x\.to\)/.test(fn('mergeClientDuplicate')), p: /_journalAdopt\(journal/.test(fn('_exportAttendanceToPaymentsCore')), h: /_journalAdopt\(journal/.test(src)}, {m: true, p: true, h: true});
}

// ── v7.802: службовий токен — лише перемикачі переходу; PAY_AUTO у дзеркалі ──
{
  const cr = require('crypto'), tk = 'вигаданий-токен-для-тесту-0123456789-abcdef', sha = cr.createHash('sha256').update(tk, 'utf8').digest('hex');
  const U = {DigestAlgorithm: {SHA_256: 1}, Charset: {UTF_8: 1}, computeDigest: (a, v) => Array.from(cr.createHash('sha256').update(v, 'utf8').digest()).map((b) => (b > 127 ? b - 256 : b))};
  const gate = (enf) => new Function('Utilities', 'H', 'ENF', `var _CURRENT_AUTH = null, _AUTH_STALE = '', _ENTRY_AUTHOR_CACHE, _ERR_CTX, _CEO_READ, OWNER_SWITCH_TOKEN_SHA256 = H;
    var _ceoReadAction = function(){ return false; }, _cliToken = function(){ return ''; }, _isNewSysToken = function(){ return false; }, _verifyToken = function(){ return null; }, _tokenProblem = function(){ return 'malformed'; }, _authLogMissing = function(){}, _authEnforceOn = function(){ return ENF; };
    ` + fn('_ownerSwitchTokenOk') + '\n' + fn('_authGate') + '\nreturn function(a, t, m){ var g = _authGate(a, t, m); return [g && g.code, _CURRENT_AUTH && _CURRENT_AUTH.id]; };')(U, sha, enf);
  const g = gate(false), e = gate(true);
  check('Перемикачі v7.802: службовий токен', 'приймається лише в POST setOwnerSwitch і setSystemReadonly v7.803 (і з AUTH_ENFORCE); інша дія, GET, чужий / порожній токен — ні',
    {ok: [g('setOwnerSwitch', tk, 'POST'), e('setOwnerSwitch', tk, 'POST'), g('setSystemReadonly', tk, 'POST'), e('setSystemReadonly', tk, 'POST')], no: [g('setSystemReadonly', tk, 'GET'), g('setSystemReadonly', tk + 'x', 'POST'), g('saveClient', tk, 'POST'), g('setOwnerSwitch', tk, 'GET'), g('setOwnerSwitch', tk + 'x', 'POST'), g('setOwnerSwitch', '', 'POST'), e('saveClient', tk, 'POST')]},
    {ok: [[null, 1], [null, 1], [null, 1], [null, 1]], no: [[null, null], [null, null], [null, null], [null, null], [null, null], [null, null], ['AUTH', null]]});
  const re = new Function(varLine('SYNC_PROPS_RE') + '\nreturn SYNC_PROPS_RE;')();
  check('Дзеркало v7.802', 'PAY_AUTO — так; перемикачі й токени — ні', ['PAY_AUTO', 'PAY_AUTO2', 'RC_OWNER', 'EXPORT_OWNER', 'CLI_TOKEN'].map((x) => re.test(x)), [true, false, false, false, false]);
}

// ── v7.804: ГХЗД — кеш лише для перегляду, сторінка одним запитом, плашка ──
{
  const store = {}, mk = () => new Function('store', `var _md5hex = function(x){ return x; }, _cacheGzGetBig = function(k){ return store[k] ? JSON.parse(store[k]) : null; }, _cacheGzPutBig = function(k, v){ store[k] = JSON.stringify(v); };
    var _GHZD_FAST = null, _GHZD_SRC_FAIL = false, GHZD_SRC_TTL = 21600, GHZD_SRC_FRESH = 600000;\n` + ['_ghzdFastOn', '_ghzdEnc', '_ghzdDec', '_ghzdSrc'].map(fn).join('\n') + '\nreturn {on:_ghzdFastOn, enc:_ghzdEnc, dec:_ghzdDec, src:_ghzdSrc, fail:function(){ _GHZD_SRC_FAIL = true; }};')(store);
  let n = 0; const d = new Date(2027, 0, 11), read = () => { n++; return {n, d}; };
  const doc = mk(); doc.src('к', read); doc.src('к', read); const noFast = [n, Object.keys(store).length];
  const a = mk(); a.on({}); a.src('к', read); a.src('к', read); const first = n;
  const b = mk(); b.on({}); const hit = b.src('к', read), c = mk(); c.on({nocache: '1'}); const fresh = c.src('к', read);
  const f = mk(); f.on({}); f.src('збій', () => { f.fail(); return {}; });
  check('ГХЗД v7.804: кеш джерел', 'без режиму перегляду — щоразу читання й нічого в кеш; у перегляді — одне читання на запит, далі кеш (дати цілі); «Оновити» перечитує; збій у кеш не йде',
    {noFast, first, hit: [hit.n, hit.d instanceof Date && hit.d.getTime() === d.getTime()], fresh: fresh.n, fail: 'gz1_збій' in store}, {noFast: [2, 0], first: 3, hit: [3, true], fresh: 4, fail: false});
  store['gz1_давнє'] = JSON.stringify({t: Date.now() - 3600000, v: {n: -1}});
  const q = (p) => { const x = mk(); x.on(p); return x.src('давнє', () => ({n: 7})).n; }, st1 = q({stale: '1'}), st0 = q({});
  check('ГХЗД v7.804: дані старші 10 хв', 'лише на прохання сторінки (stale=1), інакше — перечитати', [st1, st0], [-1, 7]);
  const on = (x) => /_ghzdFastOn\(/.test(fn(x));
  check('ГХЗД v7.804: документи — лише свіжі', 'режим кешу вмикають тільки ghzdList і ghzdCycle; пакет, збереження, статуси — ні',
    [['ghzdList', 'ghzdCycle'].map(on), ['ghzdPack', 'ghzdPackSave', 'ghzdCycleAct', 'ghzdSign', 'ghzdUoSync', '_ghzdBuild', '_ghzdCycleDaily'].map(on)], [[true, true], [false, false, false, false, false, false, false]]);
  const P = path.join(__dirname, '..', '..', 'ghzd.html');
  if (fs.existsSync(P)){ const h = fs.readFileSync(P, 'utf8');
    check('ГХЗД v7.804: сторінка', 'один запит (cyc=1); плашки немає, доки права не відомі, і в юриста ГХЗД; після запису копія вкладки скидається',
      [/gGet\('ghzdList', \{ym:ST\.ym, uo:'1', cyc:'1'/.test(h), /_roLegal\(\) && window\._ghzdRo !== true\) return/.test(h), /_ghzdRo = !CAN\.law\(\)/.test(h), /ST\.cycOk = false; ST\._wr = [^\n]*pgDrop\(\)/.test(h)], [true, true, true, true]); }
}

// ── v7.805: стан перемикачів у getSystemMode ──
{
  const m = (o, r) => { const x = new Function('_ownerNew', '_sysReadonlyOn', 'NEW_SYSTEM_URL', fn('getSystemMode') + '\nreturn getSystemMode();')((k) => o === k, () => r, 'U'); return [x.readOnly, x.url, x.RC_OWNER, x.EXPORT_OWNER]; };
  check('getSystemMode v7.805', 'режим як був + RC_OWNER / EXPORT_OWNER', [m('', false), m('RC_OWNER', true), m('EXPORT_OWNER', false)], [[false, '', 'old', 'old'], [true, 'U', 'new', 'old'], [false, '', 'old', 'new']]);
}

// ── v7.806: EXPORT_OWNER=new — тригери старої не пишуть у Payment / OPEX / Salary ──
{
  const run = (own, flipAfter) => {
    const st = {EXPORT_OWNER: own, NOTES_DIRTY: JSON.stringify({'payment|А|2026|12': 1, 'opex|Б|2026|12': 1})}, built = []; let recalc = 0;
    const PS = {getScriptProperties: () => ({getProperty: (k) => (k in st ? st[k] : null), setProperty: (k, v) => { st[k] = v; }})};
    const f = new Function('PropertiesService', 'Utilities', 'Logger', 'notesBuild', '_opex27AutoOn', '_opex27Recalc', 'trim',
      ['NOTES_TICK_EVERY_MS', 'NOTES_DAILY_FULL', 'OPEX27_DRV_TAB'].map(varLine).join('\n') + '\n' + ['_ownerNew', '_notesTickPiggy', '_notesGroup', 'notesTick', '_opex27OnEdit__impl'].map(fn).join('\n') + '\nreturn {tick: _notesTickPiggy, edit: _opex27OnEdit__impl, tab: OPEX27_DRV_TAB};')(
      PS, {formatDate: () => '12'}, {log: () => {}}, (b) => { built.push(b.kind); if (built.length === flipAfter) st.EXPORT_OWNER = 'new'; }, () => true, () => { recalc++; }, (x) => String(x).trim());
    f.tick(); f.edit({range: {getSheet: () => ({getName: () => f.tab, getRange: () => ({getValues: () => [['А']]})}), getRow: () => 2, getLastRow: () => 2}});
    return [built.length, Object.keys(JSON.parse(st.NOTES_DIRTY)).length, recalc, 'NOTES_LAST_TICK' in st]; };
  check('Один записувач v7.806', '[записано файлів, лишилось у черзі, перерахунків OPEX, позначка проходу]: old — як було; new — нічого, черга ціла; перемкнули посеред проходу — решта в черзі',
    [run('old'), run('new'), run('old', 1)], [[2, 0, 1, true], [0, 2, 0, false], [1, 1, 0, true]]);
}

// ── v7.807: часткова картка працівника не стирає решти; «Відхилити» знімає знижку; кошик показує картки ──
{
  const E = new Function(['EMP_KEYS_A_O', 'EMP_KEYS_R_V'].map(varLine).join('\n') + '\n' + `
    var HR_COLS = 26, LOG = [], ROW = [], Logger = {log: function(){}}, _cacheBump = function(){}, LockService = {getDocumentLock: function(){ return {tryLock: function(){ return true; }, releaseLock: function(){}}; }};
    var SH = {getRange: function(r, c, n, w){ return {getValues: function(){ return [ROW.slice(c - 1, c - 1 + w)]; }, setValues: function(v){ LOG.push(c); for (var i = 0; i < w; i++) ROW[c - 1 + i] = v[0][i]; }, setValue: function(v){ LOG.push(c); ROW[c - 1] = v; }}; }};
    var _getActor = function(){ return {role: 'cfo'}; }, _canEditEmployee = function(){ return true; }, _getHrSheet = function(){ return SH; }, getEmployees = function(){ return {ok: true, items: []}; }, _findEmpDuplicate = function(){ return null; },
        _empHasDirRole = function(){ return false; }, _writeHrAudit = function(){}, _parseEmpRow = function(r){ return {loc: r[2]}; }, _normalizePhone = String, _parseDateInput = function(x){ return String(x || ''); };\n`
    + ['_validateEmpPayload', '_payloadToAtoO', '_empWriteGiven', 'saveEmployee'].map(fn).join('\n') + '\nreturn function(row, p){ ROW = row.slice(); LOG = []; var r = saveEmployee(1, p, 7); return [r.ok, ROW, LOG]; };')();
  const K = ['dir','typ','loc','grp','last','first','phone','pos','stat','bday','bmon','bdate','wday','hired','fired'], row = K.map((k) => k + '0').concat(['=P', 'q', 'mail0', 'ПАСПОРТ', '25000', 'ФОП', 'За заняття', '{"a":1}', '01.02.2027', 'ІПН', 'IBAN']);
  const some = (o) => Object.assign(Object.fromEntries(K.map((k, i) => [k, row[i]])), {email: 'mail0'}, o), diff = (r) => r[1].map((v, i) => (v !== row[i] ? i : -1)).filter((i) => i >= 0);
  const back = E(row, some({stat: 'працює'})), re = E(row, some({stat: 'працює', hired: '24.12.2026', fired: ''}));
  check('Картка працівника v7.807: «Повернути в активні» / «Прийняти знов»', 'змінюються лише статус (I) / статус, дата прийняття і звільнення (I, N, O); паспорт, ставка, умови, модель — цілі',
    [back[0], diff(back), re[0], diff(re)], [true, [8], true, [8, 13, 14]]);
  const pr = E(row, {last: 'last0', first: 'first0', loc: 'loc0', pos: 'pos0', phone: '1', email: 'm1'}), clr = E(row, some({passport: '', rate: '30000', workCond: 'ЦПХ', calcModel: ''}));
  check('Картка працівника v7.807: часткова з «Предметників» і повна з форми', 'часткова — лише телефон і пошта; повна — очищене поле стирається, інші пишуться; P, Q ніколи',
    [diff(pr), diff(clr), clr[1].slice(18, 22), [back, re, pr, clr].some((x) => x[2].some((c) => c === 16 || c === 17))], [[6, 17], [18, 19, 20, 21], ['', '30000', 'ЦПХ', ''], false]);

  const CP = path.join(__dirname, '..', '..', 'clients.html');
  if (fs.existsSync(CP)){
    const h = fs.readFileSync(CP, 'utf8'), hf = (n) => { let i = h.indexOf('\nfunction ' + n + '('); if (i < 0) i = h.indexOf('\nasync function ' + n + '('); if (i < 0) throw new Error('clients.html: ' + n); let d = 0; for (let k = h.indexOf('{', h.indexOf(')', i)); k < h.length; k++){ if (h[k] === '{') d++; else if (h[k] === '}' && --d === 0) return h.slice(i, k + 1); } };
    const bin = (hr, loc) => new Function('isHR', 'S', hf('visibleLocs') + hf('_deletedVisible') + '\nreturn _deletedVisible;')(() => hr, {locs: [{loc: 'А'}, {loc: 'Б'}], user: {loc}})([{loc: 'А'}, {loc: 'Б'}, {loc: 'Закрита'}]).map((x) => x.loc);
    check('Кошик v7.807', 'мережеві ролі — усі картки; директор — лише своя локація', [bin(true, ''), bin(false, 'Б')], [['А', 'Б', 'Закрита'], ['Б']]);
    const mon = new Function('pd', hf('_feDetermineTargetMonth') + hf('_vacTargetMonthsForRange') + hf('_rejectMonths') + '\nreturn function(a){ var r = _rejectMonths(a, new Date(2026, 11, 24)); return [r.now, r.past].map(function(l){ return l.map(function(t){ return t.month + "." + t.year; }); }); };')((s) => { const p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); });
    check('«Відхилити» v7.807: місяці', 'грудень і далі — знімаємо; листопад — ні (зводить CFO); хвороба грудня — січень 2027',
      [mon({type: 'vacation', from: '2026-12-21', to: '2027-01-08', createdAt: '2026-12-10'}), mon({type: 'vacation', from: '2026-11-02', to: '2026-11-08', createdAt: '2026-11-01'}), mon({type: 'sick', from: '2026-12-14', to: '2026-12-20', createdAt: '2026-12-15'})],
      [[['12.2026', '1.2027'], []], [[], ['11.2026']], [['1.2027'], []]]);
    const rej = hf('openRejectForm'), clr2 = hf('_rejectClearDiscount');
    check('«Відхилити» v7.807: порядок', 'спершу збережений статус, потім експорт; не збереглося — експорту немає; збій видно людині',
      [/_rejectClearDiscount\(cid,absId,saved\)/.test(rej), clr2.indexOf('await saved') > 0 && clr2.indexOf('await saved') < clr2.indexOf('exportVacationDiscountToPayments'), /if\(!sv \|\| !sv\.ok\) return;/.test(clr2), /_saveErrMsg\(/.test(clr2)], [true, true, true, true]);
    // v7.815: «Перерахунки» — лише спірні
    const h1 = (n) => { const i = h.indexOf('\nfunction ' + n + '('); return h.slice(i, h.indexOf('\n', i + 1)); };
    const rv = new Function('pd', 'fmtN', 'SCHOOL_LOCS', 'isFullMonthVacation', 'getVacationLimitRemaining', 'ABS_PRESENT_MIN',
      hf('_normForMatch') + h1('_absCounted') + h1('_absSickPct') + hf('_absDays') + hf('_absAuditMap') + hf('_absReasons') + h1('_absReviewFrom') + hf('_absReview') + '\nreturn {r:_absReview, m:_absAuditMap, f:_absReviewFrom};')(
      (x) => { const q = String(x).slice(0, 10).split('-').map(Number); return new Date(q[0], q[1] - 1, q[2]); }, String, ['Школа 228'], () => false, () => 4, 2);
    const ab = (id, type, from, to, x) => Object.assign({id, type, from, to, status: 'pending', createdAt: from}, x || {}), kid = (name, abs, x) => Object.assign({name, loc: 'Кругла', contractDate: '2025-01-01', monthlyFee: 18000, absences: abs}, x || {});
    const V = ab('v', 'vacation', '2026-12-14', '2026-12-20'), kids = {
      ok: kid('Тиха', [V]), one: kid('Один день', [V]), two: kid('Два дні', [V]), chk: kid('Перевірена', [Object.assign({}, V, {checked: 'att2', status: 'done'})]), chk3: kid('Нова причина', [Object.assign({}, V, {checked: 'att2', status: 'done'})]),
      fee: kid('Без суми', [V], {monthlyFee: 0}), date: kid('Без дати', [V], {contractDate: ''}), rej: kid('Знята', [Object.assign({}, V, {status: 'rejected'})]), old: kid('Давня', [ab('o', 'vacation', '2026-10-05', '2026-10-11')]),
      sch: kid('Школяр', [V], {loc: 'Школа 228', contractDate: ''}), sick: kid('Хвора', [ab('s', 'sick', '2026-12-07', '2026-12-18')]), pay: kid('Платня', [V, ab('v2', 'vacation', '2026-12-21', '2026-12-27')]), up: kid('Управлінська', [V], {loc: 'Манхетен (Благо)'}) };
    const att = {}; [['2026-12-14', ['one', 'two', 'chk', 'chk3', 'sick', 'up']], ['2026-12-15', ['two', 'chk', 'chk3', 'sick', 'up']], ['2026-12-16', ['chk3']]].forEach(([d, l]) => { att[d] = {}; l.forEach((k) => { att[d][k] = 'present'; }); });
    const am = rv.m({res: [{loc: 'Кругла', issues: ['знижки грудень: система 9000 ≠ Payment 4500 (дітей: 1 — Платня 9000/4500)', 'допи → Payment (відмітки листопад): немає рядка: Хтось']}]});
    const am2 = rv.m({res: [{loc: 'А', issues: ['знижки грудень: помилка — збій']}, {loc: 'Б', issues: ['знижки січень: система 9 ≠ Payment 1 (дітей: 2 — Хтось Один 5/1)']}, {loc: 'В', disc: [{month: 'грудень', error: '', kids: [{name: 'Я', sys: 1, pay: 2}]}, {month: 'січень', error: '', kids: [{name: 'Я', sys: 3, pay: 4}]}]}]});
    check('Звірка v7.815', 'помилка й неповний список — видно; два місяці однієї дитини — обидва', [am2.bad, am2.map['В|я'].map((x) => x.month + x.sys)], [['А (грудень): звірка не вдалася', 'Б (січень): показано 1 з 2 дітей'], ['грудень1', 'січень3']]);
    const rr = (a, m) => { const x = rv.r(kids, a, m.map || m, rv.f(new Date(2026, 11, 28))); return x.dis.map((q) => q.cid + ':' + q.a.id + ':' + q.key).sort(); };
    check('Спірні v7.815', 'табель від 2 днів, картка без суми / дати, Payment — на останній відсутності; перевірене мовчить до нової причини; школа, зняті, давні — ні; управління — так',
      [rr(att, am), rr(null, {}), rv.f(new Date(2027, 0, 3))], [['chk3:v:att3', 'date:v:nodate', 'fee:v:nofee', 'pay:v2:pay9000/4500', 'two:v:att2', 'up:v:att2'], ['date:v:nodate', 'fee:v:nofee'], '2026-12-01']);
    const fr = new Function(h1('_cardSaving') + h1('_cardFresher') + '\nvar _cardTouch = {}; return {s: _cardSaving, f: _cardFresher};')();
    const t0 = Date.now(), b0 = fr.f('a', t0), e1 = fr.s('a'), b1 = fr.f('a', t0 + 5); e1();
    check('Свіже збереження v7.815', 'відповідь, запитана до збереження, картку не затирає; запитана після — оновлює', [b0, b1, fr.f('a', t0), fr.f('a', Date.now() + 1000)], [false, true, true, false]);
  }
}

// ── v7.815: увесь файл розбирається; дати знятої відпустки прибираються з Payment ──
{
  let syn = ''; try { new Function(fs.readFileSync(SRC, 'utf8')); } catch (e) { syn = String(e); }
  check('Синтаксис файлу v7.815', 'crm_script.js розбирається цілком', syn, '');
  const run = (role, slots, clear, cells) => { const w = [], data = [[], [], [], ['Дитина А'].concat(cells)];
    const sh = {getDataRange: () => ({getValues: () => data}), getRange: (r, c) => ({setValue: (v) => w.push([r, c, v])})}, cfg = {getDataRange: () => ({getValues: () => [[], ['', '', 'Кругла', 'id', 'Payment']]})};
    const f = new Function('SpreadsheetApp', 'Utilities', 'CONFIG_SHEET_ID', 'trim', 'detectAbsenceCols', '_promoActor', '_roleKey', 'Logger', fn('writeAbsenceToPayment') + '\nreturn writeAbsenceToPayment;')(
      {openById: (id) => id === 'cfg' ? {getSheets: () => [cfg]} : {getSheetByName: () => sh, getSheets: () => [sh], getSpreadsheetTimeZone: () => 'x'}}, {formatDate: (d, z, q) => q === 'd' ? String(d.getDate()) : ('0' + (d.getMonth() + 1)).slice(-2) + '.' + String(d.getFullYear()).slice(-2)},
      'cfg', (x) => String(x == null ? '' : x).trim(), () => [1, 2, 3, 4], () => ({role}), (x) => x, {log: () => {}});
    const r = f({childName: 'Дитина А', loc: 'Кругла', slots, clear}); return [r.ok, w]; };
  check('Дати знятої відпустки v7.815', 'прибираємо лише точний збіг (і дату-клітинку); інші дати, літо 2026, чужа роль — без змін; запис — у порожню',
    [run('director', ['14-18.12.26', '24.12.26'], true, ['14-18.12.26', '1-5.12.26', new Date(2026, 11, 24), '']), run('cfo', ['6-10.07.26'], true, ['6-10.07.26', '', '', '']), run('vyhovatel', ['14-18.12.26'], true, ['14-18.12.26', '', '', '']), run('director', ['21-25.12.26'], false, ['14-18.12.26', '', '', ''])],
    [[true, [[4, 2, ''], [4, 4, '']]], [true, []], [false, []], [true, [[4, 3, '21-25.12.26']]]]);
}

// ── v7.808: EXPORT_OWNER=new — «Оплати-Рік» веде нова ──
{
  const run = (own) => { const st = {EXPORT_OWNER: own, D: 'А|Б'}, log = [];
    const PS = {getScriptProperties: () => ({getProperty: (k) => (k in st ? st[k] : null), setProperty: (k, v) => { st[k] = v; }, deleteProperty: (k) => { delete st[k]; }})};
    const stop = () => { log.push('читає'); throw new Error('далі'); };
    const f = new Function('PropertiesService', 'CacheService', 'LockService', '_aggregatePaymentsYearlyImpl', '_cacheBump', 'trim', '_nameFoldTight', '_subLocsOfHost', 'stop', `var PAY_YR_DIRTY = 'D', NEW_SYSTEM_URL = 'U';`
      + ['_ownerNew', '_ownerOff', '_aggregatePaymentsYearly__impl', 'refreshYearlyLoc', '_payYrFlush'].map(fn).join('\n') + `\nreturn {a: _aggregatePaymentsYearly__impl, r: function(){ try { return refreshYearlyLoc('А', {force: true}); } catch(e){ return {ok: 'далі'}; } }, f: _payYrFlush};`)(
      PS, {getScriptCache: () => ({get: () => null})}, {getScriptLock: () => ({tryLock: stop})}, () => { log.push('перезбір'); return {ok: true}; }, () => {}, (x) => String(x).trim(), String, () => [], stop);
    return [f.a().ok, f.r().ok, f.f(2).length, st.D, log.length]; };
  check('Один записувач v7.808: «Оплати-Рік»', '[перезбір, одна локація, оброблено з черги, черга, звернень]: old — як було; new — нічого не пишеться, черга ціла', [run('old'), run('new')], [[true, 'далі', 2, 'А|Б', 4], [false, false, 0, 'А|Б', 0]]);
}

// ── v7.809: invPaidNotify — «оплачено» для заявок, закритих новою ──
{
  const H = ['invoice_id', 'chat_id', 'message_id', 'статус', 'дата оплати', 'лог', 'bot_msg_id', 'thread_id'], d = (n) => { const x = new Date(Date.now() - n * 86400000); return [x.getDate(), x.getMonth() + 1].map((k) => ('0' + k).slice(-2)).join('.') + '.' + x.getFullYear(); };
  const V = [H, ['a', '-1', '11', 'оплачено', d(1), '', '', '5'], ['b', '-1', '12', 'оплачено', d(1), '', '77', ''], ['c', '-1', '13', 'розпізнано', '', '', '', ''], ['d', '-1', '14', 'оплачено', d(40), '', '', ''], ['e', '-1', '15', 'оплачено', d(1), 'оплачено→-1:9', '', ''], ['f', '', '', 'оплачено', d(1), '', '', '']];
  const mk = (auth, busy) => { const st = {}, sent = []; const f = new Function('PropertiesService', 'LockService', '_CURRENT_AUTH', '_bankCfo', '_invSheet', '_invPaidFromRow', '_invPaidCtx', '_invPaidTextFull', '_invScheduleFlush',
      [varLine('INV_ST'), "var INV_NOTIFY_MAX = 100, INV_NOTIFY_DAYS = 14;"].join('\n') + ['_invQueueRead', '_invQueuePaid', '_invNotifySkip', 'invPaidNotify'].map(fn).join('\n') + '\nreturn invPaidNotify;')(
      {getScriptProperties: () => ({getProperty: (k) => st[k] || null, setProperty: (k, v) => { st[k] = v; }})}, {getScriptLock: () => ({waitLock: () => { if (busy) throw 1; }, releaseLock: () => {}})}, auth, (id) => id === 1,
      () => ({getDataRange: () => ({getValues: () => V})}), (r, h) => ({dmy: r[h.indexOf('дата оплати')]}), () => ({}), () => 'ТЕКСТ', () => { sent.push(1); }); return {f, q: () => JSON.parse(st.INV_PAID_QUEUE || '[]')}; };
  const all = ['a', 'a', 'b', 'c', 'd', 'e', 'f', 'z'], x = mk({id: 1, t: 1}), dry = x.f({ids: all, dryRun: true}), dq = x.q().length, one = x.f({ids: all}), two = x.f({ids: ['a']});
  check('invPaidNotify v7.809', 'у чергу — лише оплачена, не надіслана, свіжа; пробний режим нічого не ставить; повтор — «вже в черзі»',
    [dry.queued, dq, one.queued, one.skipped.map((s) => s.id).join(''), x.q(), two.queued, two.skipped[0].why], [1, 0, 1, 'bcdefz', [{c: '-1', m: '11', t: 'ТЕКСТ', id: 'a', th: '5'}], 0, 'вже в черзі']);
  check('invPaidNotify v7.809: доступ і межі', 'без токена (навіть з actorId 1), не CFO — відмова; понад 100 чи порожньо — відмова; замок зайнятий — повторити',
    [mk(null).f({ids: ['a'], actorId: 1}).code, mk({id: 2}).f({ids: ['a']}).code, mk({id: 1}).f({ids: []}).ok, mk({id: 1}).f({ids: Array.from({length: 101}, (_, i) => 'i' + i)}).ok, mk({id: 1}, true).f({ids: ['a']}).code], ['PERM_DENIED', 'PERM_DENIED', false, false, 'TRY_AGAIN']);
}

// ── v7.814: після переходу нічні записи в «Клієнти» і звіт «Захист CFO» — лише нова ──
{
  const run = (v) => { const log = []; const f = new Function('_ownerNew', '_ownerOff', 'geocodeClients', 'syncMissingClientsFromPayments', 'PropertiesService',
      ['_nightlyGeocodeClients__impl', '_nightlySyncMissingKindergartens__impl', '_xProtPiggy'].map(fn).join('\n') + '\nreturn [_nightlyGeocodeClients__impl, _nightlySyncMissingKindergartens__impl, _xProtPiggy];')(
      (k) => v && k === 'EXPORT_OWNER', () => ({code: 'OWNER_NEW'}), () => { log.push('гео'); return {ok: true}; }, () => { log.push('картки'); return {ok: true}; }, {getScriptProperties: () => { log.push('звіт'); throw new Error('далі'); }});
    const r = f.map((x) => { try { const o = x(); return o ? o.code || 'працює' : 'тиша'; } catch (e) { return 'працює'; } }); return [r, log]; };
  check('перехід v7.814', 'EXPORT_OWNER=new: координати, чернетки карток і «Захист CFO» нічого не чіпають; =old — як було', [run(true), run(false)],
    [[['OWNER_NEW', 'OWNER_NEW', 'тиша'], []], [['працює', 'працює', 'працює'], ['гео', 'картки', 'звіт']]]);
}

// ── v7.829: примітки без зайвого, виняток відпустки, знижка записана вручну ──
{
  const f = new Function(['_noteManualDisc', '_noteDay', '_noteMoney', '_noteRound'].map(fn).join('\n') + '\nreturn _noteManualDisc;')();
  const L = {type: 'vacation', status: 'done', from: '2026-12-23', to: '2026-12-31', manualDisc: true, discYm: '2027-01', discSum: 4500};
  check('примітки v7.829: знижка, записана вручну', 'рядок з датами й сумою; скасована, без відмітки, битий JSON — нічого',
    [f(JSON.stringify([L])), f(JSON.stringify([Object.assign({}, L, {status: 'cancelled'}), Object.assign({}, L, {manualDisc: false})])), f('{')],
    [[{ym: '2027-01', sum: 4500, kind: 'vacation', text: 'знижка відпустка 23.12–31.12: −4 500'}], [], []]);
  check('примітки v7.829: 2027 як 2026', 'без рядків журналу; ціна місяця зі «Зміни суми»', {j: /var JL = \(opt\.journal === true\)/.test(fn('_notesPayment')), c: /_feeSegments\(contract\[nk\]/.test(fn('_notesPayment'))}, {j: true, c: true});
  const kp = new Function(fn('_absKeepManual') + '\nreturn _absKeepManual;')(), t1 = [{id: 'a'}, {id: 'b'}], t2 = [{id: 'a', manualDisc: false}], o1 = JSON.stringify([{id: 'a', manualDisc: true, discYm: '2027-01', discSum: 5}]);
  kp(t1, o1); kp(t2, o1);
  check('картка v7.829: відмітка ручної знижки', 'стара вкладка не стирає; явне false — знімає', [t1, t2], [[{id: 'a', manualDisc: true, discYm: '2027-01', discSum: 5}, {id: 'b'}], [{id: 'a', manualDisc: false}]]);
  check('картка v7.829: відмітка йде в рядок таблиці', 'після _absKeepManual рядок зібрано наново', /_absKeepManual\(data\.absences, _oldAbs\);[^\n]*\n\s*row\[16\] = JSON\.stringify\(data\.absences\);/.test(fn('saveClient')), true);
  const fx = new Function(['_fxCompose', '_fxCents', '_fxR2', '_fxNum'].map(fn).join('\n') + '\nreturn _fxCompose;')();
  check('формули v7.829: зайвих доданків немає', '«=20000-2000» при ціні 18 000 — не чіпаємо; звичайна знижка — як була',
    [fx([{val: 18000}], 18000, [{txt: '20000', val: 20000}, {txt: '-2000', val: -2000}]), fx([{val: 18000}, {val: -4500}], 13500, [{txt: '13500', val: 13500}]).formula], [null, '=18000-4500']);
  const run = (abs) => { const v = new Function('trim', '_vacContractISO', '_vacContractType', '_vacParseAbsences', 'determineTargetMonth', '_normNameVac', '_pad2v', '_vacIsSummerPeriod', '_vacMonthBreakdown', '_sickMonthBreakdown', '_sickKeepSplit',
      fn('_vacDiscForTarget') + '\nreturn _vacDiscForTarget;')((x) => x.trim(), (x) => x, () => 'standard', (x) => JSON.parse(x), (m, y) => ({month: m, year: y}), (x) => x, (x) => x, () => true, () => [{ym: '2026-12', y: 2026, m: 12, discount: 100}], () => [], () => false);
    const o = v([{'Локація': 'Л', 'ПІБ дитини': 'Х', 'Відсутності (JSON)': JSON.stringify(abs)}], 'Л', 2026, 12).discByNorm['Х']; return o ? o.discount : 0; };
  const a = {type: 'vacation', status: 'done', from: '2026-12-23', to: '2026-12-31'};
  check('відпустка v7.829: знижка записана вручну', 'manualDisc — нічна гарантія не віднімає вдруге; без відмітки — як було', [run([a]), run([Object.assign({manualDisc: true}, a)])], [100, 0]);
  const fe = fs.existsSync(path.join(__dirname, '..', '..', 'clients.html')) ? fs.readFileSync(path.join(__dirname, '..', '..', 'clients.html'), 'utf8') : '';
  check('виняток відпустки v7.829', 'Бігова, Preschool — у бекенді й дзеркалі фронту', [src.split("'сатурський лев'").length - 1, fe ? fe.split("'сатурський лев'").length - 1 : 1], [1, 1]);
}

if (!fs.existsSync(path.join(__dirname, '..', '..', 'activities.html'))){
console.log('\n' + pass + ' пройдено, ' + fail + ' з помилкою — ' + path.basename(SRC));
process.exit(fail ? 1 : 0);
}
