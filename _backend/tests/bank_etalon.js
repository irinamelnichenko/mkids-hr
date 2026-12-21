#!/usr/bin/env node
// v7.559: звірка живого списку боржників бота з еталоном CFO (fixtures_bank_etalon_*.json).
// Запуск: curl …?action=bankGroupsPreview&loc=Осокорки&kinds=debt | node _backend/tests/bank_etalon.js [еталон.json]
// Вихід 1, якщо є розбіжності (дитина, позиція або сума).
'use strict';
const fs = require('fs'), path = require('path');
// v7.606: --offline — без сервера: знімок входів (fixtures_bank_input_osokorky_1127.json: рядки «Оплати-Рік», картки, відкладені, поправки CFO)
//   проганяється через ТІ САМІ функції з crm_script.js (_bankKidsFromRows → _bankDebtorsCalc / _bankEntryCalc → _bankDebtorsTexts) і
//   звіряється з тим, що бот показав 27.11 (fixtures_bank_etalon_osokorky_1127.json). Так predeploy ловить будь-яку зміну логіки боржників.
//   Еталон CFO 18.11 (fixtures_bank_etalon_osokorky.json) — для живої звірки: з 18.11 батьки доплатили (Пархоменко, Пєший, Герасимчук, Лінник…).
const OFF = process.argv.indexOf('--offline') >= 0, args = process.argv.slice(2).filter((a) => a !== '--offline');
const ET = JSON.parse(fs.readFileSync(args[0] || path.join(__dirname, OFF ? 'fixtures_bank_etalon_osokorky_1127.json' : 'fixtures_bank_etalon_osokorky.json'), 'utf8'));
const pv = OFF ? (function(){
  const B = require('./_bankload.js')(args[1]);
  const I = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures_bank_input_osokorky_1127.json'), 'utf8'));
  const KF = B._bankKidsFromRows(I.rows, I.month), kids = Object.keys(KF.by).map((k) => KF.by[k]);
  I.net.forEach((x) => { const k = KF.by[B._dopAnKid(x.name)]; if (k){ k.net = x.net; k.marks = x.marks; } });
  const debtors = B._bankHoldFilter(B._bankDebtorsCalc(kids, {}), I.hold);
  const entries = B._bankHoldFilter(B._bankEntryCalc(I.cards, KF.facts, I.year, I.today, I.entryAdj), I.hold);
  const texts = B._bankDebtorsTexts(ET.loc, I.monthName, debtors, entries, I.dayLabel, I.prevMonth);
  return {locs: {[ET.loc]: {texts: {debt: texts}}}};
})() : JSON.parse(fs.readFileSync(0, 'utf8'));
const txt = ((pv.locs || {})[ET.loc] || {}).texts.debt.join('\n');
const num = (s) => Number(String(s).replace(/[^\d]/g, ''));
const html = (s) => s.replace(/<[^>]+>/g, '').replace(/&#39;|&apos;/g, "'").replace(/&amp;/g, '&');
const bot = {}; let cur = null, block = '';
const KIND = {навчання: 'navch', допи: 'dop', харчування: 'harch', вступний: 'entry'};
txt.split('\n').map(html).forEach((l) => {
  // v7.742: стовпчиком — «N. ПІБ   38 440», під ним «   навчання   27 500»
  const top = /^\d+\.\s+(.+?)\s{2,}(\d{1,3}(?: \d{3})*)$/.exec(l);
  if (top){ cur = bot[top[1]] = {name: top[1]}; return; }
  const part = /^\s{3,}(навчання|допи|харчування|вступний)\s+(\d{1,3}(?: \d{3})*)$/.exec(l);
  if (part && cur){ cur[KIND[part[1]]] = num(part[2]); return; }
  // v7.740: «N. ПІБ — 38 440 ₴ (навчання 27 500 + допи 10 940)» / «(навчання)»
  const one = /^\d+\.\s+(.+?)\s+—\s+([\d ]+)\s*₴\s*\((.+)\)$/.exec(l);
  if (one){ cur = bot[one[1]] = {name: one[1]}; const parts = one[3].split(' + ');
    if (parts.length === 1 && KIND[parts[0].trim()]) cur[KIND[parts[0].trim()]] = num(one[2]);
    else parts.forEach((q) => { const m = /^(навчання|допи|харчування|вступний)\s+([\d ]+)/.exec(q.trim()); if (m) cur[KIND[m[1]]] = num(m[2]); });
    return; }
  if (/^Винні за кілька/.test(l)) block = 'multi'; else if (/^Тільки навчання/.test(l)) block = 'navch'; else if (/^Тільки допи/.test(l)) block = 'dop'; else if (/^Тільки вступний/.test(l)) block = 'entry';
  const pos = /^\s{2}(навчання|допи|вступний)\s+([\d ]+)/.exec(l);
  if (pos && cur){ cur[{навчання: 'navch', допи: 'dop', вступний: 'entry'}[pos[1]]] = num(pos[2]); return; }
  const kid = /^(\S.*?\S)\s{2,}([\d ]+?)(?:\s{2}\(.*\))?$/.exec(l);
  if (kid && block){ cur = bot[kid[1]] = {name: kid[1]}; if (block !== 'multi') cur[block] = num(kid[2]); }
});
const key = (n) => n.toLowerCase().replace(/[’ʼ`']/g, "'");
// v7.755: довгі ПІБ бот скорочує до «Прізвище І.» (понад 18 символів) — еталон зводимо так само
const shortN = (n) => { n = String(n).trim().replace(/\s+/g, ' '); if (n.length <= 18) return n; const w = n.split(' '); return w.length >= 2 ? w[0] + ' ' + w[1].charAt(0).toUpperCase() + '.' : n.slice(0, 17) + '…'; };
const E = {}; ET.kids.forEach((k) => { E[key(shortN(k.name))] = k; });
const B = {}; Object.values(bot).forEach((k) => { B[key(k.name)] = k; });
const diffs = [];
new Set(Object.keys(E).concat(Object.keys(B))).forEach((k) => {
  const e = E[k] || {}, b = B[k] || {};
  ['navch', 'dop', 'entry'].forEach((f) => { if ((e[f] || 0) !== (b[f] || 0)) diffs.push({name: (E[k] || B[k]).name, item: f, etalon: e[f] || 0, bot: b[f] || 0}); });
});
const tot = Object.values(B).reduce((a, k) => a + (k.navch || 0) + (k.dop || 0) + (k.entry || 0), 0);
console.log(JSON.stringify({etalonTotal: ET.total, botTotal: tot, diffs}, null, 1));
process.exit(diffs.length ? 1 : 0);
