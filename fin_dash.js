// v7.654: фінансовий дашборд — розділ «💰 Фінанси» системи (index.html, view 'finance'). Лише CFO (id 1) і засновник;
// дані віддає сервер тільки їм (getFinDash за токеном сесії). Колишня окрема сторінка finance.html — перенаправлення сюди.
(function(){

'use strict';
var API = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec';
var SK = 'mkids_session';   // вхід — сесія системи
var MON = ['Січ','Лют','Бер','Кві','Тра','Чер','Лип','Сер','Вер','Жов','Лис','Гру'];
var MONF = ['січень','лютий','березень','квітень','травень','червень','липень','серпень','вересень','жовтень','листопад','грудень'];
// показники: індекси в масивах знімка pl [rev,exp,fund,opex,ebitda,kids], cf [cfIn,cash] (cash на дашборді не показується з v7.712)
var MET = [
  {k:'rev',    n:'Виручка',        src:'pl', i:0, money:1, sum:1},
  {k:'fund',   n:'Фонд ЗП',        src:'pl', i:2, money:1, sum:1, inv:1},
  {k:'opex',   n:'OPEX',           src:'pl', i:3, money:1, sum:1, inv:1},
  {k:'ebitda', n:'EBITDA',         src:'pl', i:4, money:1, sum:1},
  {k:'margin', n:'Маржа EBITDA',   pct:1},
  {k:'kids',   n:'Дітей',          src:'pl', i:5, avg:1}
];   // v7.712: «Залишок коштів» з CF прибрано — реальні залишки ПриватБанку в окремому блоці (лише CFO)
var MK = {}; MET.forEach(function(m){ MK[m.k] = m; });
// роки: одна послідовна гама (старші світліші), поточний — найтемніший
var YC = {2021:'#FAD7C3', 2022:'#F7B993', 2023:'#F59B66', 2024:'#F47F42', 2025:'#0C8E3A', 2026:'#D9561C'};
var D = null, S = {loc:'', y:0, m:0, per:'m', met:'rev', sort:'rev', dir:-1, hide:{}};
var NOW = new Date(), CY = NOW.getFullYear(), CM = NOW.getMonth();

function $(id){ return document.getElementById('fd-' + id); }
function sess(){ try { return JSON.parse(localStorage.getItem(SK) || 'null') || null; } catch(e){ return null; } }
function tok(){ var s = sess(); return (s && s.token) || ''; }
function allowed(){ var s = sess(), u = s && s.user; if (!u) return false; var r = String(u.role || '').toLowerCase().trim(); return !!(u.founder || u.ceo || r === 'founder' || r === 'ceo' || (r === 'cfo' && Number(u.id) === 1)); }   // v7.782: + CEO (без залишків банку)
function fmt(v, m){
  if (v == null || isNaN(v)) return '—';
  if (m && m.pct) return (Math.round(v * 10) / 10).toLocaleString('uk-UA') + '%';
  if (m && !m.money) return Math.round(v).toLocaleString('uk-UA');
  var a = Math.abs(v);
  if (a >= 1e6) return (v / 1e6).toLocaleString('uk-UA', {maximumFractionDigits:2}) + ' млн';
  if (a >= 1e4) return Math.round(v / 1e3).toLocaleString('uk-UA') + ' тис';
  return Math.round(v).toLocaleString('uk-UA');
}
function full(v){ return v == null ? '—' : Math.round(v).toLocaleString('uk-UA') + ' ₴'; }

function msg(t){ var b = $('body'), e = $('empty'); if (b) b.classList.add('hidden'); if (e){ e.textContent = t; e.classList.remove('hidden'); } }
async function load(){
  var t = tok(); if (!t || !allowed()){ msg('Розділ доступний лише CFO, CEO і засновнику.'); return; }
  msg('Завантаження…');
  try {
    var r = await fetch(API + '?action=getFinDash&token=' + encodeURIComponent(t), {redirect:'follow'});
    var j = await r.json();
    if (!j.ok){ msg(j.code === 'AUTH' ? 'Немає доступу або сесія завершилась — увійдіть у систему знову.' : (j.error || 'Помилка')); return; }
    D = prep(j);
    if (j.who === 'cfo' || j.who === 'founder'){ $('adm').classList.remove('hidden'); audit(); balLoad(); }   // v7.790: засновник = CFO (з кнопками)
    if (j.who !== 'cfo' && j.who !== 'founder'){ ['reb', 'balRef'].forEach(function(k){ var b = $(k); if (b) b.classList.add('hidden'); }); }
    if (!D.years.length){ D = null; msg(j.who === 'cfo' ? 'Знімок ще не зібрано — натисни «Зібрати знімок 2021–2026» нижче' : 'Знімок ще не зібрано'); return; }
    $('empty').classList.add('hidden'); $('body').classList.remove('hidden');
    init();
  } catch(e){ msg('Помилка зʼєднання'); }
}
// CFO: зібрати знімок по роках (кожен рік — окремий запит, файли лише читаються) і показати, що не зчиталось
async function rebuild(){
  var b = $('reb'), st = $('rebSt'); b.disabled = true;
  try {
    for (var y = 2021; y <= 2026; y++){
      st.textContent = 'Рік ' + y + '…';
      var r = await fetch(API, {method:'POST', redirect:'follow', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'finDashRebuild', years:[y], token:tok()})});
      var j = await r.json(); if (!j.ok){ st.textContent = 'Рік ' + y + ': ' + (j.error || 'помилка'); return; }
    }
    st.textContent = 'Готово'; await load();
  } catch(e){ st.textContent = 'Помилка зʼєднання'; }
  finally { b.disabled = false; }
}
async function audit(){
  try {
    var r = await fetch(API + '?action=finDashAudit&token=' + encodeURIComponent(tok()), {redirect:'follow'}), j = await r.json();
    if (!j.ok) return;
    var p = j.problems || [];
    if (!j.builtAt){ $('aud').innerHTML = ''; return; }   // знімка ще немає — таблиця порожня
    $('aud').innerHTML = '<thead><tr><th>Рік</th><th>Локація</th><th>Файл</th><th>Що не зчиталось</th></tr></thead><tbody>' +
      (p.length ? p.map(function(x){ return '<tr><td>' + x.year + '</td><td>' + esc(x.loc) + '</td><td>' + esc(x.file || '') + '</td><td>' + esc(x.problem) + '</td></tr>'; }).join('')
               : '<tr><td colspan="4">' + (j.builtAt ? 'Усе зчиталось' : 'Знімка ще немає') + '</td></tr>') + '</tbody>';
  } catch(e){}
}
// дані: L[loc][y] = {pl:[12][6], cf:[12][2]}; мережа = сума
function prep(j){
  var locs = {}, years = Object.keys(j.years || {}).map(Number).sort();
  years.forEach(function(y){
    var Y = j.years[y] || {}; Object.keys(Y.locs || {}).forEach(function(l){ (locs[l] = locs[l] || {})[y] = Y.locs[l]; });
  });
  return {raw:j, years:years, locs:locs, names:Object.keys(locs).sort(function(a, b){ return a.localeCompare(b, 'uk'); })};
}
// місяць має дані? (поточний рік — лише завершені місяці)
function done(y, m){ return y < CY || (y === CY && m < CM); }
function cell(loc, y, m, met){
  var L = D.locs[loc] && D.locs[loc][y]; if (!L || !done(y, m)) return null;
  if (met.k === 'margin') return null;
  var a = met.src === 'pl' ? (L.pl && L.pl[m]) : (L.cf && L.cf[m]);
  if (!a) return null;
  var v = a[met.i];
  if (v == null) return null;
  if (met.src === 'pl'){ var rev = L.pl[m][0]; if (!rev) return null; }   // місяць без виручки — немає даних
  return v;
}
// значення по локації або мережі за місяць / з початку року
function val(loc, y, m, met, per){
  if (met.k === 'margin'){ var r = val(loc, y, m, MK.rev, per), e = val(loc, y, m, MK.ebitda, per); return (r && e != null) ? e / r * 100 : null; }
  var locs = loc ? [loc] : D.names, ms = per === 'ytd' ? range(m) : [m], tot = null, cnt = 0;
  if (met.avg || met.last){
    if (met.last) ms = [m];
    var s = null, n = 0;
    ms.forEach(function(mm){ var x = null; locs.forEach(function(l){ var v = cell(l, y, mm, met); if (v != null) x = (x || 0) + v; }); if (x != null){ s = (s || 0) + x; n++; } });
    return s == null ? null : s / n;
  }
  ms.forEach(function(mm){ locs.forEach(function(l){ var v = cell(l, y, mm, met); if (v != null){ tot = (tot || 0) + v; cnt++; } }); });
  return tot;
}
function range(m){ var a = []; for (var i = 0; i <= m; i++) a.push(i); return a; }

function init(){
  var lo = $('loc'); lo.innerHTML = '<option value="">Уся мережа</option>' + D.names.map(function(n){ return '<option>' + esc(n) + '</option>'; }).join('');
  $('yr').innerHTML = D.years.slice().reverse().map(function(y){ return '<option>' + y + '</option>'; }).join('');
  $('mo').innerHTML = MONF.map(function(n, i){ return '<option value="' + i + '">' + n + '</option>'; }).join('');
  // за замовчуванням — останній завершений місяць
  S.y = CM === 0 ? CY - 1 : CY; S.m = CM === 0 ? 11 : CM - 1;
  if (D.years.indexOf(S.y) === -1){ S.y = D.years[D.years.length - 1]; S.m = 11; }
  $('yr').value = S.y; $('mo').value = S.m;
  $('built').textContent = D.raw.builtAt ? 'знімок ' + new Date(D.raw.builtAt).toLocaleString('uk-UA', {day:'2-digit', month:'2-digit', hour:'2-digit', minute:'2-digit'}) : '';
  render();
}
function esc(s){ return String(s).replace(/[&<>"]/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }
function render(){ tiles(); chart(); table(); }

function tiles(){
  var h = '';
  MET.forEach(function(m){
    var v = val(S.loc, S.y, S.m, m, S.per), p = val(S.loc, S.y - 1, S.m, m, S.per), d = '';
    if (v != null && p != null && p !== 0){
      var ch = m.pct ? v - p : (v - p) / Math.abs(p) * 100, good = m.inv ? ch < 0 : ch > 0, zero = Math.abs(ch) < 0.05;
      d = '<span class="' + (zero ? '' : good ? 'up' : 'dn') + '">' + (zero ? '=' : ch >= 0 ? '▲' : '▼') + ' ' + Math.abs(Math.round(ch * 10) / 10).toLocaleString('uk-UA') + (m.pct ? ' п.п.' : '%') + '</span> до ' + (S.y - 1) + ' (' + fmt(p, m) + ')';
    } else d = S.y - 1 + ': ' + fmt(p, m);
    h += '<div class="tile' + (S.met === m.k ? ' on' : '') + '" data-k="' + m.k + '"><div class="l">' + m.n + (m.avg && S.per === 'ytd' ? ' (середнє)' : '') + '</div><div class="v">' + fmt(v, m) + (m.money ? ' ₴' : '') + '</div><div class="d">' + d + '</div></div>';
  });
  $('tiles').innerHTML = h;
}

function chart(){
  var m = MK[S.met], nar = ($('chart').clientWidth || 900) < 600, W = nar ? 420 : 900, H = nar ? 280 : 300, pl = nar ? 46 : 56, pr = 10, pt = 10, pb = 26;
  $('chTitle').textContent = m.n + ' по місяцях — ' + (S.loc || 'уся мережа');
  var ser = D.years.map(function(y){ return {y:y, v:MON.map(function(_, i){ return val(S.loc, y, i, m, 'm'); })}; });
  var all = []; ser.forEach(function(s){ if (!S.hide[s.y]) s.v.forEach(function(x){ if (x != null) all.push(x); }); });
  var lo = Math.min(0, Math.min.apply(null, all.length ? all : [0])), hi = Math.max.apply(null, all.length ? all : [1]);
  if (hi === lo) hi = lo + 1;
  var step = nice((hi - lo) / 4); lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step) * step;
  var X = function(i){ return pl + (W - pl - pr) * i / 11; }, Y = function(v){ return pt + (H - pt - pb) * (1 - (v - lo) / (hi - lo)); };
  var g = '';
  for (var t = lo; t <= hi + 1e-9; t += step) g += '<line x1="' + pl + '" x2="' + (W - pr) + '" y1="' + Y(t) + '" y2="' + Y(t) + '" stroke="' + (t === 0 ? '#c9ced8' : '#eef0f3') + '"/><text x="' + (pl - 6) + '" y="' + (Y(t) + 4) + '" text-anchor="end" font-size="11" fill="#8a93a3">' + fmt(t, m) + '</text>';
  MON.forEach(function(n, i){ if (nar && i % 2) return; g += '<text x="' + X(i) + '" y="' + (H - 8) + '" text-anchor="middle" font-size="11" fill="#8a93a3">' + n + '</text>'; });
  ser.forEach(function(s){
    if (S.hide[s.y]) return;
    var d = '', pen = false, cur = s.y === S.y;
    s.v.forEach(function(v, i){ if (v == null){ pen = false; return; } d += (pen ? 'L' : 'M') + X(i).toFixed(1) + ' ' + Y(v).toFixed(1); pen = true; });
    g += '<path d="' + d + '" fill="none" stroke="' + YC[s.y] + '" stroke-width="' + (cur ? 3 : 2) + '" stroke-linejoin="round" stroke-linecap="round"/>';
    s.v.forEach(function(v, i){ if (v != null && (cur || i === S.m)) g += '<circle cx="' + X(i) + '" cy="' + Y(v) + '" r="' + (cur ? 4 : 3) + '" fill="' + YC[s.y] + '" stroke="#fff" stroke-width="2"/>'; });
  });
  g += '<line id="fd-xh" x1="0" x2="0" y1="' + pt + '" y2="' + (H - pb) + '" stroke="#8a93a3" stroke-dasharray="3 3" visibility="hidden"/>';
  g += '<rect x="' + pl + '" y="0" width="' + (W - pl - pr) + '" height="' + H + '" fill="transparent" id="fd-hit"/>';
  $('chart').innerHTML = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(m.n) + '">' + g + '</svg><div class="tip hidden" id="fd-tip"></div>';
  $('leg').innerHTML = D.years.map(function(y){ return '<span data-y="' + y + '" class="' + (S.hide[y] ? 'off' : '') + '"><i style="background:' + YC[y] + '"></i>' + y + '</span>'; }).join('');
  var svg = $('chart').querySelector('svg'), hit = $('hit'), tip = $('tip'), xh = $('xh');
  function move(ev){
    var r = svg.getBoundingClientRect(), x = (ev.touches ? ev.touches[0].clientX : ev.clientX) - r.left, sx = x / r.width * W;
    var i = Math.max(0, Math.min(11, Math.round((sx - pl) / (W - pl - pr) * 11)));
    xh.setAttribute('x1', X(i)); xh.setAttribute('x2', X(i)); xh.setAttribute('visibility', 'visible');
    var rows = ser.filter(function(s){ return !S.hide[s.y]; }).slice().reverse().map(function(s){ return '<div><span style="color:' + YC[s.y] + '">●</span> ' + s.y + ': ' + (m.money ? full(s.v[i]) : fmt(s.v[i], m)) + '</div>'; }).join('');
    tip.innerHTML = '<b>' + MONF[i] + '</b>' + rows; tip.classList.remove('hidden');
    tip.style.left = Math.max(70, Math.min(r.width - 70, X(i) / W * r.width)) + 'px'; tip.style.top = '20px';
  }
  hit.addEventListener('mousemove', move); hit.addEventListener('touchstart', move, {passive:true}); hit.addEventListener('touchmove', move, {passive:true});
  hit.addEventListener('mouseleave', function(){ tip.classList.add('hidden'); xh.setAttribute('visibility', 'hidden'); });
}
function nice(x){ var p = Math.pow(10, Math.floor(Math.log10(Math.abs(x) || 1))), f = x / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p; }

var COLS = [
  {k:'name', n:'Локація'},
  {k:'rev', n:'Виручка'}, {k:'revd', n:'Δ до мин. року', opt:1},
  {k:'fund', n:'Фонд ЗП', opt:1}, {k:'opex', n:'OPEX', opt:1},
  {k:'ebitda', n:'EBITDA'}, {k:'margin', n:'Маржа'},
  {k:'kids', n:'Дітей'}
];
function table(){
  $('tbTitle').textContent = 'Локації — ' + (S.per === 'ytd' ? 'січень–' + MONF[S.m] : MONF[S.m]) + ' ' + S.y;
  var rows = D.names.map(function(l){
    var r = {name:l};
    ['rev','fund','opex','ebitda','margin','kids'].forEach(function(k){ r[k] = val(l, S.y, S.m, MK[k], S.per); });
    var p = val(l, S.y - 1, S.m, MK.rev, S.per); r.revd = (r.rev != null && p) ? (r.rev - p) / Math.abs(p) * 100 : null;
    return r;
  }).filter(function(r){ return r.rev != null; });
  rows.sort(function(a, b){
    if (S.sort === 'name') return S.dir * a.name.localeCompare(b.name, 'uk');
    var x = a[S.sort], y = b[S.sort]; if (x == null) return 1; if (y == null) return -1; return S.dir * (x - y);
  });
  var tot = {name:'Уся мережа'}; ['rev','fund','opex','ebitda','margin','kids'].forEach(function(k){ tot[k] = val('', S.y, S.m, MK[k], S.per); });
  var pt = val('', S.y - 1, S.m, MK.rev, S.per); tot.revd = (tot.rev != null && pt) ? (tot.rev - pt) / Math.abs(pt) * 100 : null;
  function td(r, c){
    var v = r[c.k], cls = c.opt ? ' class="opt"' : '';
    if (c.k === 'name') return '<td>' + esc(v) + '</td>';
    if (c.k === 'revd') return '<td' + (c.opt ? ' class="opt ' : ' class="') + (v == null ? '' : v >= 0 ? 'up' : 'dn') + '">' + (v == null ? '—' : (v >= 0 ? '▲ ' : '▼ ') + Math.abs(Math.round(v)) + '%') + '</td>';
    if (c.k === 'margin') return '<td' + cls + '>' + fmt(v, {pct:1}) + '</td>';
    if (c.k === 'kids') return '<td' + cls + '>' + fmt(v, {}) + '</td>';
    return '<td' + cls + (c.k === 'ebitda' && v < 0 ? ' style="color:var(--bad)"' : '') + '>' + fmt(v, {money:1}) + '</td>';
  }
  $('tb').innerHTML = '<thead><tr>' + COLS.map(function(c){ return '<th data-k="' + c.k + '"' + (c.opt ? ' class="opt"' : '') + '>' + c.n + (S.sort === c.k ? (S.dir < 0 ? ' ↓' : ' ↑') : '') + '</th>'; }).join('') + '</tr></thead>' +
    '<tbody>' + rows.map(function(r){ return '<tr data-l="' + esc(r.name) + '"' + (r.name === S.loc ? ' class="sel"' : '') + '>' + COLS.map(function(c){ return td(r, c); }).join('') + '</tr>'; }).join('') + '</tbody>' +
    '<tfoot><tr data-l="">' + COLS.map(function(c){ return td(tot, c); }).join('') + '</tr></tfoot>';
  $('foot').textContent = 'Дані — вкладки PL і CF фінфайлів локацій (лише читання). Фонд ЗП = Labour + Taxes Labour; OPEX = усі витрати PL − фонд ЗП. Залишки на рахунках — ПриватБанк API (блок угорі, лише CFO). Поточний рік — лише завершені місяці. Польща й Управління не включені.';
}

// ═══ v7.712: залишки на рахунках (ПриватБанк API) — мережа → юрособа → локація → рахунок; CFO і засновник (перегляд) ═══
var BAL = null, BOPEN = {};
function money(v){ return v == null ? '' : (Math.round(v * 100) / 100).toLocaleString('uk-UA', {minimumFractionDigits:2, maximumFractionDigits:2}) + ' ₴'; }
function balCell(v, err, at, cur){
  if (err) return '<span class="w">⚠️ немає даних</span>' + (at ? ' <span class="tm">' + esc(at) + '</span>' : '');
  return '<b>' + (cur && cur !== 'UAH' ? (Math.round(v * 100) / 100).toLocaleString('uk-UA') + ' ' + esc(cur) : money(v)) + '</b>' + (at ? ' <span class="tm">' + esc(at) + '</span>' : '');
}
// ═══ v7.754: плитки (залишок, кредити, овердрафти, юрособи, локації) — клік відкриває дерево мережа → юрособа → локація → рахунок ═══
var BT = 'bal';   // активна плитка
function dash(v){ return v == null ? '—' : money(v); }
function realDate(d){ var m = String(d || '').match(/(\d{4})/); return !!m && Number(m[1]) > 1900; }   // банк віддає 01.01.1900 = дати немає
function bankOf(iban){ var m = String(iban || '').slice(4, 10); return m === '305299' ? 'ПриватБанк' : (m ? 'МФО ' + m : '—'); }
function r2(v){ return Math.round(v * 100) / 100; }
// усі рахунки пласким списком; kind — з бекенду (loan / interest / current)
function balAccs(){
  var out = [];
  (BAL.entities || []).forEach(function(E){ (E.locs || []).forEach(function(L){ (L.accounts || []).forEach(function(a){
    var o = {}; for (var k in a) o[k] = a[k];
    o.org = E.name; o.loc = L.loc; o.kind = a.kind || (a.credit ? 'loan' : 'current'); o.ok = !a.err && a.bal != null && (a.cur || 'UAH') === 'UAH';
    o.debt = (o.kind !== 'current' && o.ok && a.bal < 0) ? r2(-a.bal) : 0;
    o.used = (o.kind === 'current' && o.ok && a.bal < 0) ? r2(-a.bal) : 0;
    o.own = (o.kind === 'current' && o.ok && a.bal > 0) ? a.bal : 0;
    out.push(o);
  }); }); });
  return out;
}
function accLabel(a, withOrg){ return esc(a.iban) + (a.name ? ' · ' + esc(a.name) : '') + (withOrg ? ' <span class="tm">' + esc(a.org) + '</span>' : ''); }
function balCellA(a){ if (a.err) return '<span class="w">⚠️ немає даних</span>'; return balCell(a.bal, 0, '', a.cur); }
// панелі: рахунки, рівні дерева, колонки (v — число для суми; c — вміст клітинки рахунку)
function balPanels(A){
  var cash = A.filter(function(a){ return a.kind === 'current'; });
  var loans = A.filter(function(a){ return a.debt > 0; });
  var ods = A.filter(function(a){ return a.used > 0 || a.lim != null; });
  var mon = function(f){ return function(a){ var v = f(a); return v ? money(v) : '—'; }; };
  return {
    bal:{t:'Залишок на рахунках', accs:cash, lv:['org', 'loc'], cols:[{n:'Залишок', v:function(a){ return a.ok ? a.bal : null; }, c:balCellA, err:1}]},
    cred:{t:'Кредити', accs:loans, lv:['org', 'loc'], open:1, cols:[
      {n:'Банк', c:function(a){ return esc(bankOf(a.iban)); }},
      {n:'Тип', c:function(a){ return a.kind === 'loan' ? 'тіло' : 'відсотки'; }},
      {n:'Залишок боргу', v:function(a){ return a.kind === 'loan' ? a.debt : null; }, c:function(a){ return a.kind === 'loan' ? money(a.debt) : '—'; }},
      {n:'Відсотки до сплати', v:function(a){ return a.kind === 'interest' ? a.debt : null; }, c:function(a){ return a.kind === 'interest' ? money(a.debt) : '—'; }},
      {n:'Дата погашення', c:function(a){ return a.due ? esc(a.due) : realDate(a.close) ? esc(a.close) + ' <span class="tm">(закриття рахунку)</span>' : '—'; }}]},
    od:{t:'Овердрафти', accs:ods, lv:['org', 'loc'], open:1, cols:[
      {n:'Використано', v:function(a){ return a.used; }, c:function(a){ return money(a.used); }},
      {n:'Ліміт', v:function(a){ return a.lim; }, c:function(a){ return dash(a.lim); }, need:1},
      {n:'Доступно', v:function(a){ return a.lim != null ? r2(a.lim - a.used) : null; }, c:function(a){ return a.lim != null ? money(r2(a.lim - a.used)) : '—'; }, need:1}]},
    org:{t:'Юрособи', accs:A.filter(function(a){ return a.own || a.used || a.debt || a.err; }), lv:['org', 'loc'], cols:[
      {n:'Власні кошти', v:function(a){ return a.own; }, c:mon(function(a){ return a.own; })},
      {n:'Овердрафт', v:function(a){ return a.used; }, c:mon(function(a){ return a.used; })},
      {n:'Борг по кредитах', v:function(a){ return a.kind === 'loan' ? a.debt : 0; }, c:mon(function(a){ return a.kind === 'loan' ? a.debt : 0; })},
      {n:'Відсотки', v:function(a){ return a.kind === 'interest' ? a.debt : 0; }, c:mon(function(a){ return a.kind === 'interest' ? a.debt : 0; })}]},
    loc:{t:'Локації', accs:cash, lv:['loc', 'org'], cols:[
      {n:'Залишок', v:function(a){ return a.ok ? a.bal : null; }, c:balCellA, err:1},
      {n:'Овердрафт', v:function(a){ return a.used; }, c:mon(function(a){ return a.used; })}]}
  };
}
function grpSort(lv){ return function(x, y){ if (lv === 'loc'){ if (x.k === BANK_NOLOC) return 1; if (y.k === BANK_NOLOC) return -1; } return (y.w - x.w) || x.k.localeCompare(y.k, 'uk'); }; }
var BANK_NOLOC = '🏢 Без локації (офіс / службовий)';
// дерево: групи за рівнями lv, кожна — сума колонок; клік на рядок групи — розгорнути / згорнути
function balTree(P, key){
  var cols = P.cols, h = '<div class="scroll"><table class="tbl bal tree"><thead><tr><th>' + P.lv.map(function(l){ return l === 'org' ? 'Юрособа' : 'Локація'; }).join(' / ') + ' / рахунок</th>' +
    cols.map(function(c){ return '<th>' + c.n + '</th>'; }).join('') + '</tr></thead><tbody>';
  var sumOf = function(accs, c){ if (!c.v) return null; var s = null, e = 0; accs.forEach(function(a){ var v = c.v(a); if (c.err && a.err) e++; if (v != null && !isNaN(v)){ s = r2((s || 0) + v); } }); return {s:s, e:e}; };
  var cellSum = function(accs, c){ var r = sumOf(accs, c); if (!r) return ''; if (r.s == null || (r.s === 0 && !c.err && !r.e)) return c.need || r.s === 0 ? '—' : (r.e ? '<span class="w">⚠️ немає даних</span>' : '—');
    return '<b>' + money(r.s) + '</b>' + (r.e ? ' <span class="w">⚠️ ' + r.e + ' без даних</span>' : ''); };
  var walk = function(accs, depth, path){
    if (depth >= P.lv.length){
      accs.forEach(function(a){ h += '<tr class="a d' + depth + '"><td>' + accLabel(a, P.lv.indexOf('org') < 0) + (a.at ? ' <span class="tm">' + esc(a.at) + '</span>' : '') + '</td>' + cols.map(function(c){ return '<td class="t">' + c.c(a) + '</td>'; }).join('') + '</tr>'; });
      return;
    }
    var lv = P.lv[depth], G = {};
    accs.forEach(function(a){ var k = a[lv]; (G[k] = G[k] || {k:k, accs:[], w:0}).accs.push(a); });
    var c0 = cols.filter(function(c){ return c.v; })[0];
    Object.keys(G).forEach(function(k){ var g = G[k]; g.w = c0 ? Math.abs((sumOf(g.accs, c0) || {}).s || 0) : 0; });
    Object.keys(G).map(function(k){ return G[k]; }).sort(grpSort(lv)).forEach(function(g){
      var id = key + '|' + path + '|' + g.k, open = BOPEN[id] != null ? BOPEN[id] : !!P.open;
      h += '<tr class="g d' + depth + '" data-o="' + esc(id) + '"><td>' + (open ? '▾ ' : '▸ ') + esc(g.k) + ' <span class="tm">(' + g.accs.length + ' рах.)</span></td>' + cols.map(function(c){ return '<td class="t">' + cellSum(g.accs, c) + '</td>'; }).join('') + '</tr>';
      if (open) walk(g.accs, depth + 1, path + '|' + g.k);
    });
  };
  walk(P.accs, 0, '');
  h += '</tbody><tfoot><tr><td>Разом по мережі</td>' + cols.map(function(c){ return '<td class="t">' + cellSum(P.accs, c) + '</td>'; }).join('') + '</tr></tfoot></table></div>';
  return h;
}
function balRender(){
  var b = $('balBody'); if (!b) return;
  if (!BAL){ b.innerHTML = '<div class="note">Завантаження…</div>'; return; }
  if (!BAL.ok){ b.innerHTML = '<div class="note">' + esc(BAL.error || 'Помилка') + '</div>'; return; }
  if (BAL.empty){ b.innerHTML = '<div class="note">Залишків ще немає — натисни «🔄 Оновити залишки».</div>'; return; }
  $('balAt').textContent = BAL.at ? 'станом на ' + BAL.at : '';
  var A = balAccs(), P = balPanels(A), sum = function(f){ return r2(A.reduce(function(s, a){ return s + (f(a) || 0); }, 0)); };
  var own = sum(function(a){ return a.own; }), used = sum(function(a){ return a.used; }), body = sum(function(a){ return a.kind === 'loan' ? a.debt : 0; }), pct = sum(function(a){ return a.kind === 'interest' ? a.debt : 0; });
  var orgs = {}, locs = {}; A.forEach(function(a){ orgs[a.org] = 1; if (a.loc !== BANK_NOLOC) locs[a.loc] = 1; });
  var lims = A.filter(function(a){ return a.lim != null; }), limT = lims.length ? sum(function(a){ return a.lim; }) : null;
  var T = [
    {k:'bal', l:'Залишок на рахунках', v:money(BAL.total), d:'власні ' + money(own) + (BAL.errors ? ' · <span class="w">⚠️ ' + BAL.errors + ' без даних</span>' : '')},
    {k:'cred', l:'Кредити', v:money(body), d:'+ відсотки ' + money(pct) + ' · ' + P.cred.accs.length + ' рах.', bad:1},
    {k:'od', l:'Овердрафти', v:money(used), d:'використано · ліміт ' + dash(limT) + ' · ' + P.od.accs.length + ' рах.', bad:1},
    {k:'org', l:'Юрособи', v:String(Object.keys(orgs).length), d:'власні, овердрафт, кредити'},
    {k:'loc', l:'Локації', v:String(Object.keys(locs).length), d:'залишок і овердрафт по локаціях'}
  ];
  var h = '<div class="cr-tiles">' + T.map(function(t){ return '<div class="cr-t' + (BT === t.k ? ' on' : '') + '" data-t="' + t.k + '" role="button" tabindex="0"><div class="l">' + t.l + '</div><div class="v' + (t.bad ? ' dn' : '') + '">' + t.v + '</div><div class="d">' + t.d + '</div></div>'; }).join('') + '</div>';
  var cur = P[BT] || P.bal;
  h += '<div class="bar" style="margin:12px 0 6px"><h2 class="cr-h" style="margin:0">' + cur.t + '</h2><span class="sp"></span><button data-x="1">Розгорнути все</button><button data-x="0">Згорнути</button></div>';
  h += cur.accs.length ? balTree(cur, BT) : '<div class="note">' + (BT === 'cred' ? 'Кредитного боргу немає.' : BT === 'od' ? 'Використаного овердрафту немає.' : 'Немає рахунків.') + '</div>';
  var zero = A.filter(function(a){ return a.kind !== 'current' && a.ok && !a.debt; }).length, fields = BAL.fields || [];
  if (BT === 'cred' && zero) h += '<div class="note">Ще ' + zero + ' кредитних рахунків із нульовим залишком — не показано.</div>';
  var noDue = !A.some(function(a){ return a.due; });
  if (BT === 'cred' || BT === 'od' || BT === 'org') h += '<div class="note">Кредити — рахунки 20xx (тіло; 2068/2069 — нараховані відсотки) і 2607/2627 (відсотки за овердрафтом); борг — від\'ємний залишок рахунку. Овердрафт — від\'ємний залишок поточного рахунку. Власні кошти — лише додатні залишки поточних рахунків (UAH), без кредитних грошей.' +
    (limT == null || noDue ? ' API ПриватБанку (balance) не віддає ' + [limT == null ? 'ліміт овердрафту' : '', noDue ? 'дату погашення / наступного платежу' : ''].filter(Boolean).join(' і ') + ' — показано «—».' : '') +
    (fields.length ? ' <span class="tm">Поля банку: ' + esc(fields.join(', ')) + '</span>' : '') + '</div>';
  b.innerHTML = h;
}
// клік: плитка — відкрити її дерево; рядок групи — розгорнути / згорнути; кнопки — усе
function balClick(e){
  var t = e.target.closest('[data-t]'); if (t){ BT = t.dataset.t; balRender(); return; }
  var x = e.target.closest('button[data-x]'); if (x){ var P = balPanels(balAccs())[BT], on = x.dataset.x === '1'; balKeys(P, BT).forEach(function(k){ BOPEN[k] = on; }); balRender(); return; }
  var tr = e.target.closest('tr[data-o]'); if (!tr) return; var k = tr.dataset.o, P2 = balPanels(balAccs())[BT];
  BOPEN[k] = !(BOPEN[k] != null ? BOPEN[k] : !!(P2 && P2.open)); balRender();
}
function balKeys(P, key){
  var out = []; if (!P) return out;
  var walk = function(accs, depth, path){ if (depth >= P.lv.length) return; var G = {}; accs.forEach(function(a){ (G[a[P.lv[depth]]] = G[a[P.lv[depth]]] || []).push(a); });
    Object.keys(G).forEach(function(k){ out.push(key + '|' + path + '|' + k); walk(G[k], depth + 1, path + '|' + k); }); };
  walk(P.accs, 0, ''); return out;
}
async function balLoad(){
  $('bal').classList.remove('hidden'); BAL = null; balRender();
  try { var r = await fetch(API + '?action=getBankBalances&token=' + encodeURIComponent(tok()), {redirect:'follow'}); BAL = await r.json(); }
  catch(e){ BAL = {ok:false, error:'Помилка зʼєднання'}; }
  balRender();
}
async function balRefresh(){
  var btn = $('balRef'); btn.disabled = true; btn.textContent = '⏳ Запит до банку…';
  try {
    var r = await fetch(API, {method:'POST', redirect:'follow', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'bankBalancesRefresh', token:tok()})});
    var j = null; try { j = await r.json(); } catch(_p){}
    if (j && j.ok) BAL = j; else await balLoad();   // відповідь HTML (Apps Script POST) — перечитуємо
  } catch(e){ await balLoad(); }
  finally { btn.disabled = false; btn.textContent = '🔄 Оновити залишки'; balRender(); }
}

function bind(){
$('balRef').onclick = balRefresh;
$('balBody').onclick = balClick;
$('balBody').onkeydown = function(e){ if ((e.key === 'Enter' || e.key === ' ') && e.target.closest('[data-t]')){ e.preventDefault(); balClick(e); } };
$('reb').onclick = rebuild;
$('loc').onchange = function(){ S.loc = this.value; render(); };
$('yr').onchange = function(){ S.y = Number(this.value); render(); };
$('mo').onchange = function(){ S.m = Number(this.value); render(); };
$('per').onclick = function(e){ var b = e.target.closest('button'); if (!b) return; S.per = b.dataset.p; [].forEach.call(this.children, function(x){ x.classList.toggle('on', x === b); }); render(); };
$('tiles').onclick = function(e){ var t = e.target.closest('.tile'); if (!t) return; S.met = t.dataset.k; tiles(); chart(); };
$('leg').onclick = function(e){ var s = e.target.closest('span'); if (!s) return; var y = s.dataset.y; S.hide[y] = !S.hide[y]; chart(); };
$('tb').onclick = function(e){
  var th = e.target.closest('th'); if (th){ var k = th.dataset.k; if (S.sort === k) S.dir = -S.dir; else { S.sort = k; S.dir = k === 'name' ? 1 : -1; } table(); return; }
  var tr = e.target.closest('tr[data-l]'); if (!tr) return; S.loc = tr.dataset.l; $('loc').value = S.loc; render(); try { document.getElementById('finDash').scrollIntoView({behavior:'smooth'}); } catch(_s){}
};

}
var CSS = "#finDash{--bg:#f6f7f9;--card:#fff;--ink:#1d2330;--ink2:#5b6475;--mute:#8a93a3;--line:#e4e7ec;--acc:#1f5fbf;--good:#1a7f45;--bad:#c0392b}\n#finDash *{box-sizing:border-box}\n#finDash .hidden{display:none!important}\n#finDash .bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:12px}\n#finDash .bar select,#finDash .bar button{padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:#fff;font-size:14px}\n#finDash .seg{display:inline-flex;border:1px solid var(--line);border-radius:8px;overflow:hidden}\n#finDash .seg button{border:0;border-radius:0;background:#fff;padding:7px 10px;cursor:pointer}\n#finDash .seg button.on{background:var(--acc);color:#fff}\n#finDash .sp{flex:1}\n#finDash .meta{color:var(--mute);font-size:12px}\n#finDash .tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px;margin-bottom:14px}\n#finDash .tile{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;cursor:pointer}\n#finDash .tile.on{outline:2px solid var(--acc)}\n#finDash .tile .l{color:var(--ink2);font-size:12px}\n#finDash .tile .v{font-size:21px;font-weight:600;margin:4px 0 2px;white-space:nowrap}\n#finDash .tile .d{font-size:12px;color:var(--ink2)}\n#finDash .up{color:var(--good)}#finDash .dn{color:var(--bad)}\n#finDash .card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;margin-bottom:14px}\n#finDash .card h2{font-size:15px;margin:0 0 8px}\n#finDash .legend{display:flex;flex-wrap:wrap;gap:12px;font-size:12px;color:var(--ink2);margin:4px 0 6px}\n#finDash .legend i{display:inline-block;width:14px;height:3px;border-radius:2px;vertical-align:middle;margin-right:5px}\n#finDash .legend span{cursor:pointer}#finDash .legend span.off{opacity:.35}\n#finDash .chart{position:relative}\n#finDash .chart svg{display:block;width:100%;height:auto}\n#finDash .tip{position:absolute;pointer-events:none;background:#1d2330;color:#fff;font-size:12px;padding:6px 8px;border-radius:6px;white-space:nowrap;transform:translate(-50%,-100%);margin-top:-8px}\n#finDash .tbl{width:100%;border-collapse:collapse;font-size:13px}\n#finDash .tbl th,#finDash .tbl td{padding:7px 6px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}\n#finDash .tbl th:first-child,#finDash .tbl td:first-child{text-align:left}\n#finDash .tbl th{color:var(--ink2);font-weight:500;cursor:pointer;user-select:none;position:sticky;top:0;background:#fff}\n#finDash .tbl tbody tr{cursor:pointer}#finDash .tbl tbody tr:hover{background:#f2f5fb}\n#finDash .tbl tr.sel{background:#e8f0fc}\n#finDash .tbl tfoot td{font-weight:600}\n#finDash .scroll{overflow-x:auto}\n#finDash #fd-aud td,#finDash #fd-aud th{text-align:left;white-space:normal}\n#finDash .note{font-size:12px;color:var(--mute);margin-top:6px}\n#finDash .chip{display:inline-block;background:#eef2f8;border-radius:10px;padding:1px 8px;font-size:12px;color:var(--ink2)}\n@media (max-width:600px){#finDash .tile .v{font-size:18px}#finDash .tbl .opt{display:none}}\n#finDash{color:var(--ink);font-size:14px}\n#finDash h3.fd-h{font-size:18px;margin:0}\n#finDash .bal-tot{font-size:26px;font-weight:600;margin:2px 0 8px}\n#finDash .bal .t{white-space:nowrap}\n#finDash .bal tr.e td{font-weight:600}\n#finDash .bal tr.l td:first-child{padding-left:22px}\n#finDash .bal tr.a td{color:var(--ink2);font-size:12px}\n#finDash .bal tr.a td:first-child{padding-left:40px}\n#finDash .bal .w{color:#b26a00}\n#finDash .bal .tm{color:var(--mute);font-size:12px;font-weight:400}\n#finDash .cr-tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:10px;margin:14px 0 4px}\n#finDash .cr-t{border:1px solid var(--line);border-radius:10px;padding:10px;cursor:pointer;background:#fff;transition:background .15s}\n#finDash .cr-t:hover{background:#f2f5fb}\n#finDash .cr-t.on{outline:2px solid var(--acc);background:#eef4fd}\n#finDash .bal.tree tr.g{cursor:pointer}\n#finDash .bal.tree tr.g.d0 td{font-weight:600}\n#finDash .bal.tree tr.d1 td:first-child{padding-left:22px}\n#finDash .bal.tree tr.a.d1 td:first-child{padding-left:22px}\n#finDash .bal.tree tr.a.d2 td:first-child{padding-left:40px}\n#finDash .bal.tree tr.a td{color:var(--ink2);font-size:12px;cursor:default}\n#finDash .bar button{cursor:pointer}\n#finDash .cr-t .l{color:var(--ink2);font-size:12px}\n#finDash .cr-t .v{font-size:18px;font-weight:600;margin-top:3px;white-space:nowrap}\n#finDash .cr-t .d{font-size:12px;color:var(--mute)}\n#finDash .cr-h{font-size:15px;margin:16px 0 6px}\n#finDash .tbl.cr tbody tr{cursor:default}\n#finDash .fd-empty{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px;color:var(--ink2);margin-bottom:14px}";
var TPL = "<div id=\"finDash\">\n    <div class=\"bar\">\n      <h3 class=\"fd-h\">Фінанси мережі</h3>\n      <span class=\"sp\"></span>\n      <span class=\"meta\" id=\"fd-built\"></span>\n    </div>\n    <div class=\"card hidden\" id=\"fd-bal\">\n      <div class=\"bar\" style=\"margin-bottom:6px\"><h2 style=\"margin:0\">Залишок коштів на рахунках</h2><span class=\"sp\"></span><span class=\"meta\" id=\"fd-balAt\"></span><button id=\"fd-balRef\">🔄 Оновити залишки</button></div>\n      <div id=\"fd-balBody\"></div>\n      <div class=\"note\">ПриватБанк API (balance), оновлюється разом із нічною випискою. Клік на плитку — її розріз; клік на юрособу / локацію — розгорнути до рахунків.</div>\n    </div>\n    <div class=\"fd-empty hidden\" id=\"fd-empty\"></div>\n    <div id=\"fd-body\">\n    <div class=\"bar\">\n      <select id=\"fd-loc\"></select>\n      <select id=\"fd-yr\"></select>\n      <select id=\"fd-mo\"></select>\n      <div class=\"seg\" id=\"fd-per\"><button data-p=\"m\" class=\"on\">Місяць</button><button data-p=\"ytd\">З початку року</button></div>\n    </div>\n    <div class=\"tiles\" id=\"fd-tiles\"></div>\n    <div class=\"card\">\n      <h2 id=\"fd-chTitle\">Виручка по місяцях</h2>\n      <div class=\"legend\" id=\"fd-leg\"></div>\n      <div class=\"chart\" id=\"fd-chart\"></div>\n      <div class=\"note\">Клік на плитку — показник на графіку. Клік на рік у легенді — сховати / показати.</div>\n    </div>\n    <div class=\"card\">\n      <h2 id=\"fd-tbTitle\">Локації</h2>\n      <div class=\"scroll\"><table class=\"tbl\" id=\"fd-tb\"></table></div>\n      <div class=\"note\" id=\"fd-tbNote\">Клік на рядок — показники локації. Клік на заголовок — сортування.</div>\n    </div>\n    <div class=\"note\" id=\"fd-foot\"></div>\n    </div>\n    <div class=\"card hidden\" id=\"fd-adm\" style=\"margin-top:14px\">\n      <h2>Знімок (лише CFO)</h2>\n      <div class=\"bar\"><button id=\"fd-reb\">Зібрати знімок 2021–2026</button><span class=\"meta\" id=\"fd-rebSt\"></span></div>\n      <div class=\"scroll\"><table class=\"tbl\" id=\"fd-aud\"></table></div>\n    </div>\n  </div>";
var _rz; window.addEventListener('resize', function(){ clearTimeout(_rz); _rz = setTimeout(function(){ if (D && $('chart')) chart(); }, 200); });
window.finDashAllowed = allowed;
window.renderFinance = function(el){ D = null; el.innerHTML = '<style>' + CSS + '</style>' + TPL; bind(); load(); };
})();
