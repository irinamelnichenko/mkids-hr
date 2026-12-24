// v7.782: CEO (Миронюк К.) — бачить усе, що CFO, по всій мережі, КРІМ залишків на банківських рахунках; права запису — як були.
//   Сесію CEO переводимо на роль 'cfo' з ознакою ceo:true (сторінки показують усе, як CFO). Бекенд для записів бачить справжню роль
//   CEO; дії лише для CFO (банк, звірка/автовнесення, рахунки, акції, готівка, службові) тут не відправляємо, бекенд теж відхиляє.
(function(){
  var SK = 'mkids_session';
  var DENY = /^(bank|rc[A-Z]|reconcile(Apply|Undo|Auto)|salaryReconcile(Apply|Undo)|opx|opexAuto|catPay|catRule|invoice|inv[A-Z]|promo|cash|setUser|createUser|updateUser(?!Password)|deleteUser|resetPassword|finDash|trig|tg|setLocPayment|patchClient|mergeClient|migrate|purge|cleanup|dedup|normalize|remap|pay27|notesEntries|setToggle|setProp|cfoNotify|getBankBalances$)/;
  function rd(){ try { return JSON.parse(localStorage.getItem(SK) || 'null'); } catch(e){ return null; } }
  try { var s = rd(); if (s && s.user && String(s.user.role || '').toLowerCase().trim() === 'ceo'){ s.user.ceo = true; s.user.role = 'cfo'; localStorage.setItem(SK, JSON.stringify(s)); } } catch(e){}
  function isCeo(){ var s = rd(); return !!(s && s.user && s.user.ceo); }
  window.mkidsIsCeo = isCeo;
  // підпис у шапці: сторінки показують роль 'cfo' → для CEO пишемо «CEO»
  function lbl(){ if (!isCeo()) return; var n = document.getElementById('uName'); if (n && n.textContent.trim() === 'CFO') n.textContent = 'CEO'; }
  function watchLbl(){ lbl(); var n = document.getElementById('uName'); if (n && window.MutationObserver) new MutationObserver(lbl).observe(n, {childList:true, characterData:true, subtree:true}); }
  if (isCeo()){ if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', watchLbl); else watchLbl(); }
  var _f = window.fetch;
  if (typeof _f !== 'function') return;
  window.fetch = function(input, init){
    try {
      var url = (typeof input === 'string') ? input : (input && input.url) || '';
      if (url.indexOf('script.google.com') >= 0 && isCeo()){
        var m = ((init && init.method) || 'GET').toUpperCase(), a = '';
        if (m === 'POST'){ var b = null; try { b = JSON.parse((init && init.body) || 'null'); } catch(_e){} a = String((b && b.action) || ''); if (/^get/i.test(a) && a !== 'getBankBalances') a = ''; }
        else { var mm = /[?&]action=([^&]+)/.exec(url); a = mm ? decodeURIComponent(mm[1]) : ''; if (!/^(bank(Fetch|Ingest|Token|Balances)|getBankBalances$|run|sync|import|merge|purge|refresh|send|tg)/.test(a)) a = ''; }
        if (a && DENY.test(a)) return Promise.resolve(new Response(JSON.stringify({ok:false, code:'PERM_DENIED', error:a === 'getBankBalances' ? 'Залишки на банківських рахунках — лише CFO' : 'Немає права для CEO (лише CFO)'}), {status:200, headers:{'Content-Type':'application/json'}}));
      }
    } catch(_e){}
    return _f.apply(this, arguments);
  };
})();
// v7.516: КІЛЬКА ЛОКАЦІЙ КОРИСТУВАЧА (директор / медсестра «Кар'єрна, Школа Кар'єрна») — активна локація + перемикач.
//   «Користувачі» → «Локація» через кому. У сесії: user.locs — усі, user.loc — АКТИВНА (з нею працюють усі сторінки,
//   як з однією локацією). Вибір пам'ятається в mkids_active_loc (за id користувача) і переживає перезахід.
//   Підключати в <head> ДО скриптів сторінки: сесію нормалізуємо до того, як сторінка її прочитає.
(function(){
  var SK = 'mkids_session', AK = 'mkids_active_loc';
  var NET = ['hr','cfo','ceo','cco','rnd_director','hr_trainer','legal','cmo','founder','coo'];
  function rd(k){ try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch(e){ return null; } }
  function wr(k, v){ try { localStorage.setItem(k, JSON.stringify(v)); } catch(e){} }
  function split(s){ return String(s || '').split(/\s*[,;]\s*/).map(function(x){ return x.trim(); }).filter(Boolean); }
  function locsOf(u){
    if (!u || NET.indexOf(String(u.role || '').toLowerCase()) >= 0) return [];
    var a = Array.isArray(u.locs) && u.locs.length ? u.locs.slice() : split(u.loc);
    return a.length > 1 ? a : [];
  }
  function activeFor(u, locs){
    var a = rd(AK), want = a && String(a.id) === String(u.id) ? a.loc : '';
    if (locs.indexOf(want) >= 0) return want;
    return locs.indexOf(u.loc) >= 0 ? u.loc : locs[0];
  }
  // Нормалізує об'єкт користувача (локації через кому → locs, loc = активна). Повертає true, якщо щось змінив.
  function norm(u){
    var locs = locsOf(u); if (!locs.length) return false;
    var act = activeFor(u, locs), ch = !Array.isArray(u.locs) || u.locs.join('|') !== locs.join('|') || u.loc !== act;
    u.locs = locs; u.loc = act; return ch;
  }
  var s = rd(SK);
  if (s && s.user && norm(s.user)) wr(SK, s);

  window.mkidsNormUserLocs = norm;
  window.mkidsUserLocs = function(){ var x = rd(SK); return x && x.user ? locsOf(x.user) : []; };
  window.mkidsSetActiveLoc = function(loc){
    var x = rd(SK); if (!x || !x.user) return;
    var locs = locsOf(x.user); if (locs.indexOf(loc) < 0) return;
    wr(AK, {id:x.user.id, loc:loc}); x.user.locs = locs; x.user.loc = loc; wr(SK, x);
    location.reload();
  };

  function ui(){
    var x = rd(SK), locs = x && x.user ? locsOf(x.user) : [];
    var host = document.getElementById('uLoc');
    var old = document.getElementById('mkLocSw');
    if (!locs.length || !host){ if (old) old.remove(); return; }
    if (old) return;
    var sel = document.createElement('select');
    sel.id = 'mkLocSw'; sel.title = 'Ваші локації — перемкнути';
    sel.style.cssText = 'max-width:100%;margin-top:2px;padding:2px 4px;border:1px solid rgba(127,127,127,.45);border-radius:6px;font:inherit;font-size:12px;background:transparent;color:inherit;cursor:pointer';
    locs.forEach(function(l){ var o = document.createElement('option'); o.value = l; o.textContent = '📍 ' + l; if (l === x.user.loc) o.selected = true; sel.appendChild(o); });
    ['click','mousedown','touchstart'].forEach(function(ev){ sel.addEventListener(ev, function(e){ e.stopPropagation(); }); });
    sel.addEventListener('change', function(){ window.mkidsSetActiveLoc(sel.value); });
    host.style.display = 'none';
    host.parentNode.insertBefore(sel, host.nextSibling);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', ui); else ui();
  // сторінка може показати шапку пізніше (після входу) — перевіряємо ще кілька разів
  var n = 0, t = setInterval(function(){ ui(); if (++n > 20) clearInterval(t); }, 1500);
  window.mkidsLocSwitchUi = ui;
})();

// v7.656: лічильник «Залишилось рознести» біля «💳 Звірка платежів» (лише CFO; кеш у вкладці 3 хв)
(function(){
  var URL = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec';
  function sess(){ try { return JSON.parse(localStorage.getItem('mkids_session') || 'null'); } catch(e){ return null; } }
  function paint(n){
    var nav = document.getElementById('navReconcile'); if (!nav) return;
    var b = document.getElementById('navReconcileBadge');
    if (!b){ b = document.createElement('span'); b.id = 'navReconcileBadge'; b.title = 'Залишилось рознести';
      b.style.cssText = 'margin-left:6px;background:#ef4444;color:#fff;border-radius:10px;padding:0 7px;font-size:11px;font-weight:700;line-height:18px;display:inline-block'; nav.appendChild(b); }
    n = Number(n) || 0; b.textContent = n > 99 ? '99+' : String(n); b.style.display = n > 0 ? 'inline-block' : 'none';
  }
  window.mkidsRcBadge = paint;
  function run(){
    var s = sess(), u = s && s.user; if (!u || String(u.role || '').toLowerCase() !== 'cfo' || !document.getElementById('navReconcile')) return;
    try { var c = JSON.parse(sessionStorage.getItem('rc_pend_cnt') || 'null'); if (c && Date.now() - c.at < 180000){ paint(c.n); return; } } catch(e){}
    fetch(URL + '?action=getRcPendingCount&actorId=' + encodeURIComponent(u.id || '') + (s.token ? '&token=' + encodeURIComponent(s.token) : ''), {redirect:'follow'})
      .then(function(r){ return r.json(); }).then(function(j){ if (!j || !j.ok) return;
        try { sessionStorage.setItem('rc_pend_cnt', JSON.stringify({n:j.n, at:Date.now()})); } catch(e){} paint(j.n); }).catch(function(){});
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', run); else run();
})();

// v7.724: getLocations — кеш у браузері (30 хв, як на сервері) + одне спільне очікування для паралельних викликів
//   (сторінки викликали його до 29 разів → сплески «Забагато одночасних викликів»). ?nocache=1 — повз кеш;
//   POST із дією про локації (реєстрація / картка / реквізити) кеш скидає.
(function(){
  if (!window.fetch || window.__mkLocCache) return; window.__mkLocCache = 1;
  var KEY = 'mkids_getloc_cache', TTL = 30 * 60 * 1000, _of = window.fetch.bind(window), inflight = {};
  function uid(){ try { var s = JSON.parse(localStorage.getItem('mkids_session') || 'null'); return (s && s.user && s.user.id) || ''; } catch(e){ return ''; } }
  function norm(u){ return String(u).replace(/([?&])(token|_|t|ts|cb)=[^&]*/g, '$1').replace(/[?&]+$/, ''); }
  function rd(){ try { return JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch(e){ return {}; } }
  function mk(txt){ return new Response(txt, {status:200, headers:{'Content-Type':'application/json'}}); }
  window.mkidsLocCacheClear = function(){ try { localStorage.removeItem(KEY); } catch(e){} };
  window.fetch = function(input, init){
    try {
      var url = typeof input === 'string' ? input : (input && input.url) || '';
      var m = String((init && init.method) || 'GET').toUpperCase();
      if (m === 'POST' && init && typeof init.body === 'string' && /"action"\s*:\s*"[^"]*(loc|Loc|requisit|Requisit)/.test(init.body)) window.mkidsLocCacheClear();
      if (m === 'GET' && /[?&]action=getLocations(&|$)/.test(url) && !/[?&]nocache=1/.test(url)){
        var k = uid() + '|' + norm(url), c = rd()[k];
        if (c && Date.now() - c.at < TTL) return Promise.resolve(mk(c.t));
        if (inflight[k]) return inflight[k].then(mk);
        inflight[k] = _of(input, init).then(function(r){ return r.text().then(function(t){
          try { var j = JSON.parse(t); if (j && j.ok){ var all = rd(); all[k] = {at:Date.now(), t:t}; localStorage.setItem(KEY, JSON.stringify(all)); } } catch(e){}
          return t; }); });
        var p = inflight[k]; p.then(function(){ delete inflight[k]; }, function(){ delete inflight[k]; });
        return p.then(mk);
      }
    } catch(e){}
    return _of(input, init);
  };
})();

// v7.764: пункт меню «⚖️ ГХЗД» — CFO, власник, директор; інші (юрист ГХЗД) — за відповіддю ghzdMe (кеш на добу).
(function(){
  var X = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec', CK = 'mkids_ghzd_me';
  function ses(){ try { return JSON.parse(localStorage.getItem('mkids_session') || 'null') || {}; } catch(e){ return {}; } }
  function put(show){
    var ref = document.getElementById('navPromos'); if (!ref || !ref.parentNode) return;
    var el = document.getElementById('navGhzd');
    if (!el){ el = document.createElement('div'); el.className = 'nav-item'; el.id = 'navGhzd'; el.innerHTML = '<span class="ni">⚖️</span> ГХЗД';
      el.onclick = function(){ window.location.href = 'ghzd.html'; }; ref.parentNode.insertBefore(el, ref.nextSibling); }
    el.style.display = show ? '' : 'none';
  }
  function run(){
    var s = ses(), u = s.user || {}, r = String(u.role || '').toLowerCase().trim();
    if (!u.id) return;
    if (r === 'cfo' || r === 'founder' || u.founder || r === 'director'){ put(true); return; }
    if (['legal','ceo','cco','cmo','hr','hr_trainer','rnd_director'].indexOf(r) < 0) return;
    var c = null; try { c = JSON.parse(localStorage.getItem(CK) || 'null'); } catch(e){}
    if (c && String(c.id) === String(u.id) && Date.now() - c.at < 86400000){ put(!!c.role); return; }
    fetch(X + '?action=ghzdMe&actorId=' + encodeURIComponent(u.id) + '&token=' + encodeURIComponent(s.token || ''), {redirect:'follow'}).then(function(x){ return x.json(); }).then(function(j){
      var role = j && j.ok ? j.role || '' : ''; try { localStorage.setItem(CK, JSON.stringify({id:u.id, at:Date.now(), role:role})); } catch(e){} put(!!role); }).catch(function(){});
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', run); else run();
  window.addEventListener('load', function(){ setTimeout(run, 700); });
})();

// v7.758: JS-помилки браузера → аркуш CRM «Помилки» (бекенд logClientError, без входу). Раз на текст за сесію сторінки, ≤ 10 на завантаження.
(function(){
  var U = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec?action=logClientError';
  var sent = {}, left = 10, VER = '7.783';
  function user(){ try { var s = JSON.parse(localStorage.getItem('mkids_session') || 'null'); return (s && s.user) || {}; } catch(e){ return {}; } }
  function send(msg, src, line, col, stack){
    try {
      msg = String(msg || ''); if (!msg || left <= 0) return;
      if (/^Script error\.?$/.test(msg) && !src) return;   // чужі скрипти без деталей
      var k = msg + '|' + src + '|' + line; if (sent[k]) return; sent[k] = 1; left--;
      var u = user(), b = JSON.stringify({page:location.pathname.split('/').pop() + location.search.slice(0, 60), msg:msg.slice(0, 500), src:String(src || '').split('/').pop().slice(0, 200),
        line:line || 0, col:col || 0, stack:String(stack || '').slice(0, 1500), actorId:u.id || '', role:u.role || '', ver:VER, ua:navigator.userAgent.slice(0, 200)});
      fetch(U, {method:'POST', mode:'no-cors', keepalive:true, headers:{'Content-Type':'text/plain;charset=utf-8'}, body:b}).catch(function(){});
    } catch(e){}
  }
  window.addEventListener('error', function(ev){ if (ev && ev.message) send(ev.message, ev.filename, ev.lineno, ev.colno, ev.error && ev.error.stack); });
  window.addEventListener('unhandledrejection', function(ev){ var r = ev && ev.reason; send('Promise: ' + (r && r.message || String(r)), '', 0, 0, r && r.stack); });
  window.mkidsReportError = send;
})();

// v7.797: ПЕРЕХІД — «лише читання». Бекенд відхиляє записи з code MOVED; тут — банер з адресою нової і перемикач у меню (лише CFO, id 1).
//   У новій системі (vercel.app, фронт імпортовано звідси) не діє.
(function(){
  if (!window.fetch || window.__mkMoved || /(^|\.)vercel\.app$/.test(location.hostname)) return; window.__mkMoved = 1;
  var X = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec';
  var CK = 'mkids_sys_mode', DEF = 'https://mkids-system.vercel.app', _of = window.fetch.bind(window), mode = {on:false, url:DEF}, last = 0;
  function ses(){ try { return JSON.parse(localStorage.getItem('mkids_session') || 'null') || {}; } catch(e){ return {}; } }
  function isCfo(){ var u = ses().user || {}; return Number(u.id) === 1 && String(u.role || '').toLowerCase().trim() === 'cfo' && !u.ceo; }
  function banner(){
    var b = document.getElementById('mkMoved');
    if (!mode.on){ if (b) b.remove(); return; }
    if (b || !document.body) return;
    b = document.createElement('div'); b.id = 'mkMoved';
    b.style.cssText = 'position:fixed;left:0;right:0;bottom:0;z-index:2147483000;background:#b91c1c;color:#fff;padding:12px 16px;text-align:center;font:600 15px/1.4 system-ui,sans-serif;box-shadow:0 -2px 10px rgba(0,0,0,.25)';
    b.appendChild(document.createTextNode('Система переїхала: '));
    var a = document.createElement('a'); a.href = mode.url; a.textContent = mode.url; a.style.cssText = 'color:#fff;text-decoration:underline'; b.appendChild(a);
    b.appendChild(document.createTextNode(' · тут лише перегляд, зміни не зберігаються'));
    document.body.appendChild(b);
  }
  function menu(){
    var ref = document.getElementById('navGhzd') || document.getElementById('navPromos'), el = document.getElementById('navReadonly');
    if (!isCfo()){ if (el) el.remove(); ['nav_RC_OWNER', 'nav_EXPORT_OWNER'].forEach(function(i){ var x = document.getElementById(i); if (x) x.remove(); }); return; }
    if (!ref || !ref.parentNode) return;
    if (!el){ el = document.createElement('div'); el.className = 'nav-item'; el.id = 'navReadonly'; el.onclick = toggle; ref.parentNode.insertBefore(el, ref.nextSibling); }
    el.textContent = (mode.on ? '🔒 Лише читання: УВІМК' : '🔓 Лише читання: вимк');
    owners(el);
  }
  // v7.800: хто веде роботу після переходу (setOwnerSwitch) — лише вхід CFO; стан питаємо раз на сторінку
  var OW = [['RC_OWNER', 'Рознесення банку', 'Рознесення надходжень і витрат, автовнесення та групи карток'], ['EXPORT_OWNER', 'Експорти', 'Усі експорти в Payment і Salary: допи, знижки, харчування, предметники; зведення «Оплати»']], own = null, asked = false;
  function ownCall(b){ b.action = 'setOwnerSwitch'; b.token = ses().token || '';
    return _of(X, {method:'POST', redirect:'follow', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify(b)}).then(function(r){ return r.json(); }); }
  function owners(ref){
    if (!own){ if (!asked){ asked = true; ownCall({}).then(function(j){ if (j && j.ok){ own = j; menu(); } }).catch(function(){}); } return; }
    OW.forEach(function(o){
      var id = 'nav_' + o[0], el = document.getElementById(id);
      if (!el){ el = document.createElement('div'); el.className = 'nav-item'; el.id = id; el.onclick = function(){ ownToggle(o); }; ref.parentNode.insertBefore(el, ref.nextSibling); }
      el.textContent = '🔀 ' + o[1] + ': ' + (own[o[0]] === 'new' ? 'НОВА система' : 'стара система');
    });
  }
  function ownToggle(o){
    var to = own[o[0]] === 'new' ? 'old' : 'new';
    if (!window.confirm(to === 'new' ? o[1] + ': передати новій системі?\n\n' + o[2] + ' — стара система більше цього не робитиме.' : o[1] + ': повернути старій системі?\n\n' + o[2] + ' — знову робитиме стара система. Переконайтесь, що нова їх не робить.')) return;
    ownCall({key:o[0], to:to}).then(function(j){ if (j && j.ok){ own = j; menu(); } else window.alert('Не перемкнуто: ' + ((j && j.error) || 'невідома відповідь')); })
      .catch(function(){ window.alert('Немає відповіді. Оновіть сторінку й перевірте стан перемикача.'); });
  }
  function apply(on, url){
    mode = {on:!!on, url:/^https:\/\//.test(url || '') ? url : DEF}; last = Date.now();
    try { sessionStorage.setItem(CK, JSON.stringify({on:mode.on, url:mode.url, at:last})); } catch(e){}
    banner(); menu();
  }
  function load(force){
    if (!force){ try { var c = JSON.parse(sessionStorage.getItem(CK) || 'null'); if (c && Date.now() - c.at < 300000){ mode = {on:!!c.on, url:c.url || DEF}; last = c.at; banner(); menu(); return; } } catch(e){} }
    last = Date.now();
    _of(X + '?action=getSystemMode', {redirect:'follow'}).then(function(r){ return r.json(); }).then(function(j){ if (j && j.ok && typeof j.readOnly === 'boolean') apply(j.readOnly, j.url); }).catch(function(){});
  }
  function toggle(){
    var on = !mode.on;
    if (!window.confirm(on ? 'Увімкнути «лише читання»?\n\nУсі, хто працює в старій системі, більше не зможуть нічого зберегти. Нічні задачі працюватимуть далі.' : 'Вимкнути «лише читання»?\n\nЗбереження в старій системі знову запрацює для всіх.')) return;
    _of(X, {method:'POST', redirect:'follow', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'setSystemReadonly', on:on, token:ses().token || ''})})
      .then(function(r){ return r.json(); }).then(function(j){ if (j && j.ok) apply(j.readOnly, j.url); else window.alert('Не перемкнуто: ' + ((j && j.error) || 'невідома відповідь')); })
      .catch(function(){ window.alert('Немає відповіді. Оновіть сторінку й перевірте стан перемикача.'); });
  }
  // відмова MOVED на будь-якій сторінці → банер одразу (навіть якщо вкладку відкрито до ввімкнення)
  window.fetch = function(input, init){
    var p = _of(input, init), url = typeof input === 'string' ? input : (input && input.url) || '';
    if (url.indexOf('script.google.com') < 0) return p;
    return p.then(function(r){
      try { var c = r.clone(); if (c.body && c.body.getReader){ var rd = c.body.getReader();
        rd.read().then(function(x){ if (x && x.value && /"code"\s*:\s*"MOVED"/.test(new TextDecoder('utf-8').decode(x.value.subarray(0, 600)))) apply(true, ''); try { rd.cancel().catch(function(){}); } catch(_e){} }, function(){}); } } catch(e){}
      return r; });
  };
  function run(){ load(false); setTimeout(menu, 1500); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', run); else run();
  document.addEventListener('visibilitychange', function(){ if (!document.hidden && Date.now() - last > 300000) load(true); });
})();
