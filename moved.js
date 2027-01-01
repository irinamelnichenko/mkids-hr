/* 01.01.2027 (рішення CFO): стара система закрита для локацій — працюємо в новій. Менеджмент заходить, як раніше.
   Діє лише на старій адресі. Незбережені записи цього пристрою (mkids_post_queue) не чіпаємо: даємо ввійти й дозберегти.
   Повернути, як було: прибрати moved.js зі сторінок. */
(function(){
  if (location.hostname !== 'irinamelnichenko.github.io') return;
  var NEW = 'https://mkids-system.vercel.app/', KEY = 'mk_old_login';
  var MGMT = ['cfo', 'ceo', 'cco', 'founder', 'rnd_director', 'hr_trainer', 'legal'];
  var D = document, box = null, shown = '';
  function role(){ try { var u = (JSON.parse(localStorage.getItem('mkids_session') || 'null') || {}).user; return u ? String(u.role || '?').trim().toLowerCase() : ''; } catch(e){ return ''; } }
  function queued(){ try { return (JSON.parse(localStorage.getItem('mkids_post_queue') || '[]') || []).length; } catch(e){ return 0; } }
  function wants(){ try { return sessionStorage.getItem(KEY) === '1'; } catch(e){ return false; } }
  function letIn(){ try { sessionStorage.setItem(KEY, '1'); } catch(e){} check(); }
  /* Дозберегти чергу там, де сторінка сама цього не робить (її відправляють лише index і clients). Запис прибираємо тільки після ok:true. */
  var API = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec', busy = false, last = 0;
  function pages(){ return /(\/|index\.html|clients\.html)$/.test(location.pathname); }
  function load(){ try { return JSON.parse(localStorage.getItem('mkids_post_queue') || '[]') || []; } catch(e){ return []; } }
  function flush(){
    if (busy || pages() || Date.now() - last < 60000) return; var q = load(), tok = '';
    try { tok = (JSON.parse(localStorage.getItem('mkids_session') || 'null') || {}).token || ''; } catch(e){}
    if (!q.length || !tok) return; busy = true; last = Date.now();
    q.reduce(function(p, b){ return p.then(function(){
      var body = Object.assign({}, b, {token: tok}), was = JSON.stringify(b);
      return fetch(API, {method:'POST', redirect:'follow', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify(body)}).then(function(x){ return x.json(); }).then(function(j){
        if (!j || j.ok !== true || j.authStale) return;
        localStorage.setItem('mkids_post_queue', JSON.stringify(load().filter(function(y){ return b._qid ? y._qid !== b._qid : JSON.stringify(y) !== was; })));
      }).catch(function(){});
    }); }, Promise.resolve()).then(function(){ busy = false; }, function(){ busy = false; });
  }
  function el(tag, css, text){ var e = D.createElement(tag); e.style.cssText = css; if (text) e.textContent = text; return e; }
  function hide(){ if (box){ box.remove(); box = null; } shown = ''; D.documentElement.classList.remove('mk-moved'); }
  function show(r, n){
    var k = r + '|' + n; if (shown === k && box) return; hide(); shown = k;
    D.documentElement.classList.add('mk-moved');
    box = el('div', 'position:fixed;inset:0;z-index:2147483647;background:#faf7f2;color:#2b2b2b;display:flex;align-items:center;justify-content:center;padding:20px;overflow:auto;font:17px/1.5 system-ui,-apple-system,sans-serif;visibility:visible');
    box.setAttribute('role', 'dialog'); box.setAttribute('aria-label', 'Система переїхала');
    var c = el('div', 'max-width:440px;width:100%;text-align:center');
    c.appendChild(el('div', 'font-size:26px;font-weight:800;margin-bottom:10px', 'Ми переїхали 🎉'));
    c.appendChild(el('div', 'margin-bottom:18px', 'Тепер працюємо в новій системі. Логін і пароль ті самі.'));
    var a = el('a', 'display:block;background:#15803d;color:#fff;text-decoration:none;font-weight:700;border-radius:12px;padding:15px 18px', 'Відкрити нову систему'); a.href = NEW; c.appendChild(a);
    var i = el('a', 'display:block;color:#15803d;padding:14px', '📲 Поставити значок на телефон'); i.href = NEW + 'install.html'; c.appendChild(i);
    if (n) c.appendChild(el('div', 'background:#fff7ed;border:1px solid #fdba74;border-radius:12px;padding:12px;margin:6px 0', r
      ? 'Дозберігаю записи з цього пристрою: ' + n + '. Не закривайте сторінку кілька хвилин.'
      : 'На цьому пристрої є незбережені записи: ' + n + '. Спершу увійдіть тут ще раз, вони збережуться самі, а тоді переходьте в нову.'));
    if (!r){ var b = el('button', 'background:none;border:0;color:#5f6673;font:inherit;font-size:15px;text-decoration:underline;padding:12px;cursor:pointer', n ? 'Увійти й дозберегти' : 'Вхід для менеджменту'); b.type = 'button'; b.onclick = letIn; c.appendChild(b); }
    box.appendChild(c); D.documentElement.appendChild(box);
  }
  function check(){
    var r = role();
    if (r ? MGMT.indexOf(r) >= 0 : wants()) return hide();
    var n = queued(); show(r, n); if (r && n) flush();
  }
  var st = D.createElement('style'); st.textContent = 'html.mk-moved body{visibility:hidden!important;overflow:hidden!important}'; (D.head || D.documentElement).appendChild(st);
  check(); setInterval(check, 700);
})();
