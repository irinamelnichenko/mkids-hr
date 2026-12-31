// ═══════════════════════════════════════════════════════════════════════════
// mkids HR bot — окремий Apps Script проєкт бота «m.kids Кадри» (@mkids_hr_bot). Версія — HRB_VER.
// Винесено з crm_script.js v7.748: бекенд CRM — 4,2 МБ коду і 7–10 с на запуск кожного виклику; тут ~100 КБ.
// Дані ті самі: CONFIG («Кадри_Користувачі», «Кадри_Заявки», «Кадри_Залишки_Відпусток», «Користувачі», «Реквізити_Локацій»),
// HR «2025-2026» (колонка AC «Юрособа»). Папки Диска — ID лише в CONFIG «Кадри_Налаштування» (не в коді й не у властивостях). Логін/пароль при /start перевіряє бекенд CRM (action=authenticate,
// CRM_EXEC_URL) — раз на людину; усі інші кроки CRM не викликають.
// Script Properties: HR_BOT_TOKEN, HR_WEBHOOK_SECRET, HR_GROUP_CHAT_ID, HR_TOPIC_*, HR_HOOK_URL, CRM_EXEC_URL, HR_ADMIN_KEY,
//   стан діалогів HRST_<tgId>, запити причини HRREJ*_.
// Маршрути: POST ?action=tgHrWebhook&s=<секрет> (Cloudflare-релей /hr → HR_EXEC_URL) · GET ?action=ping ·
//   POST {action, key:<HR_ADMIN_KEY>} — hrBotSetup / hrBotStatus / hrPurgeRequest / hrBotBench / hrSetConfig ·
//   POST {action:'hrBootstrap', token} — лише поки HR_BOT_TOKEN і HR_ADMIN_KEY порожні (одноразово).
// Проєкт Apps Script: «MKids Vacation Bot» (уже авторизований; scriptId у .clasp.json), Web app — деплой
//   AKfycbzSuG-e27Va70xD_lzy_KwunRpG_8hLFk3PwASU1aCuFProaB3f2HIqhLKLkI8tjzIz (= HR_EXEC_URL воркера). Скоупи: spreadsheets, drive.file, script.external_request.
// Деплой: cd _hrbot && clasp push --force && clasp update-deployment <той самий id> (URL не змінюється).
//   Перевірки (ключ — ~/.config/mkids/hr_admin_key): hrBotStatus, hrBotBench, hrCrmCheck. Новий скоуп → Run authorize() у редакторі.
// ═══════════════════════════════════════════════════════════════════════════
var _HRB_T0 = Date.now();
var HRB_VER = 'hrbot v1.34.5';   // v1.34: заява з іншою підставою на ту саму дату замінює попередню — після «Прийнято» стара заявка закривається; компанія й посада — з таблиці «Кадри – працівники», туди ж бот пише прийом, звільнення, відпустки; чернетку зі старої версії перечитує заново; v1.33: усі тексти привітні й спокійні (CFO 31.12.2026), логіку й кнопки не змінено; v1.32: юрособи немає — назву закладу не звіряємо; рік двома цифрами; друга заява на те саме звільнення — кажемо одразу; дату заяви не підказуємо; «журнал» — хто що зробив; «контроль» — і розпочате; v1.31: наказ не подвоюється; після наказу про звільнення й відпустку — що далі; v1.30: CFO бачить кожне рішення кадрів, слово «контроль» — що висить; номер заявки без «#» — Телеграм робив із нього хештег і вів у чужі канали; v1.29: після подання, бланків і наказу бот каже, що робити далі; назви PDF українською; v1.28: на кроці «оклад» паспорт чи код — не нова заява; документи особи ШІ не читає, лише Google; v1.27: у заяві немає коду ЄДРПОУ — кажемо про це (переписувати через це не просимо); v1.26: прийом — посада завжди із заяви, вчорашня чернетка не підставляє локацію; v1.25: відповідь поза гілкою йде до незавершеної заявки, фото не з тієї гілки бот переносить сам; v1.20: прийом, відпустки, лікарняні — дати за КЗпП, заяви читаються й звіряються; v1.19: v1.19: заяву від руки читає ШІ через CRM (hrAiRead), Google OCR — запасний; v1.18.1: v1.18: папки за видом (Звільнення, Прийом, Відпустки, Лікарняні) — ярлик на папку працівника; v1.17: група бачить заяву з першого фото — хто надіслав, що не так, на якому етапі; v1.16: нерозбірливе — «звірте очима», а не помилка; два читання фото; сумнівну дату перепитує; v1.15: відповідь юриста — договір для ФОП, перелік документів при прийомі, без заяви на податкову пільгу; v1.14: звіряє весь текст заяви — назву закладу, код, керівника, підставу, дату написання; v1.13: пише, що саме в заяві не відповідає даним і як має бути; v1.12: заяву про звільнення читає з фото — людина, дата, підстава, звірка посади; v1.11: працівника шукає за прізвищем, локацію підставляє сам; останній робочий день — кнопкою, по батькові зі списку бухгалтера (hrPibFill); v1.10.1: директора впізнає за посадою й локацією; v1.10: вхід за номером телефону з кадрової таблиці, без пароля; v1.9.3: роль Legal подає й приймає заявки; v1.9.2: «помічник» у документах — «помічник вихователя»; v1.9: бланки особової справи в PDF, аркуш A4; v1.8: заяви в PDF на підпис (відпустка, звільнення); v1.7: заміна ключа адміністратора (hrRotateKey); v1.6: тексти наказів у шаблонах (hrTplFill), підстава звільнення, відпустка на воєнний стан, номер наказу, ПІБ повністю; v1.5: наказ — PDF у папці працівника й у приват тому, хто подав; «Документи працівника» — фото/файли для людей, які вже працюють; v1.4: наказ із шаблону в «Шаблони» після «Прийнято», без готового шаблону — відмова з поясненням у картці; v1.3: hrFileTest — справжні файли Telegram → Диск без групи й заявок; v1.2: папки — з «Кадри_Налаштування», документи в «Особові справи», у корені Диска нічого не створюємо; v1.1: hrSelfTest — 4 тестові заявки повним сценарієм і прибирання
var CONFIG_SHEET_ID = '11NEIEBzaMiIDFnJB9RXqKnRqjCJjNyHVqylrX7cRZhc';
var HR_SHEET_ID = '1KeSelcGyp8ijUQOmzUjFlX78TOScMWAFm7Hjf33Doyo';
var HR_TAB_NAME = '2025-2026';
var HR_RATE_HIST_COL = 28;   // AB — історія ставок (AA = UID); «Юрособа» — після неї (AC)
var USERS_SHEET_NAME = 'Користувачі';
var RETIRED_ROLES = ['coo'];
var HR_CONFIG_KEYS = ['HR_GROUP_CHAT_ID', 'HR_TOPIC_HIRE', 'HR_TOPIC_FIRE', 'HR_TOPIC_VAC', 'HR_TOPIC_SICK', 'HR_TOPICS_CHAT', 'HR_HOOK_URL', 'CRM_EXEC_URL', 'HR_AI_SECRET', 'HR_DRIVE_ROOT_ID'];   // HR_DRIVE_ROOT_ID — застаріла (v1.2: не читається), лишилась, щоб її прибрати

// ── вхід ──────────────────────────────────────────────────────────────────
function doGet(e){
  var a = (e && e.parameter && e.parameter.action) || '';
  return _hrJson(a === 'ping' ? {ok:true, msg:'pong ' + HRB_VER} : {ok:false, error:'Unknown action'});
}
function doPost(e){
  try {
    if (e && e.parameter && e.parameter.action === 'tgHrWebhook') return _hrJson(tgHrWebhook(e));
    var b = {}; try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch(_j){ return _hrJson({ok:false, error:'bad json'}); }
    if (b.action === 'hrBootstrap') return _hrJson(hrBootstrap(b));
    var key = _hrProp('HR_ADMIN_KEY');
    if (!key || String(b.key || '') !== key) return _hrJson({ok:false, code:'PERM_DENIED', error:'потрібен ключ адміністратора'});
    var r;
    if      (b.action === 'hrBotSetup')     r = hrBotSetup();
    else if (b.action === 'hrBotStatus')    r = hrBotStatus();
    else if (b.action === 'hrReadDiag')     r = hrReadDiag(b);
    else if (b.action === 'hrTopicsOn')     r = hrTopicsOn(b);
    else if (b.action === 'hrPurgeRequest') r = hrPurgeRequest(b);
    else if (b.action === 'hrBotBench')     r = hrBotBench(b);
    else if (b.action === 'hrSetConfig')    r = hrSetConfig(b);
    else if (b.action === 'hrOcrTest')      r = hrOcrTest(b);
    else if (b.action === 'hrPibFill')      r = hrPibFill(b);
    else if (b.action === 'hrRegInit')      r = hrRegInit(b);
    else if (b.action === 'hrSelfTest')     r = hrSelfTest(b);
    else if (b.action === 'hrDriveRoot')    r = {ok:true, folders:_hrFolders()};
    else if (b.action === 'hrDriveCheck')   r = hrDriveCheck();
    else if (b.action === 'hrFileTest')     r = hrFileTest(b);
    else if (b.action === 'hrPdfTest')      r = hrPdfTest();
    else if (b.action === 'hrTplSetup')     r = hrTplSetup(b);
    else if (b.action === 'hrRotateKey')    r = hrRotateKey(b);
    else if (b.action === 'hrTplFill')      r = hrTplFill(b);
    else if (b.action === 'hrDocTest')      r = hrDocTest(b);
    else if (b.action === 'hrTplStatus')    r = {ok:true, templates:_hrTplStatus()};
    else if (b.action === 'hrTrashEmptyFolder') r = hrTrashEmptyFolder(b);
    else if (b.action === 'hrTrashTestFiles') r = hrTrashTestFiles(b);
    else if (b.action === 'hrCrmCheck')     r = (function(){ var t = Date.now(), x = _hrCrmAuth('__hrbot_probe__', 'x'); return {ok:true, crmReachable:!!(x && x.error && !/недоступна|не задано/.test(x.error)), answer:x.error, ms:Date.now() - t}; })();   // зв'язок із CRM (неіснуючий логін)
    else r = {ok:false, error:'Unknown action'};
    return _hrJson(r);
  } catch(err){ try { _hrLogErr(String(err && err.message || err).slice(0, 300)); } catch(_l){} return _hrJson({ok:false, error:'hrbot error'}); }
  finally { _hrJFlush(); }
}
function _hrJson(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
// один раз у редакторі: Run → authorize → Allow (таблиці, лише власні файли Диска, зовнішні запити)
function authorize(){
  SpreadsheetApp.openById(CONFIG_SHEET_ID).getName(); SpreadsheetApp.openById(HR_SHEET_ID).getName();
  _hrDrive('get', 'https://www.googleapis.com/drive/v3/files?pageSize=1&fields=files(id)'); UrlFetchApp.fetch('https://api.telegram.org', {muteHttpExceptions:true});
  CacheService.getScriptCache().put('auth_ok', '1', 60); LockService.getScriptLock();
  Logger.log('✅ авторизовано');
}
// одноразово: токен приходить лише POST-тілом (приховане вікно → curl stdin), назад — лише довжина, 4 символи і @username
function hrBootstrap(b){
  var P = PropertiesService.getScriptProperties();
  if (P.getProperty('HR_BOT_TOKEN') || P.getProperty('HR_ADMIN_KEY')) return {ok:false, error:'вже налаштовано'};
  var tok = String(b.token || '').trim();
  if (!/^\d{6,12}:[A-Za-z0-9_-]{30,50}$/.test(tok)) return {ok:false, error:'формат токена'};
  var me = null; try { me = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/getMe', {muteHttpExceptions:true}).getContentText()); } catch(_e){}
  if (!(me && me.ok && me.result && me.result.username === 'mkids_hr_bot')) return {ok:false, error:'getMe: не @mkids_hr_bot'};
  var key = 'hra_' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  P.setProperty('HR_BOT_TOKEN', tok); P.setProperty('HR_ADMIN_KEY', key);
  return {ok:true, bot:'@' + me.result.username, tokenLen:tok.length, tokenHead4:tok.slice(0, 4), adminKey:key};
}
// {newKey} — заміна ключа (старий уже перевірено в doPost); значення у відповідь не повертаємо
function hrRotateKey(b){
  var k = String(b.newKey || ''); if (!/^hra_[0-9a-f]{40}$/.test(k) || k === String(b.key)) return {ok:false, error:'формат нового ключа'};
  PropertiesService.getScriptProperties().setProperty('HR_ADMIN_KEY', k); _HR_PROPS = null; return {ok:true};
}
// несекретні налаштування (група, гілки, URL релею і CRM) — білий список
function hrSetConfig(b){
  var set = [], P = PropertiesService.getScriptProperties();
  Object.keys(b.values || {}).forEach(function(k){ if (HR_CONFIG_KEYS.indexOf(k) >= 0){ var v = String(b.values[k] == null ? '' : b.values[k]); if (v) P.setProperty(k, v); else P.deleteProperty(k); set.push(k); } });
  _HR_PROPS = null; return {ok:true, set:set};
}
function _hrLogErr(msg){
  try { var P = PropertiesService.getScriptProperties(), a = []; try { a = JSON.parse(P.getProperty('HR_ERRLOG') || '[]'); } catch(_j){}
    a.unshift(Utilities.formatDate(new Date(), 'Europe/Kiev', 'dd.MM HH:mm') + ' ' + msg); P.setProperty('HR_ERRLOG', JSON.stringify(a.slice(0, 20))); } catch(_e){}
  console.error(msg);
}
// логін/пароль — бекенд CRM (той самий authenticate, що й вхід у CRM); пароль нікуди не пишемо
function _hrCrmAuth(login, pass){
  var url = _hrProp('CRM_EXEC_URL'); if (!url) return {ok:false, error:'CRM_EXEC_URL не задано'};
  var j = null;
  try {
    var r = UrlFetchApp.fetch(url, {method:'post', contentType:'application/json', muteHttpExceptions:true, followRedirects:true,
      payload:JSON.stringify({action:'authenticate', login:String(login), password:String(pass)})});
    j = JSON.parse(r.getContentText());
  } catch(_e){ return {ok:false, error:'CRM недоступна — спробуйте за хвилину'}; }
  if (j && j.ok && j.user) return {ok:true, user:{id:Number(j.user.id) || 0, name:String(j.user.name || ''), role:String(j.user.role || ''), loc:String(j.user.loc || '')}};
  return {ok:false, error:(j && (j.message || j.error)) || 'вхід не вдався'};
}

// ── мінімум хелперів CRM (копії, без змін логіки) ─────────────────────────
function trim(s){ return String(s || '').trim(); }
function _htmlEsc(s){ return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
var _APOSTROPHES = /["'‘’‚‛“”„‟ʼʹʻ`´′″«»]/g;
function _nameFold(s){
  return String(s == null ? '' : s).replace(/[​‌‍﻿‎‏]/g, '').replace(_APOSTROPHES, "'")
    .replace(/[‐-―−]/g, '-').replace(/[\s ]+/g, ' ').trim().toLowerCase();
}
function _nameFoldTight(s){ return _nameFold(s).replace(/\s+/g, ''); }
function _roleKey(r){ return String(r == null ? '' : r).trim().toLowerCase(); }
function _roleRetired(r){ return RETIRED_ROLES.indexOf(_roleKey(r)) !== -1; }
function _actorLocList(actor){ return String((actor && actor.loc) || '').split(/\s*[,;]\s*/).map(function(x){ return trim(x); }).filter(Boolean); }
// канонізація локації, як у CRM, але звіряємо з локаціями з HR (без довідника локацій CRM)
function _hrCanonLoc(loc, names){
  loc = trim(loc); if (!loc) return '';
  var f = _nameFold(loc), tok = function(x){ return _nameFold(x).replace(/['’ʼ`.,()]/g, ' ').split(/\s+/).filter(Boolean); }, ut = tok(loc), best = '', bn = 0;
  for (var i = 0; i < names.length; i++){ if (_nameFold(names[i]) === f) return names[i]; }
  names.forEach(function(n){ var nt = tok(n); if (nt.length > bn && nt.every(function(t){ return ut.indexOf(t) >= 0; })){ best = n; bn = nt.length; } });
  return best || loc;
}
function _hrFiredPast(firedStr){   // = _empIsArchived CRM
  if (!firedStr) return false;
  var iso = null, dmy = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(firedStr);
  if (dmy) iso = dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  else { var m2 = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(firedStr); if (m2) iso = m2[1] + '-' + ('0' + m2[2]).slice(-2) + '-' + ('0' + m2[3]).slice(-2); }
  if (!iso) return true;
  return iso <= Utilities.formatDate(new Date(), 'Europe/Kiev', 'yyyy-MM-dd');
}
function _getHrSheet(){
  var sh = SpreadsheetApp.openById(HR_SHEET_ID).getSheetByName(HR_TAB_NAME);
  if (!sh) throw new Error('HR sheet tab "' + HR_TAB_NAME + '" not found');
  return sh;
}
function _getUsersSheet(){
  var sh = SpreadsheetApp.openById(CONFIG_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!sh) throw new Error('Users sheet "' + USERS_SHEET_NAME + '" not found in CONFIG');
  return sh;
}
function _parseUserRow(row){   // без пароля
  return {id:Number(row[0]) || 0, name:String(row[1] || '').trim(), role:String(row[4] || '').trim(), loc:String(row[5] || '').trim(),
    active:row[7] === true || /^(true|так|y|1|active|активний)$/i.test(String(row[7]))};
}

// v7.746: TELEGRAM-БОТ «m.kids Кадри» (етап 1) — кадрові заявки директорів.
// Механізм той самий, що в бота рахунків: Telegram → Cloudflare-релей (_worker/tg-relay.js, маршрут /hr)
//   → exec?action=tgHrWebhook&s=<HR_WEBHOOK_SECRET> (повз _authGate, перевірка — секрет). Свій токен HR_BOT_TOKEN.
// Прив'язка: /start у приваті → логін → пароль (повідомлення видаляється) → authenticate → «Кадри_Користувачі».
// Група «m.kids Кадри» з темами: /bind (CFO) → HR_GROUP_CHAT_ID + 4 гілки HR_TOPIC_HIRE/FIRE/VAC/SICK; /topics — перевірка.
// Заявки → «Кадри_Заявки» (CONFIG), документи → Drive «Особові справи»/<Юрособа>/<ПІБ> (без шарингу).
// v1.4: наказ формується після «Прийнято» з шаблону в «Шаблони»; поле «Наказ» = посилання або причина відмови.
// НЕ чіпає Payment / Salary / OPEX / Оплати-Рік / Табель (окремого роуту відсутності персоналу немає).
// ═══════════════════════════════════════════════════════════════════════════
var HR_USERS_SHEET = 'Кадри_Користувачі';
var HR_USERS_HEADER = ['TgId','UserId','ПІБ','Роль','Локація','Коли'];
var HR_REQ_SHEET = 'Кадри_Заявки';
var HR_REQ_HEADER = ['ID','Коли','Директор','Локація','Юрособа','Тип','Працівник','Дата з','Дата по','Днів','Оклад','Посада',
  'Статус','Ким опрацьовано','Коли опрацьовано','Попередження','Папка документів','Наказ','TgChatId','TgThreadId','TgMessageId',
  'DirTgId','Причина відхилення','Документи','Номер наказу'];
var HR_PIB_SHEET = 'Кадри_ПІБ';   // v1.6: у HR немає по батькові — питаємо раз на людину
var HR_PIB_HEADER = ['Локація','Працівник','ПІБ повністю','Хто вніс','Коли'];
var HR_SET_SHEET = 'Кадри_Налаштування';
var HR_SET_HEADER = ['Ключ','Значення','Опис'];
var HR_VAC_SHEET = 'Кадри_Залишки_Відпусток';
var HR_VAC_HEADER = ['ПІБ','Юрособа','Залишок днів','Станом на'];
var HR_LEGAL_HEADER = 'Юрособа';          // колонка HR «2025-2026» (AC), заповнюється вручну
var HR_DOCS_SHEET = 'Кадри_Документи';   // v1.5: що вже зібрано по працівнику
var HR_DOCS_HEADER = ['Коли','Локація','Юрособа','Працівник','Документ','Файл','Хто додав','ID файлу'];
var HR_LOG_SHEET = 'Кадри_Журнал';   // v1.32: хто, що й коли зробив
var HR_LOG_HEADER = ['Коли','Хто','Дія','Вид','Працівник','Локація','Заявка','Деталі','TgId'];
var HR_ST = {NEW:'нова', OK:'прийнято', NO:'відхилено'};
var HR_KINDS = {
  vac:  {title:'Відпустка',  icon:'🏖', topic:'HR_TOPIC_VAC',  topicName:'Відпустки'},
  sick: {title:'Лікарняний', icon:'🤒', topic:'HR_TOPIC_SICK', topicName:'Лікарняні'},
  hire: {title:'Прийом',     icon:'🆕', topic:'HR_TOPIC_HIRE', topicName:'Прийом'},
  fire: {title:'Звільнення', icon:'🚪', topic:'HR_TOPIC_FIRE', topicName:'Звільнення'},
  docs: {title:'Документи працівника', icon:'📎'}   // v1.5: без заявки й без гілки
};
var HR_TOPIC_ORDER = ['hire','fire','vac','sick'];
var HR_HIRE_DOCS = [
  {k:'pass', n:'Паспорт/ID'}, {k:'ipn', n:'ІПН'}, {k:'app', n:'Заява про прийом'}, {k:'dipl', n:'Диплом', skip:true},
  {k:'pol', n:'Довідка з поліції', guard:true, h:'про відсутність стягнень за домашнє насильство чи булінг; не потрібна лише охоронцю'}, {k:'crim', n:'Витяг про несудимість', h:'витяг з Дії'}, {k:'psy', n:'Довідка від психіатра', h:'форма 100-2/2о'},
  {k:'med', n:'Медична книжка'}, {k:'card', n:'Реквізити картки'},
  {k:'vpo', n:'Довідка ВПО', skip:true, h:'якщо є'}, {k:'inv', n:'Довідка про інвалідність', skip:true, h:'якщо є'}
];
function _hrDocSkip(d, st){ return !!(d.skip || (d.guard && /охорон/i.test(String(st.pos || '')))); }   // v1.15: перелік юриста 28.12.2026
var HR_EMP_DOCS = HR_HIRE_DOCS.map(function(d){ return d.n; }).concat(['Трудовий договір', 'Згода на обробку даних', 'Наказ про прийом', 'Посадова інструкція', 'Особовий листок', 'Автобіографія', 'Військовий облік', 'Підвищення кваліфікації', 'Свідоцтво про шлюб', 'Свідоцтво про народження дитини', 'Документи на пільги', 'Переведення / зміна даних', 'Картка П-2', 'Внутрішній опис', 'Заява про відпустку', 'Заява про звільнення', 'Інше']);
var HR_VAC_TYPES = {a:'щорічна', u:'без збереження ЗП', m:'без збереження ЗП, воєнний стан'};
var HR_FIRE_TYPES = {v:'за власним бажанням', a:'за угодою сторін'};   // v1.6
var HR_DPS_WARN = '☝️ До першого робочого дня бухгалтер має подати повідомлення про прийом у податкову.';
var HR_PAGE = 40;

// v7.748: швидкість — Script Properties читаємо ОДИН раз на виконання; довідники — CacheService (HR_CACHE_TTL)
var _HR_ACQ = false;   // v7.748: релей /hr уже відповів на callback (answerCallbackQuery у відповіді на вебхук)
var HR_CACHE_TTL = 600, _HR_PROPS = null, _HR_MEMO = {}, _HR_NOCACHE = false, _HR_STUB = null;
var _HR_PRIV_STUB = '', _HR_FAKE_FILE = false, _HR_GROUP_SENT = null, _HR_PRIV_LOG = null;   // v1.1 hrSelfTest: приват — без надсилання, група — справжня (id повідомлень збираємо)
function _hrProp(k){
  if (_HR_NOCACHE) return PropertiesService.getScriptProperties().getProperty(k) || '';
  if (!_HR_PROPS) _HR_PROPS = PropertiesService.getScriptProperties().getProperties();
  return _HR_PROPS[k] == null ? '' : String(_HR_PROPS[k]);
}
function _hrSetProp(k, v){ PropertiesService.getScriptProperties().setProperty(k, String(v)); if (_HR_PROPS) _HR_PROPS[k] = String(v); }
function _hrDelProp(k){ PropertiesService.getScriptProperties().deleteProperty(k); if (_HR_PROPS) delete _HR_PROPS[k]; }
// значення з кешу (JSON, частинами по 40k символів — ліміт CacheService 100 КБ на ключ), інакше loader() і в кеш
function _hrCached(key, loader){
  if (_HR_NOCACHE) return loader();
  if (Object.prototype.hasOwnProperty.call(_HR_MEMO, key)) return _HR_MEMO[key];
  var c = CacheService.getScriptCache(), v, hit = false;
  try {
    var head = c.get('hrc_' + key);
    if (head && head.charAt(0) === '0'){ v = JSON.parse(head.slice(1)); hit = true; }
    else if (head && head.charAt(0) === 'N'){
      var n = Number(head.slice(1)), ks = []; for (var i = 0; i < n; i++) ks.push('hrc_' + key + '_' + i);
      var got = c.getAll(ks), str = '', okAll = true;
      ks.forEach(function(k){ if (got[k] == null) okAll = false; else str += got[k]; });
      if (okAll){ v = JSON.parse(str); hit = true; }
    }
  } catch(_c){ hit = false; }
  if (!hit){
    v = loader();
    try {
      var js = JSON.stringify(v), CH = 40000;
      if (js.length <= CH) c.put('hrc_' + key, '0' + js, HR_CACHE_TTL);
      else { var put = {}, m = Math.ceil(js.length / CH); for (var j = 0; j < m; j++) put['hrc_' + key + '_' + j] = js.slice(j * CH, (j + 1) * CH);
        c.putAll(put, HR_CACHE_TTL); c.put('hrc_' + key, 'N' + m, HR_CACHE_TTL); }
    } catch(_p){}
  }
  _HR_MEMO[key] = v; return v;
}
function _hrCacheDrop(key){ delete _HR_MEMO[key]; try { CacheService.getScriptCache().remove('hrc_' + key); } catch(_e){} }
// кілька викликів Telegram паралельно (UrlFetchApp.fetchAll) — напр. answerCallbackQuery + прибрати кнопки
// ── v1.21: гілки в чаті з ботом (CFO 29.12.2026: одне місце — бот; подають і приймають у ньому, група не потрібна) ──
// HR_PT = '1' — увімкнено (hrTopicsOn); HRPT_<tg> — {hire,fire,vac,sick: id гілки}; HRMSG_<K-n> — [[чат, картка], …] тих, хто приймає.
var _HR_PT = null;   // {chat, th, kind} — гілка, з якої прийшло повідомлення; у кожної гілки своя чернетка
var HR_PT_HINT = {
  hire:'🆕 <b>Прийом</b>\nНадішліть сюди, будь ласка, фото заяви про прийом.\n\nЗаяви ще немає? Напишіть ПІБ нового працівника.\nПотрібні документи того, хто вже працює? Напишіть «документи».',
  fire:'🚪 <b>Звільнення</b>\nНадішліть сюди, будь ласка, фото підписаної заяви.\n\nЗаяви ще немає? Напишіть прізвище працівника, і я її підготую.',
  vac:'🏖 <b>Відпустки</b>\nНадішліть сюди, будь ласка, фото підписаної заяви.\n\nЗаяви ще немає? Напишіть прізвище працівника, і я її підготую.',
  sick:'🤒 <b>Лікарняні</b>\nПрацівник захворів? Напишіть його прізвище.\nОдужав? Напишіть «закрити».'
};
function _hrNoBtn(chat){ return Number(chat) > 0 && _hrPTon(); }
// CFO 29.12.2026: питання — кнопками «Так» / «Ні» чи коротким вибором, без цифр; довгий список (понад 8) — номерами; меню й «Скасувати» прибрано
function _hrPlain(chat, text, extra){
  var kb = extra && extra.reply_markup && extra.reply_markup.inline_keyboard; if (!kb || !_hrNoBtn(chat)) return null;
  var all = [].concat.apply([], kb); if (all.some(function(b){ return !b.callback_data || /^h\|(ok|no|doc)\|/.test(b.callback_data); })) return null;
  var ch = all.filter(function(b){ return !/^h\|(x|m)\|/.test(b.callback_data); }), k = 'HROPT_' + _hrStKey(String(chat)), x = {}; for (var q in extra) if (q !== 'reply_markup') x[q] = extra[q];
  if (!extra.message_thread_id){ if (ch.length) _hrSetProp(k, JSON.stringify(ch.map(function(b){ return {d:b.callback_data, t:b.text}; }))); else if (_hrProp(k)) _hrDelProp(k); }
  if (ch.length <= 8){ if (ch.length) x.reply_markup = {inline_keyboard:kb.map(function(r){ return r.filter(function(b){ return ch.indexOf(b) >= 0; }); }).filter(function(r){ return r.length; })}; return {text:String(text), extra:x}; }
  return {text:String(text) + (ch.length ? '\n\n<b>Напишіть цифру:</b>\n' + ch.map(function(b, i){ return (i + 1) + ' — ' + _hrE(b.text); }).join('\n') : ''), extra:x};
}
function _hrYesNo(yes, no){ return [[{text:'Так', callback_data:yes}, {text:'Ні', callback_data:no}]]; }
var HR_NO_TXT = {pib:'✏️ Напишіть, будь ласка, <b>ПІБ</b> правильно, за паспортом.', emp:'✏️ Напишіть, будь ласка, <b>прізвище</b> працівника.', date:'📅 Напишіть, будь ласка, <b>дату звільнення</b>, наприклад 12.01.2027.', re:'👌 Добре, чекаю на фото переписаної заяви.', ph:'👌 Добре, поки не подаю. Надішліть, будь ласка, чіткіше фото або напишіть «скасувати».', app:'👌 Добре, чекаю на фото підписаної заяви.', sick:'👌 Добре, поки не подаю. Напишіть, будь ласка, «скасувати» й почніть заново.'};
function _hrSumSig(st){ var t = [st.emp, st.loc, st.from, st.to, st.ftype, st.vtype, st.salary, (st.docs || []).map(function(d){ return d && d.fid; }).join()].join('|'), h = 7; for (var i = 0; i < t.length; i++) h = (h * 31 + t.charCodeAt(i)) % 2147483647; return h.toString(36); }   // кнопка старого повідомлення не подасть іншу заявку
function _hrOptPick(chat, text){   // «2» або «так» → вибір з останнього списку в цій гілці
  if (!_hrNoBtn(chat)) return ''; var o = _hrJsonProp('HROPT_' + _hrStKey(String(chat))) || [], t = String(text || '').trim().toLowerCase();
  o = o.map(function(x){ return x && x.d ? x : {d:String(x), t:''}; });
  if (/^\d{1,2}$/.test(t)) return (o[Number(t) - 1] || {}).d || '';
  t = t.replace(/[.!]$/, ''); if (t === 'да') t = 'так'; if (t === 'нет') t = 'ні'; return (o.filter(function(x){ return /^(так|ні)$/.test(t) && String(x.t).toLowerCase() === t; })[0] || {}).d || '';
}
function _hrStopRead(tgId){ if (_hrReading(tgId)) CacheService.getScriptCache().put('hrcx_' + _hrStKey(tgId), '1', 600); }   // скасували, поки читаємо фото
function _hrReading(tgId){ return !!CacheService.getScriptCache().get('hrrd_' + _hrStKey(tgId)); }
function _hrWords(msg, chat, tgId, st, text){   // слова замість кнопок; true — опрацьовано
  if (!_hrNoBtn(chat) || _hrLoginSt(st)) return false; var t = String(text || '').trim().toLowerCase(), go = function(d){ _hrOnPrivateCb({}, chat, tgId, d.split('|')); return true; }, c = _hrCtx(), p = _hrOptPick(chat, text);
  if (p){ _hrRejDrop(chat, tgId); if (/^h\|s\|/.test(p) && _hrReading(tgId)){ _hrSend(chat, '⏳ Ще читаю фото. Зачекайте, будь ласка, кілька секунд.'); return true; } return go(p); }
  if (/^(скасувати|скасуй|відміна|стоп)[.!]?$/.test(t)) return go('h|x|');
  if (/^контроль[.!]?$/.test(t)){ var cu = _hrUserByTg(tgId); if (cu && (_hrReviewerRole(cu.role) || Number(cu.id) === 1)){ _hrControl(chat); return true; } }
  var jq = /^журнал(?:[ :]+(.{1,60}))?[.!]?$/.exec(t); if (jq){ var ju = _hrUserByTg(tgId); if (ju && (_hrSubmitRole(ju.role, ju.id) || _hrReviewerRole(ju.role))){ _hrJShow(chat, tgId, ju, String(jq[1] || '').replace(/[.!\s]+$/, '')); return true; } }
  if (st && st.step === 'confirm' && /^надіслати[.!]?$/.test(t) && !_hrReading(tgId)) return go('h|s|');
  if (c === 'sick' && /^(закри|одужа)/.test(t) && (!st || st.kind !== 'sickc')) return go('h|m|sickc');
  if (c === 'hire' && !st && /^документи/.test(t)) return go('h|m|docs');
  if (st && st.kind === 'hire' && st.step === 'doc' && /^(немає|нема|не потріб|пропуст)/.test(t)) return go('h|k|');
  return false;
}
var _HR_SUM = '';   // що прочитано — одним повідомленням разом із номером заявки
function _hrCtx(){ return (_HR_PT && _HR_PT.kind) || ''; }
function _hrPTon(){ return _hrProp('HR_PT') === '1'; }
function _hrStKey(tgId){ var k = _hrCtx(); return 'HRST_' + tgId + (k && String(tgId) === _HR_PT.chat ? '_' + k : ''); }
function _hrPTopics(tg){
  var T = _hrJsonProp('HRPT_' + tg) || {}, need = HR_TOPIC_ORDER.filter(function(k){ return !T[k]; }); if (!need.length || !_hrPTon()) return T;
  var c = CacheService.getScriptCache(), key = 'hrpt_' + tg;
  if (c.get(key)){ Utilities.sleep(3000); try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('HRPT_' + tg) || '{}'); } catch(_e){ return T; } }   // гілки вже створює сусідній виклик
  c.put(key, '1', 60);
  var made = []; need.reverse().forEach(function(k){
    var r = _hrApi('createForumTopic', {chat_id:tg, name:HR_KINDS[k].topicName}); if (r && r.ok && r.result){ T[k] = r.result.message_thread_id; made.push(k); } else _hrLogErr('гілка в боті: ' + String((r && r.description) || '?').slice(0, 120)); });
  if (made.length) _hrSetProp('HRPT_' + tg, JSON.stringify(T));
  made.forEach(function(k){ _hrSend(tg, HR_PT_HINT[k], {message_thread_id:Number(T[k]), reply_markup:_hrMenuKb(k), disable_notification:true}); });
  return T;
}
function _hrPtIn(msg, make){
  _HR_PT = null; _HR_RAW = null; if (!msg || !msg.chat || msg.chat.type !== 'private' || !_hrPTon()) return;
  var chat = String(msg.chat.id), u = make ? _hrUserByTg(chat) : null, T = u && _hrSubmitRole(u.role, u.id) ? _hrPTopics(chat) : _hrJsonProp('HRPT_' + chat) || {}, th = String(msg.message_thread_id || '');
  if (th) _HR_PT = {chat:chat, th:Number(th), kind:HR_TOPIC_ORDER.filter(function(k){ return String(T[k] || '') === th; })[0] || ''};
  if (make && !_hrCtx()) _hrPtHome(msg, chat, T);
}
var _HR_MANY = null;   // незавершені заявки в кількох гілках: куди саме відповідь — невідомо
function _hrTakes(st, kind){ return (kind === 'hire' ? HR_HIRE_EARLY : /^(loc|emp|patr|confirm|fdoc)$/).test(st.step); }   // чи бере чернетка фото заяви
// v1.25: написали чи кинули фото поза гілкою (загальна стрічка) — це відповідь на останнє запитання бота, а не нова розмова
function _hrPtHome(msg, chat, T){
  _HR_MANY = null; var pic = !!(msg.photo || msg.document), rt = msg.reply_to_message, now = Date.now(), at = function(k){ return {chat:chat, th:Number(T[k]), kind:k}; };
  if ((!pic && !msg.text) || /^\//.test(String(msg.text || '')) || _hrJsonProp('HRST_' + chat)) return;
  if (!pic && rt && _hrJsonProp('HRREJ_' + rt.message_id)) return;   // відповідь на запит причини
  var D = HR_TOPIC_ORDER.filter(function(k){ return T[k]; }).map(function(k){ return {k:k, st:_hrJsonProp('HRST_' + chat + '_' + k)}; }).filter(function(x){ return x.st && now - (x.st.at || 0) < 86400000; }).sort(function(a, b){ return b.st.at - a.st.at; });
  var rj = _hrJsonProp('HRREJU_' + chat); rj = !pic && rj && String(rj.chat) === chat && _hrRejFresh(rj, now) ? rj : null;
  if (rj && (!D.length || Number(rj.at) >= D[0].st.at)){   // останнім бот питав причину відхилення — це вона
    if (!rj.thread) return; var rk = HR_TOPIC_ORDER.filter(function(k){ return String(T[k] || '') === String(rj.thread); })[0]; if (!rk) return;
    _HR_PT = at(rk); msg.message_thread_id = Number(rj.thread); if (rj.qmid) msg.reply_to_message = {message_id:rj.qmid}; return;
  }
  if (pic) D = D.filter(function(x){ return x.k !== 'sick' && (_hrTakes(x.st, x.k) || /^(doc|dfile|read|confirm)$/.test(x.st.step)); });
  if (D.length && (D.length === 1 || D[0].st.at - D[1].st.at > 1800000)){ _HR_PT = at(D[0].k); msg.home = 1; return; }
  if (D.length) _HR_MANY = D.map(function(x){ return x.k; }); if (!pic) return;
  if (T.fire && !_hrJsonProp('HRST_' + chat + '_fire')) _HR_PT = at('fire');   // чия гілка — видно із самої заяви: _hrMove
}
function _hrManyTxt(){ return '🙂 У вас кілька незавершених заявок. Надішліть це, будь ласка, в потрібну гілку: ' + _HR_MANY.map(function(k){ return '«' + HR_KINDS[k].topicName + '»'; }).join(', ') + '.'; }
var _HR_MV = 0;
function _hrMove(chat, tgId, text, kind, fid, ext, pic){   // заява не з цієї гілки: переносимо самі, фото вдруге не просимо; false — перенести нікуди
  _HR_PROPS = null;   // поки читали, у тій гілці могла з'явитись заявка
  var k = _HR_MV || !_hrPTon() ? '' : _hrAskKinds(text).filter(function(x){ return x !== kind; })[0], T = k ? _hrPTopics(String(chat)) : {}; if (!k || !T[k]) return false;
  var was = _HR_PT, to = {chat:String(chat), th:Number(T[k]), kind:k}, nm = '📂 Це заява про ' + HR_ASK_NAME[k]; _HR_PT = to; var s = _hrState(tgId); _HR_PT = was;
  if (s && !_hrTakes(s, k)){ _hrSend(chat, nm + ', а в гілці «' + HR_ASK_TOPIC[k] + '» є незавершена заявка' + (s.emp ? ' «' + _hrE(s.emp) + '»' : '') + '. Завершіть її, будь ласка, або напишіть там «скасувати», а потім надішліть фото ще раз.'); return true; }
  _hrSend(chat, nm + ', тож я переніс її в гілку «' + HR_ASK_TOPIC[k] + '». Продовжимо там.');
  _HR_PT = to; _HR_MV = 1; try { _hrOnPrivateFile(pic ? {photo:[{file_id:fid}]} : {document:{file_id:fid, file_name:'заява.' + ext}}, String(chat), tgId); } finally { _HR_MV = 0; } return true;
}
function _hrThX(chat, kind){ return _HR_PT && _HR_PT.chat === String(chat) ? _HR_PT.th : kind && _hrPTon() ? _hrPTopics(chat)[kind] || '' : ''; }
function _hrPay(method, p){   // відповідь — у ту саму гілку
  if (!_HR_PT || !_HR_PT.th || !p || !/^send/.test(method) || String(p.chat_id) !== _HR_PT.chat || p.message_thread_id != null) return p;
  var q = {}; for (var k in p) q[k] = p[k]; q.message_thread_id = _HR_PT.th; return q;
}
function _hrReviewers(){   // хто приймає заявки: CFO, кадри, юрист — прив'язані в боті
  if (_HR_PRIV_STUB) return [String(_HR_PRIV_STUB)];
  var out = []; _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER).getDataRange().getValues().slice(1).forEach(function(r){ var t = String(r[0] || ''), u = t && out.indexOf(t) < 0 ? _hrUserByTg(t) : null; if (u && (_hrReviewerRole(u.role) || Number(u.id) === 1)) out.push(t); });
  return out;
}
function _hrRejPend(msg, chat, tgId, st){   // причина відхилення — відповіддю на запит; наступним повідомленням — лише коли в гілці немає своєї чернетки
  var rt = msg.reply_to_message, p = rt ? _hrJsonProp('HRREJ_' + rt.message_id) : null; if (p && String(p.chat) === String(chat)) return p;
  p = _hrJsonProp('HRREJU_' + tgId); if (!p || !_hrRejMatch(p, chat, msg.message_thread_id, Date.now())) return null;
  return !st || (rt && String(rt.message_id) === String(p.qmid)) ? p : null;
}
function _hrRejDrop(chat, tgId){   // передумав відхиляти
  var p = _hrJsonProp('HRREJU_' + tgId); if (!p || String(p.chat) !== String(chat)) return null;
  var q = _hrJsonProp('HRREJQ_' + p.id); if (q && String(q.chat) === String(chat)) _hrDelProp('HRREJQ_' + p.id); if (p.qmid) _hrDelProp('HRREJ_' + p.qmid); _hrDelProp('HRREJU_' + tgId); return p;
}
function _hrReadOnce(msg, chat, tgId, fn){   // альбом або друге фото, поки читаємо перше
  var c = CacheService.getScriptCache(), k = 'hrrd_' + _hrStKey(tgId), mk = msg.media_group_id ? 'hrmg_' + msg.media_group_id : ''; if (mk && c.get(mk)) return null;
  if (c.get(k)) return _hrSend(chat, '⏳ Ще читаю попереднє фото. Надішліть це, будь ласка, трохи згодом.');
  c.put(k, '1', 180); if (mk) c.put(mk, '1', 600); var rk = _hrStKey(tgId); c.remove('hrcx_' + rk); _HR_RAW = {k:rk, v:_hrRaw(rk)}; try { return fn(); } finally { c.remove(k); }
}
function _hrCtxText(chat, tgId, u, text){   // у гілці без чернетки: текст — це прізвище
  var kind = _hrCtx(); if (!_hrSubmitRole(u.role, u.id)) return _hrSend(chat, '🙏 Заявки подають директори, кадри й CFO. Попросіть, будь ласка, директора подати заявку.');
  if (kind === 'hire') return _hrHirePib(chat, {tg:tgId, kind:kind}, u, text);
  return _hrByName(chat, tgId, {tg:tgId, kind:kind, step:'loc', locs:_hrUserLocs(u, _hrEmployees())}, text);
}
function _hrCtxFile(msg, chat, tgId, kind){   // фото в гілці без чернетки
  var u = _hrUserByTg(tgId); if (!u || !_hrSubmitRole(u.role, u.id)) return _hrSend(chat, '👋 Щоб увійти, надішліть, будь ласка, /start.');
  if (kind === 'sick'){ _hrSend(chat, '🙂 Для лікарняного фото не потрібне.'); return _hrAskLoc(chat, {tg:tgId, kind:kind}, u); }
  var d = msg.document, pic = msg.photo && msg.photo.length, fid = pic ? msg.photo[pic - 1].file_id : d ? d.file_id : '', ext = pic ? 'jpg' : (/\.([A-Za-z0-9]{2,5})$/.exec(String((d && d.file_name) || '')) || ['', ''])[1].toLowerCase();
  if (!/^(jpe?g|png|webp|pdf)$/.test(ext)) return _hrSend(chat, '📎 Такий файл я не відкрию. Надішліть, будь ласка, фото або PDF.');
  if (kind === 'hire') return _hrHirePhoto(chat, tgId, u, fid, ext, pic);
  _hrSend(chat, '🔎 Дякую, читаю заяву. Це займе кілька секунд.');
  var st = {tg:tgId, kind:'vac', step:'loc', who:u.name, locs:_hrUserLocs(u, _hrEmployees())}, r = _hrReadVac(fid, ext, st.locs);
  if (_hrStale(chat, tgId)) return null;
  if (!r) return _hrSend(chat, '📷 Не вдалося прочитати фото. Спробуйте, будь ласка, зняти заяву рівно й при світлі або напишіть прізвище працівника.');
  if (!r.p.ok) return _hrMove(chat, tgId, r.p.text, 'vac', fid, ext, pic) ? null : _hrSend(chat, _hrNotAsk(r.p.text, 'vac'));
  st.ph = {fid:fid, ext:ext, pic:pic ? 1 : 0, text:r.p.text}; st.av = r.p;
  if (r.sure){ st.auto = 1; return _hrPickEmp(chat, tgId, st, r.emps[0]); }
  if (r.emps.length && r.emps.length <= 20) return _hrChoose(chat, tgId, st, r.emps);
  _hrStateSet(tgId, st); return _hrAsk(chat, '✏️ Заяву прочитав, але прізвище не розібрав. Напишіть, будь ласка, <b>прізвище</b> працівника.');
}
function _hrHasName(text, emp){   // прізвище й ім'я працівника — поруч у заяві, у будь-якому відмінку
  var y = function(x){ return _nameFold(x).replace(/и/g, 'і'); }, n = String(emp || '').trim().split(/\s+/).map(y), ws = _nameFold(String(text || '')).split(/[^а-яіїєґ'-]+/).filter(Boolean).map(y); if (n.length < 2) return false;
  var end = /^(а|я|у|ю|і|ї|е|ем|єм|ом|ою|ею|єю|ої|ій|ого|ому|ім|ові|еві|єві)?$/;
  var ok = function(w, x0, cut){ return !!w && [x0, x0.replace(/[ео](ць|нь|к)$/, '$1'), x0.replace(/і([а-яґ]ь?)$/, 'о$1')].some(function(x){ var k = 0; while (k < w.length && k < x.length && w[k] === x[k]) k++; return w === x || (k >= Math.max(2, x.length - cut) && /^(а|я|о|е|і|ї|ь|й|ій|ья|ьй)?$/.test(x.slice(k)) && end.test(w.slice(k))); }); };
  return ws.some(function(w, i){ return ok(w, n[0], 2) && [i + 1, i - 1, i - 2].some(function(j){ return ok(ws[j], n[1], 1) || (ws[j] && n[1].length > 4 && _hrLev(ws[j], n[1].replace(/[ая]$/, 'і')) <= 0); }); });
}
function _hrSumWhy(st){   // чому не подаємо самі: бот не зміг звірити
  if (st.kind === 'sick') return []; var out = [], p = st.kind === 'fire' ? st.ph : st.kind === 'vac' ? st.av : null, D = _hrIsoToDmy, all = (st.eye || []).concat(st.warns || []).join(' ');
  if (st.kind === 'hire'){ if (!st.hok) out.push('заяву не зміг прочитати повністю: ПІБ «' + st.emp + '» і вихід ' + D(st.from)); }
  else if (!p || !p.text) out.push('заяву на фото не прочитав');
  else {
    if (p.ok !== true && _hrKeyAt(p.text, st.kind === 'vac' ? 'відпустк' : '') < 0) out.push('на фото не видно заяви ' + (st.kind === 'fire' ? 'про звільнення' : 'про відпустку'));
    if (!_hrHasName(p.text, st.emp)) out.push('у заяві не знайшов «' + st.emp + '»');
    if (st.kind === 'fire' ? (p.read || p.from) !== st.from : p.from !== st.from || p.to !== st.to) out.push('дату в заяві не розібрав, у заявці ' + D(st.from) + (st.to ? ' – ' + D(st.to) : ''));
    if (p.text.indexOf('¦') >= 0) out.push('текст прочитав неточно, помилки міг пропустити');
  }
  var sp = all.match(/написано «[^»]*» → має бути «[^»]*»/g); if (sp) out.push('можлива описка: ' + sp.join('; ')); if (/підпис працівника/.test(all)) out.push('не бачу підпису працівника'); else if (/шапка заяви/.test(all) || (p && p.text && p.text.length >= 880)) out.push('шапку й підпис перевірити не зміг'); return out;
}
var HR_HIRE_EARLY = /^(hstart|loc|pib|pos|legal|hdate|salary)$/;   // до документів: фото — це заява про прийом
var HR_ID_RE = /паспорт|громадян|платник|ідентифікац|серія|народжен|област[іь]|довідка|свідоцтв|диплом|медичн|реквізит|стать/;
function _hrOcrOnly(fid, ext){   // чи заява це взагалі: лише Google — паспорт, код, довідки ШІ не показуємо
  try { var b = _hrTgBlob(fid); _HR_RD.now = ''; return b ? _nameFold(_hrOcr(b.getBytes(), ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg', HR_OCR_LANGS)[0] || '') : ''; }
  catch(e){ _hrLogErr('розпізнавання фото: ' + String(e && e.message || e).slice(0, 150)); return null; }   // null — збій, а не порожнє фото
}
function _hrAppTxt(t){ return /прошу/.test(t) || (/заява/.test(t) && !HR_ID_RE.test(t)); }
function _hrIsDoc(t){ return !/прошу|заяв|прийнят|призначит/.test(t) && HR_ID_RE.test(t); }   // напевно документ, а не заява
var HR_OCR_FAIL = '📷 Не вдалося відкрити фото. Надішліть його, будь ласка, ще раз за хвилину.';
function _hrHirePhoto(chat, tgId, u, fid, ext, pic){
  var old = _hrState(tgId), st = old && old.kind === 'hire' && old.emp && HR_HIRE_EARLY.test(old.step) && !(old.at && Date.now() - old.at > 43200000) ? old : {tg:tgId, kind:'hire', step:'hstart'}; st.who = u.name;
  var early = !!old && old.kind === 'hire' && old.step !== 'hstart' && HR_HIRE_EARLY.test(old.step), had = early && !!(old.ha || old.step === 'salary');
  _hrSend(chat, early ? '🔎 Дякую, дивлюсь фото. Це займе кілька секунд.' : '🔎 Дякую, читаю заяву. Це займе кілька секунд.');
  if (!_HR_MV){   // паспорт і код часто кидають раніше, ніж бот просить: спершу дивиться Google, ШІ — лише заяви
    var ot = _hrOcrOnly(fid, ext), redo = had && old.step === 'salary' && (old.haw || []).some(function(x){ return !/^👀/.test(x); }); if (_hrStale(chat, tgId)) return null;
    if (ot === null) return _hrSend(chat, HR_OCR_FAIL);
    if (had && !redo ? !_hrAppTxt(ot) : _hrIsDoc(ot)) return _hrSend(chat, !early ? '📎 Це документ, а не заява. Почніть, будь ласка, з фото заяви про прийом або напишіть ПІБ нового працівника. Документи попрошу після окладу.'
      : (old.step === 'salary' ? '📎 Дякую, документи прийму після окладу. Напишіть, будь ласка, <b>оклад</b> числом, наприклад 18000.' : '📎 Дякую, документи прийму трохи згодом. Спершу дайте, будь ласка, відповідь на запитання вище.') + '\nДалі попрошу документи по одному, перший — паспорт. Це фото тоді надішліть ще раз.' + '\n\nЯкщо це нова заява, напишіть «скасувати» й надішліть її знову.');
  }
  var x = '', td = _hrToday(); try { var b = _hrTgBlob(fid); x = b ? _hrReadText(b.getBytes(), ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg')[0] || '' : ''; } catch(e){ _hrLogErr('читання заяви: ' + String(e && e.message || e).slice(0, 150)); }
  if (_hrStale(chat, tgId)) return null;
  if (!x) return _hrSend(chat, '📷 Не вдалося прочитати фото. Спробуйте, будь ласка, зняти заяву рівно й при світлі або напишіть ПІБ нового працівника.');
  var p = _hrAskParse(x, 'hire', td); if (!p.ok) return _hrMove(chat, tgId, p.text, 'hire', fid, ext, pic) ? null : _hrSend(chat, st === old ? '📷 На фото не бачу заяви про прийом. Надішліть, будь ласка, чіткіше фото. Якщо помилки в заяві немає, дайте відповідь на запитання вище.' : _hrNotAsk(p.text, 'hire'));
  if (st.emp && _hrOtherHire(p.text, st.emp)) return _hrSend(chat, _hrOther(st));
  st.ha = {fid:fid, ext:ext, p:p}; delete st.haw;
  var lg = _hrLegalByCode(x, _hrCodes()); if (lg) st.legal = lg; var lx = lg && st.loc ? _hrLegalsForLoc(st.loc) : []; if (lx.length && lx.indexOf(lg) < 0) delete st.loc;   // нова заява головніша за попередні відповіді
  var em = _hrEmployees(), sg = _hrPosAsk(p.text);
  if (sg || !st.pos) st.pos = _hrPosPick(sg, [st.pos || ''].concat(em.map(function(e){ return e.pos; }))); st.posRead = st.pos ? '' : sg.slice(0, 60);
  var d = _hrSane(p.from, td); if (d > td) st.from = d;
  if (st.emp) return _hrHireNext(chat, st, u);
  st.guess = _hrHireName(p.text, em); st.step = 'pib'; _hrStateSet(tgId, st);
  return st.guess ? _hrAsk(chat, '🆕 Новий працівник: <b>' + _hrE(st.guess) + '</b>\nЗвірте, будь ласка, з паспортом. Якщо не так, напишіть ПІБ правильно.', _hrYesNo('h|hn|', 'h|w|pib')) : _hrAsk(chat, '✏️ Заяву прочитав, але ПІБ не розібрав. Напишіть, будь ласка, <b>ПІБ нового працівника</b> за паспортом.');
}
// ПІБ із шапки («від кого», родовий) → називний; лише пропозиція, людина підтверджує
function _hrHireName(text, emps){
  var t0 = String(text || '').split('¦').filter(function(x){ return x.trim(); })[0] || '', z = t0.search(/(^|[^а-яіїєґ])(заява|прошу)/), tw = (z > 0 ? t0.slice(0, z) : '').split(/[^а-яіїєґ'-]+/).filter(Boolean), i = tw.length - 1; while (i >= 2 && !_hrPatrOk(tw[i])) i--; if (i < 2) return '';
  var patr = _hrPatrOk(tw[i]), n = tw[i - 1], l = tw[i - 2], fem = /а$/.test(patr), nom = tw[i] === patr, ends = function(w, T){ for (var k = 0; k < T.length; k++) if (T[k][0].test(w)) return w.replace(T[k][0], T[k][1]); return w; };
  if (n.length < 3 || l.length < 3) return '';
  if (!nom){
    var known = emps.map(function(e){ return _nameFold(e.first); }).filter(function(x){ return x.length > 2 && (fem ? _hrGen(x) === n : x + 'а' === n || (/[ойь]$/.test(x) && x.slice(0, -1) + (/о$/.test(x) ? 'а' : 'я') === n)); })[0];
    n = known || (fem ? ends(n, [[/([аеиіоуєїюя]|')ї$/, '$1я'], [/[жчшщ]і$/, function(x){ return x.charAt(0) + 'а'; }], [/і$/, 'я'], [/и$/, 'а']]) : ends(n, [[/ра$/, 'р'], [/([аеиіоуєї])я$/, '$1й'], [/я$/, 'ь'], [/а$/, '']]));
    l = fem ? ends(l, [[/ої$/, 'а'], [/ці$/, 'ця'], [/и$/, 'а']]) : ends(l, [[/ого$/, 'ий'], [/енка$/, 'енко'], [/(ук|юк|ак|як|ик|ік)а$/, '$1'], [/ка$/, 'ко'], [/([аеиіоуєї])я$/, '$1й'], [/я$/, 'ь'], [/а$/, '']]);
  }
  return [l, n, patr].map(function(x){ return x.split('-').map(function(y){ return y.charAt(0).toUpperCase() + y.slice(1); }).join('-'); }).join(' ');
}
function _hrHirePib(chat, st, u, text){
  if (!_hrPibOk(text)) return _hrSend(chat, '🙂 Надішліть, будь ласка, фото заяви про прийом або напишіть ПІБ нового працівника повністю, наприклад «Шевченко Олена Петрівна».');
  st.emp = String(text).trim().replace(/\s+/g, ' '); delete st.guess; return _hrHireNext(chat, st, u);
}
function _hrHireLocs(st, u){   // спершу локації юрособи із заяви; закриті й чужі (HR_LOC_HIDE у «Кадри_Налаштування») не показуємо
  var all = _hrUserLocs(u, _hrEmployees()), hide = ''; _hrSheet(HR_SET_SHEET, HR_SET_HEADER).getDataRange().getValues().forEach(function(r){ if (String(r[0]).trim() === 'HR_LOC_HIDE') hide = String(r[1] || ''); });
  hide = hide.split(';').map(function(x){ return _nameFold(x); }).filter(Boolean); var vis = all.filter(function(l){ var f = _nameFold(l); return !hide.some(function(x){ return f.indexOf(x) >= 0; }); }); if (!vis.length) vis = all;
  var own = st.legal ? vis.filter(function(l){ return _hrLegalsForLoc(l).indexOf(st.legal) >= 0; }) : []; return own.length ? own : vis;
}
function _hrOtherHire(text, emp){   // напевно інша людина: ПІБ прочитано, і прізвище починається інакше
  var g = _nameFold(_hrHireName(text, _hrEmployees())), e = _nameFold(emp); return !!g && !_hrHasName(text, emp) && g.slice(0, 3) !== e.slice(0, 3);
}
function _hrHireOk(p, st){ return p && p.ok && p.text.length < 880 && p.text.indexOf('¦') < 0 && p.from === st.from && _hrHasName(p.text, st.emp) ? 1 : 0; }
function _hrHireNext(chat, st, u){   // питаємо лише те, чого немає в заяві
  if (!st.emp) return _hrAskLoc(chat, st, u);
  var td = _hrToday();
  if (!st.loc){
    var L = _hrHireLocs(st, u); if (!L.length){ _hrStateSet(st.tg, null); return _hrSend(chat, '🙏 Не бачу локацій, за які ви відповідаєте. Напишіть, будь ласка, у кадри.'); }
    if (L.length === 1) st.loc = L[0]; else { st.locs = L; st.step = 'loc'; _hrStateSet(st.tg, st); return L.length <= 8 ? _hrAsk(chat, '📍 <b>Локація</b> нового працівника?', _hrGrid(L.map(function(l, i){ return {text:l, callback_data:'h|l|' + i}; }), 2)) : _hrAsk(chat, '📍 Напишіть, будь ласка, <b>локацію</b>, досить перших літер.'); }
  }
  if (!st.pos && _hrNoBtn(chat)){ st.step = 'pos'; _hrStateSet(st.tg, st); return _hrAsk(chat, st.posRead ? '✏️ У заяві посада «' + _hrE(st.posRead) + '». Напишіть, будь ласка, <b>посаду</b> для наказу, наприклад «юрист».' : '✏️ Напишіть, будь ласка, <b>посаду</b>, наприклад «вихователь».'); }
  if (!st.pos){
    st.posList = _hrPositions(_hrEmployees()); st.step = 'pos'; _hrStateSet(st.tg, st);
    return _hrAsk(chat, '👤 Оберіть, будь ласка, посаду:', _hrGrid(st.posList.map(function(p, i){ return {text:p, callback_data:'h|o|' + i}; }), 2).concat([[{text:'іншої немає в списку', callback_data:'h|o|-1'}]]));
  }
  var G = _hrLegalsForLoc(st.loc); if (st.legal && st.legal !== 'не внесено' && G.length && G.indexOf(st.legal) < 0) st.legal = ''; if (!st.legal && G.length === 1) st.legal = G[0];
  if (!st.legal){
    st.legals = G; st.step = 'legal'; _hrStateSet(st.tg, st);
    if (!G.length) return _hrAsk(chat, '☝️ Для локації ' + _hrE(st.loc) + ' ще не внесено компанію. Попросіть, будь ласка, кадри внести її або продовжуйте без неї.', [[{text:'продовжити — «не внесено»', callback_data:'h|j|-1'}]]);
    return _hrAsk(chat, '🏢 Оберіть, будь ласка, юрособу:', _hrGrid(G.map(function(n, i){ return {text:n, callback_data:'h|j|' + i}; }), 1));
  }
  if (!st.from){ st.step = 'hdate'; _hrStateSet(st.tg, st); return _hrAsk(chat, '📅 З якої дати працівник <b>виходить</b> на роботу? Напишіть, наприклад, 12.01.2027. Це може бути завтра або пізніше.\n\n' + HR_DPS_WARN); }
  if (st.ha && !st.haw){ st.haw = _hrAskChk(st.ha.p, st, st.emp, td); st.hok = _hrHireOk(st.ha.p, st); }
  st.step = 'salary'; _hrStateSet(st.tg, st);
  var H = '🆕 <b>' + _hrE(st.emp) + '</b>\n' + _hrE(st.loc) + ' · ' + _hrE(st.pos) + '\n' + _hrE(st.legal) + '\nВихід: ' + _hrIsoToDmy(st.from) + '\n', w = st.ha ? st.haw : [], bad = w.filter(function(x){ return !/^👀/.test(x); }), eye = w.filter(function(x){ return /^👀/.test(x); });
  if (bad.length) return _hrAsk(chat, H + '\n📝 <b>Заяву прочитав, треба дещо виправити:</b>\n' + _hrE(bad.map(function(x){ return x.replace(/^⚠️ заява: /, '• '); }).concat(eye).join('\n')) + '\n\nПопросіть, будь ласка, працівника переписати заяву й надішліть сюди нове фото. Оклад запитаю після нього.\nЯкщо помилки немає, напишіть <b>оклад</b> числом. Документи попрошу після окладу.');
  return _hrAsk(chat, H + (st.ha ? (eye.length ? '\n👌 Помилок у заяві не бачу. ' + _hrE(eye.join('\n')) + '\nПереписувати не треба.\n' : '\n✅ Дякую! Заява написана правильно.\n') : '') + '\n' + HR_DPS_WARN + '\n\nЯкщо локація чи посада не та, напишіть «локація» або «посада».\n\n💵 Напишіть, будь ласка, <b>оклад у гривнях</b>, наприклад 18000. Документи попрошу після нього, по одному.');
}
function _hrReadVac(fid, ext, locs){
  try { var b = _hrTgBlob(fid); if (!b) return null;
    var x = _hrReadText(b.getBytes(), ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg')[0], td = _hrToday(); if (!x) return null;
    var a = _hrAppParse(x, _hrEmployees().filter(function(e){ return locs.indexOf(e.loc) >= 0; }), td, 'відпустк'); return {emps:a.emps, sure:a.sure, p:_hrAskParse(x, 'vac', td)};
  } catch(e){ _hrLogErr('читання заяви: ' + String(e && e.message || e).slice(0, 150)); return null; }
}
function _hrVacWarn(st, c){ return c.warns.concat(st.av && (st.docs || []).length ? _hrAskChk(st.av, st, _hrFullName(st.loc, st.emp), _hrToday()) : []); }
function _hrSane(x, today){ return x && _hrParseDate(_hrIsoToDmy(x), today) === x && x >= _hrAddDays(today, -31) && x <= _hrAddDays(today, 366) ? x : ''; }
function _hrVacNext(chat, st){   // заяву вже прочитано: питаємо лише те, чого в ній не розібрали
  var p = st.av || {}; if (!(st.docs || []).length) _hrLegalFromApp(st, p.text);
  if (st.ph && !(st.docs || []).length){
    var s = _hrSaveTgFile(st.ph.fid, st.ph.ext, 'Заява про відпустку', st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp);
    if (s.error){ delete st.ph; _hrSend(chat, _hrNoSave(s.error, true)); } else { st.folderUrl = s.folderUrl; st.docs = [{n:'Заява про відпустку', fid:s.id}]; _hrDraftLink(st); }
  }
  if (!st.vtype) st.vtype = p.vt || '';
  if (!st.vtype){ st.step = 'vtype'; _hrStateSet(st.tg, st); return _hrAsk(chat, '🏖 Яка це відпустка? Оберіть, будь ласка:', HR_VAC_BTN); }
  if (!st.noav){ var td = _hrToday(); p.from = _hrSane(p.from, td); p.to = _hrSane(p.to, td); if (!st.from) st.from = p.from; if (!st.to && st.from && p.to >= st.from) st.to = p.to; }
  if (!st.from){ st.step = 'from'; _hrStateSet(st.tg, st); return _hrAsk(chat, '📅 З якої дати відпустка? Напишіть, наприклад, 12.01.2027.'); }
  if (!st.to){ st.step = 'to'; _hrStateSet(st.tg, st); return _hrAsk(chat, '📅 Початок: ' + _hrIsoToDmy(st.from) + '. До якої дати включно? Напишіть, наприклад, ' + _hrIsoToDmy(_hrAddDays(st.from, 13)) + '.'); }
  var c = _hrVacChecks(st);
  if (c.block){ st.step = 'from'; st.noav = 1; delete st.from; delete st.to; _hrStateSet(st.tg, st); return _hrAsk(chat, '☝️ ' + _hrE(c.block) + '\nЗ якої дати відпустка? Напишіть, будь ласка, ще раз.'); }
  st.warns = _hrVacWarn(st, c); return _hrSummary(chat, st);
}
function _hrGroupFile(msg, chat){   // фото за звичкою кинули в групу: забираємо в бот
  var from = msg.from || {}, th = String(msg.message_thread_id || ''), kind = th && HR_TOPIC_ORDER.filter(function(k){ return String(_hrProp(HR_KINDS[k].topic)) === th; })[0];
  if (!kind || from.is_bot) return {ok:true, ignored:'group-file'};
  if (msg.media_group_id){ var c = CacheService.getScriptCache(), mk = 'hrmg_' + msg.media_group_id; if (c.get(mk)) return {ok:true, ignored:'album'}; c.put(mk, '1', 600); }
  var u = _hrUserByTg(from.id), ok = !!(u && _hrSubmitRole(u.role, u.id)), T = ok ? _hrPTopics(String(from.id)) : {}, take = !!(ok && T[kind] && kind !== 'sick'), busy = false;
  if (take){ _HR_PT = {chat:String(from.id), th:Number(T[kind]), kind:kind}; var s0 = _hrState(String(from.id)); busy = !!s0 && !_hrTakes(s0, kind); }
  var nm = _hrProp('HR_BOT_NAME'); if (!nm){ var me = _hrApi('getMe', {}); nm = me && me.ok ? me.result.username : ''; if (nm) _hrSetProp('HR_BOT_NAME', nm); }
  var link = '<a href="https://t.me/' + nm + (T[kind] ? '/' + T[kind] : '') + '">m.kids Кадри → ' + HR_KINDS[kind].topicName + '</a>';
  _hrSend(chat, busy ? '🙂 У боті є незавершена заявка. Завершіть її, будь ласка, а потім надішліть це фото туди: ' + link : take ? '📥 Дякую, фото взяв. Продовжимо в боті: ' + link : '🙂 Заяви приймаю в боті. Надішліть, будь ласка, туди: ' + link, {message_thread_id:Number(th), reply_to_message_id:msg.message_id, allow_sending_without_reply:true});
  if (take && !busy){ var mg = {}; for (var mi in msg) if (mi !== 'media_group_id') mg[mi] = msg[mi]; _hrOnPrivateFile(mg, String(from.id), String(from.id)); }
  return {ok:true, kind:'group-file', taken:take && !busy};
}
// {key, off?} — вмикає гілки в чаті з ботом і створює їх тим, хто вже прив'язаний
function hrTopicsOn(p){
  var s = _hrApi('setMySettings', {has_topics_enabled:!p.off, allows_users_to_create_topics:false, has_topic_sidebar:!p.off}), me = _hrApi('getMe', {}), on = !!(me && me.ok && me.result.has_topics_enabled);
  on = on && !p.off; _hrSetProp('HR_PT', on ? '1' : ''); var out = {ok:on === !p.off, on:on, set:s && (s.ok || s.description), users:[]};
  if (on && p.hints){   // прибрати кнопки зі старих повідомлень бота (крім карток заявок) і поставити підказку без кнопок
    var keep = {}, all = PropertiesService.getScriptProperties().getProperties(); Object.keys(all).forEach(function(k){ if (/^HRMSG_/.test(k)) try { JSON.parse(all[k]).forEach(function(x){ keep[x[0] + ':' + x[1]] = 1; }); } catch(_e){} });
    out.hints = []; _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER).getDataRange().getValues().slice(1).forEach(function(r){
      var tg = String(r[0] || ''), T = _hrJsonProp('HRPT_' + tg); if (!T) return; var ids = Object.keys(T).map(function(k){ return Number(T[k]); }), a = Math.min.apply(null, ids) + 1, n = 0;
      for (var b = 0; b < 4; b++){
        var rq = []; for (var i = a + b * 20; i < a + (b + 1) * 20; i++) if (!keep[tg + ':' + i]) rq.push({url:'https://api.telegram.org/bot' + _hrProp('HR_BOT_TOKEN') + '/editMessageReplyMarkup', method:'post', contentType:'application/json', payload:JSON.stringify({chat_id:tg, message_id:i, reply_markup:{inline_keyboard:[]}}), muteHttpExceptions:true});
        UrlFetchApp.fetchAll(rq).forEach(function(x){ if (x.getResponseCode() === 200) n++; }); Utilities.sleep(800);
      }
      HR_TOPIC_ORDER.forEach(function(k){ if (T[k]) _hrSend(tg, HR_PT_HINT[k], {message_thread_id:Number(T[k]), disable_notification:true}); }); out.hints.push({topics:T, cleaned:n});
    });
  }
  if (on) _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER).getDataRange().getValues().slice(1).forEach(function(r){ var u = r[0] && _hrUserByTg(r[0]); if (u && _hrSubmitRole(u.role, u.id)) out.users.push({name:u.name, topics:Object.keys(_hrPTopics(String(r[0]))).length}); });
  return out;
}
function _hrApiAll(calls){
  var tok = _hrProp('HR_BOT_TOKEN'); if (!tok) return calls.map(function(){ return {ok:false, description:'no HR_BOT_TOKEN'}; });
  if (_HR_STUB || _HR_PRIV_STUB) return calls.map(function(c){ return _HR_STUB ? (_HR_STUB.push(c[0]), {ok:true, result:{message_id:0}}) : _hrApi(c[0], c[1]); });
  try {
    return UrlFetchApp.fetchAll(calls.map(function(c){ return {url:'https://api.telegram.org/bot' + tok + '/' + c[0], method:'post', contentType:'application/json',
      payload:JSON.stringify(c[1] || {}), muteHttpExceptions:true}; })).map(function(r){ try { return JSON.parse(r.getContentText()); } catch(_j){ return {ok:false}; } });
  } catch(e){ return calls.map(function(){ return {ok:false, description:String(e && e.message || e)}; }); }
}
var _HR_NO_GROUP = false, _HR_GROUP_BLOCKED = 0;   // v1.3 hrFileTest: будь-яке звернення до групи — відмова
function _hrApi(method, payload){
  payload = _hrPay(method, payload);
  if (_HR_NO_GROUP && payload && payload.chat_id != null && String(payload.chat_id) !== _HR_NO_GROUP){ _HR_GROUP_BLOCKED++; return {ok:false, description:'тест: лише приват CFO'}; }
  var tok = _hrProp('HR_BOT_TOKEN');
  if (!tok) return {ok:false, description:'no HR_BOT_TOKEN'};
  if (_HR_STUB && method !== 'getMe'){ _HR_STUB.push(method); return {ok:true, result:{message_id:0}}; }   // hrBotBench: без надсилання
  if (_HR_PRIV_STUB && payload && String(payload.chat_id || payload.callback_query_id && _HR_PRIV_STUB) === String(_HR_PRIV_STUB)){ if (_HR_PRIV_LOG && payload.text) _HR_PRIV_LOG.push(String(payload.text).slice(0, 160)); return {ok:true, result:{message_id:0}}; }
  try {
    var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/' + method, {
      method:'post', contentType:'application/json', payload:JSON.stringify(payload || {}), muteHttpExceptions:true});
    var jr = JSON.parse(res.getContentText());
    if (!jr.ok && payload && payload.message_thread_id && Number(payload.chat_id) > 0 && /thread|topic/i.test(String(jr.description))){   // гілку в боті видалено — у загальний чат, гілку створимо знову
      var T0 = _hrJsonProp('HRPT_' + payload.chat_id) || {}; Object.keys(T0).forEach(function(k){ if (String(T0[k]) === String(payload.message_thread_id)) delete T0[k]; }); _hrSetProp('HRPT_' + payload.chat_id, JSON.stringify(T0));
      var q0 = {}; for (var k0 in payload) if (k0 !== 'message_thread_id') q0[k0] = payload[k0]; if (_HR_PT && _HR_PT.chat === String(payload.chat_id) && String(_HR_PT.th) === String(payload.message_thread_id)) _HR_PT.th = 0; return _hrApi(method, q0);
    }
    if (_HR_GROUP_SENT && method === 'sendMessage' && jr && jr.ok) _HR_GROUP_SENT.push({chat:payload.chat_id, mid:jr.result.message_id});
    return jr;
  } catch(e){ return {ok:false, description:String(e && e.message || e)}; }
}
function _hrSend(chatId, text, extra){
  var pl = _hrPlain(chatId, text, extra); if (pl){ text = pl.text; extra = pl.extra; }
  var p = {chat_id:chatId, text:String(text), parse_mode:'HTML', disable_web_page_preview:true};
  if (extra) for (var k in extra) p[k] = extra[k];
  return _hrApi('sendMessage', p);
}
function _hrE(s){ return _htmlEsc(s); }

// ── чисті помічники (тести) ────────────────────────────────────────────────
// «ДД.ММ.РРРР» / «ДД.ММ.РР» / «ДД.ММ» (рік — todayIso) → 'yyyy-MM-dd' або ''.
function _hrParseDate(s, todayIso){
  var m = /^\s*(\d{1,2})[.\/\-](\d{1,2})(?:[.\/\-](\d{2}|\d{4}))?\s*$/.exec(String(s || ''));
  if (!m) return '';
  var d = Number(m[1]), mo = Number(m[2]), y = m[3] ? Number(m[3]) : Number(String(todayIso || '').slice(0, 4));
  if (y < 100) y += 2000;
  if (!y || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return '';
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}
function _hrIsoToDmy(iso){ var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || '')); return m ? m[3] + '.' + m[2] + '.' + m[1] : String(iso || ''); }
function _hrDmyToIso(s){
  if (s instanceof Date) return Utilities.formatDate(s, 'Europe/Kiev', 'yyyy-MM-dd');
  var m = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(String(s || '').trim()); return m ? m[3] + '-' + m[2] + '-' + m[1] : '';
}
// календарні дні включно
function _hrDays(fromIso, toIso){
  var a = Date.parse(fromIso + 'T00:00:00Z'), b = Date.parse(toIso + 'T00:00:00Z');
  if (isNaN(a) || isNaN(b) || b < a) return 0;
  return Math.round((b - a) / 86400000) + 1;
}
function _hrAddDays(iso, n){ var t = new Date(Date.parse(iso + 'T00:00:00Z') + n * 86400000); return t.toISOString().slice(0, 10); }
// перетин [a1,a2] і [b1,b2]; порожній кінець = відкритий (лікарняний не закрито)
function _hrOverlap(a1, a2, b1, b2){
  var E = '9999-12-31';
  return a1 <= (b2 || E) && b1 <= (a2 || E);
}
// заявки того ж працівника (локація+ПІБ), відпустка/лікарняний, не відхилені, що перетинаються з [from,to]
function _hrLegalOpen(st){ return !!st.many && (!st.legal || /^не внесено/.test(st.legal)); }   // кілька компаній, а яка — не ясно: не відмовляємо й не замінюємо, лише попереджаємо
function _hrOtherLegal(a, b){ var f = function(x){ x = _nameFold(x || ''); return /^не внесено/.test(x) ? '' : x; }; return !!f(a) && !!f(b) && f(a) !== f(b); }   // оформлено у двох компаніях — це дві окремі заявки
function _hrConflicts(rows, loc, emp, fromIso, toIso, skipId, legal){
  var f = function(x){ return typeof _nameFoldTight === 'function' ? _nameFoldTight(x) : String(x || '').toLowerCase().replace(/\s+/g, ''); };
  return (rows || []).filter(function(r){
    if (skipId && r.id === skipId) return false;
    if (r.status === HR_ST.NO || (legal && _hrOtherLegal(r.legal, legal))) return false;
    if (String(r.type).indexOf(HR_KINDS.vac.title) !== 0 && String(r.type).indexOf(HR_KINDS.sick.title) !== 0) return false;
    if (String(r.loc) !== String(loc) || f(r.emp) !== f(emp)) return false;
    return !!r.from && _hrOverlap(fromIso, toIso, r.from, r.to);
  });
}
// залишок відпустки за ПІБ (рядки [ПІБ, Юрособа, Залишок, Станом на]); null — не внесено
function _hrVacLeft(rows, emp, legal){
  var f = function(x){ return String(x || '').toLowerCase().replace(/[’ʼ`]/g, "'").replace(/\s+/g, ' ').trim(); };
  var e = f(emp), hit = null;
  (rows || []).forEach(function(r){
    var n = f(r[0]); if (!n || String(r[2]).trim() === '') return;
    if (n === e || n.indexOf(e + ' ') === 0){
      if (!hit || (legal && f(r[1]) === f(legal))) hit = {left:Number(String(r[2]).replace(',', '.')), asOf:r[3], legal:String(r[1] || '')};
    }
  });
  return hit && !isNaN(hit.left) ? hit : null;
}
function _hrReviewerRole(role){ var r = String(role || '').trim().toLowerCase(); return r === 'cfo' || r === 'legal' || /(^|_)hr(_|$)/.test(r); }   // v1.9.3: юрист веде кадри — подає й приймає (рішення CFO 28.12.2026)
function _hrSubmitRole(role, uid){ var r = String(role || '').trim().toLowerCase(); return Number(uid) === 1 || r === 'cfo' || r === 'director' || _hrReviewerRole(r); }
function _hrPibOk(s){ var p = String(s || '').trim().split(/\s+/); return p.length >= 2 && p.length <= 4 && p.every(function(w){ return /^[A-Za-zА-Яа-яІіЇїЄєҐґ'’ʼ\-]{2,}$/.test(w); }); }
function _hrSalary(s){ var n = Number(String(s || '').replace(/\s+/g, '').replace(',', '.')); return isFinite(n) && n > 0 && n < 10000000 ? Math.round(n * 100) / 100 : 0; }

// ── аркуші ─────────────────────────────────────────────────────────────────
function _hrSheet(name, header){
  var mk = 'sh:' + name; if (!_HR_NOCACHE && _HR_MEMO[mk]) return _HR_MEMO[mk];   // v7.748: один openById/перевірка шапки на виконання
  var sh = _hrSheetOpen(name, header); if (!_HR_NOCACHE) _HR_MEMO[mk] = sh; return sh;
}
function _hrSheetOpen(name, header){
  var ss = SpreadsheetApp.openById(CONFIG_SHEET_ID), sh = ss.getSheetByName(name);
  if (!sh){ sh = ss.insertSheet(name); sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold'); sh.setFrozenRows(1); sh.getRange(1, 1, sh.getMaxRows(), header.length).setNumberFormat('@'); }
  else if (sh.getLastColumn() < header.length){ sh.getRange(1, 1, 1, header.length).setValues([header]); }
  return sh;
}
function _hrHrLegalCol(create){
  var sh = _getHrSheet(), w = sh.getLastColumn(), hd = sh.getRange(1, 1, 1, Math.max(w, 1)).getValues()[0].map(function(x){ return String(x).trim(); });
  var i = hd.indexOf(HR_LEGAL_HEADER); if (i >= 0) return i + 1;
  if (!create) return 0;
  var col = Math.max(w + 1, HR_RATE_HIST_COL + 1);   // після AB (AA = UID, AB = історія ставок) → AC
  if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
  sh.getRange(1, col).setValue(HR_LEGAL_HEADER);
  return col;
}

// ── журнал дій: збираємо за виконання, пишемо раз наприкінці; збій журналу роботу не спиняє ──
var _HR_J = [];
function _hrJ(tg, name, act, x, note){   // x — чернетка (kind, emp, loc) або рядок заявки
  if (_HR_FAKE_FILE || _HR_PRIV_STUB || _HR_STUB) return;
  try { x = x || {}; var K = HR_KINDS[x.kind]; _HR_J.push([_hrNow(), name || (tg && _hrUserByTg(tg) || {}).name || '—', act, x['Тип'] ? String(x['Тип']).split(' · ')[0] : K ? K.title : '', x['Працівник'] || x.emp || '', x['Локація'] || x.loc || '', x['ID'] || '', String(note || '').replace(/\s+/g, ' ').slice(0, 400), tg || ''].map(String)); } catch(_e){}
}
function _hrIsReq(st){ return !!(st && st.emp && HR_KINDS[st.kind] && HR_KINDS[st.kind].topic); }   // чернетка заявки, а не документи працівника
function _hrJSeed(reqs, a){   // перший запис: те, що вже відомо із заявок
  var out = []; reqs.forEach(function(o){ var add = function(t, who, act, note, tg){ if (t && !a.some(function(x){ return x[6] === String(o['ID']) && x[2] === act; })) out.push([t, who, act, String(o['Тип']).split(' · ')[0], o['Працівник'], o['Локація'], o['ID'], note || '', tg || ''].map(String)); };
    add(o['Коли'], o['Директор'], 'Подано', '', o['DirTgId']); if (o['Статус'] !== HR_ST.NEW) add(o['Коли опрацьовано'], o['Ким опрацьовано'], o['Статус'] === HR_ST.OK ? 'Прийнято' : 'Відхилено', o['Причина відхилення']); });
  return out.sort(function(a, b){ var k = function(t){ return _hrDmyToIso(t.slice(0, 10)) + t.slice(10); }; return k(a[0]) < k(b[0]) ? -1 : k(a[0]) > k(b[0]) ? 1 : 0; });
}
function _hrJFlush(){
  if (!_HR_J.length) return; var a = _HR_J, mine = a.slice(-15), lock = null, got = false, done = false, P = PropertiesService.getScriptProperties(); _HR_J = [];
  try { lock = LockService.getScriptLock(); got = lock.tryLock(30000); if (!got) throw new Error('зайнято, допишу згодом');
    var all = P.getProperties(), late = Object.keys(all).filter(function(k){ return k.indexOf('HRJQ_') === 0; }).sort(), old = [];   // те, що минулого разу не встигли
    late.forEach(function(k){ try { old = old.concat(JSON.parse(all[k])); } catch(_j){} }); a = old.concat(a);
    var sh = _hrSheet(HR_LOG_SHEET, HR_LOG_HEADER); if (sh.getLastRow() < 2) a = _hrJSeed(_hrReqRows().map(_hrReqObj), a).concat(a);
    var more = sh.getLastRow() + a.length - sh.getMaxRows(); if (more > 0) sh.insertRowsAfter(sh.getMaxRows(), more + 200);
    sh.getRange(sh.getLastRow() + 1, 1, a.length, HR_LOG_HEADER.length).setNumberFormat('@').setValues(a); SpreadsheetApp.flush(); done = true; late.forEach(function(k){ P.deleteProperty(k); });
  } catch(e){ if (!done) try { if (Object.keys(P.getProperties()).filter(function(k){ return k.indexOf('HRJQ_') === 0; }).length < 100) P.setProperty('HRJQ_' + Date.now() + '_' + Math.floor(Math.random() * 1000), JSON.stringify(mine)); } catch(_q){} _hrLogErr('журнал: ' + String(e && e.message || e).slice(0, 200)); } finally { if (got) lock.releaseLock(); }
}
function _hrJPick(rows, q, locs, tg){   // locs null — бачить усе; інакше свої локації й свої дії. Найновіші першими
  var f = _nameFold(q || ''), id = /^[kк]-?(\d+)$/i.exec(String(q || '').trim());
  return rows.filter(function(r){ return r[0] && (!locs || locs.indexOf(String(r[5])) >= 0 || String(r[8]) === String(tg)) && (id ? String(r[6]) === 'K-' + id[1] : !f || [r[1], r[4], r[5]].some(function(x){ return _nameFold(x).indexOf(f) >= 0; })); }).reverse();
}
function _hrJShow(chat, tgId, u, q){
  var all = _hrReviewerRole(u.role) || Number(u.id) === 1, jr = _hrSheet(HR_LOG_SHEET, HR_LOG_HEADER).getDataRange().getValues().slice(1), rows = _hrJPick(jr.length ? jr : _hrJSeed(_hrReqRows().map(_hrReqObj), []), q, all ? null : _hrUserLocs(u, _hrEmployees()), tgId), out = '', day = '', n = 0;
  rows.slice(0, 25).some(function(r){
    var d = String(r[0]).slice(0, 10), x = (d !== day ? '\n\n<b>' + _hrE(d) + '</b>' : '') + '\n' + _hrE(String(r[0]).slice(11)) + ' <b>' + _hrE(r[1]) + '</b> — ' + _hrE(r[2]) + (r[4] ? ': ' + _hrE([String(r[3]).toLowerCase(), r[4], r[5]].filter(Boolean).join(', ')) : '') + (r[6] ? ' · № ' + _hrE(r[6]) : '') + (r[7] ? '\n   ' + _hrE(String(r[7]).slice(0, 160)) : '');
    if (out.length + x.length > 3500) return true; out += x; day = d; n++; return false; });
  return _hrSend(chat, '📒 <b>Журнал кадрів</b>' + (q ? ' · ' + _hrE(q) : '') + (out || '\n\nПоки записів немає.') + (rows.length > n ? '\n\n…і ще ' + (rows.length - n) + ' раніше' : '') + '\n\nПотрібна одна людина або заявка? Напишіть, наприклад, «журнал Прізвище» чи «журнал K-2».');
}
// ── користувачі ────────────────────────────────────────────────────────────
function _hrUserByTg(tgId){
  // v7.748: прив'язки (лише A:B «Кадри_Користувачі») і активні користувачі — з кешу 10 хв
  var map = _hrCached('tg', function(){
    var sh = _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER), n = sh.getLastRow() - 1, m = {};
    if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach(function(r){ if (r[0] !== '') m[String(r[0])] = Number(r[1]) || 0; });
    return m;
  });
  var uid = map[String(tgId)]; if (!uid) return null;
  var u = _hrCached('actors', _hrActorsLoad)[String(uid)];
  if (!u) return null;   // деактивовано / видалено
  return {tgId:String(tgId), id:uid, name:u.name, role:u.role, loc:u.loc};
}
function _hrActorsLoad(){
  var sh = _getUsersSheet(), n = sh.getLastRow() - 1, out = {}; if (n < 1) return out;
  sh.getRange(2, 1, n, sh.getLastColumn()).getValues().forEach(function(r){
    var u = _parseUserRow(r); if (!u.id || !u.active || _roleRetired(u.role)) return;
    out[String(u.id)] = {name:u.name, role:u.role, loc:u.loc};
  });
  return out;
}
// без _resolveActorId (у вебхуку немає токена) — пряме читання «Користувачів», лише активні
function _getActorRaw_(uid){
  var v = _getUsersSheet().getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (Number(v[i][0]) === Number(uid)){
    var u = _parseUserRow(v[i]); if (!u.active || _roleRetired(u.role)) return null; delete u.password; return u;
  }
  return null;
}
function _hrBindUser(tgId, u){
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER), v = sh.getDataRange().getValues(), row = -1;
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === String(tgId)){ row = i + 1; break; }
    var rec = [String(tgId), Number(u.id), u.name, u.role, u.loc, Utilities.formatDate(new Date(), 'Europe/Kiev', 'dd.MM.yyyy HH:mm')];
    if (row < 0) row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, rec.length).setNumberFormat('@').setValues([rec.map(String)]);
  } finally { lock.releaseLock(); }
  _hrJ(tgId, u.name, 'Вхід у бота', {loc:u.loc});
  _hrCacheDrop('tg'); _hrCacheDrop('actors');   // v7.748: нова прив'язка видна одразу
}
// v1.10: вхід без пароля — номер, підтверджений Telegram → працівник у кадровій таблиці → його ж користувач m.kids (роль звідти, нових прав немає)
function _hrPhoneKey(x){ var d = String(x == null ? '' : x).replace(/\D/g, ''); return d.length >= 9 ? d.slice(-9) : ''; }
function _hrPersonKey(x){ return _nameFold(x).replace(/['ь]/g, '').replace(/[иіїйы]/g, 'і').replace(/[еєэё]/g, 'е').split(' ').slice(0, 2).join(' '); }   // «Юлия» = «Юлія»
function _hrPhoneUser(phone, rows, users){
  var k = _hrPhoneKey(phone), who = {}; if (!k) return {error:'номер не розпізнано'};
  rows.forEach(function(e){ if (e.phone === k){ var n = _hrPersonKey(String(e.last).trim() + ' ' + String(e.first).trim()); if (n.indexOf(' ') > 0) who[n] = 1; } });
  var names = Object.keys(who);
  if (!names.length) return {error:'цього номера немає серед працівників у кадровій таблиці'};
  if (names.length > 1) return {error:'цей номер записано за кількома працівниками'};
  var hit = Object.keys(users).filter(function(id){ return _hrPersonKey(users[id].name) === names[0]; });
  if (!hit.length){   // логіни директорів — «Директор <локація>» без прізвища: посада «директор» + та сама локація в кадровій таблиці
    var locs = rows.filter(function(e){ return e.phone === k && /^директор$/i.test(String(e.pos || '').trim()); }).map(function(e){ return _nameFold(e.loc); });
    hit = Object.keys(users).filter(function(id){ return _roleKey(users[id].role) === 'director' && _actorLocList(users[id]).some(function(l){ return locs.indexOf(_nameFold(l)) >= 0; }); });
  }
  if (hit.length !== 1) return {error:hit.length ? 'у m.kids кілька користувачів із таким іменем' : 'у вас немає доступу до кадрових заявок'};
  var u = users[hit[0]]; if (_roleKey(u.role) === 'cfo') return {error:'CFO входить лише за логіном'};
  return {user:{id:Number(hit[0]), name:u.name, role:u.role, loc:u.loc}};
}
function _hrPhoneRows(){
  var sh = _getHrSheet(), n = sh.getLastRow() - 1; if (n < 1) return [];
  var v = sh.getRange(2, 1, n, 15).getValues(), out = [];
  v.forEach(function(r){
    var fired = r[14] instanceof Date ? Utilities.formatDate(r[14], 'Europe/Kiev', 'dd.MM.yyyy') : String(r[14] == null ? '' : r[14]).trim();
    if (!_hrFiredPast(fired) && !/звільн/i.test(String(r[8]))) out.push({last:r[4], first:r[5], phone:_hrPhoneKey(r[6]), loc:r[2], pos:r[7]});
  });
  return out;
}
// CFO 31.12.2026: вітання лише у відповідь на /start; самі нікому його не шлемо
var HR_HELLO = '👋 <b>Вітаю! Я бот «m.kids Кадри».</b>\nДопомагаю оформити прийом, звільнення, відпустку й лікарняний.\n\n👉 <b>Що зробити зараз</b>\nПідтвердьте свій номер кнопкою внизу. Пароль не потрібен.\nЯкщо номер інший, напишіть, будь ласка, ваш <b>логін</b> m.kids.\n\n<b>Як ми працюємо</b>\n1. Ви надсилаєте фото заяви в потрібну гілку.\n2. Я читаю її й підказую, якщо треба щось уточнити.\n3. Кадри перевіряють, і готовий наказ приходить сюди.';
var HR_PHONE_KB = {keyboard:[[{text:'📱 Підтвердити мій номер', request_contact:true}]], resize_keyboard:true, one_time_keyboard:true};
function _hrOnContact(msg, chat, tgId){
  var c = msg.contact || {};
  if (_hrUserByTg(tgId)) return _hrShowMenu(chat, _hrUserByTg(tgId));
  if (!c.user_id || String(c.user_id) !== String(tgId)) return _hrSend(chat, '🙂 Це контакт іншої людини. Натисніть, будь ласка, кнопку «📱 Підтвердити мій номер».', {reply_markup:HR_PHONE_KB});
  var a = _hrPhoneUser(c.phone_number, _hrPhoneRows(), _hrActorsLoad());
  if (a.error){ _hrStateSet(tgId, {tg:tgId, step:'login'}); return _hrSend(chat, (/^цього номера немає/.test(a.error) ? '🙏 На жаль, не знайшов вашого номера в кадровій таблиці.' : '🙏 На жаль, не вдалося вас упізнати: ' + _hrE(a.error) + '.') + '\nНапишіть, будь ласка, ваш <b>логін</b> m.kids або зверніться до юриста.'); }
  _hrStateSet(tgId, null); _hrBindUser(tgId, a.user);
  _hrSend(chat, '✅ Дякую! Номер підтверджено: <b>' + _hrE(a.user.name) + '</b>. Можемо починати.', {reply_markup:{remove_keyboard:true}});
  return _hrSubmitRole(a.user.role, a.user.id) ? _hrShowMenu(chat, a.user) : _hrSend(chat, '🙏 Заявки подають директори, кадри й CFO. Попросіть, будь ласка, директора подати заявку.');
}
function _hrCfoTgIds(){
  var sh = _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER), v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) if (Number(v[i][1]) === 1 || String(v[i][3]).toLowerCase().trim() === 'cfo') out.push(String(v[i][0]));
  return out;
}
function _hrNotifyCfo(text){ _hrCfoTgIds().forEach(function(id){ _hrSend(id, text); }); }

// ── стан діалогу (приват) ─────────────────────────────────────────────────
function _hrLoginSt(st){ return !!st && (st.step === 'login' || st.step === 'pass'); }
function _hrState(tgId){ var g = function(k){ try { return JSON.parse(_hrProp(k) || 'null'); } catch(_e){ return null; } }, k = _hrStKey(tgId), st = g(k), b = st || k === 'HRST_' + tgId ? null : g('HRST_' + tgId); return st || (_hrLoginSt(b) ? b : null); }
var _HR_RAW = null;   // що це виконання востаннє записало (або побачило) у чернетці
function _hrRaw(k){ return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function _hrStale(chat, tgId, quiet){   // поки читали чи формували, людина скасувала або подала — її рішення головніше
  if (!_HR_RAW || _HR_RAW.k !== _hrStKey(tgId) || (_hrRaw(_HR_RAW.k) === _HR_RAW.v && !CacheService.getScriptCache().get('hrcx_' + _HR_RAW.k))) return false;
  _HR_PROPS = null; if (!quiet) _hrSend(chat, '🙂 Поки я читав, заявку змінили. Якщо фото ще потрібне, надішліть його, будь ласка, ще раз.'); return true;
}
function _hrStateSet(tgId, st){   // вхід (логін, пароль) — спільний для всіх гілок
  var k = _hrStKey(tgId), b = 'HRST_' + tgId; if (_hrLoginSt(st)){ if (k !== b) _hrDelProp(k); k = b; }
  if (st && k !== b) st.at = Date.now();   // коли відповідали востаннє
  _HR_RAW = {k:k, v:st ? JSON.stringify(st) : ''}; if (st) return _hrSetProp(k, JSON.stringify(st)); var cur = null; if (k !== b) try { cur = JSON.parse(_hrProp(b) || 'null'); } catch(_e){}
  _hrDelProp(k); if (_hrLoginSt(cur)) _hrDelProp(b);
}
function _hrStDrop(tgId){ HR_TOPIC_ORDER.forEach(function(k){ _hrDelProp('HRST_' + tgId + '_' + k); }); _hrDelProp('HRST_' + tgId); }

// ── працівники / локації / юрособи ─────────────────────────────────────────
function _hrEmployees(){
  // v7.748: кеш 10 хв, лише поля, потрібні боту (рядок, ПІБ, локація, посада, юрособа)
  // v1.34: компанія й офіційна посада — з «Кадри – працівники»; кадрова таблиця лише підказує, хто на якій локації
  var old = function(){ return _hrEmployeesRead().map(function(e){ return {rowNum:e.rowNum, last:e.last, first:e.first, loc:e.loc, pos:e.pos, legal:e.legal}; }); };
  try { return _hrCached('emps3', function(){ var reg = _hrRegPeople(); return reg.length ? _hrRegMerge(old(), reg) : old(); }); }
  catch(e){ _hrLogErr('Кадри – працівники: ' + String(e && e.message || e).slice(0, 150)); return _HR_MEMO.emps3 = old().map(function(x){ x.off = 1; return x; }); }   // збій — лише на це виконання, у кеш не йде
}
// ── v1.34: «Кадри – працівники» — хто, у якій компанії й на якій посаді оформлений; бот сам пише туди прийом, звільнення, відпустки, лікарняні ──
var HR_REG_KEY = 'HR_REG_SHEET_ID', HR_REG_TAB = 'Працівники', HR_EV_TAB = 'Події';
var HR_REG_HEADER = ['ПІБ','Компанія','Код компанії','Локація','Посада','Ставка','Оклад, грн','Прийнято','Звільнено','Статус','Заявка прийому','Заявка звільнення','Оновлено','Перевірити'];
var HR_EV_HEADER = ['Заявка','Коли','Подія','ПІБ','Компанія','Локація','Посада','Дата з','Дата по','Днів','Наказ №','Наказ','Хто подав','Хто прийняв','Стан'];
var HR_NAME_SAME = {аня:'анна', ганна:'анна', альона:'олена', лена:'олена', марічка:'марія', тая:'таїсія', настя:'анастасія', наталі:'наталія', наталя:'наталія', наталья:'наталія', катя:'катерина', катерина:'катерина', юля:'юлія', таня:'тетяна', татьяна:'тетяна', саша:'олександра', іра:'ірина', даша:'дарія', дарья:'дарія'};
function _hrRegId(){ return _hrCached('regid', function(){ var id = ''; _hrSheet(HR_SET_SHEET, HR_SET_HEADER).getDataRange().getValues().forEach(function(r){ if (String(r[0]).trim() === HR_REG_KEY) id = String(r[1] || '').trim(); }); return id; }); }
function _hrRegTab(name){ var id = _hrRegId(); return id ? SpreadsheetApp.openById(id).getSheetByName(name) : null; }
function _hrRegStr(x){ return x instanceof Date ? Utilities.formatDate(x, 'Europe/Kiev', 'dd.MM.yyyy') : String(x == null ? '' : x).replace(/\s+/g, ' ').trim(); }
function _hrRegPeople(){   // рядки людей, які зараз оформлені
  var sh = _hrRegTab(HR_REG_TAB), n = sh ? sh.getLastRow() - 1 : 0; if (n < 1) return [];
  return sh.getRange(2, 1, n, HR_REG_HEADER.length).getValues().map(function(r, i){ return {row:i + 2, pib:_hrRegStr(r[0]), legal:_hrRegStr(r[1]), code:_hrRegStr(r[2]), loc:_hrRegStr(r[3]), pos:_hrRegStr(r[4]), fired:_hrRegStr(r[8])}; })
    .filter(function(x){ return x.pib && !(x.fired && _hrFiredPast(x.fired)); });
}
function _hrNameKey(x){ x = _nameFold(x).replace(/и/g, 'і').replace(/ь/g, ''); return x; }
function _hrFirstKey(x){ var f = _nameFold(x), k = HR_NAME_SAME[f]; return _hrNameKey(k || f); }
function _hrRegHit(last, first, pib){   // 2 — та сама людина напевно, 1 — різниця в одну літеру, 0 — інша; завжди за прізвищем та ім'ям
  var w = String(pib || '').trim().split(/\s+/), f1 = _hrFirstKey(String(first || '').trim().split(/\s+/)[0]), f2 = _hrFirstKey(w[1]); if (f1.length < 3 || f2.length < 3) return 0;
  var ls = _hrNameKey(last).split(/[\\\/() ]+/).filter(Boolean), l2 = _hrNameKey(w[0]), fd = f1 === f2 ? 0 : Math.min(f1.length, f2.length) >= 5 && _hrLev(f1, f2) <= 1 ? 1 : 9;
  var ld = Math.min.apply(null, ls.map(function(l){ return l === l2 ? 0 : Math.min(l.length, l2.length) >= 7 && _hrLev(l, l2) <= 1 ? 1 : 9; }).concat([9]));
  return ld + fd === 0 ? 2 : ld + fd === 1 ? 1 : 0;
}
function _hrRegFind(reg, last, first, loc){   // рядки однієї людини, лише точний збіг прізвища та імені; двоє різних людей → порожньо
  var a = reg.filter(function(x){ return _hrRegHit(last, first, x.pib) === 2; }), one = function(l){ return l.length && l.every(function(x){ return _nameFold(x.pib) === _nameFold(l[0].pib); }); }, h = a.filter(function(x){ return x.loc === loc; });
  return one(a) ? a : one(h) ? h : [];
}
function _hrRegMerge(emps, reg){
  var used = {}, set = function(e, hit){
    var h1 = hit.filter(function(x){ return x.loc === e.loc; }), cs = []; if (h1.length) hit = h1; hit.forEach(function(x){ if (x.legal && cs.indexOf(x.legal) < 0) cs.push(x.legal); });
    e.pib = hit[0].pib; e.reg = 1; if (cs.length === 1){ e.legal = cs[0]; var ps = hit.filter(function(x){ return x.pos; }); if (ps.length) e.opos = ps[0].pos; } else { e.legal = ''; if (cs.length > 1) e.many = cs; } return e; };
  emps.forEach(function(e){ var hit = _hrRegFind(reg, e.last, e.first, e.loc); if (!hit.length){ var nr = reg.filter(function(x){ return x.loc === e.loc && _hrRegHit(e.last, e.first, x.pib) === 1; })[0]; if (nr) e.near = nr.pib; return; } set(e, hit); reg.forEach(function(x){ if (_nameFold(x.pib) === _nameFold(e.pib)) used[x.row] = 1; }); });
  reg.forEach(function(x){ if (used[x.row]) return; var w = x.pib.split(' '), all = reg.filter(function(y){ return _nameFold(y.pib) === _nameFold(x.pib); }); all.forEach(function(y){ used[y.row] = 1; });
    emps.push(set({rowNum:100000 + x.row, last:w[0] || '', first:w[1] || '', loc:x.loc, pos:x.pos, legal:''}, all)); });
  return emps;
}
function _hrEmpFind(loc, emp){ var n = _nameFoldTight(emp), l = _hrEmployees().filter(function(e){ return e.loc === loc && _nameFoldTight(_hrEmpName(e)) === n; }); return l.filter(function(e){ return e.reg; })[0] || l[0] || null; }
function _hrLegalWarn(st){   // чого бракує щодо компанії — просто й по суті
  if (st.legalApp) return '';
  if (st.many) return '⚠️ працівника оформлено в кількох компаніях (' + st.many.join(', ') + '). Потрібна окрема заява на кожну, з кодом ЄДРПОУ або РНОКПП ФОП';
  if (st.reg && st.legalHr) return '';
  if (st.off) return '⚠️ таблиця «Кадри – працівники» зараз не відкрилась' + (st.legalHr ? '. Компанію «' + st.legal + '» взято за локацією, звірте перед наказом' : ', компанію уточнять кадри');
  if (st.near) return '⚠️ у таблиці «Кадри – працівники» є схоже ім’я «' + st.near + '». Якщо це та сама людина, виправте написання' + (st.legalHr ? '. Компанію «' + st.legal + '» взято за локацією, звірте перед наказом' : '');
  return st.legalHr ? '⚠️ у таблиці «Кадри – працівники» цієї людини немає. Компанію «' + st.legal + '» взято за локацією, звірте перед наказом' : '⚠️ не знайшов, у якій компанії оформлено працівника. Додайте його, будь ласка, в таблицю «Кадри – працівники»';
}
function _hrLegalFromApp(st, text){   // код ЄДРПОУ із заяви: коли компанії не знаємо, їх кілька або взято лише за локацією
  if ((st.reg && st.legalHr) || !text) return false;
  var cs = _hrCodes(), lg = _hrLegalByCode(text, cs); if (!lg && st.many){ var nums = String(text).match(/\d{8,10}/g) || [], own = st.many.filter(function(n){ return cs.some(function(c){ return _hrRegStr(c[0]) === n && nums.indexOf(String(c[1]).replace(/\D/g, '')) >= 0; }); }); if (own.length === 1) lg = own[0]; }
  if (!lg || (st.many && st.many.indexOf(lg) < 0)) return false; var ch = lg !== st.legal; st.legal = lg; st.legalApp = 1; return ch;
}
function _hrRegDrop(){ _hrCacheDrop('emps3'); }
// подія й стан людини після рішення; повторний виклик оновлює той самий рядок. off — заявку замінено або видалено
function _hrRegPut(o, off){
  if (_HR_FAKE_FILE || _HR_STUB) return '';
  var note = '', lock = LockService.getScriptLock(), fail = '⚠️ № ' + o['ID'] + ': не вдалося записати в таблицю «Кадри – працівники». Внесіть, будь ласка, самостійно.'; if (!lock.tryLock(20000)){ _hrLogErr('Кадри – працівники: зайнято, № ' + o['ID']); return fail; }
  try {
    var ev = _hrRegTab(HR_EV_TAB), sh = _hrRegTab(HR_REG_TAB); if (!ev || !sh) return '';
    var id = String(o['ID']), kind = _hrKindOf(o['Тип']), legal = /^не внесено/.test(String(o['Юрособа'])) ? '' : _hrRegStr(o['Юрособа']), pib = _hrRegStr(kind === 'hire' ? o['Працівник'] : _hrFullName(o['Локація'], o['Працівник']) || o['Працівник']);
    var put = function(s, row, vals){ s.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals.map(function(x){ return String(x == null ? '' : x); })]); };
    var ids = ev.getLastRow() > 1 ? ev.getRange(2, 1, ev.getLastRow() - 1, 1).getValues().map(function(r){ return String(r[0]); }) : [], k = ids.indexOf(id);
    if (off === 'видалено'){ if (k >= 0) ev.deleteRow(k + 2); }
    else if (!off || k >= 0) put(ev, k >= 0 ? k + 2 : ev.getLastRow() + 1, [id, o['Коли опрацьовано'], o['Тип'], pib, legal, o['Локація'], o['Посада'], o['Дата з'], o['Дата по'], o['Днів'], o['Номер наказу'], _hrDocDone(o) ? o['Наказ'] : '', o['Директор'], o['Ким опрацьовано'], off || 'прийнято']);
    if (kind === 'hire' || kind === 'fire'){
      var n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, HR_REG_HEADER.length).getValues().map(function(r){ return r.map(_hrRegStr); }) : [], C = function(h){ return HR_REG_HEADER.indexOf(h); };
      var w = pib.split(' '), full = w.length >= 3, mine = function(r){ return r[1] === legal && (full && r[0].split(' ').length >= 3 ? _nameFold(r[0]) === _nameFold(pib) || (_hrRegHit(w[0], w[1], r[0]) === 2 && _hrNameKey(r[0].split(' ')[2]) === _hrNameKey(w[2])) : _hrRegHit(w[0], w[1], r[0]) === 2); };
      if (off){ for (var i = v.length - 1; i >= 0; i--){ var r = v[i];
        if (kind === 'hire' && r[C('Заявка прийому')] === id && off === 'видалено') sh.deleteRow(i + 2);
        else if (kind === 'fire' && r[C('Заявка звільнення')] === id){ r[C('Звільнено')] = ''; r[C('Статус')] = 'працює'; r[C('Заявка звільнення')] = ''; r[C('Оновлено')] = _hrNow(); put(sh, i + 2, r); } }
      } else if (kind === 'hire'){
        if (!v.some(function(r){ return r[C('Заявка прийому')] === id || (mine(r) && !(r[C('Звільнено')] && _hrFiredPast(r[C('Звільнено')]))); })) put(sh, sh.getLastRow() + 1, [pib, legal, legal ? String(_hrOrg(legal).CODE || '').replace(/\D/g, '') : '', o['Локація'], o['Посада'], '1', o['Оклад'], o['Дата з'], '', 'працює', id, '', _hrNow(), '']);
      } else {
        var hs = []; v.forEach(function(r, i){ if (mine(r) && (!r[C('Звільнено')] || r[C('Заявка звільнення')] === id)) hs.push(i); });
        if (!hs.length || hs.some(function(i){ return _nameFold(v[i][0]) !== _nameFold(v[hs[0]][0]); })) note = '⚠️ № ' + id + ': у таблиці «Кадри – працівники» ' + (hs.length ? 'кілька людей з іменем' : 'не знайшов рядка') + ' «' + pib + '»' + (legal ? ', ' + legal : '') + '. Позначте, будь ласка, звільнення там самостійно.';
        else hs.forEach(function(i){ var r = v[i]; r[C('Звільнено')] = _hrRegStr(o['Дата з']); r[C('Статус')] = 'звільнено з ' + r[C('Звільнено')]; r[C('Заявка звільнення')] = id; r[C('Оновлено')] = _hrNow(); put(sh, i + 2, r); });
      }
    }
    SpreadsheetApp.flush(); _hrRegDrop();
  } catch(e){ _hrLogErr('Кадри – працівники, № ' + o['ID'] + ': ' + String(e && e.message || e).slice(0, 150)); note = fail; } finally { lock.releaseLock(); }
  if (note) _hrLogErr(note); return note;
}
function _hrLegalFix(o, r){   // компанії немає або її взято за локацією → з таблиці «Кадри – працівники»; один раз, до позначки «звільнено»
  var w = String(o['Попередження'] || ''), guess = /взято за локацією/.test(w); if (_hrKindOf(o['Тип']) === 'hire' || !(guess || /^(не внесено|$)/.test(String(o['Юрособа'] || '')))) return;
  var em = _hrEmpFind(String(o['Локація']), o['Працівник']); if (!em || !em.reg || !(em.legal || em.many)) return;
  var p = {'Юрособа':em.legal || 'не внесено', 'Попередження':w.split('\n').filter(function(x){ return !/^⚠️ (юрособ|не знайшов, у якій)|«не внесено»|взято за локацією/.test(x); }).concat(em.many && guess ? [_hrLegalWarn({many:em.many})] : []).join('\n')}; if (em.opos) p['Посада'] = em.opos;
  _hrReqSet(r.row, r.H, p); for (var k in p) o[k] = p[k];
}
function _hrPibKeep(loc, emp, who){   // повне ПІБ — на постійно, до позначки «звільнено»: наказ можна сформувати й пізніше
  if (_HR_FAKE_FILE) return; var e = _hrEmpFind(loc, emp); if (!e || !e.pib || e.pib.split(' ').length < 3) return;
  if (!_hrFullNameFrom(_hrSheet(HR_PIB_SHEET, HR_PIB_HEADER).getDataRange().getValues().slice(1), loc, emp)) _hrFullNameSave(loc, emp, e.pib, who);
}
var HR_REG_LOC = {'Осокорки школа':'Школа Осокорки', 'Осокорки сад':'Осокорки', 'Тичини/Березняки':'Тичини', 'Польова':'Кар\'єрна', '228':'Школа 228', 'Оранж/Крюківщина':'Оранж', 'Бігова/Львів':'Бігова', 'Кругла/Львів':'Кругла', 'Кухня':'Київ'};
function _hrRegPos(p){   // скорочення й описки зі списку зарплати → повна посада
  p = _hrRegStr(p).replace(/госопдраством|господраством/gi, 'господарством').replace(/^зауч$/i, 'завуч').replace(/^заст\.\s*/i, 'заступник ').replace(/^заступник (дир\. |директора )?з економ[а-яіїєґ.]*( питань)?$/i, 'заступник директора з економічних питань').replace(/гпд$/i, 'ГПД');
  return p ? p.charAt(0).toLowerCase() + p.slice(1) : '';
}
// POST {action:'hrRegInit', payroll:'<id списку зарплати>', dryRun} — один раз: створити таблицю в папці «Кадри» й заповнити; наявну не перезаписує
function hrRegInit(p){
  var have = _hrRegId(); if (have) return {ok:true, already:true, id:have};
  var ss = SpreadsheetApp.openById(String(p.payroll || '')), tab = function(n, w){ var s = ss.getSheetByName(n), k = s.getLastRow() - 3; return s.getRange(4, 1, k, w).getValues().map(function(r){ return r.map(_hrRegStr); }); };
  var codes = {}, known = _hrCodes(), nm = function(code, full){ var h = known.filter(function(r){ return String(r[1]).replace(/\D/g, '') === code; })[0]; if (h) return _hrRegStr(h[0]); var m = /^ФІЗИЧНА ОСОБА-ПІДПРИЄМЕЦЬ (.+)$/i.exec(full); return m ? 'ФОП ' + m[1].toLowerCase().replace(/(^|[ -])([а-яіїєґ])/g, function(x, a, b){ return a + b.toUpperCase(); }) : full; };
  tab('Компанії', 5).forEach(function(r){ if (r[1] && r[3]) codes[r[1]] = {code:r[3], name:nm(r[3], r[4])}; });
  var old = _getHrSheet().getDataRange().getValues().slice(1), rows = tab('Працівники', 10).filter(function(r){ return r[0]; }).map(function(r){
    var c = codes[r[1]] || {code:'', name:r[1]}, w = r[0].split(' '), pos = _hrRegPos(r[4]), chk = [], o = old.filter(function(x){ return _hrRegHit(x[4], x[5], r[0]) === 2; });
    if (!pos) chk.push('посади немає'); if (!c.code) chk.push('коду компанії немає'); if (o.length && o.every(function(x){ return /звільн/i.test(String(x[8])); })) chk.push('у старій таблиці кадрів — звільнено'); else if (o.some(function(x){ return /декрет/i.test(String(x[8])); })) chk.push('у старій таблиці кадрів — декрет');
    if (/\./.test(pos)) chk.push('посада скорочена'); var loc = HR_REG_LOC[r[2]] || r[2];
    return [r[0], c.name, c.code, loc, pos, r[5], r[7] || r[6], r[8], r[9], r[9] ? 'звільнено з ' + r[9] : 'працює', '', '', _hrNow(), chk.join('; ')];
  });
  if (p.dryRun) return {ok:true, rows:rows.length, check:rows.filter(function(r){ return r[13]; }).map(function(r){ return [r[0], r[1], r[13]]; })};
  if (rows.length < 50) return {ok:false, error:'у списку зарплати лише ' + rows.length + ' рядків'};
  var f = _hrDrive('post', 'https://www.googleapis.com/drive/v3/files?fields=id', JSON.stringify({name:'Кадри – працівники', mimeType:'application/vnd.google-apps.spreadsheet', parents:[_hrFolderId('root')]}));
  var nw = SpreadsheetApp.openById(f.id), a = nw.getSheets()[0].setName(HR_REG_TAB), b = nw.insertSheet(HR_EV_TAB), fill = function(s, h, data){
    s.getRange(1, 1, Math.max(data.length + 1, 2), h.length).setNumberFormat('@'); s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#e8eef7').setWrap(true); if (data.length) s.getRange(2, 1, data.length, h.length).setValues(data); s.setFrozenRows(1); s.setColumnWidth(1, 250); };
  fill(a, HR_REG_HEADER, rows); fill(b, HR_EV_HEADER, []); a.setColumnWidth(2, 230); a.setColumnWidth(5, 220); a.setColumnWidth(14, 260); b.setColumnWidth(1, 80); b.setColumnWidth(4, 250);
  SpreadsheetApp.flush(); var st = _hrSheet(HR_SET_SHEET, HR_SET_HEADER); st.getRange(st.getLastRow() + 1, 1, 1, 3).setValues([[HR_REG_KEY, f.id, 'Таблиця «Кадри – працівники»: хто, у якій компанії й на якій посаді оформлений']]); SpreadsheetApp.flush();
  _hrCacheDrop('regid'); _hrCacheDrop('regcodes'); _hrRegDrop();
  return {ok:true, id:f.id, rows:rows.length};
}
function _hrEmployeesRead(){
  // лише A..O (локація C, прізвище E, ім'я F, посада H, статус I, звільнення O) + колонка «Юрособа» (AC)
  var sh = _getHrSheet(), n = sh.getLastRow() - 1; if (n < 1) return [];
  var lc = _hrHrLegalCol(false), v = sh.getRange(2, 1, n, 15).getValues(), lg = lc ? sh.getRange(2, lc, n, 1).getValues() : null;
  var s = function(x){ return String(x == null ? '' : x).trim(); }, out = [];
  for (var i = 0; i < v.length; i++){
    var r = v[i], fired = r[14] instanceof Date ? Utilities.formatDate(r[14], 'Europe/Kiev', 'dd.MM.yyyy') : s(r[14]);
    var e = {rowNum:i + 2, loc:s(r[2]), last:s(r[4]), first:s(r[5]), pos:s(r[7]), stat:s(r[8]), legal:lg ? s(lg[i][0]) : ''};
    if ((e.last || e.first) && !_hrFiredPast(fired) && !/звільн/i.test(e.stat)) out.push(e);
  }
  return out;
}
function _hrUserLocs(u, emps){
  var all = []; emps.forEach(function(e){ var l = String(e.loc || '').trim(); if (l && all.indexOf(l) < 0) all.push(l); }); all.sort();
  if (Number(u.id) === 1 || _hrReviewerRole(u.role) || String(u.role).toLowerCase().trim() === 'cfo') return all;
  var own = _actorLocList(u).map(function(l){ return _hrCanonLoc(l, all); });
  return all.filter(function(l){ return own.indexOf(l) >= 0; });
}
function _hrLegalsForLoc(loc){
  var rows = _hrCached('legals', function(){   // v7.748: лише A:C, кеш 10 хв
    var sh = SpreadsheetApp.openById(CONFIG_SHEET_ID).getSheetByName('Реквізити_Локацій'); if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().map(function(r){ return [String(r[0] || ''), String(r[1] || ''), String(r[2] || '')]; });
  }), out = [];
  rows.forEach(function(r){
    if (String(r[0] || '').trim() !== loc || /лише фінанси/i.test(String(r[1] || ''))) return;
    var n = String(r[2] || '').replace(/\s+/g, ' ').trim(); if (n && out.indexOf(n) < 0) out.push(n);
  });
  return out;
}
function _hrPositions(emps){
  var cnt = {};
  emps.forEach(function(e){ var p = String(e.pos || '').replace(/\s+/g, ' ').trim(); if (!p) return; p = p.charAt(0).toUpperCase() + p.slice(1).toLowerCase(); cnt[p] = (cnt[p] || 0) + 1; });
  return Object.keys(cnt).sort(function(a, b){ return cnt[b] - cnt[a] || (a < b ? -1 : 1); }).slice(0, 30);
}
function _hrEmpName(e){ return (String(e.last || '') + ' ' + String(e.first || '')).trim(); }

// ── заявки ─────────────────────────────────────────────────────────────────
function _hrReqRows(){
  var sh = _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER), v = sh.getDataRange().getValues(), H = v[0].map(String), out = [];
  var g = function(r, n){ var i = H.indexOf(n); return i >= 0 ? r[i] : ''; };
  for (var i = 1; i < v.length; i++){
    if (!v[i][0]) continue;
    out.push({row:i + 1, id:String(g(v[i], 'ID')), type:String(g(v[i], 'Тип')), loc:String(g(v[i], 'Локація')), emp:String(g(v[i], 'Працівник')),
      from:_hrDmyToIso(g(v[i], 'Дата з')), to:_hrDmyToIso(g(v[i], 'Дата по')), status:String(g(v[i], 'Статус')), legal:String(g(v[i], 'Юрособа')), raw:v[i], H:H});
  }
  return out;
}
function _hrReqGet(id){
  // v7.748: шукаємо по колонці A і читаємо лише шапку та знайдений рядок
  var sh = _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER), n = sh.getLastRow() - 1; if (n < 1) return null;
  var ids = sh.getRange(2, 1, n, 1).getValues(), k = -1;
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)){ k = i; break; }
  if (k < 0) return null;
  var w = Math.max(sh.getLastColumn(), HR_REQ_HEADER.length), two = [sh.getRange(1, 1, 1, w).getValues()[0], sh.getRange(k + 2, 1, 1, w).getValues()[0]];
  var H = two[0].map(String), raw = two[1], g = function(nm){ var j = H.indexOf(nm); return j >= 0 ? raw[j] : ''; };
  return {row:k + 2, id:String(g('ID')), type:String(g('Тип')), loc:String(g('Локація')), emp:String(g('Працівник')),
    from:_hrDmyToIso(g('Дата з')), to:_hrDmyToIso(g('Дата по')), status:String(g('Статус')), legal:String(g('Юрособа')), raw:raw, H:H};
}
function _hrReqObj(r){ var o = {}; r.H.forEach(function(h, i){ o[h] = r.raw[i]; }); o._row = r.row; return o; }
function _hrReqSet(row, H, patch){
  // v7.748: один setValues на діапазон від першої до останньої зміненої колонки (решту колонок діапазону — як були)
  var sh = _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER), idx = [];
  Object.keys(patch).forEach(function(k){ var i = H.indexOf(k); if (i >= 0) idx.push(i); });
  if (!idx.length) return;
  var a = Math.min.apply(null, idx), b = Math.max.apply(null, idx), contiguous = (b - a + 1) === idx.length;
  var rg = sh.getRange(row, a + 1, 1, b - a + 1), vals = contiguous ? new Array(b - a + 1) : rg.getValues()[0].map(function(x){ return String(x == null ? '' : x); });
  Object.keys(patch).forEach(function(k){ var i = H.indexOf(k); if (i >= 0) vals[i - a] = String(patch[k] == null ? '' : patch[k]); });
  rg.setNumberFormat('@').setValues([vals]); SpreadsheetApp.flush();   // до зняття блокування: інакше сусідній натиск читає старе й робить другий наказ
}
function _hrNow(){ return Utilities.formatDate(new Date(), 'Europe/Kiev', 'dd.MM.yyyy HH:mm'); }
function _hrToday(){ return Utilities.formatDate(new Date(), 'Europe/Kiev', 'yyyy-MM-dd'); }

// ── Drive ──────────────────────────────────────────────────────────────────
// Drive — REST API зі скоупом drive.file (не restricted: бот бачить лише свої папки/файли, верифікація Google не потрібна)
function _hrDrive(method, url, payload, ctype){
  var o = {method:method, muteHttpExceptions:true, headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}};
  if (payload != null){ o.payload = payload; o.contentType = ctype || 'application/json'; }
  var r = UrlFetchApp.fetch(url, o), code = r.getResponseCode(), j = null; try { j = JSON.parse(r.getContentText() || '{}'); } catch(_e){}
  if (code >= 300) throw new Error('Drive ' + code + ': ' + ((j && j.error && j.error.message) || '').slice(0, 120));
  return j || {};
}
var HR_FOLDER_MIME = 'application/vnd.google-apps.folder';
function _hrDriveQ(v){ return String(v).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }
function _hrFindOrMakeFolder(parentId, name){
  var q = "name = '" + _hrDriveQ(name) + "' and mimeType = '" + HR_FOLDER_MIME + "' and '" + parentId + "' in parents and trashed = false";
  var l = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files?fields=files(id)&pageSize=1&q=' + encodeURIComponent(q));
  if (l.files && l.files.length) return l.files[0].id;
  return _hrDrive('post', 'https://www.googleapis.com/drive/v3/files?fields=id', JSON.stringify({name:name, mimeType:HR_FOLDER_MIME, parents:[parentId]})).id;
}
// v1.2: ID папок — лише з «Кадри_Налаштування» (кеш 10 хв). Немає ID або доступу → помилка; запасної папки в корені Диска НЕ створюємо
var HR_FOLDER_KEYS = {root:'HR_DRIVE_ROOT_ID', templates:'HR_DRIVE_TEMPLATES_ID', files:'HR_DRIVE_FILES_ID', buh:'BUH_DRIVE_ROOT_ID'};
function _hrFoldersFrom(rows){
  var m = {}, out = {}; (rows || []).forEach(function(r){ var k = String(r[0] == null ? '' : r[0]).trim(); if (k) m[k] = String(r[1] == null ? '' : r[1]).trim(); });
  Object.keys(HR_FOLDER_KEYS).forEach(function(n){ var id = m[HR_FOLDER_KEYS[n]] || ''; out[n] = /^[A-Za-z0-9_-]{20,}$/.test(id) ? id : ''; });
  return out;
}
function _hrFolders(){ return _hrCached('folders', function(){ return _hrFoldersFrom(_hrSheet(HR_SET_SHEET, HR_SET_HEADER).getDataRange().getValues().slice(1)); }); }
function _hrFolderId(n){ var id = _hrFolders()[n]; if (!id) throw new Error('немає ' + HR_FOLDER_KEYS[n] + ' у «' + HR_SET_SHEET + '»'); return id; }
// справжній шлях документів: «Особові справи»/<Юрособа>/<ПІБ> двічі — та сама папка без дубля; тестова гілка — одразу в кошик.
// Скоуп drive.file: папок CFO бот не «бачить» (404 на читання), але створювати в них і знаходити власні підпапки може.
function hrDriveCheck(){
  var out = {ok:false}, top = '', api = 'https://www.googleapis.com/drive/v3/files/', nm = 'ТЕСТ hrDriveCheck ' + Utilities.getUuid().slice(0, 8);
  try {
    var a = _hrEmpFolder(nm, 'ТЕСТ'); top = (_hrDrive('get', api + a + '?fields=parents').parents || [])[0] || '';
    out.inFiles = (_hrDrive('get', api + top + '?fields=parents').parents || []).indexOf(_hrFolderId('files')) >= 0;
    out.noDup = _hrEmpFolder(nm, 'ТЕСТ') === a;
    var tl = {'ID':'K-0', 'Тип':'Звільнення', 'Працівник':'ТЕСТ', 'Юрособа':nm, 'Локація':'ТЕСТ', 'Дата з':'01.06.2027'}, l1 = _hrKindLink(tl, true), sc = _hrDrive('get', api + l1 + '?fields=name,shortcutDetails');
    out.link = sc.name === '2027-06-01 · ТЕСТ · ТЕСТ · K-0' && sc.shortcutDetails.targetId === a && _hrKindLink(tl, true) === l1; out.linkGone = _hrKindLink(tl, false) === 1; ['hire', 'vac', 'sick', 'fire'].forEach(function(k){ _hrChildFolder(_hrFolderId('root'), HR_KINDS[k].topicName); });
    out.ok = out.inFiles && out.noDup && out.link && out.linkGone;
  } catch(e){ out.error = String(e && e.message || e).slice(0, 200); }
  if (top) try { if (_hrDrive('get', api + top + '?fields=name').name === nm){ _hrDrive('patch', api + top + '?fields=id', JSON.stringify({trashed:true})); out.cleaned = true; } } catch(_c){}
  return out;
}
// v1.3 hrFileTest {files:[{name, mime, b64, photo?}]} — справжній шлях документа: файл у приват CFO (без звуку, одразу видаляється) → file_id →
//   getFile → завантаження → «Особові справи»/<Юрособа>/<ПІБ>. photo — крок «Прийом», інакше — заява про звільнення. Заявка не подається,
//   у групу не пишемо (_HR_NO_GROUP), діалог CFO не чіпаємо (власний ключ стану). Тестова гілка папок — у кошик.
function hrFileTest(p){
  var tg = _hrCfoTgIds()[0], files = p.files || []; if (!tg || !files.length || files.length > 5) return {ok:false, error:'немає CFO або файлів'};
  var api = 'https://www.googleapis.com/drive/v3/files/', key = 'FILETEST', mark = 'ТЕСТ hrFileTest ' + Utilities.getUuid().slice(0, 8), out = {ok:true, files:[]}, top = '', saved = [];
  _HR_NO_GROUP = String(tg); _HR_GROUP_BLOCKED = 0;
  try {
    files.forEach(function(f){
      var bytes = Utilities.base64Decode(f.b64), kind = f.photo ? 'photo' : 'document', body = {chat_id:tg, disable_notification:'true', caption:'ТЕСТ бота кадрів — видаляється'}, x = {name:f.name, sent:bytes.length};
      out.files.push(x); body[kind] = Utilities.newBlob(bytes, f.mime, f.name);
      var m = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + _hrProp('HR_BOT_TOKEN') + '/' + (f.photo ? 'sendPhoto' : 'sendDocument'), {method:'post', payload:body, muteHttpExceptions:true}).getContentText());
      if (!m.ok){ x.error = m.description; out.ok = false; return; }
      x.msgDeleted = !!_hrApi('deleteMessage', {chat_id:tg, message_id:m.result.message_id}).ok;
      _hrStateSet(key, {tg:key, kind:f.photo ? 'hire' : 'fire', step:f.photo ? 'doc' : 'fdoc', loc:'ТЕСТ', emp:'Тестовий Працівник', legal:mark, legalHr:mark, from:'2027-06-01', docs:[]});
      _HR_PRIV_STUB = String(tg); _HR_PRIV_LOG = [];
      _hrOnPrivateFile(f.photo ? {photo:m.result.photo} : {document:m.result.document}, tg, key);
      x.reply = _HR_PRIV_LOG.slice(-1)[0] || ''; _HR_PRIV_STUB = ''; _HR_PRIV_LOG = null;
      var st = _hrState(key) || {}, d = (st.docs || [])[0]; if (!d || !d.fid){ x.error = 'не збережено'; out.ok = false; return; }
      saved.push(d);
      var g = _hrDrive('get', api + d.fid + '?fields=name,size,md5Checksum,mimeType,parents'), emp = _hrDrive('get', api + g.parents[0] + '?fields=id,name,parents'), leg = _hrDrive('get', api + emp.parents[0] + '?fields=id,name,parents');
      if (leg.name === mark) top = leg.id;
      x.saved = {name:g.name, size:Number(g.size), mime:g.mimeType, md5:g.md5Checksum}; x.nextStep = st.step; x.docs = (st.docs || []).length;
      x.path = leg.name === mark && emp.name === 'Тестовий Працівник' && leg.parents[0] === _hrFolderId('files'); if (!x.path) out.ok = false;
    });
  } catch(e){ out.ok = false; out.error = String(e && e.message || e).slice(0, 200); }
  finally {
    _HR_PRIV_STUB = ''; _HR_PRIV_LOG = null; _hrDraftUnlink(_hrState(key)); _hrStateSet(key, null); _hrTrashFiles({docs:saved});
    if (top) try { _hrDrive('patch', api + top + '?fields=id', JSON.stringify({trashed:true})); } catch(_t){}
    try { out.cleaned = !!top && _hrDrive('get', api + top + '?fields=trashed').trashed === true && saved.every(function(d){ return _hrDrive('get', api + d.fid + '?fields=trashed').trashed === true; }); } catch(_c){ out.cleaned = false; }
    out.groupCalls = _HR_GROUP_BLOCKED; _HR_NO_GROUP = false;
  }
  return out;
}
// {id} — порожню папку, створену ботом, у кошик; папки з «Кадри_Налаштування» — ніколи
function hrTrashEmptyFolder(p){
  var id = String(p.id || ''), F = _hrFolders(); if (!/^[A-Za-z0-9_-]{20,}$/.test(id)) return {ok:false, error:'id?'};
  if (Object.keys(F).some(function(n){ return F[n] === id; })) return {ok:false, error:'папка з налаштувань'};
  var f = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files/' + id + '?fields=id,name,mimeType,trashed');
  if (f.mimeType !== HR_FOLDER_MIME) return {ok:false, error:'не папка'};
  if (f.trashed) return {ok:true, already:true, name:f.name};
  var l = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files?pageSize=1&fields=files(id)&q=' + encodeURIComponent("'" + id + "' in parents and trashed = false"));
  if (l.files && l.files.length) return {ok:false, error:'папка не порожня'};
  _hrDrive('patch', 'https://www.googleapis.com/drive/v3/files/' + id + '?fields=id', JSON.stringify({trashed:true})); return {ok:true, trashed:true, name:f.name};
}
// v1.34.5: {id: папка людини, who:'Прізвище', from, to: 'рррр-мм-дд', dryRun} — пробні файли однієї людини за ці дні → кошик Диска (30 днів можна повернути); папки не чіпає
function hrTrashTestFiles(p){
  var id = String(p.id || ''), who = String(p.who || '').trim().toLowerCase(), F = _hrFolders(), day = /^\d{4}-\d\d-\d\d$/;
  if (!/^[A-Za-z0-9_-]{20,}$/.test(id)) return {ok:false, error:'id?'};
  if (who.length < 4 || !day.test(p.from) || !day.test(p.to)) return {ok:false, error:'потрібні who, from, to'};
  if (Object.keys(F).some(function(n){ return F[n] === id; })) return {ok:false, error:'папка з налаштувань'};
  var api = 'https://www.googleapis.com/drive/v3/files', l = _hrDrive('get', api + '?pageSize=100&fields=nextPageToken,files(id,name,mimeType,createdTime)&q=' + encodeURIComponent("'" + id + "' in parents and trashed = false"));
  if (l.nextPageToken) return {ok:false, error:'понад 100 файлів — не пробна папка'};
  var hit = (l.files || []).filter(function(f){ var d = String(f.createdTime).slice(0, 10); return f.mimeType !== HR_FOLDER_MIME && f.name.toLowerCase().indexOf('_' + who) > 0 && d >= p.from && d <= p.to; });
  var out = {ok:true, dryRun:!!p.dryRun, found:hit.map(function(f){ return f.name; }), left:(l.files || []).length - hit.length, trashed:0, failed:[]};
  if (!p.dryRun) hit.forEach(function(f){ try { _hrDrive('patch', api + '/' + f.id + '?fields=id', JSON.stringify({trashed:true})); out.trashed++; } catch(e){ out.failed.push(f.name); } });
  return out;
}
function _hrChildFolder(parentId, name){
  name = String(name || '').replace(/[\/\\]/g, '-').trim() || 'без назви';
  return _hrFindOrMakeFolder(parentId, name);
}
function _hrEmpFolder(legal, pib){ return _hrChildFolder(_hrChildFolder(_hrFolderId('files'), legal || 'Юрособа не внесено'), pib); }
// v1.18: «Кадри»/<Звільнення…>/<дата · локація · ПІБ · K-1> — ярлик на папку працівника, файли не дублюються. Збій заявку не спиняє
function _hrKindLink(o, add){
  try {
    var K = HR_KINDS[_hrKindOf(o['Тип'])]; if (!K || !K.topicName) return '';
    var api = 'https://www.googleapis.com/drive/v3/files', dir = _hrChildFolder(_hrFolderId('root'), K.topicName), end = ' · ' + o['ID'];
    var have = (_hrDrive('get', api + '?pageSize=100&fields=files(id,name)&q=' + encodeURIComponent("'" + dir + "' in parents and mimeType = 'application/vnd.google-apps.shortcut' and trashed = false and name contains '" + _hrDriveQ(o['ID']) + "'")).files || []).filter(function(f){ return f.name.slice(-end.length) === end; });
    if (!add){ have.forEach(function(f){ _hrDrive('patch', api + '/' + f.id + '?fields=id', JSON.stringify({trashed:true})); }); return have.length; }
    if (have.length) return have[0].id;
    var L = String(o['Юрособа'] || ''), iso = String(o['Дата з']).split('.').reverse().join('-');
    return _hrDrive('post', api + '?fields=id', JSON.stringify({name:iso + ' · ' + (o['Локація'] ? o['Локація'] + ' · ' : '') + o['Працівник'] + end, mimeType:'application/vnd.google-apps.shortcut', parents:[dir], shortcutDetails:{targetId:_hrEmpFolder(L === 'не внесено' ? '' : L, o['Працівник'])}})).id;
  } catch(e){ _hrLogErr('папка за видом: ' + String(e && e.message || e).slice(0, 150)); return ''; }
}
// v1.19: заяву видно в папці «Звільнення» одразу, ще до «Надіслати»; після подачі чи скасування цей ярлик зникає
function _hrDraftLink(st){
  if (_HR_FAKE_FILE || st.kl || !HR_KINDS[st.kind].topicName) return;
  try { st.kl = _hrDrive('post', 'https://www.googleapis.com/drive/v3/files?fields=id', JSON.stringify({name:'НЕ ПОДАНО · ' + st.loc + ' · ' + st.emp, mimeType:'application/vnd.google-apps.shortcut', parents:[_hrChildFolder(_hrFolderId('root'), HR_KINDS[st.kind].topicName)],
    shortcutDetails:{targetId:_hrEmpFolder(st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp)}})).id; } catch(e){ _hrLogErr('ярлик заяви: ' + String(e && e.message || e).slice(0, 150)); }
}
function _hrDraftUnlink(st){   // усі «НЕ ПОДАНО» цієї людини: два фото одночасно лишали б зайвий ярлик
  if (!st || !st.kl) return; var kl = st.kl, api = 'https://www.googleapis.com/drive/v3/files'; delete st.kl;
  try { _hrDrive('patch', api + '/' + kl + '?fields=id', JSON.stringify({trashed:true})); } catch(_k){}   // свій — за id: пошук Диска щойно створеного ще не бачить
  try { var nm = 'НЕ ПОДАНО · ' + st.loc + ' · ' + st.emp;
    (_hrDrive('get', api + '?pageSize=100&fields=files(id,name)&q=' + encodeURIComponent("'" + _hrChildFolder(_hrFolderId('root'), HR_KINDS[st.kind].topicName) + "' in parents and mimeType = 'application/vnd.google-apps.shortcut' and trashed = false and name contains 'НЕ ПОДАНО'")).files || []).filter(function(f){ return f.name === nm && f.id !== kl; })
      .forEach(function(f){ _hrDrive('patch', api + '/' + f.id + '?fields=id', JSON.stringify({trashed:true})); });
  } catch(e){ _hrLogErr('ярлик заяви: ' + String(e && e.message || e).slice(0, 150)); }
}
function _hrNoSave(err, later){ var e = String(err || ''); _hrLogErr('файл не збережено: ' + e.slice(0, 200));
  if (/too big/i.test(e)) return '🙏 Файл завеликий для Telegram. Надішліть, будь ласка, фото або менший PDF.';
  if (/^Диск:/.test(e)) return '🙏 Не вдалося зберегти файл, але це не через вас. Напишіть, будь ласка, у кадри.';
  if (later) return '🙏 Не вдалося зберегти фото заяви. Попрошу його ще раз трохи згодом, а поки продовжимо.';
  return '🙏 Не вдалося зберегти файл. Надішліть його, будь ласка, ще раз за хвилину. Якщо не допоможе, напишіть у кадри.'; }   // технічну причину — в журнал, людині — що зробити
function _hrFolderUrl(id){ return 'https://drive.google.com/drive/folders/' + id; }
// файл з Telegram → папка працівника; {id, url, name} або {error}
function _hrSaveTgFile(fileId, ext, docName, legal, pib){
  var resp;
  if (_HR_FAKE_FILE){ ext = 'txt'; resp = {getBlob:function(){ return Utilities.newBlob('ТЕСТ hrSelfTest ' + docName, 'text/plain'); }}; }   // v1.1: тестовий документ без Telegram
  else {
  var gf = _hrApi('getFile', {file_id:fileId});
  if (!gf || !gf.ok || !gf.result || !gf.result.file_path) return {error:'Telegram не віддав файл: ' + ((gf && gf.description) || '?')};
  resp = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + _hrProp('HR_BOT_TOKEN') + '/' + gf.result.file_path, {muteHttpExceptions:true});
  if (resp.getResponseCode() !== 200) return {error:'завантаження: HTTP ' + resp.getResponseCode()};
  if (!ext){ var m = /\.([A-Za-z0-9]{2,5})$/.exec(gf.result.file_path); ext = m ? m[1].toLowerCase() : 'jpg'; }
  }
  var nm = docName.replace(/[\/\\]/g, '-') + '_' + pib + '_' + Utilities.formatDate(new Date(), 'Europe/Kiev', 'dd.MM.yyyy') + '.' + ext;
  var folder, file;
  try {
    folder = _hrEmpFolder(legal, pib);
    var blob = resp.getBlob(), bd = 'hrb' + Utilities.getUuid().replace(/-/g, ''), mime = blob.getContentType() || 'application/octet-stream';
    var body = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify({name:nm, parents:[folder]}) + '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes()
      .concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + bd + '--').getBytes());
    file = _hrDrive('post', 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink', body, 'multipart/related; boundary=' + bd);
  } catch(e){ return {error:'Диск: ' + String(e && e.message || e).slice(0, 150)}; }
  return {id:file.id, url:file.webViewLink || ('https://drive.google.com/file/d/' + file.id + '/view'), name:nm, folderUrl:_hrFolderUrl(folder)};
}
function _hrTrashFiles(st){ _hrDraftUnlink(st); ((st && st.docs) || []).concat((st && st.app) || []).forEach(function(d){ if (d.fid) try { _hrDrive('patch', 'https://www.googleapis.com/drive/v3/files/' + d.fid + '?fields=id', JSON.stringify({trashed:true})); } catch(_e){} }); }

// ── v1.4: наказ із шаблону ─────────────────────────────────────────────────
// Шаблон — Google-документ у «Шаблони» з назвою з HR_TPL_NAMES (для окремої юрособи: «<назва> — <Юрособа>», він має перевагу).
// Скоуп drive.file: бот бачить лише СВОЇ файли, тому бланки створює сам (hrTplSetup), а люди вставляють у них текст.
// Готовий = без позначки HR_TPL_STUB і з полем {{PIB}}. Не готовий, поле порожнє чи невідоме → документа немає, причина в «Наказ» і в картці; повідомлень не шлемо.
var HR_DOC_WAIT = 'очікує шаблон', HR_TPL_STUB = 'ШАБЛОН НЕ ЗАПОВНЕНО', HR_DOC_MIME = 'application/vnd.google-apps.document';
var HR_TPL_NAMES = {hire:'Наказ — Прийом', fire_v:'Наказ — Звільнення за власним бажанням', fire_a:'Наказ — Звільнення за угодою сторін', vac_a:'Наказ — Відпустка щорічна', vac_u:'Наказ — Відпустка без збереження ЗП', vac_m:'Наказ — Відпустка без збереження ЗП (воєнний стан)', sick:'Наказ — Лікарняний', app_fire_v:'Заява — Звільнення за власним бажанням', app_fire_a:'Заява — Звільнення за угодою сторін', app_vac_a:'Заява — Відпустка щорічна', app_vac_u:'Заява — Відпустка без збереження ЗП', app_vac_m:'Заява — Відпустка без збереження ЗП (воєнний стан)', pk_opys:'Бланк — Внутрішній опис', pk_dog:'Бланк — Трудовий договір', pk_list:'Бланк — Особовий листок', pk_p2:'Бланк — Картка П-2', pk_zgoda:'Бланк — Згода на обробку даних', pk_dogf:'Бланк — Трудовий договір (ФОП)'};   // v1.8: заява про прийом — від руки
var HR_TPL_FIELDS = {PIB:'ПІБ працівника повністю', SURNAME:'прізвище', NAME:'ім\'я', PATR:'по батькові', POSADA:'посада', LEGAL:'юрособа (як у системі)', ORG:'повна назва юрособи', CODE:'код ЄДРПОУ або РНОКПП', NUM:'номер наказу', SIGN_POS:'хто підписує (Директор / ФОП)', SIGN_NAME:'ПІБ підписанта або лінія', LOC:'локація', DATE_FROM:'дата з / виходу / останній робочий день', DATE_TO:'дата по', DAYS:'календарних днів', OKLAD:'оклад, грн', DATE_DOC:'дата наказу', ID:'номер заявки в боті'};
var HR_TPL_USE = {hire:'POSADA DATE_FROM OKLAD', fire_v:'POSADA DATE_FROM', fire_a:'POSADA DATE_FROM', vac_a:'DATE_FROM DATE_TO DAYS', vac_u:'POSADA DATE_FROM DATE_TO DAYS', vac_m:'DATE_FROM DATE_TO DAYS', sick:'DATE_FROM DATE_TO DAYS'};
var HR_TPL_COMMON = 'PIB ORG CODE NUM DATE_DOC SIGN_POS SIGN_NAME LEGAL LOC ID';
function _hrDocDone(o){ return /^https:\/\//.test(String(o['Наказ'] || '')); }
function _hrTplKey(o){   // '' — вид не вказано
  var k = _hrKindOf(o['Тип']), T = k === 'vac' ? HR_VAC_TYPES : k === 'fire' ? HR_FIRE_TYPES : null; if (!T) return k;
  var v = String(o['Тип']).split('·').slice(1).join('·').trim(), hit = Object.keys(T).filter(function(x){ return T[x] === v; })[0];
  return hit ? k + '_' + hit : '';
}
// реквізити для наказу: код — «Реквізити_Локацій» (D), повна назва й підписант — «Кадри_Налаштування» (HR_LEGAL_NAME_<код>, HR_SIGN_<код>)
function _hrOrgFrom(legal, codes, sets){
  var norm = function(x){ return String(x == null ? '' : x).replace(/\s+/g, ' ').trim(); }, L = norm(legal), fop = /^ФОП\s+/i.test(L), code = '', m = {};
  codes.forEach(function(r){ if (!code && norm(r[0]).toLowerCase() === L.toLowerCase()) code = norm(r[1]).replace(/\D/g, ''); });
  sets.forEach(function(r){ m[norm(r[0])] = norm(r[1]); });
  var ok = fop ? /^\d{10}$/.test(code) : /^\d{8}$/.test(code), who = L.replace(/^ФОП\s+/i, '');
  var r0 = {ORG:(ok && m['HR_LEGAL_NAME_' + code]) || (fop ? 'Фізична особа-підприємець ' + who : L), CODE:ok ? (fop ? 'РНОКПП ' : 'Код ЄДРПОУ ') + code : '',
    SIGN_POS:fop ? 'Фізична особа-підприємець' : 'Директор', SIGN_NAME:(ok && m['HR_SIGN_' + code]) || (fop ? who : '______________________')};
  var hd = m['HR_HEAD_DAT'] || ''; if (!fop && hd && r0.SIGN_NAME.slice(0, 5).toLowerCase() === hd.slice(0, 5).toLowerCase()) r0.HEAD_DAT = hd;
  return r0;
}
function _hrCodes(){
  return _hrCached('codes', function(){ var sh = SpreadsheetApp.openById(CONFIG_SHEET_ID).getSheetByName('Реквізити_Локацій'); return !sh || sh.getLastRow() < 2 ? [] : sh.getRange(2, 3, sh.getLastRow() - 1, 2).getValues().map(function(r){ return r.map(String); }); }).concat(_hrRegCodes());
}
function _hrRegCodes(){ try { return _hrCached('regcodes', function(){ var l = _hrRegPeople(), s = {}; return l.filter(function(x){ var k = x.legal; if (!x.code || s[k]) return false; s[k] = 1; return true; }).map(function(x){ return [x.legal, x.code]; }); }); } catch(_e){ return []; } }
function _hrOrg(legal){
  return _hrOrgFrom(legal, _hrCodes(), _hrSheet(HR_SET_SHEET, HR_SET_HEADER).getDataRange().getValues().slice(1));
}
// ПІБ для наказу: '' — по батькові ще не внесено
// хто вніс чинне ПІБ
function _hrFullBy(loc, emp){ var hit = _hrSheet(HR_PIB_SHEET, HR_PIB_HEADER).getDataRange().getValues().slice(1).filter(function(r){ return String(r[0]).trim() === String(loc) && _nameFoldTight(r[1]) === _nameFoldTight(emp) && String(r[2] || '').trim(); }).pop(); return hit ? String(hit[3] || '').trim() : ''; }
function _hrFullNameFrom(rows, loc, emp){
  var hit = (rows || []).filter(function(r){ return String(r[0]).trim() === String(loc) && _nameFoldTight(r[1]) === _nameFoldTight(emp) && String(r[2] || '').trim(); }).pop();
  return hit ? String(hit[2]).trim() : String(emp || '').trim().split(/\s+/).length >= 3 ? String(emp).trim() : '';
}
function _hrFullName(loc, emp){ if (_HR_FAKE_FILE) return emp; var f = _hrFullNameFrom(_hrSheet(HR_PIB_SHEET, HR_PIB_HEADER).getDataRange().getValues().slice(1), loc, emp); if (f) return f; var e = _hrEmpFind(loc, emp); return e && e.pib && e.pib.split(' ').length >= 3 ? e.pib : ''; }
function _hrFullNameSave(loc, emp, full, who){
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return false;
  try { var sh = _hrSheet(HR_PIB_SHEET, HR_PIB_HEADER); sh.getRange(sh.getLastRow() + 1, 1, 1, HR_PIB_HEADER.length).setNumberFormat('@').setValues([[loc, emp, full, who, _hrNow()].map(String)]); SpreadsheetApp.flush(); return true; }
  catch(e){ _hrLogErr('Кадри_ПІБ: ' + String(e && e.message || e).slice(0, 150)); return false; } finally { lock.releaseLock(); }
}
// номер наказу: свій ряд у кожної юрособи й року; «-кб» (кадри, бот) — щоб не збігся з паперовим журналом бухгалтера
function _hrNextNum(rows, legal, year){
  var mx = 0, norm = function(x){ return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().toLowerCase(); };
  rows.forEach(function(r){ var a = r.H.indexOf('Номер наказу'), b = r.H.indexOf('Юрособа'); if (a < 0 || norm(r.raw[b]) !== norm(legal)) return;
    var m = /^(\d+)-кб\/(\d{4})$/.exec(String(r.raw[a] || '').trim()); if (m && m[2] === String(year)) mx = Math.max(mx, Number(m[1])); });
  return (mx + 1) + '-кб/' + year;
}
function _hrTplNorm(n){ return String(n || '').replace(/[–—-]/g, '-').replace(/\s+/g, ' ').trim().toLowerCase(); }
function _hrTplVars(o){
  var legal = String(o['Юрособа'] || '').trim(), pos = String(o['Посада'] || '').trim();
  pos = _hrPosFull(pos);   // v1.9.2
  var org = legal && !/^не внесено/.test(legal) ? _hrOrg(legal) : {};
  var pib = String((_hrKindOf(o['Тип']) === 'hire' ? o['Працівник'] : _hrFullName(o['Локація'], o['Працівник'])) || '').trim(), w = pib.split(/\s+/);
  return {PIB:pib, SURNAME:w[0], NAME:w[1], PATR:w.slice(2).join(' '), ORG:org.ORG, CODE:org.CODE, SIGN_POS:org.SIGN_POS, SIGN_NAME:org.SIGN_NAME, HEAD_DAT:org.HEAD_DAT, NUM:o['Номер наказу'], POSADA:/^не внесено/.test(pos) ? '' : pos, LEGAL:/^не внесено/.test(legal) ? '' : legal, LOC:o['Локація'], DATE_FROM:o['Дата з'], DATE_TO:o['Дата по'],
    DAYS:o['Днів'], OKLAD:o['Оклад'], DATE_DOC:_hrIsoToDmy(_hrToday()), ID:o['ID']};
}
// {id} або {error}: files — [{id,name}] із «Шаблони»
function _hrTplPick(files, key, legal){
  var nm = HR_TPL_NAMES[key]; if (!nm) return {error:'у заявці не вказано вид'};
  var by = function(n){ return files.filter(function(f){ return _hrTplNorm(f.name) === _hrTplNorm(n); }); };
  var own = legal ? by(nm + ' — ' + legal) : [], hit = own.length ? own : by(nm);
  if (key === 'pk_dog' && !own.length && /^ФОП\s/i.test(legal)){ nm = HR_TPL_NAMES.pk_dogf; hit = by(nm); }   // v1.15: той самий текст, але без статуту
  if (!hit.length) return {error:'немає шаблону «' + nm + '» у «Шаблони»'};
  if (hit.length > 1) return {error:'у «Шаблони» кілька файлів «' + hit[0].name + '» — лишіть один'};
  return {id:hit[0].id, name:hit[0].name};
}
// '' — шаблон придатний; інакше причина. vars = null — лише готовність тексту
function _hrTplProblem(text, name, vars){
  if (text.indexOf(HR_TPL_STUB) >= 0 || !text.trim()) return 'шаблон «' + name + '» ще не заповнено';
  var used = {}; (text.match(/\{\{[^{}]*\}\}/g) || []).forEach(function(x){ used[x.slice(2, -2)] = 1; });
  var bad = Object.keys(used).filter(function(k){ return !HR_TPL_FIELDS[k]; });
  if (bad.length) return 'у шаблоні «' + name + '» невідомі поля: ' + bad.join(', ').slice(0, 120);
  if (!used.PIB) return 'у шаблоні «' + name + '» немає поля {{PIB}}';
  var empty = vars ? Object.keys(used).filter(function(k){ return vars[k] == null || String(vars[k]).trim() === ''; }) : [];
  return empty.length ? 'у заявці немає даних: ' + empty.map(function(k){ return HR_TPL_FIELDS[k]; }).join(', ') : '';
}
function _hrTplFiles(){
  var q = "'" + _hrFolderId('templates') + "' in parents and mimeType = '" + HR_DOC_MIME + "' and trashed = false";
  return _hrDrive('get', 'https://www.googleapis.com/drive/v3/files?pageSize=200&fields=files(id,name)&q=' + encodeURIComponent(q)).files || [];
}
var HR_DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
function _hrExport(id, mime){
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=' + encodeURIComponent(mime), {headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}, muteHttpExceptions:true});
  if (r.getResponseCode() !== 200) throw new Error('Диск: читання документа ' + r.getResponseCode()); return r;
}
function _hrDocText(id){ return _hrExport(id, 'text/plain').getContentText('UTF-8'); }
// v1.5: Google-документ → PDF у папці parent; {id, webViewLink}
function _hrPdfSave(docId, name, parent){
  var blob = _hrExport(docId, 'application/pdf').getBlob(), b = blob.getBytes();
  if (b.length < 500 || Utilities.newBlob(b.slice(0, 5)).getDataAsString() !== '%PDF-') throw new Error('PDF не сформовано');
  return _hrUploadAs(name + '.pdf', b, 'application/pdf', parent, 'application/pdf');
}
// PDF у приват (тому, хто подав заявку); у групу файл не шлемо — там посилання в картці
function _hrPdfForm(f, name){   // форму складаємо самі: UrlFetchApp губить кирилицю в назві файлу
  var bd = 'hrp' + Utilities.getUuid().replace(/-/g, ''), h = '';
  Object.keys(f).forEach(function(k){ if (f[k] !== '') h += '--' + bd + '\r\nContent-Disposition: form-data; name="' + k + '"\r\n\r\n' + f[k] + '\r\n'; });
  return {bd:bd, head:h + '--' + bd + '\r\nContent-Disposition: form-data; name="document"; filename="' + String(name).replace(/["\\\r\n]/g, '') + '.pdf"\r\nContent-Type: application/pdf\r\n\r\n', tail:'\r\n--' + bd + '--\r\n'};
}
function _hrSendPdf(chatId, fid, name, caption, kind){
  if (!chatId || _HR_STUB || _HR_PRIV_STUB || _HR_NO_GROUP) return false;
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + fid + '?alt=media', {headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}, muteHttpExceptions:true});
  if (r.getResponseCode() !== 200) return false;
  var m = _hrPdfForm({chat_id:String(chatId), caption:String(caption).slice(0, 900), message_thread_id:String(_hrThX(chatId, kind) || '')}, name);
  var t = UrlFetchApp.fetch('https://api.telegram.org/bot' + _hrProp('HR_BOT_TOKEN') + '/sendDocument', {method:'post', muteHttpExceptions:true, contentType:'multipart/form-data; boundary=' + m.bd,
    payload:Utilities.newBlob(m.head).getBytes().concat(r.getContent(), Utilities.newBlob(m.tail).getBytes())});
  return JSON.parse(t.getContentText()).ok === true;
}
// перевірка PDF без шаблонів, заявок і повідомлень: тестовий документ → PDF → кошик
function hrPdfTest(){
  var api = 'https://www.googleapis.com/drive/v3/files/', mark = 'ТЕСТ hrPdfTest ' + Utilities.getUuid().slice(0, 8), out = {ok:false}, top = '';
  try {
    var dir = _hrEmpFolder(mark, 'ТЕСТ'); top = (_hrDrive('get', api + dir + '?fields=parents').parents || [])[0] || '';
    var d = _hrUploadDoc(mark, Utilities.newBlob('Наказ. Перевірка: їжак, ґанок, № 1').getBytes(), 'text/plain; charset=UTF-8', dir), f = _hrPdfSave(d.id, mark, dir);
    var g = _hrDrive('get', api + f.id + '?fields=mimeType,size,parents'); out.mime = g.mimeType; out.size = Number(g.size); out.inFolder = (g.parents || []).indexOf(dir) >= 0;
    out.ok = g.mimeType === 'application/pdf' && out.size > 500 && out.inFolder;
  } catch(e){ out.error = String(e && e.message || e).slice(0, 200); }
  if (top) try { if (_hrDrive('get', api + top + '?fields=name').name === mark){ _hrDrive('patch', api + top + '?fields=id', JSON.stringify({trashed:true})); out.cleaned = true; } } catch(_c){}
  return out;
}
// вміст (docx / text) → новий Google-документ у папці parent
function _hrUploadDoc(name, bytes, mime, parent){ return _hrUploadAs(name, bytes, mime, parent, HR_DOC_MIME); }
function _hrUploadAs(name, bytes, mime, parent, asMime){
  var bd = 'hrd' + Utilities.getUuid().replace(/-/g, '');
  var body = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify({name:name, mimeType:asMime, parents:[parent]}) + '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes()
    .concat(bytes).concat(Utilities.newBlob('\r\n--' + bd + '--').getBytes());
  return _hrDrive('post', 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink', body, 'multipart/related; boundary=' + bd);
}
// поле може бути розрізане на кілька w:t (частина жирним тощо): значення — у перший шматок, решту поля прибираємо
function _hrDocxFill(xml, vars){
  var esc = function(v){ return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  return xml.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, function(par){
    if (par.indexOf('[[нова сторінка]]') >= 0){   // позначка в шаблоні: абзац — з нової сторінки
      par = par.replace('[[нова сторінка]]', '').replace(/<w:pageBreakBefore\b[^>]*\/>/g, '');
      par = /<w:pPr>/.test(par) ? par.replace(/<w:pPr>(<w:pStyle\b[^>]*\/>)?/, '$&<w:pageBreakBefore w:val="1"/>') : par.replace(/^<w:p\b[^>]*>/, '$&<w:pPr><w:pageBreakBefore w:val="1"/></w:pPr>');
    }
    var t = []; par.replace(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g, function(m, x){ t.push(x); return m; });
    var all = t.join(''); if (!/\{\{.*\}\}/.test(all)) return par;
    var out = t.map(function(){ return ''; }), node = [], pos = 0;
    t.forEach(function(x, i){ for (var c = 0; c < x.length; c++) node.push(i); });
    all.replace(/\{\{([A-Z_]+)\}\}/g, function(m, k, at){
      if (!HR_TPL_FIELDS[k]) return m;
      for (; pos < at; pos++) out[node[pos]] += all.charAt(pos);
      out[node[at]] += esc(vars[k] == null ? '' : vars[k]); pos = at + m.length; return m;
    });
    for (; pos < all.length; pos++) out[node[pos]] += all.charAt(pos);
    var n = 0; return par.replace(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g, function(){ return '<w:t xml:space="preserve">' + out[n++] + '</w:t>'; });
  });
}
// копія шаблону в папку працівника + заміна полів; {url} або {error}
// Google-документи з HTML — розміру Letter; друкуємо на A4. Свій розмір, який виставили люди, не чіпає
function _hrA4(xml){
  return xml.replace(/<w:sectPr[ >][\s\S]*?<\/w:sectPr>/g, function(x){
    if (!/<w:pgSz\b(?=[^>]*w:w="12240")(?=[^>]*w:h="15840")/.test(x)) return x;
    return x.replace(/<w:pgSz\b[^>]*>/, '<w:pgSz w:w="11906" w:h="16838"/>').replace(/(<w:pgMar\b[^>]*?)>/, function(m){ return m.replace(/w:(top|bottom|right)="1440"/g, 'w:$1="1000"').replace('w:left="1440"', 'w:left="1300"'); });
  });
}
function _hrDocBuild(o, app){   // app: true — заява замість наказу; 'pk_…' — бланк особової справи
  var api = 'https://www.googleapis.com/drive/v3/files/', copy = '';
  try {
    var vars = _hrTplVars(o); if (!vars.LEGAL) return {error:'не знаю, у якій компанії оформлено працівника. Внесіть його, будь ласка, в таблицю «Кадри – працівники»'};
    var form = typeof app === 'string', base = form ? app : _hrTplKey(o), key = app && base && !form ? 'app_' + base : base;
    if (form){ if (!vars.CODE) return {error:'немає коду юрособи «' + vars.LEGAL + '» у «Реквізити_Локацій»'}; ['POSADA', 'SURNAME', 'NAME', 'PATR'].forEach(function(k){ if (!vars[k]) vars[k] = '______________________'; }); }   // чого немає — лінія, допишуть від руки
    if (/^fire_/.test(key || '') && !vars.POSADA) vars.POSADA = '______________________';   // v1.34.4: посада в наказі про звільнення; немає в таблиці — лінія, а не зупинка наказу
    if (/^app_/.test(key) && vars.HEAD_DAT) vars.ORG = 'Директору ' + String(vars.ORG).replace(/^Приватний заклад/, 'Приватного закладу') + ' ' + vars.HEAD_DAT;   // шапка заяви: кому — посада, заклад, керівник
    var t = _hrTplPick(_hrTplFiles(), key, vars.LEGAL); if (t.error) return t;
    var bad = _hrTplProblem(_hrDocText(t.id), t.name, vars); if (bad) return {error:bad};
    var nm = (HR_TPL_NAMES[key] + '_' + o['Працівник'] + '_' + o['ID']).replace(/[\/\\]/g, '-');
    var parts = Utilities.unzip(_hrExport(t.id, HR_DOCX_MIME).getBlob().setContentType('application/zip')).map(function(b){ var n = b.getName();
      return /^word\/(document|header\d*|footer\d*)\.xml$/.test(n) ? Utilities.newBlob(_hrA4(_hrDocxFill(b.getDataAsString('UTF-8'), vars)), 'application/xml', n) : b; });
    var dir = _hrEmpFolder(vars.LEGAL, o['Працівник']), f = _hrUploadDoc(nm, Utilities.zip(parts, 'doc.docx').getBytes(), HR_DOCX_MIME, dir); copy = f.id;
    if (/\{\{|\}\}/.test(_hrDocText(copy))) throw new Error('у документі лишились незаповнені поля');
    var pdf = _hrPdfSave(copy, nm, dir);   // v1.5: у заявці й картці — PDF; документ для правок лишається поруч
    return {url:pdf.webViewLink || 'https://drive.google.com/file/d/' + pdf.id + '/view', id:copy, pdf:pdf.id, name:nm};
  } catch(e){
    if (copy) try { _hrDrive('patch', api + copy + '?fields=id', JSON.stringify({trashed:true})); } catch(_t){}
    return {error:String(e && e.message || e).slice(0, 160)};
  }
}
// лише для прийнятих; повторний виклик другого наказу не робить; нових повідомлень не шле — оновлює картку
function _hrHireStep(o, rev, signed){   // що робити далі із заявкою на прийом: {t, kb}
  var n = '№ ' + _hrE(o['ID']), st = String(o['Статус'] || HR_ST.NEW), f = [{text:'🖨 Бланки й підписані документи', callback_data:'h|hf|' + o['ID']}];
  if (st === HR_ST.NEW) return rev ? {t:'👉 <b>Що далі:</b> перевірте, будь ласка, заявку ' + n + ' і натисніть «Прийнято». Наказ у PDF одразу прийде в гілку «Прийом» тому, хто подав.', kb:_hrReqKb(o)}
    : {t:'👉 <b>Що далі:</b> заявку ' + n + ' перевірять кадри. Щойно приймуть, наказ у PDF прийде сюди.', kb:null};
  if (st !== HR_ST.OK) return {t:'🙏 Заявку ' + n + ' не прийнято.', kb:null};
  if (!_hrDocDone(o)) return {t:'👉 <b>Що далі:</b> заявку ' + n + ' прийнято, але наказу ще немає' + (/^не сформовано/.test(o['Наказ']) ? ' (' + _hrE(o['Наказ']) + ')' : '') + '.' + (rev ? ' Натисніть «Сформувати наказ».' : ' Його зроблять кадри.'), kb:rev ? _hrReqKb(o) : null};
  var d = _hrDmyToIso(o['Дата з']) >= _hrToday() ? 'До ' + _hrE(o['Дата з']) + ' бухгалтер подає повідомлення в податкову. До цього працівник ще не виходить на роботу.' : 'Перевірте, будь ласка, що повідомлення в податкову подано до ' + _hrE(o['Дата з']) + '.';
  if (signed) return {t:'👉 <b>Що далі:</b> ' + d, kb:null};
  return {t:'👉 <b>Що далі:</b>\n1. Роздрукуйте, будь ласка, наказ і бланки, дайте підписати.\n2. Підписані додайте кнопкою нижче.\n3. ' + d, kb:{inline_keyboard:[f].concat(rev ? _hrReqKb(o).inline_keyboard : [])}};
}
function _hrNextStep(o, rev){   // після наказу про звільнення чи відпустку; {t, kb} або null
  var k = _hrKindOf(o['Тип']), d = _hrE(o['Дата з']), past = _hrDmyToIso(o['Дата з']) < _hrToday(), over = 'строк виплати вже минув (' + d + '), виплатити треба негайно', kb = rev ? _hrReqKb(o) : null; if (!_hrDocDone(o)) return null;
  if (k === 'fire') return {t:'👉 <b>Що далі:</b>\n1. Роздрукуйте, будь ласка, наказ, дайте підписати директору й працівнику.\n2. Одразу передайте наказ бухгалтеру: він рахує зарплату й компенсацію за невикористану відпустку; ' + (past ? over : 'виплата — у день звільнення, ' + d) + '.\n3. ' + (past ? 'Одразу' : 'Того ж дня') + ' працівник отримує копію наказу й письмовий розрахунок (КЗпП, ст. 47, 116).', kb:kb};
  if (k === 'vac') return {t:'👉 <b>Що далі:</b>\n1. Роздрукуйте, будь ласка, наказ, дайте підписати директору й працівнику.\n2. Передайте наказ бухгалтеру' + (/без збереження/i.test(o['Тип']) ? ' для табеля.' : past ? ': ' + over + '.' : ': відпускні виплачують до початку відпустки, ' + d + ' (КЗпП, ст. 115).'), kb:kb};
  return null;
}
function _hrHireTell(o){
  var k = _hrKindOf(o['Тип']), u = _hrUserByTg(o['DirTgId']); if (!u) return; var rev = _hrReviewerRole(u.role) || Number(u.id) === 1, s = k === 'hire' ? _hrHireStep(o, rev) : _hrNextStep(o, rev); if (!s) return;
  var th = _hrThX(o['DirTgId'], k), x = {}; if (s.kb) x.reply_markup = s.kb; if (th) x.message_thread_id = Number(th);
  _hrSend(o['DirTgId'], s.t, x);
}
function _hrSignMiss(have, ord){ return Object.keys(HR_FORMS).map(function(k){ return HR_FORMS[k]; }).concat(ord ? ['Наказ про прийом'] : []).filter(function(n){ return HR_EMP_DOCS.indexOf(n) >= 0 && !have[n]; }); }
function _hrDocsDone(chat, st, u){   // «Готово» в документах: чого ще бракує і який крок наступний
  var have = _hrDocsHave(_hrSheet(HR_DOCS_SHEET, HR_DOCS_HEADER).getDataRange().getValues().slice(1), st.loc, st.emp), q = _hrReqRows().filter(function(r){ return r.type === HR_KINDS.hire.title && r.loc === st.loc && r.status !== HR_ST.NO && _hrSameEmp(r.emp, st.emp); }).pop();
  if (!q) return _hrSend(chat, '✅ Готово: ' + _hrE(st.emp) + '\nЩоб повернутись до документів, напишіть «документи».', {reply_markup:_hrMenuKb()});
  var o = _hrReqObj(q), miss = _hrSignMiss(have, _hrDocDone(o)), s = _hrHireStep(o, _hrReviewerRole(u.role) || Number(u.id) === 1, !miss.length);
  return _hrSend(chat, '📁 <b>' + _hrE(st.emp) + '</b>\n' + (miss.length ? 'Залишилось додати підписані: ' + _hrE(miss.join(', ')) + '.' : '✅ Дякую! Усі підписані документи зібрано.') + '\n\n' + s.t, s.kb ? {reply_markup:s.kb} : null);
}
function _hrDocMake(id, rv){   // rv — хто натиснув «Сформувати наказ»; без нього — бот одразу після «Прийнято»
  var lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) return {ok:false, error:'lock'};
  var o, res;
  try {
    SpreadsheetApp.flush(); var dk = 'HRDOC_' + id, was = PropertiesService.getScriptProperties().getProperty(dk);   // позначка поза аркушем: паралельний натиск міг прочитати аркуш раніше
    was = String(was || '').split('|'); if (was[1] && Date.now() - Number(was[0]) < 600000) return {ok:true, already:true, url:was[1]};   // 10 хв; далі вирішує аркуш — наказ можна зробити заново
    var r = _hrReqGet(id); if (!r) return {ok:false, error:'нема ' + id};
    o = _hrReqObj(r);
    if (_hrDocDone(o)) return {ok:true, already:true, url:o['Наказ']};
    if (r.status !== HR_ST.OK) return {ok:false, error:'заявку не прийнято'};
    if (/^(не внесено|$)/.test(String(o['Юрособа'] || ''))) _hrLegalFix(o, r);
    if (!o['Номер наказу']) o['Номер наказу'] = _hrNextNum(_hrReqRows(), o['Юрособа'], _hrToday().slice(0, 4));
    res = _hrDocBuild(o); var val = res.error ? 'не сформовано: ' + res.error : res.url;
    if (val === String(o['Наказ'])) return {ok:false, error:res.error};
    _hrReqSet(r.row, r.H, res.error ? {'Наказ':val} : {'Наказ':val, 'Номер наказу':o['Номер наказу']}); o['Наказ'] = val; if (!res.error) _hrSetProp(dk, Date.now() + '|' + val);
  } finally { lock.releaseLock(); }
  _hrJ(rv ? rv.tgId : '', rv ? rv.name : 'бот', res.error ? 'Наказ не сформовано' : 'Наказ сформовано', o, res.error || '№ ' + o['Номер наказу']);
  _hrMaking(id, 0); try { _hrRefreshGroupMsg(o); } catch(_g){}
  if (!res.error) _hrRegPut(o);
  if (!res.error) try { _hrSendPdf(o['DirTgId'], res.pdf, res.name, '📄 Наказ до заявки № ' + o['ID'] + ' · ' + o['Працівник'], _hrKindOf(o['Тип'])); } catch(_p){ _hrLogErr('PDF у приват: ' + String(_p && _p.message || _p).slice(0, 150)); }
  if (o['DirTgId']) try { _hrHireTell(o); } catch(_n){ _hrLogErr('наступний крок: ' + String(_n && _n.message || _n).slice(0, 150)); }
  return res.error ? {ok:false, error:res.error} : {ok:true, url:res.url, fid:res.id};
}
// {legal?} — створює бланки, яких бракує (наявні не чіпає)
function hrTplSetup(p){
  var legal = String((p && p.legal) || '').trim(), have = _hrTplFiles(), made = [];
  if (p && p.drop){   // зайвий бланк — у кошик Диска; чинні шаблони не чіпає
    var z = have.filter(function(f){ return f.name === p.drop; }); if (z.length !== 1 || Object.keys(HR_TPL_NAMES).some(function(k){ return _hrTplNorm(p.drop).indexOf(_hrTplNorm(HR_TPL_NAMES[k])) === 0; })) return {ok:false, error:'не зайвий бланк'};
    _hrDrive('patch', 'https://www.googleapis.com/drive/v3/files/' + z[0].id + '?fields=id', JSON.stringify({trashed:true})); return {ok:true, dropped:p.drop};
  }
  Object.keys(HR_TPL_NAMES).forEach(function(k){
    var nm = HR_TPL_NAMES[k] + (legal ? ' — ' + legal : ''); if (have.some(function(f){ return _hrTplNorm(f.name) === _hrTplNorm(nm); })) return;
    var txt = HR_TPL_STUB + '\nВставте сюди затверджений текст і видаліть УСЕ, що написано в цьому бланку зараз. Назву файлу не змінюйте.\nПоля, які бот підставить сам (пишіть саме так, у подвійних дужках):\n'
      + (HR_TPL_COMMON + ' ' + (HR_TPL_USE[k.replace('app_', '')] || 'POSADA SURNAME NAME PATR')).split(' ').map(function(x){ return '{{' + x + '}} — ' + HR_TPL_FIELDS[x]; }).join('\n') + '\nОбов\'язкове поле — {{PIB}}. Доки перший рядок на місці, бот наказів не формує.\n';
    _hrUploadDoc(nm, Utilities.newBlob(txt).getBytes(), 'text/plain; charset=UTF-8', _hrFolderId('templates')); made.push(nm);
  });
  return {ok:true, made:made, templates:_hrTplStatus()};
}
// {tpl, html, from?, force?} — текст у шаблон. Заповнений людьми шаблон не перезаписує (лише force); from — стара назва порожнього бланка
function hrTplFill(p){
  var nm = HR_TPL_NAMES[p.tpl], html = String(p.html || ''); if (!nm) return {ok:false, error:'невідомий вид шаблону'};   // не p.key: там ключ адміністратора
  var bad = _hrTplProblem(html.replace(/<[^>]*>/g, ' '), nm, null); if (bad) return {ok:false, error:bad};
  var api = 'https://www.googleapis.com/', files = _hrTplFiles(), by = function(n){ return files.filter(function(f){ return _hrTplNorm(f.name) === _hrTplNorm(n); }); }, hit = by(nm), old = false;
  if (!hit.length && p.from){ hit = by(p.from); old = true; }
  if (hit.length > 1) return {ok:false, error:'кілька файлів «' + hit[0].name + '»'};
  var bytes = Utilities.newBlob(html).getBytes(), ct = 'text/html; charset=UTF-8';
  if (!hit.length) return {ok:true, made:true, id:_hrUploadDoc(nm, bytes, ct, _hrFolderId('templates')).id};
  if ((old || !p.force) && _hrDocText(hit[0].id).indexOf(HR_TPL_STUB) < 0) return {ok:false, error:'«' + hit[0].name + '» вже заповнено — не чіпаю'};
  _hrDrive('patch', api + 'upload/drive/v3/files/' + hit[0].id + '?uploadType=media&fields=id', bytes, ct);
  if (old) _hrDrive('patch', api + 'drive/v3/files/' + hit[0].id + '?fields=id', JSON.stringify({name:nm}));
  return {ok:true, id:hit[0].id};
}
// {legal, keep?, only?: 'app_'} — кожен готовий шаблон → PDF на вигаданих даних, без заявок і повідомлень; {trash:id} — прибрати папку перевірки
function hrDocTest(p){
  var api = 'https://www.googleapis.com/drive/v3/files/', pib = 'ТЕСТ Шаблон Перевірка', out = {ok:true, docs:{}};
  var bin = function(id){ if (_hrDrive('get', api + id + '?fields=name').name !== pib) return false; _hrDrive('patch', api + id + '?fields=id', JSON.stringify({trashed:true})); return true; };
  if (p.trash) return {ok:bin(String(p.trash))};
  if (!_hrOrg(p.legal).CODE) return {ok:false, error:'немає коду для «' + p.legal + '»'};
  var types = {hire:'Прийом', sick:'Лікарняний'}; Object.keys(HR_VAC_TYPES).forEach(function(k){ types['vac_' + k] = 'Відпустка · ' + HR_VAC_TYPES[k]; }); Object.keys(HR_FIRE_TYPES).forEach(function(k){ types['fire_' + k] = 'Звільнення · ' + HR_FIRE_TYPES[k]; });
  try { Object.keys(HR_TPL_NAMES).filter(function(k){ return !p.only || k.indexOf(p.only) === 0; }).forEach(function(k){
    var app = k.indexOf('pk_') === 0 ? k : k.indexOf('app_') === 0, d = _hrDocBuild({'ID':'K-0-' + k, 'Тип':types[k.replace('app_', '')], 'Працівник':pib, 'Локація':'ТЕСТ', 'Юрособа':p.legal, 'Посада':'вихователь', 'Дата з':'01.06.2027', 'Дата по':'05.06.2027', 'Днів':5, 'Оклад':'18000', 'Номер наказу':'0-кб/2027'}, app);
    out.docs[k] = d.error || d.pdf; }); }
  finally { out.dir = _hrEmpFolder(p.legal, pib); if (!p.keep) out.cleaned = bin(out.dir); }
  return out;
}
function _hrTplStatus(){
  return _hrTplFiles().map(function(f){ var bad = ''; try { bad = _hrTplProblem(_hrDocText(f.id), f.name, null); } catch(e){ bad = String(e && e.message || e).slice(0, 120); }
    return {name:f.name, ready:!bad, why:bad, url:'https://docs.google.com/document/d/' + f.id + '/edit'}; });
}

// ── група і гілки ──────────────────────────────────────────────────────────
function _hrTopicAlive(chatId, threadId, name){
  var r = _hrApi('editForumTopic', {chat_id:chatId, message_thread_id:Number(threadId), name:name});
  if (r && r.ok) return true;
  var d = String((r && r.description) || '');
  if (/TOPIC_NOT_MODIFIED/i.test(d)) return true;
  if (/TOPIC_ID_INVALID|thread not found|TOPIC_DELETED|TOPIC_CLOSED/i.test(d)) return false;
  return null;   // невідомо (права тощо) — не створюємо
}
// verify=true — перевіряє наявні; повертає {kind:{id, created, status}}
function _hrEnsureTopics(chatId, verify){
  var P = PropertiesService.getScriptProperties(), out = {};
  if (_hrProp('HR_TOPICS_CHAT') && _hrProp('HR_TOPICS_CHAT') !== String(chatId)) HR_TOPIC_ORDER.forEach(function(k){ _hrDelProp(HR_KINDS[k].topic); });
  _hrSetProp('HR_TOPICS_CHAT', String(chatId));
  HR_TOPIC_ORDER.forEach(function(k){
    var K = HR_KINDS[k], id = _hrProp(K.topic), status = 'збережено';
    if (id && verify){ var alive = _hrTopicAlive(chatId, id, K.topicName); if (alive === false){ id = ''; status = 'видалено → створюю'; } else if (alive === null) status = 'не вдалося перевірити'; else status = 'є'; }
    if (!id){
      var r = _hrApi('createForumTopic', {chat_id:chatId, name:K.topicName});
      if (r && r.ok && r.result){ id = String(r.result.message_thread_id); _hrSetProp(K.topic, id); status = (status === 'збережено' ? '' : status + ' · ') + 'створено'; }
      else status = 'помилка: ' + ((r && r.description) || '?');
    }
    out[k] = {name:K.topicName, id:id, status:status};
  });
  return out;
}
// публікація в гілку; без гілки — загальна гілка з позначкою + CFO в приват
function _hrPost(kind, text, markup, replyTo){
  if (_hrPTon()){
    var list = []; _hrReviewers().forEach(function(tg){ var th = _hrPTopics(tg)[kind], ex = {}; if (markup) ex.reply_markup = markup; if (th) ex.message_thread_id = Number(th); var x = _hrSend(tg, text, ex); if (x && x.ok) list.push([tg, x.result.message_id]); else _hrLogErr('картка в бот: ' + String((x && x.description) || '?').slice(0, 120)); });
    if (list.length) return {ok:true, chat:list[0][0], thread:'', mid:list[0][1], list:list};   // нікому не дійшло — у групу, як раніше
  }
  var chat = _hrProp('HR_GROUP_CHAT_ID');
  if (!chat){ _hrNotifyCfo('⚠️ Кадри: група не прив\'язана (/bind) — заявку не опубліковано.\n\n' + text); return {ok:false, error:'група не прив\'язана'}; }
  var K = HR_KINDS[kind], thread = _hrProp(K.topic), extra = {};
  if (markup) extra.reply_markup = markup;
  if (replyTo){ extra.reply_to_message_id = Number(replyTo); extra.allow_sending_without_reply = true; }
  var r = null;
  if (thread){ extra.message_thread_id = Number(thread); r = _hrSend(chat, text, extra); if (r && r.ok) return {ok:true, chat:chat, thread:thread, mid:r.result.message_id}; }
  var why = thread ? String((r && r.description) || '?') : 'id гілки не збережено';
  delete extra.message_thread_id; delete extra.reply_to_message_id;
  var r2 = _hrSend(chat, '⚠️ гілку «' + K.topicName + '» не знайдено\n\n' + text, extra);
  _hrNotifyCfo('⚠️ Кадри: гілку «' + _hrE(K.topicName) + '» не знайдено (' + _hrE(why) + '). Заявку опубліковано в загальній гілці. Перевірте /topics у групі.');
  return r2 && r2.ok ? {ok:true, chat:chat, thread:'', mid:r2.result.message_id, fallback:true} : {ok:false, error:(r2 && r2.description) || '?'};
}

// v1.17: чернетка в гілці — керівництво бачить заяву до «Надіслати». Збій тут подачу не спиняє
function _hrDraftText(st, stage){
  var K = HR_KINDS[st.kind], L = [K.icon + ' ' + K.title + ' · ЧЕРНЕТКА', 'Подає: ' + (st.who || '—')];
  if (st.emp) L.push('Працівник: ' + st.emp + ' · ' + (st.loc || ''));
  if (st.kind === 'fire' && st.ftype) L.push('Підстава: ' + HR_FIRE_TYPES[st.ftype]);
  if (st.from) L.push((st.kind === 'fire' ? 'Останній робочий день: ' : 'Дата: ') + _hrIsoToDmy(st.from) + (st.to ? ' – ' + _hrIsoToDmy(st.to) : ''));
  var w = st.warns || []; if (w.length) L.push('', w.join('\n'));
  return L.concat(['', 'Етап: ' + stage]).join('\n').slice(0, 1000);
}
function _hrDraft(st, stage){
  if (!HR_KINDS[st.kind] || !HR_KINDS[st.kind].topic) return;
  try {
    var chat = _hrProp('HR_GROUP_CHAT_ID'), th = _hrProp(HR_KINDS[st.kind].topic); if (!chat || !th) return;
    if (!st.who) st.who = (_hrUserByTg(st.tg) || {}).name || '';
    var t = _hrDraftText(st, stage), d = st.dc; if (!d && _hrPTon()) return;   // v1.21: у групу чернетки більше не йдуть
    if (d) return void _hrApi(d.f ? 'editMessageCaption' : 'editMessageText', d.f ? {chat_id:chat, message_id:d.m, caption:t} : {chat_id:chat, message_id:d.m, text:t});
    var q = {chat_id:chat, message_thread_id:Number(th)}, f = st.ph && st.ph.fid, pic = f && st.ph.pic;
    if (f){ q[pic ? 'photo' : 'document'] = f; q.caption = t; } else q.text = t;
    var x = _hrApi(f ? (pic ? 'sendPhoto' : 'sendDocument') : 'sendMessage', q);
    if (x && x.ok) st.dc = {m:x.result.message_id, f:f ? 1 : 0}; else _hrLogErr('чернетка в гілку: ' + String((x && x.description) || '?').slice(0, 120));
  } catch(e){ _hrLogErr('чернетка: ' + String(e && e.message || e).slice(0, 120)); }
}
function _hrDraftEnd(st, stage){ if (st && st.dc){ _hrDraft(st, stage); delete st.dc; } }

// ── текст заявки ───────────────────────────────────────────────────────────
function _hrReqText(o){
  var kind = _hrKindOf(o['Тип']), K = HR_KINDS[kind] || {icon:'📄', title:o['Тип']};
  var L = [K.icon + ' <b>' + _hrE(K.title) + '</b> · № ' + _hrE(o['ID'])];
  L.push('Локація: ' + _hrE(o['Локація'] || 'не внесено'));
  L.push('Юрособа: ' + _hrE(o['Юрособа'] || 'не внесено'));
  L.push((kind === 'hire' ? 'Новий працівник: ' : 'Працівник: ') + '<b>' + _hrE(o['Працівник']) + '</b>');
  if (o['Посада']) L.push('Посада: ' + _hrE(o['Посада']));
  if ((kind === 'vac' || kind === 'fire') && String(o['Тип']).indexOf('·') > 0) L.push((kind === 'fire' ? 'Підстава: ' : 'Вид: ') + _hrE(String(o['Тип']).split('·')[1].trim()));
  if (kind === 'vac') L.push('Дати: ' + _hrE(o['Дата з']) + ' – ' + _hrE(o['Дата по']) + ' (' + _hrE(o['Днів']) + ' кал. дн.)');
  else if (kind === 'sick') L.push('Початок: ' + _hrE(o['Дата з']) + (o['Дата по'] ? ' · закрито: ' + _hrE(o['Дата по']) + ' (' + _hrE(o['Днів']) + ' дн.)' : ' · відкритий'));
  else if (kind === 'hire') L.push('Дата виходу: ' + _hrE(o['Дата з']));
  else if (kind === 'fire') L.push('Останній робочий день: ' + _hrE(o['Дата з']));
  if (o['Оклад']) L.push('Оклад: ' + _hrE(o['Оклад']) + ' ₴');
  if (o['Попередження']) L.push(_hrE(o['Попередження']));
  if (o['Папка документів']) L.push('📁 <a href="' + _hrE(o['Папка документів']) + '">Документи</a>' + (o['Документи'] ? ': ' + _hrE(o['Документи']) : ''));
  L.push('📄 Наказ: ' + (_hrDocDone(o) ? '<a href="' + _hrE(o['Наказ']) + '">відкрити</a>' : _hrE(o['Наказ'] && o['Наказ'] !== HR_DOC_WAIT ? o['Наказ'] : String(o['Статус'] || HR_ST.NEW) === HR_ST.NEW ? 'буде одразу після «Прийнято»' : o._make ? '⏳ формую…' : HR_DOC_WAIT)));
  L.push('Подав(ла): ' + _hrE(o['Директор']) + ', ' + _hrE(o['Коли']));
  var st = String(o['Статус'] || HR_ST.NEW);
  if (st === HR_ST.OK) L.push('\n✅ <b>Прийнято</b> — ' + _hrE(o['Ким опрацьовано']) + ', ' + _hrE(o['Коли опрацьовано']));
  else if (st === HR_ST.NO) L.push('\n❌ <b>Відхилено</b> — ' + _hrE(o['Ким опрацьовано']) + ', ' + _hrE(o['Коли опрацьовано']) + (o['Причина відхилення'] ? '\nПричина: ' + _hrE(o['Причина відхилення']) : ''));
  else L.push('\nСтатус: 🆕 нова');
  return L.join('\n');
}
function _hrKindOf(type){ for (var k in HR_KINDS) if (String(type || '').indexOf(HR_KINDS[k].title) === 0) return k; return null; }
function _hrReqKb(o){
  var n = String(o['Статус'] || HR_ST.NEW), id = o['ID'], u = [], f = String(o['Папка документів'] || '');
  if (/^https:\/\//.test(f)) u.push({text:'📁 Документи', url:f}); if (_hrDocDone(o)) u.push({text:'📄 Наказ', url:String(o['Наказ'])});   // v1.30: посилання в тексті картки не помічали
  return {inline_keyboard:(n === HR_ST.NEW ? [[{text:'✅ Прийнято', callback_data:'h|ok|' + id}, {text:'❌ Відхилити', callback_data:'h|no|' + id}]] : n === HR_ST.OK && !_hrDocDone(o) && !o._make ? [[{text:'📄 Сформувати наказ', callback_data:'h|doc|' + id}]] : []).concat(u.length ? [u] : [])};
}
function _hrMaking(id, on){ try { var c = CacheService.getScriptCache(), k = 'hrmk_' + id; if (on === 1) c.put(k, '1', 180); else if (on === 0) c.remove(k); else return !!c.get(k); } catch(_e){} return false; }   // наказ саме готується — видно всім виконанням
function _hrRefreshGroupMsg(o){
  if (String(o['Статус']) === HR_ST.OK && !_hrDocDone(o) && _hrMaking(o['ID'])) o._make = 1; else delete o._make;
  var l = _hrJsonProp('HRMSG_' + o['ID']) || (o['TgChatId'] && o['TgMessageId'] ? [[o['TgChatId'], o['TgMessageId']]] : []), r = null;
  l.forEach(function(x){ r = _hrApi('editMessageText', {chat_id:x[0], message_id:Number(x[1]), text:_hrReqText(o), parse_mode:'HTML', disable_web_page_preview:true, reply_markup:_hrReqKb(o)}); });
  return r;
}

// ── запис заявки (LockService) ─────────────────────────────────────────────
function _hrSubmit(st, u, tgId){
  var kind = st.kind, K = HR_KINDS[kind];
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return {ok:false, error:'зараз багато запитів'};
  var o, sh, rowNum;
  try {
    SpreadsheetApp.flush();
    if (kind === 'vac' || kind === 'sick'){   // повторна перевірка перетину під замком
      var cf = _hrConflicts(_hrReqRows(), st.loc, st.emp, st.from, kind === 'vac' ? st.to : '', '', st.legal); if (kind === 'sick') cf = cf.filter(function(r){ return !_hrIsVac(r); });
      if (cf.length && !_hrLegalOpen(st)) return {ok:false, error:'перетин із заявкою № ' + cf[0].id + ' (' + cf[0].type + ', ' + _hrIsoToDmy(cf[0].from) + (cf[0].to ? '–' + _hrIsoToDmy(cf[0].to) : ', відкритий') + ')'};
    }
    if (kind === 'fire' || kind === 'hire'){
      var du = _hrReqRows().filter(function(r){ return r.status !== HR_ST.NO && _hrKindOf(r.type) === kind && r.loc === st.loc && r.from === st.from && _nameFoldTight(r.emp) === _nameFoldTight(st.emp) && !_hrOtherLegal(r.legal, st.legal) && !(kind === 'fire' && _hrLegalOpen(st)) && !(kind === 'fire' && (st.repl || []).indexOf(r.id) >= 0); })[0]; if (du) return {ok:false, error:'така заявка вже є — № ' + du.id};
    }
    sh = _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER);
    var v = sh.getDataRange().getValues(), mx = 0;
    for (var i = 1; i < v.length; i++){ var m = /^K-(\d+)$/.exec(String(v[i][0])); if (m) mx = Math.max(mx, Number(m[1])); }
    o = {};
    o['ID'] = 'K-' + (mx + 1); if (_hrProp('HRDOC_' + o['ID'])) _hrDelProp('HRDOC_' + o['ID']);   // номер звільнився після видалення
    o['Коли'] = _hrNow(); o['Директор'] = u.name; o['Локація'] = st.loc; o['Юрособа'] = st.legal || 'не внесено';
    o['Тип'] = K.title + (kind === 'vac' ? ' · ' + (HR_VAC_TYPES[st.vtype] || '') : kind === 'fire' ? ' · ' + (HR_FIRE_TYPES[st.ftype] || '') : ''); o['Працівник'] = st.emp;
    o['Дата з'] = _hrIsoToDmy(st.from); o['Дата по'] = st.to ? _hrIsoToDmy(st.to) : ''; o['Днів'] = st.to ? _hrDays(st.from, st.to) : '';
    o['Оклад'] = st.salary || ''; o['Посада'] = st.pos || '';
    o['Статус'] = HR_ST.NEW; o['Ким опрацьовано'] = ''; o['Коли опрацьовано'] = '';
    o['Попередження'] = (st.warns || []).join('\n'); o['Папка документів'] = st.folderUrl || ''; o['Наказ'] = HR_DOC_WAIT;
    o['DirTgId'] = String(tgId); o['Причина відхилення'] = '';
    o['Документи'] = (st.docs || []).map(function(d){ return d.n + (d.skip ? ' — немає' : ' ✓'); }).join(', ');
    rowNum = sh.getLastRow() + 1;
    var p = _hrPost(kind, _hrReqText(o), _hrReqKb(o));   // v7.748: спершу картка, потім ОДИН setValues рядка разом з її id
    if (p.ok){ o['TgChatId'] = p.chat; o['TgThreadId'] = p.thread; o['TgMessageId'] = p.mid; if (p.list) _hrSetProp('HRMSG_' + o['ID'], JSON.stringify(p.list)); }
    sh.getRange(rowNum, 1, 1, HR_REQ_HEADER.length).setNumberFormat('@').setValues([HR_REQ_HEADER.map(function(h){ return String(o[h] == null ? '' : o[h]); })]); SpreadsheetApp.flush();   // до зняття блокування: інакше сусідня подача візьме той самий номер
  } finally { lock.releaseLock(); }
  return {ok:true, o:o, id:o['ID'], posted:p.ok, fallback:!!p.fallback, postErr:p.ok ? '' : p.error};
}

// ── меню / кроки (приват) ──────────────────────────────────────────────────
function _hrMenuKb(kind){
  kind = kind || _hrCtx();
  if (kind) return {inline_keyboard:kind === 'sick' ? [[{text:'🤒 Лікарняний', callback_data:'h|m|sick'}], [{text:'✅ Закрити лікарняний', callback_data:'h|m|sickc'}]] : kind === 'hire' ? [[{text:'🆕 Прийом', callback_data:'h|m|hire'}], [{text:'📎 Документи працівника', callback_data:'h|m|docs'}]] : [[{text:HR_KINDS[kind].icon + ' Нова заявка', callback_data:'h|m|' + kind}]]};
  return {inline_keyboard:[
    [{text:'🏖 Відпустка', callback_data:'h|m|vac'}, {text:'🤒 Лікарняний', callback_data:'h|m|sick'}],
    [{text:'✅ Закрити лікарняний', callback_data:'h|m|sickc'}],
    [{text:'🆕 Прийом', callback_data:'h|m|hire'}, {text:'🚪 Звільнення', callback_data:'h|m|fire'}],
    [{text:'📎 Документи працівника', callback_data:'h|m|docs'}]
  ]};
}
var HR_CANCEL_BTN = [{text:'✖ Скасувати', callback_data:'h|x|'}];
function _hrShowMenu(chat, u){
  if (_hrCtx()) return _hrSend(chat, HR_PT_HINT[_hrCtx()], {reply_markup:_hrMenuKb()});
  if (_HR_MANY) return _hrSend(chat, _hrManyTxt());
  return _hrSend(chat, '👋 ' + _hrE(u.name) + ', ' + (_hrPTon() ? 'відкрийте потрібну гілку: «Прийом», «Звільнення», «Відпустки» чи «Лікарняні». Надішліть туди, будь ласка, фото заяви.' : 'оберіть, будь ласка, кадрову заявку:'), {reply_markup:_hrMenuKb()});
}
function _hrAsk(chat, text, rows){ return _hrSend(chat, text, {reply_markup:{inline_keyboard:(rows || []).concat([HR_CANCEL_BTN])}}); }
function _hrGrid(btns, per){ var out = []; for (var i = 0; i < btns.length; i += per) out.push(btns.slice(i, i + per)); return out; }

function _hrAskLoc(chat, st, u){
  if (st.kind === 'hire'){ st.step = 'hstart'; _hrStateSet(st.tg, st); return _hrAsk(chat, HR_PT_HINT.hire); }
  var emps = _hrEmployees(), locs = _hrUserLocs(u, emps);
  if (!locs.length){ _hrStateSet(st.tg, null); return _hrSend(chat, '🙏 Не бачу працівників у ваших локаціях (зараз у системі: ' + _hrE(u.loc || 'не внесено') + '). Напишіть, будь ласка, у кадри.'); }
  st.locs = locs;
  if (locs.length === 1 && st.kind !== 'fire'){ st.loc = locs[0]; return _hrAfterLoc(chat, st, u); }
  st.step = 'loc'; _hrStateSet(st.tg, st);
  return _hrAsk(chat, st.kind === 'hire' ? '📍 Оберіть, будь ласка, локацію:' : st.kind === 'fire' ? '📸 Надішліть, будь ласка, <b>фото підписаної заяви</b>, я її прочитаю.\n\nЗаяви ще немає? Напишіть <b>прізвище</b> працівника, і я її підготую.' : '✍️ Напишіть, будь ласка, <b>прізвище</b> працівника. Локацію, посаду й заклад підставлю сам.\nАбо оберіть локацію:', st.kind === 'fire' ? [] : _hrGrid(locs.map(function(l, i){ return {text:l, callback_data:'h|l|' + i}; }), 2));
}
function _hrAfterLoc(chat, st, u){
  if (st.kind === 'hire'){ delete st.locs; return _hrHireNext(chat, st, u); }
  return _hrAskEmp(chat, st, 0);
}
function _hrAskEmp(chat, st, page){
  var emps = _hrEmployees().filter(function(e){ return e.loc === st.loc; }).sort(function(a, b){ return _hrEmpName(a) < _hrEmpName(b) ? -1 : 1; });
  if (!emps.length){ _hrStateSet(st.tg, null); return _hrSend(chat, '🙏 У локації ' + _hrE(st.loc) + ' не бачу працівників у кадровій таблиці. Напишіть, будь ласка, у кадри.'); }
  st.step = 'emp'; _hrStateSet(st.tg, st);
  var pg = emps.slice(page * HR_PAGE, (page + 1) * HR_PAGE), rows = _hrGrid(pg.map(function(e){ return {text:_hrEmpName(e) + (e.pos ? ' · ' + e.pos : ''), callback_data:'h|e|' + e.rowNum}; }), 1);
  var nav = []; if (page > 0) nav.push({text:'◀', callback_data:'h|p|' + (page - 1)}); if ((page + 1) * HR_PAGE < emps.length) nav.push({text:'▶', callback_data:'h|p|' + (page + 1)});
  if (nav.length) rows.push(nav);
  return _hrAsk(chat, HR_KINDS[st.kind === 'sickc' ? 'sick' : st.kind].icon + ' ' + _hrE(st.loc) + ': оберіть, будь ласка, працівника', rows);
}
var HR_VAC_BTN = [[{text:'щорічна', callback_data:'h|t|a'}], [{text:'без збереження ЗП — сімейні обставини', callback_data:'h|t|u'}], [{text:'без збереження ЗП — на період воєнного стану', callback_data:'h|t|m'}]];
var HR_APP_BTN = [{text:'📝 Заява в PDF — на підпис', callback_data:'h|ap|'}];
// v1.8: заява на підпис за даними чернетки; PDF — у приват і в папку працівника; повторне натискання шле той самий файл
function _hrSendApp(chat, st){
  var K = HR_KINDS[st.kind], cap = '📝 Заява · ' + st.emp + '\nРоздрукуйте й дайте працівнику підписати. ' + (st.kind === 'fire' ? 'Фото підписаної надішліть сюди.' : 'Фото підписаної надішліть сюди.');
  var f = (st.app || [])[0], url = st.appUrl;
  if (!f){
    var type = K.title + ' · ' + (st.kind === 'vac' ? HR_VAC_TYPES[st.vtype] : HR_FIRE_TYPES[st.ftype]);
    var res = _hrDocBuild({'ID':_hrIsoToDmy(st.from), 'Тип':type, 'Працівник':st.emp, 'Локація':st.loc, 'Юрособа':st.legal, 'Посада':st.pos, 'Дата з':_hrIsoToDmy(st.from), 'Дата по':st.to ? _hrIsoToDmy(st.to) : '', 'Днів':st.to ? _hrDays(st.from, st.to) : ''}, true);
    if (res.error) return _hrSend(chat, '🙏 Не вдалося підготувати заяву: ' + _hrE(res.error) + '.\nПрацівник може написати її від руки.');
    f = {fid:res.pdf, n:res.name}; url = res.url;
    var now = _hrStale(chat, st.tg, true) ? null : _hrState(st.tg);   // поки формували, чернетку могли надіслати чи скасувати — не відновлюємо її
    if (now && now.kind === st.kind && now.emp === st.emp && now.from === st.from && now.step === st.step){ now.app = [f, {fid:res.id}]; now.appUrl = url; _hrStateSet(st.tg, now); }
  }
  var sent = false; try { sent = _hrSendPdf(chat, f.fid, f.n, cap); } catch(e){ _hrLogErr('заява у приват: ' + String(e && e.message || e).slice(0, 150)); }
  return sent || _hrSend(chat, _hrE(cap) + '\n<a href="' + _hrE(url) + '">Відкрити заяву</a>');
}
// v1.11: пошук за прізвищем (або «Прізвище Ім'я») серед працівників своїх локацій; одна картка — одразу далі, кілька — вибір із локацією
function _hrOcr(bytes, mime, langs){   // [тексти] із фото/PDF через Google (Drive OCR), по одному на мову, одночасно; тимчасові документи — одразу в кошик
  var au = {Authorization:'Bearer ' + ScriptApp.getOAuthToken()}, dir = _hrFolderId('files'), api = 'https://www.googleapis.com/', ids = [];
  var up = langs.map(function(lg){
    var bd = 'hro' + Utilities.getUuid().replace(/-/g, '');
    return {url:api + 'upload/drive/v3/files?uploadType=multipart&fields=id' + (lg ? '&ocrLanguage=' + lg : ''), method:'post', headers:au, contentType:'multipart/related; boundary=' + bd, muteHttpExceptions:true,
      payload:Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify({name:'ТИМЧАСОВО розпізнавання', mimeType:HR_DOC_MIME, parents:[dir]}) + '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes().concat(bytes).concat(Utilities.newBlob('\r\n--' + bd + '--').getBytes())};
  });
  try {
    ids = UrlFetchApp.fetchAll(up).map(function(q){ return q.getResponseCode() === 200 ? JSON.parse(q.getContentText()).id : ''; }).filter(Boolean);
    if (!ids.length) throw new Error('Диск: розпізнавання не вдалося');
    return UrlFetchApp.fetchAll(ids.map(function(id){ return {url:api + 'drive/v3/files/' + id + '/export?mimeType=text%2Fplain', headers:au, muteHttpExceptions:true}; })).map(function(q){ return q.getResponseCode() === 200 ? q.getContentText('UTF-8') : ''; });
  } finally { ids.forEach(function(id){ _hrDrive('patch', api + 'drive/v3/files/' + id + '?fields=id', JSON.stringify({trashed:true})); }); }
}
// v1.19: рукопис читає ШІ (ключ ШІ — лише в CRM, у бота свій секрет HR_AI_SECRET). Не вийшло → Google OCR, як було.
function _hrReadText(bytes, mime){
  var id = _HR_RD.now; _HR_RD.now = ''; if (id && _HR_RD.id === id) return _HR_RD.r.slice(); var r = _hrReadText2(bytes, mime); if (id && r.length){ _HR_RD.id = id; _HR_RD.r = r.slice(); } return r;
}
function _hrReadText2(bytes, mime){
  var url = _hrProp('CRM_EXEC_URL'), key = _hrProp('HR_AI_SECRET'), why = '';
  if (url && key) try {
    var r = UrlFetchApp.fetch(url, {method:'post', contentType:'application/json', muteHttpExceptions:true, followRedirects:true, payload:JSON.stringify({action:'hrAiRead', key:key, mime:mime, b64:Utilities.base64Encode(bytes)})}), j = JSON.parse(r.getContentText());
    if (j && j.ok && j.text) return [j.text];
    why = (j && j.error) || 'без тексту';
  } catch(e){ why = String(e && e.message || e).slice(0, 120); }
  if (why) _hrLogErr('ШІ-читання заяви: ' + why);
  return _hrOcr(bytes, mime, HR_OCR_LANGS).map(function(x){ return '¦\n' + x; });   // «¦» — читання неточне: зауваження лише «звірити очима»
}
var HR_OCR_LANGS = ['uk'];   // друга мова на реальних заявах дала той самий текст
// v1.12: текст заяви про звільнення → {emps, ftype, from, posMiss}; рукопис читається з помилками, тож прізвище — найближче до працівника з таблиці, а людина звіряє підсумок
function _hrLev(a, b){
  var d = []; for (var j = 0; j <= b.length; j++) d[j] = j;
  for (var i = 1; i <= a.length; i++){ var pr = d[0]; d[0] = i; for (var k = 1; k <= b.length; k++){ var t = d[k]; d[k] = Math.min(d[k] + 1, d[k - 1] + 1, pr + (a.charAt(i - 1) === b.charAt(k - 1) ? 0 : 1)); pr = t; } }
  return d[b.length];
}
function _hrPosFull(pos){ pos = String(pos || '').trim(); return /^помічник$/i.test(pos) ? 'помічник вихователя' : pos; }   // у таблиці кадрів коротко, у документах — повна посада
function _hrAppDate(t, today){
  var M = ['січ', 'лют', 'берез', 'квіт', 'трав', 'черв', 'лип', 'серп', 'верес', 'жовт', 'лист', 'груд'], iso = '';
  var a = /(\d[\d .]{0,4})[ .,«»"]*(січ|лют|берез|квіт|трав|черв|лип|серп|верес|жовт|лист|груд)[а-яіїєґ]*[ .,]*(20\d\d)?/.exec(t), n = /(\d{1,2})[.\/](\d{1,2})[.\/](20\d\d|2\d(?!\d))/.exec(t); if (n && n[3].length === 2) n[0] = n[1] + '.' + n[2] + '.20' + n[3];
  if (a && (!n || a.index <= n.index)) iso = _hrParseDate(('0' + a[1].replace(/\D/g, '')).slice(-2) + '.' + ('0' + (M.indexOf(a[2]) + 1)).slice(-2) + '.' + (a[3] || today.slice(0, 4)), today);
  if (a && a[1].replace(/\D/g, '').length > 2) iso = '';
  if (!a || (n && n.index < a.index)) iso = n ? _hrParseDate(n[0].replace(/\//g, '.'), today) : '';
  return iso && iso >= _hrAddDays(today, -31) && iso <= _hrAddDays(today, 92) ? iso : '';
}
function _hrKeyAt(t, key){ var i = t.indexOf(key || 'звільни'); return i >= 0 ? i : _hrAskKinds(t).indexOf(key ? 'vac' : 'fire') >= 0 ? Math.max(t.search(/прошу/), t.search(/заява/)) : -1; }
function _hrAppParse(text, emps, today, key){
  var t = _nameFold(String(text || '').replace(/[«»"„“”]/g, ' ')), i = _hrKeyAt(t, key), body = i >= 0 ? t.slice(i) : '', cut = t.search(/(^|[^а-яіїєґ])від( кого)?[: ]/), head = (cut >= 0 ? t.slice(cut) : t).slice(0, 400);
  var z = head.search(/заява|прошу/); if (z > 0) head = head.slice(0, z);
  var words = function(x){ return x.split(/[^а-яіїєґ'-]+/).filter(function(w){ return w.length >= 4; }); }, me = /(^|[^а-яіїєґ])я[, ]+([а-яіїєґ'-]{4,})/.exec(t), ws = words(head).slice(0, 5).concat(me ? [me[2]] : []);
  // v1.20: «від» немає — заявник стоїть останнім перед «Заява»; керівника в шапці (давальний: «Петренко Марії Іванівні», «директору Петренко М. І.») пропускаємо
  if (cut < 0) ws = words(head.replace(/[а-яіїєґ'-]+ [а-яіїєґ'-]+ [а-яіїєґ'-]+(івні|ївні|овичу|йовичу|ьовичу)(?![а-яіїєґ'-])/g, ' ').replace(/директор[а-яіїєґ]* [а-яіїєґ'-]+ [а-яіїєґ]\. ?([а-яіїєґ]\.)?/g, ' ')).slice(-7).concat(me ? [me[2]] : []);
  var nmHit = function(e){ var y = function(x){ return x.replace(/и/g, 'і'); }, f = y(_nameFold(e.first)); return f.length > 2 && (cut < 0 ? ws : words(t)).some(function(w){ return _hrLev(y(w), f) <= 1; }); };   // без «від» — лише слова заявника, не керівника; «Юлия» в таблиці = «Юлії» в заяві
  var best = 99, hit = [];
  if (i >= 0) emps.forEach(function(e){
    var s = _nameFold(e.last); if (s.length < 4) return;
    var m = Math.min.apply(null, ws.map(function(w){ return _hrLev(w, s); }).concat([99])); if (m > (s.length >= 9 ? 3 : s.length >= 7 ? 2 : s.length >= 5 ? 1 : 0)) return;
    if (m < best){ best = m; hit = []; } if (m === best) hit.push(e);
  });
  if (hit.length > 1){ var nm = hit.filter(nmHit); if (nm.length) hit = nm; }
  var sure = hit.length === 1 && nmHit(hit[0]);   // збіг — за прізвищем та ім'ям; інакше питає людину
  // v1.19: перша дата — дата звільнення, лише якщо стоїть у самому проханні; остання — коли заяву написано
  var from = _hrAppDate(body, today), ds = _hrDatesIn(body, today), wr = '';
  if (ds.length < 2 && from && from <= today){ var p1 = body.search(/\d[\d .]{0,4}[ .,«»"]*(січ|лют|берез|квіт|трав|черв|лип|серп|верес|жовт|лист|груд)|\d{1,2}[.\/]\d{1,2}[.\/](?:\d{4}|2\d(?!\d))/); if (!/(^|[^а-яіїєґ])(з|із|мене|посади [а-яіїєґ' -]{3,60})[ :.,]*$/.test(body.slice(0, p1)) && !/^[\d .,\/а-яіїєґ]{4,30}(сторін|бажан)/.test(body.slice(p1))) from = ''; }
  if (ds.length > 1) wr = ds[ds.length - 1]; else if (ds.length && !from) wr = ds[0];
  if (wr && (wr < _hrAddDays(today, -60) || wr > _hrAddDays(today, 92))) wr = '';
  return {fire:i >= 0, best:best, sure:sure, wr:wr, emps:hit, ftype:/(згод|угод)[а-яіїєґ]* +стор/.test(body) ? 'a' : /власн/.test(body) ? 'v' : '', from:from, text:t.slice(0, 900)};
}
// кілька читань одного фото → одне: людина — з найточнішого, дата — лише якщо читання не суперечать; days — усі прочитані дати
function _hrAppMerge(ds, today){
  var raw = ((ds[0] || {}).text) || '';
  ds = ds.filter(function(d){ return d.fire; }); if (!ds.length) return {fire:false, raw:raw, emps:[], ftype:'', from:'', text:'', days:[]};
  var one = function(k){ var v = []; ds.forEach(function(d){ if (d[k] && v.indexOf(d[k]) < 0) v.push(d[k]); }); return v; }, em = ds.filter(function(d){ return d.emps.length; }).sort(function(a, b){ return a.best - b.best || a.emps.length - b.emps.length; })[0], fr = one('from'), ft = one('ftype'), days = fr.slice();
  ds.forEach(function(d){ _hrDatesIn(d.text, today).forEach(function(x){ if (days.indexOf(x) < 0 && x >= _hrAddDays(today, -31) && x <= _hrAddDays(today, 92)) days.push(x); }); });
  return {fire:true, sure:!!(em && em.sure), emps:em ? em.emps : [], ftype:ft.length === 1 ? ft[0] : '', from:fr.length === 1 && fr[0] >= today ? fr[0] : '', read:fr.length === 1 ? fr[0] : '', wr:one('wr').length === 1 ? one('wr')[0] : '', days:days.sort().reverse().slice(0, 4), text:ds.map(function(d){ return d.text; }).join('\n¦\n')};
}
function _hrPosCase(text, pos){ pos = _hrPosClean(pos);   // «з посади юриста»: чоловічі назви одним словом — у родовому
  var w = _nameFold(_hrPosFull(pos)), m = /з посади +([а-яіїєґ'-]+)/.exec(String(text || '')), g = /ь$/.test(w) ? w.slice(0, -1) + 'я' : /[бвгджзклмнпрстфхцчш]$/.test(w) ? w + 'а' : ''; if (!m || !g || / /.test(w)) return '';
  return m[1] !== g && m[1].slice(0, w.length - 1) === w.slice(0, -1) ? 'посада: «' + m[1] + '» → «' + g + '»' : '';
}
function _hrPosClean(pos){ return String(pos || '').replace(/[\s,(]*\d+(\s*[\\\/.,]\s*\d+)?\s*(став[а-яіїєґ]*)?\s*\)?\s*$/i, '').trim(); }   // «Вихователь 1\2» → «Вихователь»: частка ставки — не посада
function _hrPosAsk(text){   // як посаду названо в проханні: «на посаду …», «на роботу …», «мене …ем»; до дати чи умов
  var t = String(text || ''), i = t.indexOf('прошу'); if (i > 0) t = t.slice(i);
  var m = /посад[а-яіїєґ]* +([^\n]{3,80})/.exec(t) || /(?:на роботу|мене) +(?!на |з |із )([^\n]{3,80})/.exec(t); if (!m) return '';
  return m[1].split(/ (?:(?:з|із|зі)(?= *\d| +(?:оклад|посадов|випроб|неповн|повн|основн|січ|лют|берез|квіт|трав|черв|лип|серп|верес|жовт|лист|груд))|на(?! кухн)|від|за|в|у|до|згідно|відповідно|тимчасово|початок)(?= |$)|[,.;:(\[«"]| ?\d/)[0].trim();
}
function _hrPosPick(ask, list){   // відома посада, якщо збіглися всі слова й зайвих немає; '' — питаємо людину
  var tw = _nameFold(String(ask || '')).split(/[^а-яіїєґ'-]+/).filter(Boolean), best = '', bn = 0;
  var eq = function(x, w){ var k = w.slice(0, 6); return x === w || (w.length === 4 && x.length <= 6 && x.slice(0, 3) === w.slice(0, 3)) || (w.length > 4 && Math.abs(x.length - w.length) <= 4 && _hrLev(x.slice(0, k.length), k) <= 1); };
  list.forEach(function(q){
    q = _hrPosClean(q); var ws = _nameFold(_hrPosFull(q)).split(' ').filter(Boolean); if (!ws.length || /[^а-яіїєґ' -]/.test(ws.join(' '))) return;
    if (!ws.every(function(w){ return tw.some(function(x){ return eq(x, w); }); }) || tw.some(function(x){ return x.length > 3 && !ws.some(function(w){ return eq(x, w); }); })) return;
    var n = ws.join('').length; if (n > bn){ best = q.charAt(0).toUpperCase() + q.slice(1); bn = n; }
  });
  return best;
}
function _hrPosMiss(text, pos){   // чи є в заяві посада з таблиці: за початками слів
  if (/^(сестра медична|медична сестра|медсестра)$/i.test(String(pos || '').trim()) && /медсестр|медичн[а-яіїєґ]* сестр|сестр[а-яіїєґ]* медичн/.test(String(text || ''))) return false;   // одна й та сама посада
  pos = _hrPosClean(pos); var ws = _nameFold(_hrPosFull(pos)).split(' '), tw = String(text || '').split(/[^а-яіїєґ'-]+/); if (!pos || /[^а-яіїєґ' -]/.test(ws.join(' '))) return false;
  return !ws.every(function(w){ var k = w.slice(0, 6); return k.length < 4 || tw.some(function(x){ return _hrLev(x.slice(0, k.length), k) <= 1; }); });
}
// v1.19: дати за КЗпП. Угода сторін (п. 1 ст. 36) — будь-яка узгоджена дата, без попередження. Власне бажання (ст. 38) — письмово за два тижні
// (строк — з дня після заяви, ст. 241-1), крім поважної причини. Копія наказу — у день звільнення (ст. 47), тож минулою датою не звільняють.
var HR_FIRE_WHY = /переїзд|переїжд|переведен|вступ|вагітн|догляд|пенсі|конкурс|поважн|здоров|інвалід|не викону|мобінг|бойов/;
function _hrFireLaw(ftype, from, wr, text, today){
  var bad = [], eye = [], D = _hrIsoToDmy; if (!from) return {bad:bad, eye:eye};
  if (from < today) bad.push('дата звільнення вже минула: ' + D(from) + ' → не раніше ніж ' + D(today));
  if (wr && wr > today) bad.push('дата написання ще не настала: ' + D(wr) + ' → не пізніше ніж ' + D(today));
  if (wr && wr > from) bad.push('дата написання ' + D(wr) + ' пізніша за дату звільнення ' + D(from) + ' → заяву пишуть до звільнення або того самого дня');
  if (ftype === 'v' && wr && wr <= from && from < _hrAddDays(wr, 14)){
    if (HR_FIRE_WHY.test(String(text || ''))) eye.push('поважна причина: є документ, що її підтверджує (КЗпП, ст. 38)');
    else bad.push('дата: за власним бажанням попереджають за 2 тижні (КЗпП, ст. 38) → звільнення не раніше ніж ' + D(_hrAddDays(wr, 14)) + ', або поважна причина в заяві, або підстава «за угодою сторін»');
  }
  return {bad:bad, eye:eye};
}
// відпустка: оплата до початку (Закон «Про відпустки», ст. 21); без збереження за згодою сторін — до 30 днів на рік (ст. 26), понад — лише воєнний стан
function _hrVacLaw(vtype, from, to, today, used){   // used — дні «без збереження» за згодою сторін, вже внесені цього року
  var w = [], D = _hrIsoToDmy, n = _hrDays(from, to), all = n + (Number(used) || 0);
  if (from < today) w.push('⚠️ дата: початок відпустки вже минув (' + D(from) + '), наказ має бути до початку');
  if (vtype === 'a') w.push(from <= today ? '⚠️ дата: відпускні мають бути виплачені до початку відпустки (ст. 21 Закону «Про відпустки»)' : 'Відпускні виплатити не пізніше ' + D(_hrAddDays(from, -1)));
  if (vtype === 'u' && all > 30) w.push('⚠️ без збереження за рік виходить ' + all + ' дн. — понад 30 лише видом «воєнний стан» (ст. 26 Закону «Про відпустки»)');
  return w;
}
// v1.20: лікарняний (Закон № 1105, ст. 15, 16; КЗпП, ст. 80). Збіг зі щорічною відпусткою — її продовжують або переносять, а не забороняють лікарняний
function _hrSickLaw(from, to, today, vacs){
  var w = [], D = _hrIsoToDmy, E = '9999-12-31';
  if (from > today) w.push('⚠️ дата: початок лікарняного ще не настав (' + D(from) + ')');
  if (to && to > _hrAddDays(today, 30)) w.push('⚠️ дата: закінчення надто далеко (' + D(to) + ')');
  if (to){ var n = _hrDays(from, to); w.push('Якщо хворіє працівник: ' + (n <= 5 ? n + ' дн. платить роботодавець' : 'перші 5 дн. платить роботодавець, ' + (n - 5) + ' дн. — Пенсійний фонд')); }
  (vacs || []).forEach(function(v){
    var a = v.from > from ? v.from : from, b = !to ? '' : (v.to || E) < to ? v.to : to, n = b ? _hrDays(a, b) : 0;
    w.push(/щорічна/.test(v.type) ? '⚠️ збіг із відпусткою № ' + v.id + (n ? ' на ' + n + ' дн.' : '') + ': її продовжити або перенести (КЗпП, ст. 80)' : '⚠️ збіг із відпусткою без збереження № ' + v.id + (n ? ' на ' + n + ' дн.' : '') + ': ці дні лікарняним не оплачуються (Закон № 1105, ст. 16)');
  });
  return w;
}
function _hrIsVac(r){ return String(r.type).indexOf(HR_KINDS.vac.title) === 0; }
// прийом: наказ, договір і повідомлення в ДПС — до початку роботи (КЗпП, ст. 24; постанова КМУ № 413)
function _hrHireLaw(from, today){
  return from <= today ? ['⚠️ дата виходу ' + _hrIsoToDmy(from) + ': до роботи допускають лише після наказу й повідомлення в ДПС'] : ['⚠️ До ' + _hrIsoToDmy(from) + ': договір, наказ і повідомлення в ДПС. Без них до роботи не допускати (КЗпП, ст. 24)'];
}
// v1.20: заява про відпустку чи прийом → {ok, from, to, wr, days, vt}; дати — із самого прохання, остання — коли написано
// про що прохання: за змістом, а не за одним словом («прийняти», «призначити», «працевлаштувати» — усе прийом)
var HR_ASK_RE = {fire:/звільн|розірв[а-яіїєґ]* +(?:зі мною +|мій +)?(?:трудов|догов)|припин[а-яіїєґ]* +(?:зі мною +|мій +)?(?:трудов|догов)|останн[а-яіїєґ]* +(?:робоч|дн)/, vac:/відпустк|відгул|(?:надати|дозвол)[а-яіїєґ ]{0,30}(?:вихідн|календарн|\d+ +(?:дн|кален))/, hire:/прийн[яі]|прийом|зарахув|признач|працевлашт|оформити мене|взяти мене|на робот|на посад/};
var HR_ASK_NAME = {fire:'звільнення', vac:'відпустку', hire:'прийом'}, HR_ASK_TOPIC = {fire:'Звільнення', vac:'Відпустки', hire:'Прийом'};
function _hrAskKinds(text){
  var t = _nameFold(String(text || '')), i = t.search(/прошу/), b = i >= 0 ? t.slice(i) : t.search(/заява/) >= 0 ? t.slice(t.search(/заява/)) : ''; return Object.keys(HR_ASK_RE).filter(function(k){ return HR_ASK_RE[k].test(b); });
}
function _hrNotAsk(text, kind){   // чому не беремо фото: інша гілка чи не заява
  var k = _hrAskKinds(text).filter(function(x){ return x !== kind; })[0];
  return k ? '📂 Це заява про ' + HR_ASK_NAME[k] + '. Надішліть її, будь ласка, в гілку «' + HR_ASK_TOPIC[k] + '».' : '📷 На фото не бачу заяви про ' + HR_ASK_NAME[kind] + '. Надішліть, будь ласка, чіткіше фото' + (kind === 'hire' ? ' або напишіть ПІБ нового працівника.' : ' або напишіть прізвище працівника.');
}
function _hrAskParse(text, kind, today){
  var MN = '(січ|лют|берез|квіт|трав|черв|лип|серп|верес|жовт|лист|груд)', t = _nameFold(String(text || '').replace(/[«»"„“”]/g, ' ')), i = t.search(/прошу/), body = i >= 0 ? t.slice(i) : '';
  body = body.replace(/(\d{1,2}) ?[.\/] ?(\d{1,2})(?:[.\/] ?| )(2[4-9])(?!\d)(?! *(?:дн|кал|роб|\())/g, '$1.$2.20$3');   // «24.01.27», «30.12 26» → «30.12.2026»
  body = body.replace(new RegExp('(\\d{1,2}) ?(по|до|-) ?(\\d{1,2}) ' + MN + '([а-яіїєґ]*)( ?\\d{4})?', 'g'), '$1 $4$5$6 $2 $3 $4$5$6').replace(/(\d{1,2})\.(\d{1,2}) ?(по|до|-) ?(\d{1,2})\.(\d{1,2})\.(\d{4})/g, function(m, d, mo, w, d2, mo2, y){ return d + '.' + mo + '.' + (Number(mo) > Number(mo2) ? y - 1 : y) + ' ' + w + ' ' + d2 + '.' + mo2 + '.' + y; });   // «з 28.12 по 10.01.2027» — початок торік
  body = body.replace(/((?:за|період)[а-яіїєґ ]{0,30}(?:період[а-яіїєґ]* роботи|робоч[а-яіїєґ]* (?:рік|року|період[а-яіїєґ]*))|період[а-яіїєґ]* роботи|робоч[а-яіїєґ]* (?:рік|року|період[а-яіїєґ]*))[ :(]*(?:з|із)? *\d{1,2}[ .][\d.а-яіїєґ ]{3,20}?\d{4} *(?:р\.|року|р)? *(?:по|до|-) *\d{1,2}[ .][\d.а-яіїєґ ]{3,20}?\d{4}/g, function(m, g, off, all){ return /(^|[^а-яіїєґ])(з|із) *\d/.test(all.slice(0, off) + ' ' + all.slice(off + m.length)) ? ' ' : m; });   // робочий рік — не дати відпустки
  body = body.replace(new RegExp('(\\d{1,2}) +' + MN + '([а-яіїєґ]*)([ .,]*\\d{4})?', 'g'), function(m, d, mon, tail, y, off, all){   // без року: рік наступної дати, інакше найближчий
    if (y) return m; var nx = /^[ ,.]*(?:року|р\.?)? *(?:по|до|-) *\d{1,2}[ .]+[а-яіїєґ\d]{2,10}[ .]*(\d{4})/.exec(all.slice(off + m.length)), iso = _hrDatesIn(m, today)[0];
    if (nx){ var e = _hrDatesIn(nx[0], today)[0] || ''; return m + ' ' + (iso && e && iso.slice(5) > e.slice(5) ? nx[1] - 1 : nx[1]); }   // «з 28 грудня по 10 січня 2027» — початок торік
    return m + ' ' + (iso && iso < _hrAddDays(today, -60) ? Number(today.slice(0, 4)) + 1 : today.slice(0, 4));
  });
  var ok = i >= 0 && _hrAskKinds(t).indexOf(kind) >= 0 && !(kind === 'hire' && /звільн|відпустк/.test(body)), ds = _hrDatesIn(body, today), dn = /(\d{1,3}) *(?:\([^)]*\) *)?(?:календарн|к\.? ?д|дн)|календарних днів:? *(\d{1,3})/.exec(body), n = dn ? Number(dn[1] || dn[2]) : 0, need = kind === 'vac' ? 2 : 1; if (dn) ds = _hrDatesIn(body.replace(dn[0], ' днів '), today);   // «днів: 14. 29 грудня» не склеювати
  var out = {ok:ok, from:'', to:'', wr:'', days:n, vt:'', text:t.slice(0, 900)};
  if (kind === 'vac') out.vt = /без збереж/.test(body) ? (/воєнн/.test(body) ? 'm' : 'u') : /щорічн|основн|оплачуван/.test(body) ? 'a' : '';
  if (kind === 'vac' && n && (ds.length > 1 || ds[0] > today) && !/(^|[^а-яіїєґ])(по|до) +(\d|включ)/.test(body)) ds.splice(1, 0, _hrAddDays(ds[0], n - 1));   // «на 14 днів з 11.01»
  if (ds.length > need || (ds.length === need && (kind === 'vac' || ds[0] > today))){ out.from = ds[0]; if (kind === 'vac') out.to = ds[1]; }
  if (ds.length > need) out.wr = ds[ds.length - 1];
  if (kind === 'vac' && out.to && out.to < out.from){ out.wr = out.wr || out.to; out.to = ''; }   // кінець не розібрано — друга дата це дата написання
  return out;
}
// що в заяві не так, як у заявці: ['⚠️ заява: …'] і ['👀 …']
function _hrAskIssues(p, st, full, today){
  var D = _hrIsoToDmy, bad = [], eye = [], K = st.kind === 'vac' ? 'про відпустку' : 'про прийом';
  if (!p) return ['👀 заяву не прочитано, звірте на фото дати й підпис'];
  if (!p.ok) return ['⚠️ заява: на фото не видно заяви ' + K + ' — перевірте, чи той документ'];
  var tw = p.text.split(/[^а-яіїєґ'-]+/), w = String(full || st.emp || '').trim().split(/\s+/), has = function(x, d){ x = _nameFold(x); return tw.some(function(y){ return _hrLev(y, x) <= d; }); };
  if (!has(w[0], w[0].length >= 7 ? 2 : 1)) eye.push('прізвище'); else if (w[1] && !has(w[1], 2)) eye.push('ім\'я повністю');
  if (!p.from) eye.push('дата початку'); else if (p.from !== st.from) bad.push('дата початку ' + D(p.from) + ' → у заявці ' + D(st.from));
  if (st.kind === 'vac'){
    if (!p.to) eye.push('дата закінчення'); else if (p.to !== st.to) bad.push('дата закінчення ' + D(p.to) + ' → у заявці ' + D(st.to));
    if (p.days && p.days !== _hrDays(st.from, st.to)) bad.push('днів ' + p.days + ' → за датами заявки ' + _hrDays(st.from, st.to));
    if (!p.vt) eye.push('вид відпустки'); else if (p.vt !== st.vtype) bad.push('вид «' + HR_VAC_TYPES[p.vt] + '» → у заявці «' + HR_VAC_TYPES[st.vtype] + '»');
  }
  if (!p.wr) eye.push('дата написання');
  else { if (p.wr > today) bad.push('дата написання ' + D(p.wr) + ' ще не настала'); if (p.wr > st.from) bad.push('дата написання ' + D(p.wr) + ' пізніша за початок ' + D(st.from) + ' → заяву пишуть до початку'); }
  return bad.map(function(x){ return '⚠️ заява: ' + x; }).concat(eye.length ? ['👀 почерк не розібрано, звірити очима: ' + eye.join(', ')] : []);
}
function _hrReadAsk(fid, ext, kind){
  if (!/^(jpe?g|png|webp|pdf)$/.test(ext)) return null;
  try { var b = _hrTgBlob(fid); if (!b) return null; var td = _hrToday();
    return _hrReadText(b.getBytes(), ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg').map(function(x){ return _hrAskParse(x, kind, td); })[0] || null;
  } catch(e){ _hrLogErr('читання заяви: ' + String(e && e.message || e).slice(0, 150)); return null; }
}
// v1.13: розбіжності заяви з даними — «що не так → як має бути»
var HR_ORG_COMMON = /^(пздо$|приватн|заклад|освіт|ступен|фізичн|особа|підприєм|товарист|обмежен|відповідал|дошкільн)/;   // слова, спільні для всіх назв: рукопис читається неточно, тож звіряємо відмінні
function _hrDatesIn(t, today){   // усі дати тексту: [iso]; рік не прочитано — поточний
  var M = ['січ', 'лют', 'берез', 'квіт', 'трав', 'черв', 'лип', 'серп', 'верес', 'жовт', 'лист', 'груд'], out = [], m, re = /(\d[\d .]{0,4})[ .,«»"]*(січ|лют|берез|квіт|трав|черв|лип|серп|верес|жовт|лист|груд)[а-яіїєґ]*[ .,]*(\d{4})?|(\d{1,2}) ?[.\/] ?(\d{1,2})(?:[.\/] ?| )(\d{4}(?!\d)|2[4-9](?!\d)(?! *(?:дн|кал|роб|\()))/g, z = function(x){ return ('0' + x).slice(-2); };
  while ((m = re.exec(t))){ var d = m[1] ? m[1].replace(/\D/g, '') : m[4], y = m[3] || m[6] || today.slice(0, 4); if (y.length === 2) y = '20' + y; if (d.length <= 2 && Number(d) >= 1 && Number(d) <= 31) out.push(y + '-' + (m[2] ? z(M.indexOf(m[2]) + 1) : z(m[5])) + '-' + z(d)); }
  return out;
}
// bad — прочитано й воно інше; eye — не розібрано, звіряє людина (рукопис читається неточно, тож «не бачу» — не помилка)
function _hrOrgIss(t, org, legal){   // назва закладу й код
  var bad = [], eye = [], tw = t.split(/[^а-яіїєґ'-]+/), has = function(w, d){ w = _nameFold(w); return tw.some(function(x){ return _hrLev(x, w) <= d; }); };
  org = org || {}; if (/^не внесено/.test(String(legal || ''))) legal = ''; var on = _nameFold(String(org.ORG || legal || '').replace(/[«»"„“”]/g, ' ')), lost = on.split(/[^а-яіїєґ']+/).filter(function(x){ return x.length >= 4 && !HR_ORG_COMMON.test(x) && !has(x, x.length >= 7 ? 2 : 1); });
  if (!on.trim()) return {bad:bad, eye:eye};   // юрособу не визначено — звіряти ні з чим
  var head = t.slice(0, Math.max(t.search(/заява|прошу/), 0)), alien = ['школа', 'садок', 'соломенка', 'глобал', 'захід'].filter(function(x){ return on.indexOf(x) < 0 && head.split(/[^а-яіїєґ']+/).some(function(y){ return y.slice(0, 4) === x.slice(0, 4) && _hrLev(y, x) <= 1; }); });
  if (alien.length) bad.push('у назві закладу зайве «' + alien.join('», «') + '» → має бути «' + (org.ORG || legal) + '»'); else if (lost.length) eye.push('назва закладу: ' + (org.ORG || legal));
  var code = String(org.CODE || '').replace(/\D/g, ''), nums = (t.match(/(^|\D)\d{8}(\d\d)?(?=\D|$)/g) || []).map(function(x){ return x.replace(/\D/g, ''); }).filter(function(x){ return x.length === code.length; }); if (code && nums.length && nums.indexOf(code) < 0) eye.push('код: ' + code);
  else if (code.length === 8 && !nums.length && t.replace(/(\d) +(?=\d)/g, '$1').indexOf(code) < 0) eye.push(/єдрпоу|\d{6,}/.test(head) ? 'код: ' + code : 'немає коду ЄДРПОУ ' + code);
  return {bad:bad, eye:eye};
}
function _hrGen(w, sur){   // жіноче — у родовому (від кого); '' — форму напевно не знаємо; чоловічі не чіпаємо
  if (sur && w.indexOf('-') > 0){ var ps = w.split('-').map(function(x){ return _hrGen(x, true); }); return ps.indexOf('') >= 0 ? '' : ps.join('-'); }
  if (/(і|ї)вна$/.test(w)) return w.slice(0, -1) + 'и';
  if (sur && (/(ськ|цьк|зьк)а$/.test(w) || (w.length >= 6 && /(ов|єв|ев|ін|їн)а$/.test(w)))) return w.slice(0, -1) + 'ої';
  if (sur && /[лнртв]а$/.test(w)) return '';   // Біла → Білої, але Сова → Сови
  if (w === 'любов') return 'любові';
  return /([аеиіоуєїюя]|')я$/.test(w) ? w.slice(0, -1) + 'ї' : /я$|[жчшщ]а$/.test(w) ? w.slice(0, -1) + 'і' : /а$/.test(w) ? w.slice(0, -1) + 'и' : w;
}
// v1.22: слова, з яких складається прохання; схоже, але не таке — помилка в написанні
var HR_APP_WORDS = 'прошу звільнити звільнення мене мені займаної посади посаду посаді угодою угода згодою згода сторін сторони власним бажанням бажання надати щорічну щорічної основну основної оплачувану відпустку відпустки відпустка збереження збереженням заробітної плати сімейними сімейні обставинами обставини календарних календарні днів тривалістю тривалість призначити призначте працевлаштувати зарахувати окладом оклад згідно відповідно штатного штатним розпису розписом період воєнного стану прийняти прийому роботу роботи робочий основне основним місцем місце січня лютого березня квітня травня червня липня серпня вересня жовтня листопада грудня року сплати сплачується стажу стаж надали надано подати оплати оплата місяця місяців місяці додати додаткову додаткової'.split(' ');
function _hrSpell(t){
  var t0 = String(t || '').split('¦')[0], i = t0.search(/(^|[^а-яіїєґ])(заява|прошу|про[а-яіїєґ]{1,2}у)(?![а-яіїєґ])/), out = [], seen = {}; if (i < 0) return out;
  t0.slice(i).split(/[^а-яіїєґ'-]+/).forEach(function(x){
    if (x.length < 5 || seen[x] || HR_APP_WORDS.indexOf(x) >= 0) return; seen[x] = 1;
    var w = HR_APP_WORDS.filter(function(y){ return y.length >= 5 && _hrLev(x, y) === 1; })[0] || HR_APP_WORDS.filter(function(y){ return y.length >= 9 && _hrLev(x, y) === 2 && x.slice(0, 3) === y.slice(0, 3) && x.slice(-2) === y.slice(-2); })[0];
    if (w && x.slice(0, w.length - 1) === w.slice(0, -1)) return;   // інше закінчення («роботі», «місця») — не помилка
    if (w && /^(звільн|відпуст|прийн|признач|бажан|угод|сторін|щорічн|заробітн|збережен|календарн|обставин|сімейн|посад|власн)/.test(w)) out.push('написано «' + x + '» → має бути «' + w + '»');
  });
  return out;
}
// v1.22: шапка заяви, як її вичитує кадровик: кому (посада, керівник — давальний), від кого (родовий), слово «Заява», підпис
function _hrHeadDat(){ var v = ''; try { _hrSheet(HR_SET_SHEET, HR_SET_HEADER).getDataRange().getValues().forEach(function(r){ if (String(r[0]).trim() === 'HR_HEAD_DAT') v = String(r[1] || '').trim(); }); } catch(e){ _hrLogErr('керівник: ' + e.message); } return v; }
function _hrHeadIssues(t, full, org){ if (!(org && org.ORG) && !(org && org.HEAD_DAT) && !/(^|[^а-яіїєґ])(фоп|фізичн)/.test(String(t || ''))) org = {HEAD_DAT:_hrHeadDat()}; try { return _hrHeadCheck(t, full, org); } catch(e){ _hrLogErr('шапка заяви: ' + String(e && e.message || e).slice(0, 120)); return {bad:[], eye:['шапка заяви: кому й від кого']}; } }
function _hrHeadCheck(t, full, org){
  t = String(t || '').replace(/з +а +я +в +а(?![а-яіїєґ])/g, 'заява');
  var bad = [], eye = [], want = String((org && org.HEAD_DAT) || ''), hd = _nameFold(want).split(' '), t0 = t.split('¦').filter(function(x){ return x.trim(); })[0] || '';
  var z = t0.search(/(^|[^а-яіїєґ])(заява|прошу)/), h = z > 0 ? t0.slice(0, z) : '', tw = h.split(/[^а-яіїєґ'-]+/).filter(Boolean), sm = t.indexOf('¦') >= 0;
  if (tw.length < 3 && z >= 0 && t0.length < 880 && !sm && t.indexOf('[?]') < 0) return {bad:['немає шапки → вгорі праворуч: «Директору», назва закладу, ' + (want ? '«' + want + '», ' : '') + 'нижче — ПІБ працівника в родовому відмінку'].concat(_hrSpell(t0)), eye:eye};
  if (tw.length < 3) return {bad:bad, eye:['шапка заяви: кому й від кого']};
  var soft = function(x){ return x.replace(/[ії]/g, 'и').replace(/є/g, 'е').replace(/ґ/g, 'г'); }, same = function(a, b){ return !!a && !!b && a.slice(-1) === b.slice(-1) && soft(a) === soft(b); };   // закінчення — точно, решта — з поправкою на почерк
  var cap = function(x){ return x.split('-').map(function(y){ return y.charAt(0).toUpperCase() + y.slice(1); }).join('-'); }, alt = function(w){ return [w, w.slice(0, -1) + 'ові', w.slice(0, -1) + 'еві']; }, near = function(x, w){ return !!x && x.slice(0, 2) === w.slice(0, 2) && alt(w).some(function(y){ return _hrLev(x, y) <= 2; }); };
  var fw = _nameFold(full).split(' '), used = [];
  if (hd.length >= 3){   // заклад із відомим керівником (у ФОП — лише «від кого», написання й підпис)
    var dir = tw.filter(function(x){ return /^директ/.test(x); })[0], at = -1, got = [null, null, null];
    if (!dir) bad.push('у шапці не написано, кому → «Директору»'); else if (!/^директор(у|ові|ці)$/.test(dir)) bad.push('у шапці «' + cap(dir) + '» → має бути «Директору»');
    tw.forEach(function(x, i){ if (at < 0 && near(x, hd[0])) at = i; });
    if (at < 0) bad.push('у шапці немає керівника → «' + want + '»');
    else {   // ім'я й по батькові керівника — лише поруч із його прізвищем
      got[0] = tw[at]; var a1 = tw[at + 1] || '', b1 = tw[at - 1] || '';
      if (near(a1, hd[1])){ got[1] = a1; if (near(tw[at + 2], hd[2])) got[2] = tw[at + 2]; }
      else if (near(b1, hd[2]) && near(tw[at - 2], hd[1])){ got[2] = b1; got[1] = tw[at - 2]; }
      else if (near(b1, hd[1])) got[1] = b1;
      if (got.some(function(x, i){ return x && !alt(hd[i]).some(function(y){ return same(x, y); }); })) bad.push('керівник у шапці «' + got.filter(Boolean).map(cap).join(' ') + '» → має бути «' + want + '»');
      else if (!got[1] && a1.length !== 1 && b1.length !== 1) bad.push('у шапці лише прізвище керівника → має бути «' + want + '»');
      used = got;
    }
  }
  if (!/від кого/.test(h)){
    if (fw.length !== 3) eye.push('від кого: ПІБ у родовому відмінку');
    else {
      var fem = /вна$/.test(fw[2]), gen = fem ? [_hrGen(fw[0], true), _hrGen(fw[1]), _hrGen(fw[2])] : ['', '', /ч$/.test(fw[2]) ? fw[2] + 'а' : ''];
      var err = fw.map(function(w, i){
        if (fem ? gen[i] === w || (!gen[i] && !/а$/.test(w)) : i < 2 || !gen[i]) return '';
        return tw.filter(function(x){ return used.indexOf(x) < 0 && !same(x, gen[i]) && (same(x, w) || (i === 2 && same(x, fem ? w.slice(0, -1) + 'і' : w + 'у'))); })[0] || ''; }).filter(Boolean);
      if (err.length) bad.push('від кого: «' + err.map(cap).join(' ') + '» → має бути ' + (fem && !gen[0] ? 'в родовому відмінку, напр. «' + cap(gen[1]) + ' ' + cap(gen[2]) + '»' : '«' + (fem ? gen : gen.slice(2)).map(cap).join(' ') + '»'));
    }
  }
  if (!/(^|[^а-яіїєґ])заява/.test(t0)) bad.push('немає слова «Заява» → його пишуть окремим рядком під шапкою');
  _hrSpell(t0).forEach(function(x){ eye.push(x); });   // те саме: описка чи нечітка літера — вирішує людина
  if (sm || /\[\?\]/.test(h)){ eye = eye.concat(bad.map(function(x){ return x.split(' → ')[0]; })); bad = []; }   // прочитано неточно — лише звірити очима
  if (!sm && t0.length < 880 && (!/підпис/.test(t0.slice(z)) || /без підпис|підпис[а-яіїєґ]* (відсутн|нема)/.test(t0.slice(z)))) eye.push('підпис працівника');
  return {bad:bad, eye:eye};
}
function _hrAskChk(p, st, full, today){   // відпустка й прийом: дати, вид і вся шапка
  var r = _hrAskIssues(p, st, full, today); if (!p || !p.ok) return r;
  try {
  var org = st.legal && !/^не внесено/.test(st.legal) ? _hrOrg(st.legal) : {}, h = _hrHeadIssues(p.text, full, org), o = _hrOrgIss(p.text, org, st.legal), eye = h.eye.concat(o.eye, st.kind === 'hire' && _hrPosMiss(p.text, st.pos) ? ['посада: ' + _hrPosFull(_hrPosClean(st.pos))] : []);
  return h.bad.concat(o.bad).map(function(x){ return '⚠️ заява: ' + x; }).concat(r, eye.length ? ['👀 звірити очима: ' + eye.join(', ')] : []);
  } catch(e){ _hrLogErr('вичитування заяви: ' + String(e && e.message || e).slice(0, 120)); return r; }
}
function _hrAppIssues(st, full, org, today){
  var ph = st.ph || {}, t = String(ph.text || ''), bad = [], eye = []; if (!st.ph) return {bad:bad, eye:eye};
  if (!t) return {bad:_hrFireLaw(st.ftype, st.from, '', '', today).bad, eye:['увесь текст заяви', 'дата звільнення: ' + _hrIsoToDmy(st.from)]};
  var tw = t.split(/[^а-яіїєґ'-]+/), has = function(w, d){ w = _nameFold(w); return tw.some(function(x){ return _hrLev(x, w) <= d; }); }, w = String(full || '').trim().split(/\s+/);
  if (w.length >= 3 && !(has(w[1], 2) && has(w[2], 2))){
    var sn = _nameFold(w[0]), ini = false, re = /([а-яіїєґ'-]{4,})[ .,]+[а-яіїєґ0-9]{1,2} ?[.,]/g, m;
    while ((m = re.exec(t))) if (_hrLev(m[1], sn) <= (sn.length >= 6 ? 2 : 1)) ini = true;
    if (ini) bad.push('ПІБ не повністю, лише ініціали → має бути «' + full + '»'); else eye.push('ПІБ повністю: ' + full);
  }
  // v1.34.2 (юрист, 31.12.2026): посаду в заяві не вимагаємо й не звіряємо — працівник може не знати точної назви; у записи йде з «Кадри – працівники»
  org = org || {}; var oi = _hrOrgIss(t, org, st.legal), hi = _hrHeadIssues(t, full, org); bad = bad.concat(hi.bad, oi.bad); eye = eye.concat(hi.eye, oi.eye);
  var boss = org.HEAD_DAT ? '' : /[а-яіїєґ]/i.test(String(org.SIGN_NAME || '')) ? _nameFold(org.SIGN_NAME).split(/[ .]+/).filter(function(x){ return x.length > 3; })[0] : ''; if (boss && !has(boss, 2)) eye.push('кому: ' + org.SIGN_NAME);
  var rd = ph.read || ph.from;   // v1.19: звіряємо саме з датою звільнення; дата написання заяви — інша дата, збіг із нею не рахується
  if (!rd) eye.push('дата звільнення: ' + _hrIsoToDmy(st.from)); else if (rd !== st.from) bad.push('дата звільнення в заяві ' + _hrIsoToDmy(rd) + ' → у заявці ' + _hrIsoToDmy(st.from));
  if (!ph.ftype) eye.push('підстава: ' + HR_FIRE_TYPES[st.ftype]);
  else if (ph.ftype !== st.ftype) bad.push('підстава в заяві «' + HR_FIRE_TYPES[ph.ftype] + '» → у заявці «' + HR_FIRE_TYPES[st.ftype] + '»');
  else if (ph.ftype === 'a' && !/угод/.test(t)) bad.push('написано «за згодою сторін» → має бути «за угодою сторін»');
  var seen = t.split('¦').some(function(x){ var k = _hrKeyAt(x); return k >= 0 && _hrDatesIn(x.slice(k), today).length >= 2; });
  if (!seen || ph.wr === '') eye.push('дата написання заяви' + (st.ftype === 'v' ? ': якщо вона пізніша за ' + _hrIsoToDmy(_hrAddDays(st.from, -14)) + ', змінити треба дату звільнення, а не дату заяви' : ''));
  var lw = _hrFireLaw(st.ftype, st.from, ph.wr || '', t, today); bad = bad.concat(lw.bad); eye = eye.concat(lw.eye);
  return {bad:bad, eye:eye};
}
var _HR_RD = {};   // перенесли в іншу гілку — фото вдруге не читаємо
function _hrTgBlob(fid){
  _HR_RD.now = fid;
  var gf = _hrApi('getFile', {file_id:fid}); if (!gf || !gf.ok || !gf.result || !gf.result.file_path) return null;
  var q = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + _hrProp('HR_BOT_TOKEN') + '/' + gf.result.file_path, {muteHttpExceptions:true}); return q.getResponseCode() === 200 ? q.getBlob() : null;
}
function _hrReadFire(fid, ext, locs){   // фото/PDF заяви → розібраний текст або null
  try { var b = _hrTgBlob(fid); if (!b) return null;
    var em = _hrEmployees().filter(function(e){ return locs.indexOf(e.loc) >= 0; }), td = _hrToday();
    return _hrAppMerge(_hrReadText(b.getBytes(), ext === 'pdf' ? 'application/pdf' : ext === 'png' ? 'image/png' : ext === 'webp' ? 'image/webp' : 'image/jpeg').map(function(x){ return _hrAppParse(x, em, td); }), td);
  } catch(e){ _hrLogErr('читання заяви: ' + String(e && e.message || e).slice(0, 150)); return null; }
}
function _hrPh(d, fid, ext, pic){ return {fid:fid, ext:ext, pic:pic ? 1 : 0, text:d ? d.text : '', from:d ? d.from : '', ftype:d ? d.ftype : '', read:d ? d.read : '', wr:d ? d.wr : '', days:d ? d.days : []}; }
function _hrRereadEnd(chat, now, r){ return now && now.step === 'confirm' && now.v !== HRB_VER ? _hrSend(chat, '📷 Стару заяву перечитати не вдалося. Надішліть, будь ласка, нове фото або напишіть «скасувати».') : r; }
function _hrReread(chat, tgId, st, u){   // v1.34: заява лежала з минулої версії бота — читаємо фото заново, старих зауважень не подаємо
  return _hrReadOnce({}, chat, tgId, function(){
    _hrSend(chat, '🔄 Ця заявка лежала з минулого разу, тож перечитую заяву заново.'); var ph = st.ph, ids = function(x){ return JSON.stringify((x.docs || []).map(function(d){ return d.fid; })); };
    if (st.kind === 'fire'){ var f = _hrReadApp(chat, tgId, {tg:tgId, kind:'fire', step:'loc', locs:_hrUserLocs(u, _hrEmployees())}, u, ph.fid, ph.ext, true, st, ph.pic); return _hrRereadEnd(chat, _hrState(tgId), f); }
    var r = _hrCtxFile(ph.pic ? {photo:[{file_id:ph.fid}]} : {document:{file_id:ph.fid, file_name:'заява.' + ph.ext}}, chat, tgId, 'vac'), now = _hrState(tgId);
    if (now && now.kind === 'vac' && ids(now) !== ids(st)) _hrTrashFiles(st);   // старий файл — лише коли є нова чернетка
    return _hrRereadEnd(chat, now, r);
  });
}
function _hrOther(st){ return '🙂 Це заява іншої людини. Спершу завершіть, будь ласка, або скасуйте заявку «' + _hrE(st.emp) + '» вище, а потім надішліть це фото ще раз.'; }
function _hrReadApp(chat, tgId, st, u, fid, ext, auto, old, pic){
  var d = null;
  if (!/^(jpe?g|png|webp|pdf)$/.test(ext)) return _hrSend(chat, '📎 Такий файл я не відкрию. Надішліть, будь ласка, фото або PDF.');
  _hrSend(chat, '🔎 Дякую, читаю заяву. Це займе кілька секунд.');
  d = _hrReadFire(fid, ext, st.locs);
  if (_hrStale(chat, tgId)) return null;
  if (!auto && d && !d.fire && /прошу/.test(d.raw || '') && _hrMove(chat, tgId, d.raw, 'fire', fid, ext, pic)) return null;
  if (auto && !(d && d.fire)) return d && _hrMove(chat, tgId, d.raw, 'fire', fid, ext, pic) ? null : _hrSend(chat, _HR_MANY && !_HR_MV ? _hrManyTxt() : _hrNotAsk(d && d.raw, 'fire'));
  if (old && old.step === 'confirm' && d && d.sure && _hrEmpName(d.emps[0]) !== old.emp) return _hrSend(chat, _hrOther(old));
  if (old){ _hrTrashFiles(old); _hrDraftEnd(old, '🔁 замінено новим фото'); }   // нова заява замість попередньої
  st.who = u.name; st.ph = _hrPh(d, fid, ext, pic); if (d && d.ftype) st.ftype = d.ftype; if (d && d.from) st.from = d.from;
  if (d && d.sure){ var e1 = d.emps[0]; st.emp = _hrEmpName(e1); st.loc = e1.loc; }
  _hrDraft(st, '⏳ заяву отримано, бот уточнює дані');
  if (d && d.sure){ st.auto = 1; return _hrPickEmp(chat, tgId, st, d.emps[0]); }
  if (d && d.emps.length && d.emps.length <= 20) return _hrChoose(chat, tgId, st, d.emps);
  var seen = !!(d && /(^|[^а-яіїєґ])від(?: кого)?[: ]+[а-яіїєґ'-]{4,}/.test(d.text));
  _hrStateSet(tgId, st); return _hrAsk(chat, (seen ? '🔍 Прізвища із заяви немає серед працівників ваших локацій.' : '✏️ Фото отримав, але прізвище не розібрав.') + ' Напишіть, будь ласка, <b>прізвище</b> працівника.');
}
// звільнення: питає лише те, чого немає в заяві
// v1.20: юрособи в HR немає — за кодом ЄДРПОУ із заяви; лише якщо код один і є в «Реквізити_Локацій»
function _hrLegalByCode(text, codes){
  var ds = String(text || '').match(/(^|[^\d])\d{8}(?!\d)/g) || [], out = [];
  ds.forEach(function(d){ d = d.replace(/\D/g, ''); codes.forEach(function(r){ var n = String(r[0] || '').replace(/\s+/g, ' ').trim(); if (n && String(r[1]).replace(/\D/g, '') === d && out.indexOf(n) < 0) out.push(n); }); });
  return out.length === 1 ? out[0] : '';
}
function _hrAtMs(t){ try { return Utilities.parseDate(String(t), 'Europe/Kiev', 'dd.MM.yyyy HH:mm').getTime(); } catch(_e){ return Date.now(); } }   // не прочитали час — вважаємо щойно: файл лишиться
function _hrFireDup(rows, st){ return rows.filter(function(r){ return r.status !== HR_ST.NO && _hrKindOf(r.type) === 'fire' && r.loc === st.loc && _nameFoldTight(r.emp) === _nameFoldTight(st.emp) && !_hrOtherLegal(r.legal, st.legal); }).sort(function(a, b){ return (b.from === st.from) - (a.from === st.from); })[0] || null; }
// v1.34: та сама людина й дата, але інша підстава → нова заява замінює попередню. Позначка — рядок 🔄 у «Попередження», старе закриває _hrDecide
function _hrFireWhat(type){ return String(type).replace(/^Звільнення · /, ''); }
function _hrFireSame(rows, st){ var td = _hrToday(); return rows.filter(function(r){ return (r.from === st.from || r.from >= td) && _hrFireDup([r], st); }); }   // v1.34.1: і з іншою датою, якщо звільнення ще не настало
function _hrReplIds(o){ var out = []; String(o['Попередження'] || '').split('\n').forEach(function(x){ if (/^🔄 Замінює заявку № /.test(x)) out = out.concat(x.split('. ')[0].match(/K-\d+/g) || []); }); return out; }
function _hrReplClose(r, o, rv){   // під замком _hrDecide; лише названі в заміні, та сама людина й компанія
  var out = [];
  if (_hrKindOf(o['Тип']) !== 'fire') return out;
  _hrReplIds(o).forEach(function(id){
    var q = id === r.id ? null : _hrReqGet(id); if (!q || !_hrFireDup([q], r)) return;
    var x = _hrReqObj(q), was = x['Статус'], pt = {'Статус':HR_ST.NO, 'Ким опрацьовано':rv.name, 'Коли опрацьовано':_hrNow(), 'Причина відхилення':'замінено заявкою № ' + r.id + ' (' + _hrFireWhat(r.type) + ')' + (_hrDocDone(x) ? '. Наказ № ' + (x['Номер наказу'] || '—') + ' за цією заявкою не використовувати' : '')};
    _hrReqSet(q.row, q.H, pt); for (var k in pt) x[k] = pt[k];
    out.push({o:x, was:was});
  });
  return out;
}
function _hrFireNext(chat, st){
  var tgId = st.tg, lgCh = !!st.ph && _hrLegalFromApp(st, st.ph.text), rows = st.from ? _hrReqRows() : [], du = st.from ? _hrFireDup(rows, st) : null, same = _hrLegalOpen(st) ? [] : _hrFireSame(rows, st), hit = same.filter(function(r){ return r.from === st.from && _hrFireWhat(r.type) === HR_FIRE_TYPES[st.ftype]; })[0];
  delete st.repl; if (st.ftype && same.length && !hit) st.repl = same.map(function(r){ return r.id; });
  if (hit) du = hit;
  if (hit){   // кажемо одразу, а не після переписаної заяви
    var o7 = du.raw ? _hrReqObj(du) : {}, fresh = String(o7['DirTgId'] || '') === String(tgId) && Date.now() - _hrAtMs(o7['Коли']) < 900000;   // подвійний натиск: це та сама щойно подана заявка — її файл не чіпаємо
    if (!fresh){ _hrTrashFiles(st); _hrDraftEnd(st, '✖️ не подано, вже є заявка № ' + du.id); _hrJ(tgId, '', 'Не подано', st, 'вже є заявка № ' + du.id); }
    _hrStateSet(tgId, null);
    return _hrSend(chat, '☝️ <b>' + _hrE(st.emp) + '</b>: звільнення ' + _hrIsoToDmy(st.from) + ' уже оформлюємо, заявка <b>№ ' + _hrE(du.id) + '</b> (' + _hrE(_hrFireWhat(du.type)) + ', ' + _hrE(du.status) + ').\nДруга така сама заява не потрібна.\nТреба змінити підставу або дату? Надішліть, будь ласка, нову заяву працівника, де це вже виправлено.');
  }
  _hrNameFromApp(st);
  if (st.ph){ if (lgCh){ var lg = st.legal;
    if ((st.docs || []).length) try {   // фото вже збережено в «Юрособа не внесено» — перенести до папки юрособи
      var api = 'https://www.googleapis.com/drive/v3/files/', to = _hrEmpFolder(lg, st.emp); _hrDraftUnlink(st);
      st.docs.forEach(function(d){ if (!d.fid) return; var ps = (_hrDrive('get', api + d.fid + '?fields=parents').parents || []).join(','); _hrDrive('patch', api + d.fid + '?addParents=' + to + (ps ? '&removeParents=' + ps : '') + '&fields=id', '{}'); });
      st.folderUrl = _hrFolderUrl(to); _hrDraftLink(st);
    } catch(e){ _hrLogErr('перенесення заяви: ' + String(e && e.message || e).slice(0, 150)); }
  } }
  if (st.ph && !(st.docs || []).length){
    var s = _hrSaveTgFile(st.ph.fid, st.ph.ext, 'Заява про звільнення', st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp);
    if (s.error){ delete st.ph; _hrSend(chat, _hrNoSave(s.error, true)); } else { st.folderUrl = s.folderUrl; st.docs = [{n:'Заява про звільнення', fid:s.id}]; _hrDraftLink(st); }
  }
  if (!st.ftype){ st.step = 'ftype'; _hrStateSet(tgId, st); return _hrAsk(chat, '🚪 ' + _hrE(st.emp) + ' · ' + _hrE(st.loc) + '\nЯка підстава звільнення? Оберіть, будь ласка:', Object.keys(HR_FIRE_TYPES).map(function(k){ return [{text:HR_FIRE_TYPES[k], callback_data:'h|fr|' + k}]; })); }
  if (!st.from){
    st.step = 'last'; _hrStateSet(tgId, st); var td = _hrToday(), tm = _hrAddDays(td, 1), dd = (st.ph && st.ph.days) || [];
    if (st.ph && st.ph.read) return _hrAsk(chat, '📅 У заяві звільнення з <b>' + _hrIsoToDmy(st.ph.read) + '</b>. Правильно?', _hrYesNo('h|ld|' + st.ph.read, 'h|w|date'));
    if (dd.length) return _hrAsk(chat, '📅 Дату в заяві прочитав не зовсім упевнено. Який <b>останній робочий день</b>? Оберіть, будь ласка, або напишіть іншу дату, наприклад 12.01.2027.', dd.map(function(x){ return [{text:_hrIsoToDmy(x), callback_data:'h|ld|' + x}]; }));
    return _hrAsk(chat, '📅 Який <b>останній робочий день</b>? Оберіть, будь ласка, або напишіть дату, наприклад 12.01.2027.', [[{text:'Сьогодні · ' + _hrIsoToDmy(td), callback_data:'h|ld|' + td}, {text:'Завтра · ' + _hrIsoToDmy(tm), callback_data:'h|ld|' + tm}]]);
  }
  if (!(st.docs || []).length && _hrNoBtn(chat)){ st.step = 'fdoc'; _hrStateSet(tgId, st); _hrAsk(chat, '📎 Останній робочий день: <b>' + _hrIsoToDmy(st.from) + '</b>. Готую заяву на підпис. Коли підпишуть, надішліть, будь ласка, її фото сюди.'); return _hrSendApp(chat, st); }
  if (!(st.docs || []).length){ st.step = 'fdoc'; _hrStateSet(tgId, st); return _hrAsk(chat, '📎 Останній робочий день: <b>' + _hrIsoToDmy(st.from) + '</b>.\nНадішліть, будь ласка, фото або файл підписаної <b>заяви про звільнення</b>.\nЗаяви ще немає? Натисніть кнопку, і я її підготую.', [HR_APP_BTN]); }
  st.warns = [_hrLegalWarn(st)].filter(Boolean);
  if (st.repl) st.warns.push('🔄 Замінює заявку № ' + same.map(function(r){ return r.id + ' (' + _hrFireWhat(r.type) + (r.from === st.from ? '' : ', з ' + _hrIsoToDmy(r.from)) + ', ' + r.status + ')'; }).join(', № ') + '. Попередню закрию, коли кадри приймуть цю');
  else if (du) st.warns.push('⚠️ на цю людину вже є заявка № ' + du.id + ' на звільнення ' + _hrIsoToDmy(du.from) + ' (' + du.status + '): лишити має одна');
  if (st.ftype === 'v' && st.ph && st.ph.wr && st.ph.wr < _hrAddDays(_hrToday(), -3) && st.from < _hrAddDays(_hrToday(), 14)) st.warns.push('⚠️ заяву датовано ' + _hrIsoToDmy(st.ph.wr) + ', а надійшла ' + _hrIsoToDmy(_hrToday()) + ': дата має бути справжня, заднім числом не писати');
  var ai = _hrAppIssues(st, _hrFullName(st.loc, st.emp), st.legal && !/^не внесено/.test(st.legal) ? _hrOrg(st.legal) : {}, _hrToday()); st.bad = ai.bad.length; st.badT = ai.bad.filter(function(x){ return !/^дата/.test(x); }).length; st.fd = st.ph && (st.ph.read || st.ph.from) && (st.ph.read || st.ph.from) !== st.from ? (st.ph.read || st.ph.from) : ''; st.eye = ai.eye; ai.bad.forEach(function(x){ st.warns.push('⚠️ заява: ' + x); });
  var fn = _hrFullName(st.loc, st.emp), f1 = fn.split(/\s+/)[1], t1 = String(st.emp).trim().split(/\s+/)[1]; if (f1 && t1 && f1 !== t1 && _hrFirstKey(f1) !== _hrFirstKey(t1)) st.warns.push('⚠️ у таблиці кадрів «' + t1 + '», у заяві «' + f1 + '»: у наказ піде «' + f1 + '», таблицю виправити');
  st.warns.push('Розрахунок, компенсація відпустки й копія наказу — у день звільнення, ' + _hrIsoToDmy(st.from) + ' (КЗпП, ст. 47, 83, 116)');
  if (ai.eye.length) st.warns.push('👀 почерк не розібрано, звірити очима: ' + ai.eye.map(function(x){ return x.split(':')[0]; }).join(', '));
  return _hrSummary(chat, st);
}
function hrOcrTest(p){
  if (p.drive) p.b64 = Utilities.base64Encode(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(p.drive) + '?alt=media', {headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}}).getContent());
  if (p.kind){ var tx = _hrReadText(Utilities.base64Decode(p.b64), p.mime || 'image/jpeg')[0], ap = _hrAskParse(tx, p.kind, _hrToday()), s1 = p.st || {}; s1.kind = p.kind; return {ok:true, text:tx, found:ap, issues:_hrAskChk(ap, s1, s1.emp, _hrToday())}; }   // відпустка, прийом
  var t0 = Date.now(), ts = p.langs ? _hrOcr(Utilities.base64Decode(p.b64), p.mime || 'image/jpeg', p.langs) : _hrReadText(Utilities.base64Decode(p.b64), p.mime || 'image/jpeg'), ms = Date.now() - t0, td = _hrToday(), em = _hrEmployees(), d = _hrAppMerge(ts.map(function(x){ return _hrAppParse(x, em, td); }), td);
  var e = p.row ? em.filter(function(x){ return x.rowNum === p.row; })[0] : d.emps[0], out = {fire:d.fire, emps:d.emps, ftype:d.ftype, from:d.from, read:d.read, wr:d.wr, sure:d.sure, days:d.days};
  out.issues = e ? _hrAppIssues({ph:d, pos:e.pos, legal:e.legal, from:p.from || d.from || td, ftype:p.ftype || d.ftype || 'a'}, _hrFullName(e.loc, _hrEmpName(e)), e.legal ? _hrOrg(e.legal) : {}, td) : null;
  return {ok:true, ms:ms, text:ts.join('\n======\n'), found:out};
}
function _hrFindEmp(text, emps, locs){
  var q = _nameFold(text); if (q.length < 2) return [];
  var mine = emps.filter(function(e){ return locs.indexOf(e.loc) >= 0; }), seen = {}, uniq = function(e){ var k = e.loc + '|' + _nameFoldTight(_hrEmpName(e)) + '|' + _nameFold(e.pos) + '|' + e.legal; if (seen[k]) return false; seen[k] = 1; return true; };
  var full = mine.filter(function(e){ var n = _nameFold(_hrEmpName(e)); return n === q || n.indexOf(q + ' ') === 0; });
  return (full.length ? full : mine.filter(function(e){ return _nameFold(_hrEmpName(e)).indexOf(q) === 0; })).filter(uniq);
}
function _hrByName(chat, tgId, st, text){
  var hit = _hrFindEmp(text, _hrEmployees(), st.locs || []);
  if (!hit.length) return _hrSend(chat, '🔍 Не знайшов «' + _hrE(text.slice(0, 40)) + '» серед працівників. Перевірте, будь ласка, прізвище й напишіть ще раз.');
  if (hit.length > 20) return _hrSend(chat, '🙂 Знайшов забагато схожих. Напишіть, будь ласка, прізвище повністю.');
  if (hit.length === 1) return _hrPickEmp(chat, tgId, st, hit[0]);
  return _hrChoose(chat, tgId, st, hit);
}
function _hrChoose(chat, tgId, st, hit){
  st.found = hit.map(function(e){ return e.rowNum; }); st.step = 'emp'; _hrStateSet(tgId, st);
  if (hit.length === 1) return _hrAsk(chat, 'Це <b>' + _hrE(_hrEmpName(hit[0])) + '</b> · ' + _hrE(hit[0].loc + (hit[0].pos ? ' · ' + hit[0].pos : '')) + '?', _hrYesNo('h|e|' + hit[0].rowNum, 'h|w|emp'));
  return _hrAsk(chat, '🙂 Знайшов кількох. Оберіть, будь ласка:', hit.map(function(e){ return [{text:_hrEmpName(e) + ' · ' + e.loc + (e.pos ? ' · ' + e.pos : ''), callback_data:'h|e|' + e.rowNum}]; }));
}
// v1.20.2: по батькові — із самої заяви (поруч мають стояти прізвище й ім'я працівника); називний відмінок. Немає або нечітко — '' і бот питає
function _hrPatrOk(w){
  var m = /^([а-яіїєґ'-]{2,}(?:івн|ївн))(а|и|у|ою)$/.exec(w); if (m) return m[1] + 'а';
  m = /^([а-яіїєґ'-]{2,}(?:ович|йович)|ілліч|лукич|кузьмич|хомич|фомич)(а|ем)?$/.exec(w); return m ? m[1] : '';
}
// → {name, patr}: ім'я — українською, як у заяві, якщо в таблиці російське («Юлия» → «Юлія»); решта літер — з таблиці, щоб почерк не псував правильне
function _hrNameParts(text, emp){
  var y = function(x){ return _nameFold(x).replace(/и/g, 'і'); }, up = function(x){ return x.charAt(0).toUpperCase() + x.slice(1); }, n = String(emp || '').trim().split(/\s+/), ws = _nameFold(String(text || '')).split(/[^а-яіїєґ'-]+/).filter(Boolean), ps = [], ns = [];
  if (n.length !== 2) return {name:'', patr:''};
  var L = y(n[0]), f = _nameFold(n[1]), F = y(f), isL = function(w){ return !!w && _hrLev(y(w), L) <= (L.length >= 7 ? 2 : 1); };
  for (var i = 0; i < ws.length; i++){
    if (_hrLev(y(ws[i]), F) > 1 || !(isL(ws[i - 1]) || isL(ws[i + 1]) || (_hrPatrOk(ws[i + 1] || '') && isL(ws[i + 2])))) continue;
    var p = _hrPatrOk(ws[i + 1] || ''), k = 0, w = y(ws[i]); while (k < w.length && k < F.length && w[k] === F[k]) k++;
    var nm = ws[i].slice(0, k) + f.slice(k); if (p && ps.indexOf(p) < 0) ps.push(p); if (ns.indexOf(nm) < 0) ns.push(nm);
  }
  return {name:/ия$|^и|викт/.test(f) && ns.length === 1 && ns[0] !== f && !/[ыэёъ]/.test(ns[0]) ? up(ns[0]) : '', patr:ps.length === 1 ? up(ps[0]) : ''};
}
// ПІБ для наказу із заяви; внесене людиною по батькові не змінює
function _hrNameFromApp(st){
  if ((st.kind !== 'fire' && st.kind !== 'vac') || !st.ph || !st.ph.text || !st.emp) return;
  var full = _hrFullName(st.loc, st.emp), a = full ? full.split(/\s+/) : [], n = String(st.emp).trim().split(/\s+/), p = _hrNameParts(st.ph.text, st.emp); if (n.length !== 2) return;
  var mine = !full || _hrFullBy(st.loc, st.emp) === 'із заяви', first = p.name && (mine || a[1] === n[1]) ? p.name : a[1] || n[1], patr = mine ? p.patr || a[2] : a[2]; if (!patr) return;
  var nw = [a[0] || n[0], first, patr].join(' '); if (nw !== full) _hrFullNameSave(st.loc, st.emp, nw, 'із заяви');
}
function _hrPickEmp(chat, tgId, st, e){
  st.loc = e.loc; delete st.found; delete st.legalApp; st.emp = _hrEmpName(e); st.legalHr = e.legal; st.legal = e.legal || 'не внесено'; st.pos = e.opos || e.pos; st.reg = e.reg ? 1 : 0; if (e.many) st.many = e.many; else delete st.many; if (e.near) st.near = e.near; else delete st.near; if (e.off) st.off = 1; else delete st.off;
  if (st.kind === 'docs') return _hrAskEmpDoc(chat, st, '');
  _hrNameFromApp(st);
  if (st.kind !== 'sick' && !_hrFullName(st.loc, st.emp)){ st.step = 'patr'; _hrStateSet(tgId, st); return _hrAsk(chat, _hrE(st.emp) + ' · ' + _hrE(st.loc) + '\n✏️ Напишіть, будь ласка, <b>по батькові</b>. Це для наказу, питаю лише один раз.', [[{text:'немає по батькові', callback_data:'h|np|'}]]); }
  return _hrAfterEmp(chat, st);
}
// v1.11: {rows:[[локація, працівник, ПІБ повністю]]} — по батькові зі списку бухгалтера; внесене раніше не змінює
function hrPibFill(p){
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return {ok:false, error:'lock'};
  try {
    var sh = _hrSheet(HR_PIB_SHEET, HR_PIB_HEADER), have = sh.getDataRange().getValues().slice(1), add = [];
    (p.rows || []).forEach(function(x){ if (x.length === 3 && _hrPibOk(x[2]) && String(x[2]).trim().split(/\s+/).length === 3 && !_hrFullNameFrom(have.concat(add), x[0], x[1])) add.push([x[0], x[1], x[2], 'список бухгалтера', _hrNow()].map(String)); });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, HR_PIB_HEADER.length).setNumberFormat('@').setValues(add);
    return {ok:true, added:add.length, skipped:(p.rows || []).length - add.length};
  } finally { lock.releaseLock(); }
}
function _hrAfterEmp(chat, st){
  if (st.kind === 'vac'){ if (st.av) return _hrVacNext(chat, st); st.step = 'vtype'; _hrStateSet(st.tg, st); return _hrAsk(chat, '🏖 Яка це відпустка? Оберіть, будь ласка:', HR_VAC_BTN); }
  if (st.kind === 'sick'){ st.step = 'start'; _hrStateSet(st.tg, st); return _hrAsk(chat, '🤒 Коли почався лікарняний? Напишіть, будь ласка, дату, наприклад 12.01.2027.'); }
  if (st.kind === 'fire') return _hrFireNext(chat, st);
  if (st.kind === 'docs') return _hrAskForms(chat, st);
  return null;
}
function _hrHireApp(st){   // що бот прочитав у заяві про прийом
  var ha = null; try { ha = JSON.parse(_hrProp('HRAPP_' + st.tg) || 'null'); } catch(_h){}
  if (ha && (st.docs || []).some(function(d){ return d.fid === ha.fid; })){ st.warns = (st.warns || []).filter(function(x){ return !/^(⚠️ заява|👀)/.test(x); }).concat(ha.w); if (ha.ok != null) st.hok = ha.ok; _hrDelProp('HRAPP_' + st.tg); }
}
function _hrSummary(chat, st){
  if (st.kind === 'hire') _hrHireApp(st);
  var K = HR_KINDS[st.kind], L = ['<b>Перевірте заявку</b>', K.icon + ' ' + K.title + ' · ' + _hrE(st.loc), 'Юрособа: ' + _hrE(st.legal || 'не внесено'), 'Працівник: ' + _hrE(st.kind === 'fire' || st.kind === 'vac' ? _hrFullName(st.loc, st.emp) || st.emp : st.emp)];
  if (st.kind === 'vac') L.push('Вид: ' + HR_VAC_TYPES[st.vtype], 'Дати: ' + _hrIsoToDmy(st.from) + ' – ' + _hrIsoToDmy(st.to) + ' (' + _hrDays(st.from, st.to) + ' кал. дн.)');
  if (st.kind === 'sick') L.push('Початок: ' + _hrIsoToDmy(st.from));
  if (st.kind === 'hire') L.push('Посада: ' + _hrE(st.pos), 'Дата виходу: ' + _hrIsoToDmy(st.from), 'Оклад: ' + st.salary + ' ₴', 'Документи: ' + st.docs.map(function(d){ return d.n + (d.skip ? ' — немає' : ' ✓'); }).join(', '));
  if (st.kind === 'fire') L.push('Підстава: ' + HR_FIRE_TYPES[st.ftype], 'Останній робочий день: ' + _hrIsoToDmy(st.from), 'Заява: ✓');
  if (st.ph && st.auto) L.push('🔎 Прочитано із заяви — звірте.');
  if (st.kind === 'fire' && st.bad) L.push('\n📝 <b>У заяві треба дещо виправити:</b>');
  (st.warns || []).filter(function(w){ return st.kind !== 'fire' || !/^(👀|Розрахунок)/.test(w); }).forEach(function(w){ L.push(_hrE(st.kind === 'fire' ? w.replace(/^⚠️ заява: /, '• ') : w)); });
  if (st.kind === 'vac') L.push((st.docs || []).length ? 'Заява: ✓' : '\n📎 Надішліть сюди фото підписаної заяви: бот звірить дати. Немає — натисніть «Заява в PDF».');
  if (st.kind === 'fire') (st.warns || []).filter(function(w){ return /^Розрахунок/.test(w); }).forEach(function(w){ L.push('\n' + _hrE(w)); });
  if (st.kind === 'fire' && (st.eye || []).length) L.push('\n👀 <b>Почерк не розібрав. Звірте на фото, чи там так:</b>\n' + st.eye.map(function(x){ return '• ' + _hrE(x); }).join('\n'));
  if (st.kind === 'fire' && st.fd) L.push('\nДата в заявці має бути така сама, як у заяві. Натисніть «Взяти дату із заяви».');
  else if (st.kind === 'fire' && st.bad > (st.badT || 0)) L.push('\nЯкщо дату вибрано помилково, натисніть «Змінити дату або підставу». Якщо помилка в самій заяві, працівник має написати нову.');
  if (st.kind === 'fire' && st.badT) L.push('\nЩо робити: натисніть «Правильна заява в PDF», дайте підписати й надішліть сюди нове фото. Якщо в заяві все правильно — надсилайте як є.');
  else if (st.kind === 'fire' && !st.bad && (st.eye || []).length) L.push('\nЯкщо все так — натискайте «Надіслати».');
  if (_hrNoBtn(chat) && _hrStale(chat, st.tg)){ _hrTrashFiles(st); return null; }
  _hrDraft(st, '⏳ перевіряє, ще НЕ подано');
  st.step = 'confirm'; st.v = HRB_VER; _hrStateSet(st.tg, st);
  if (_hrNoBtn(chat)) return _hrSumPlain(chat, st);
  return _hrAsk(chat, L.join('\n'), (st.kind === 'fire' && st.fd ? [[{text:'📅 Взяти дату із заяви · ' + _hrIsoToDmy(st.fd), callback_data:'h|fd|'}]] : []).concat(st.kind === 'fire' && st.bad ? (st.badT ? [[{text:'📝 Правильна заява в PDF', callback_data:'h|ap|'}]] : []).concat([[{text:'📤 Надіслати як є', callback_data:'h|s|'}]]) : [[{text:'📤 Надіслати', callback_data:'h|s|'}]]).concat(st.kind === 'vac' ? [HR_APP_BTN] : st.kind === 'fire' ? [[{text:'✏️ Змінити дату або підставу', callback_data:'h|ed|'}]] : []));
}
function _hrSumPlain(chat, st){   // v1.22: як у рахунках — кинули фото, і готово
  var K = HR_KINDS[st.kind], fix = [], note = [], hold = [], noApp = st.kind === 'vac' && !(st.docs || []).length;
  (st.warns || []).forEach(function(w){ if (/^⚠️ заява: /.test(w)) fix.push('• ' + w.replace(/^⚠️ заява: /, '')); else if (/^⚠️ (дата:|без збереження|на цю людину|заяву датовано|працівника оформлено в кіл)|^🔄/.test(w)) hold.push(w.replace(/^⚠️ /, '')); else if (!/^👀/.test(w) || st.kind !== 'fire') note.push(w); });
  if (!noApp) hold = _hrSumWhy(st).concat(hold);
  var eye = (st.eye || []).length ? '👀 Прочитав не зовсім упевнено, гляньте, будь ласка, на фото:\n' + st.eye.map(function(x){ return '• ' + x; }).join('\n') : '';
  var head = K.icon + ' <b>' + _hrE((st.kind === 'fire' || st.kind === 'vac' ? _hrFullName(st.loc, st.emp) : '') || st.emp) + '</b> · ' + _hrE(st.loc) + '\n'
    + (st.kind === 'fire' ? 'Звільнення ' + _hrE(HR_FIRE_TYPES[st.ftype]) + ', останній робочий день ' + _hrIsoToDmy(st.from) : st.kind === 'vac' ? 'Відпустка ' + _hrE(HR_VAC_TYPES[st.vtype]) + ': ' + _hrIsoToDmy(st.from) + ' – ' + _hrIsoToDmy(st.to) + ' (' + _hrDays(st.from, st.to) + ' кал. дн.)' : st.kind === 'sick' ? 'Лікарняний з ' + _hrIsoToDmy(st.from) : _hrE(st.pos) + ', вихід ' + _hrIsoToDmy(st.from) + ', оклад ' + st.salary + ' ₴');
  var tail = note.concat(eye ? [eye] : []).map(_hrE).join('\n');
  if (!fix.length && !hold.length && !noApp && !(st.kind === 'fire' && (st.bad || st.fd))){ _HR_SUM = head + (st.kind === 'sick' ? '' : eye || note.some(function(w){ return /^👀/.test(w); }) ? '\n👌 Помилок не бачу, але не все розібрав.' : '\n✅ Дякую! Заяву перевірив, усе правильно.') + (tail ? '\n\n' + tail : ''); return _hrOnPrivateCb({}, chat, st.tg, ['h', 's', '']); }
  _hrJ(st.tg, '', fix.length ? 'Бот просить виправити заяву' : noApp ? 'Немає підписаної заяви' : 'Бот просить звірити й підтвердити', st, fix.map(function(x){ return x.slice(2); }).concat(hold).join('; '));
  var rows = [];
  if (noApp && !(st.app || []).length){ _hrSendApp(chat, st); if (_hrStale(chat, st.tg, true)) return null; }   // спершу файл, потім запитання: відповідь не розминеться з чернеткою
  if (st.kind === 'fire' && st.fd) rows.push([{text:'Взяти дату із заяви: ' + _hrIsoToDmy(st.fd), callback_data:'h|fd|'}]);
  if (st.kind === 'fire' && st.bad > (st.badT || 0)) rows.push([{text:'Змінити дату або підставу', callback_data:'h|ed|'}]);
  var ask = noApp ? 'Подати без підписаної заяви?' : fix.length ? 'Я все правильно помітив?' : 'Усе вірно, подати?', send = 'h|s|' + _hrSumSig(st);
  rows = (fix.length && !noApp ? _hrYesNo('h|w|re', send) : _hrYesNo(send, noApp ? 'h|w|app' : st.kind === 'sick' ? 'h|w|sick' : 'h|w|ph')).concat(rows);
  return _hrAsk(chat, head + (noApp ? '\n\n📎 Заява на підпис вище. Коли підпишуть, надішліть, будь ласка, її фото сюди.' : '\n\n📝 Заяву ' + (st.kind === 'sick' ? '' : 'прочитав, ') + 'поки не подаю.'
    + (fix.length ? ' Треба дещо виправити:\n' + _hrE(fix.join('\n')) + '\n\nПопросіть, будь ласка, працівника переписати заяву й надішліть сюди нове фото.' : '')
    + (hold.length ? '\n<b>Гляньте, будь ласка, самі:</b>\n' + _hrE(hold.map(function(x){ return '• ' + x; }).join('\n')) + (fix.length || st.kind === 'sick' || hold.every(function(x){ return /^🔄/.test(x); }) ? '' : '\n\nАбо надішліть чіткіше фото.') : '')) + (tail ? '\n\n' + tail : '') + '\n\n<b>' + ask + '</b>', rows);
}
function _hrNextDoc(chat, st){
  var have = (st.docs || []).length;
  if (have >= HR_HIRE_DOCS.length) return _hrSummary(chat, st);
  var d = HR_HIRE_DOCS[have];
  if (d.k === 'app' && st.ha){
    var ha = st.ha, sv = _hrSaveTgFile(ha.fid, ha.ext, d.n, st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp); delete st.ha;
    if (!sv.error){ st.folderUrl = sv.folderUrl; st.docs.push({n:d.n, fid:sv.id}); _hrSetProp('HRAPP_' + st.tg, JSON.stringify({fid:sv.id, w:st.haw || [], ok:st.hok || 0})); delete st.haw; return _hrNextDoc(chat, st); }
    _hrSend(chat, _hrNoSave(sv.error));
  }
  st.step = 'doc'; _hrStateSet(st.tg, st);
  return _hrAsk(chat, '📎 Документ ' + (have + 1) + '/' + HR_HIRE_DOCS.length + ': надішліть, будь ласка, фото або файл — <b>' + _hrE(d.n) + '</b>' + (d.h ? '\n<i>' + _hrE(d.h) + '</i>' : '') + (_hrNoBtn(chat) && _hrDocSkip(d, st) ? '\nЯкщо документа немає, напишіть «немає».' : ''),
    _hrDocSkip(d, st) && !_hrNoBtn(chat) ? [[{text:'⏭ пропустити (не потрібно)', callback_data:'h|k|'}]] : []);
}
function _hrVacChecks(st){
  var warns = [], rows = _hrReqRows();
  var cf = _hrConflicts(rows, st.loc, st.emp, st.from, st.kind === 'vac' ? st.to : '', '', st.legal), over = st.kind === 'sick' ? cf.filter(_hrIsVac) : []; if (_hrLegalOpen(st)){ over = over.concat(cf.filter(function(x){ return over.indexOf(x) < 0; })); cf = []; }
  if (over.length) cf = cf.filter(function(r){ return !_hrIsVac(r); });
  if (cf.length) return {block:'Ці дати перетинаються із заявкою № ' + cf[0].id + ' (' + cf[0].type + ', ' + _hrIsoToDmy(cf[0].from) + (cf[0].to ? ' – ' + _hrIsoToDmy(cf[0].to) : ', не закрито') + '). Оберіть, будь ласка, інші дати.'};
  var lw = _hrLegalWarn(st); if (lw) warns.push(lw);
  if (st.kind === 'vac') warns = warns.concat(_hrVacLaw(st.vtype, st.from, st.to, _hrToday(), rows.filter(function(r){
    return r.status !== HR_ST.NO && r.type === HR_KINDS.vac.title + ' · ' + HR_VAC_TYPES.u && r.loc === st.loc && _nameFoldTight(r.emp) === _nameFoldTight(st.emp) && r.from.slice(0, 4) === st.from.slice(0, 4); }).reduce(function(a, r){ return a + _hrDays(r.from, r.to); }, 0)));
  if (st.kind === 'sick') warns = warns.concat(_hrSickLaw(st.from, '', _hrToday(), over));
  if (st.kind === 'vac' && st.vtype === 'a'){
    var sh = _hrSheet(HR_VAC_SHEET, HR_VAC_HEADER), left = _hrVacLeft(sh.getDataRange().getValues().slice(1), st.emp, st.legal);
    var days = _hrDays(st.from, st.to);
    if (!left) warns.push('⚠️ залишок не внесено');
    else {
      var asOf = left.asOf instanceof Date ? Utilities.formatDate(left.asOf, 'Europe/Kiev', 'dd.MM.yyyy') : String(left.asOf || '');
      warns.push('Залишок: ' + left.left + ' дн.' + (asOf ? ' станом на ' + asOf : ''));
      if (days > left.left) warns.push('⚠️ запитано ' + days + ' дн. — більше за залишок ' + left.left);
    }
  }
  return {warns:warns};
}

// текст у приваті
function _hrOnPrivateText(msg, chat, tgId){
  var text = String(msg.text || '').trim(), st = _hrState(tgId), pend = text && text.charAt(0) !== '/' && !(_hrNoBtn(chat) && /^(\d{1,2}|контроль[.!]?|журнал([ :]+\S{1,30}( \S{1,30})?)?[.!]?)$/i.test(text) && !msg.reply_to_message) ? _hrRejPend(msg, chat, tgId, st) : null;
  if (pend && _hrNoBtn(chat) && /^(скасувати|скасуй|відміна|стоп)[.!]?$/i.test(text)){ _hrRejDrop(chat, tgId); return _hrSend(chat, 'Заявку № ' + _hrE(pend.id) + ' не відхилено, вона чекає рішення.'); }
  if (pend){
    var rv = _hrUserByTg(tgId);
    if (rv && (_hrReviewerRole(rv.role) || Number(rv.id) === 1)){ var rd = _hrDecide(pend.id, rv, HR_ST.NO, text.slice(0, 500), chat, msg.message_thread_id); if (rd && rd.ok) _hrDelProp('HRREJU_' + tgId); if (rd && rd.already){ return _hrSend(chat, 'Заявку № ' + _hrE(pend.id) + ' уже розглянуто: ' + _hrE(rd.already) + '.'); } return rd && rd.ok ? rd : _hrSend(chat, '⏳ Зараз багато запитів. Надішліть, будь ласка, причину ще раз за хвилину.'); }
  }
  if (/^\/(start|menu|cancel)\b/.test(text)){
    var dr = _hrRejDrop(chat, tgId); if (dr && /^\/cancel/.test(text)) return _hrSend(chat, 'Заявку № ' + _hrE(dr.id) + ' не відхилено, вона чекає рішення.');
    _hrStopRead(tgId); if (st && st.docs) _hrTrashFiles(st);
    if (_hrIsReq(st)) _hrJ(tgId, '', 'Скасовано, не подано', st); _hrDraftEnd(st, '✖️ не подано, скасовано');
    _hrStateSet(tgId, null);
    var u0 = _hrUserByTg(tgId);
    if (u0) return _hrShowMenu(chat, u0);
    if (/^\/cancel/.test(text)) return _hrSend(chat, '👌 Добре, скасував. Нічого не подано.');
    _hrStateSet(tgId, {tg:tgId, step:'login'});
    return _hrSend(chat, HR_HELLO, {reply_markup:HR_PHONE_KB});
  }
  if (/^\/logout\b/.test(text)){
    if (_hrUserByTg(tgId)) _hrJ(tgId, '', 'Вихід із бота');
    var shU = _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER), vU = shU.getDataRange().getValues();
    for (var i = vU.length - 1; i >= 1; i--) if (String(vU[i][0]) === String(tgId)) shU.deleteRow(i + 1);
    _hrCacheDrop('tg');
    _hrStDrop(tgId); return _hrSend(chat, '👌 Готово, ви вийшли з бота. Щоб увійти знову, надішліть /start.');
  }
  if (_hrWords(msg, chat, tgId, st, text)) return null;
  if (!st){ var u1 = _hrUserByTg(tgId); return u1 ? (_hrCtx() ? _hrCtxText(chat, tgId, u1, text) : _hrShowMenu(chat, u1)) : _hrSend(chat, '👋 Щоб почати, надішліть, будь ласка, /start.'); }
  if (st.step === 'login'){
    if (!text || text.length > 100) return _hrSend(chat, '✏️ Напишіть, будь ласка, логін.');
    _hrStateSet(tgId, {tg:tgId, step:'pass', login:text});
    return _hrSend(chat, '🔐 Напишіть, будь ласка, <b>пароль</b>. Повідомлення з паролем я одразу видалю.');
  }
  if (st.step === 'pass'){
    _hrApi('deleteMessage', {chat_id:chat, message_id:msg.message_id});   // пароль не лишається в чаті
    var login = st.login; _hrStateSet(tgId, null);
    var a = _hrCrmAuth(login, text); text = '';
    if (!a || !a.ok){ _hrStateSet(tgId, {tg:tgId, step:'login'}); return _hrSend(chat, '❌ ' + _hrE((a && (a.message || a.error)) || 'не вдалося') + '\nВведіть логін ще раз:'); }
    _hrBindUser(tgId, a.user);
    _hrSend(chat, '✅ Дякую, вхід виконано: <b>' + _hrE(a.user.name) + '</b> · ' + _hrE(a.user.role) + ' · ' + _hrE(a.user.loc || '—'));
    return _hrSubmitRole(a.user.role, a.user.id) ? _hrShowMenu(chat, {name:a.user.name}) : null;
  }
  var u = _hrUserByTg(tgId);
  if (!u){ _hrStateSet(tgId, null); return _hrSend(chat, '🙂 Треба увійти ще раз. Надішліть, будь ласка, /start.'); }
  var today = _hrToday();
  if (st.kind === 'hire' && (st.step === 'pib' || st.step === 'hstart')) return _hrHirePib(chat, st, u, text);
  if (st.kind === 'hire' && st.step === 'loc'){
    var lq = _nameFold(text), lh = (st.locs || []).filter(function(l){ return _nameFold(l) === lq; }); if (!lh.length) lh = (st.locs || []).filter(function(l){ return lq.length >= 2 && _nameFold(l).indexOf(lq) >= 0; });
    if (lh.length === 1){ st.loc = lh[0]; delete st.locs; return _hrHireNext(chat, st, u); }
    return _hrAsk(chat, lh.length ? '🙂 Знайшов кілька. Оберіть, будь ласка:' : '🔍 Такої локації не знайшов. Напишіть, будь ласка, ще раз.', _hrGrid(lh.map(function(l){ return {text:l, callback_data:'h|l|' + st.locs.indexOf(l)}; }), 2));
  }
  if (st.kind === 'hire' && st.step === 'pos'){
    var pq = _nameFold(text); if (pq.length < 3 || pq.length > 60 || /\d/.test(pq)) return _hrSend(chat, '🙂 Напишіть, будь ласка, посаду словами, наприклад «вихователь».');
    st.pos = _hrPositions(_hrEmployees()).filter(function(x){ return _nameFold(x) === pq; })[0] || text.charAt(0).toUpperCase() + text.slice(1); delete st.posList; return _hrHireNext(chat, st, u);
  }
  if (st.step === 'loc' && st.kind !== 'hire') return _hrByName(chat, tgId, st, text);
  if (st.kind === 'fire' && st.step === 'confirm' && _hrPatrOk(_nameFold(text)) && !_hrEmployees().some(function(e){ return _nameFold(e.last) === _nameFold(text); })){   // по батькові прочитано з помилкою — написати правильне просто в чат
    var pn = _hrPatrOk(_nameFold(text)); if (!_hrFullNameSave(st.loc, st.emp, (_hrFullName(st.loc, st.emp) || st.emp).split(/\s+/).slice(0, 2).join(' ') + ' ' + pn.charAt(0).toUpperCase() + pn.slice(1), u.name)) return _hrSend(chat, '🙏 Не вдалося записати. Напишіть, будь ласка, ще раз.');
    delete st.app; delete st.appUrl;
    return _hrSummary(chat, st);
  }
  if (st.step === 'patr'){
    if (!/^[А-Яа-яІіЇїЄєҐґ'’ʼ-]{4,30}$/.test(text)) return _hrSend(chat, '🙂 Напишіть, будь ласка, лише по батькові, одним словом, наприклад «Петрівна».');
    if (!_hrFullNameSave(st.loc, st.emp, st.emp + ' ' + text.charAt(0).toUpperCase() + text.slice(1), u.name)) return _hrSend(chat, '🙏 Не вдалося записати. Напишіть, будь ласка, ще раз.');
    return _hrAfterEmp(chat, st);
  }
  if (st.step === 'from' || st.step === 'to' || st.step === 'start' || st.step === 'hdate' || st.step === 'last' || st.step === 'end'){
    var iso = _hrParseDate(text, today);
    if (!iso) return _hrSend(chat, '📅 Не розпізнав дату. Напишіть, будь ласка, так: ' + _hrIsoToDmy(today));
    if (st.step === 'from'){ st.from = iso; st.step = 'to'; _hrStateSet(tgId, st); return _hrAsk(chat, '📅 До якої дати включно? Напишіть, наприклад, ' + _hrIsoToDmy(_hrAddDays(st.from, 13)) + '.'); }
    if (st.step === 'to'){
      if (iso < st.from) return _hrSend(chat, '📅 Кінець відпустки вийшов раніше за початок (' + _hrIsoToDmy(st.from) + '). Напишіть, будь ласка, дату закінчення ще раз.');
      st.to = iso; var c = _hrVacChecks(st);
      if (c.block){ st.step = 'from'; delete st.from; delete st.to; _hrStateSet(tgId, st); return _hrSend(chat, '☝️ ' + _hrE(c.block) + '\nЗ якої дати відпустка? Напишіть, будь ласка, ще раз.'); }
      st.warns = _hrVacWarn(st, c); return _hrSummary(chat, st);
    }
    if (st.step === 'start'){
      st.from = iso; var c2 = _hrVacChecks(st);
      if (c2.block){ delete st.from; _hrStateSet(tgId, st); return _hrSend(chat, '☝️ ' + _hrE(c2.block) + '\nКоли почався лікарняний? Напишіть, будь ласка, дату ще раз.'); }
      st.warns = c2.warns; return _hrSummary(chat, st);
    }
    if (st.step === 'hdate'){
      if (iso <= today) return _hrSend(chat, '📅 Вийти на роботу можна не раніше ніж завтра (' + _hrIsoToDmy(_hrAddDays(today, 1)) + '). Напишіть, будь ласка, іншу дату.');
      st.from = iso; return _hrHireNext(chat, st, u);
    }
    if (st.step === 'last'){
      st.from = iso; return _hrFireNext(chat, st);
    }
    if (st.step === 'end'){
      var r = _hrReqGet(st.reqId); if (!r){ _hrStateSet(tgId, null); return _hrSend(chat, '🔍 Такої заявки не знайшов. Напишіть, будь ласка, у кадри.'); }
      if (iso < r.from) return _hrSend(chat, '📅 Кінець лікарняного вийшов раніше за початок (' + _hrIsoToDmy(r.from) + '). Напишіть, будь ласка, дату закінчення ще раз.');
      return _hrCloseSick(chat, tgId, u, r, iso);
    }
  }
  if (st.step === 'salary'){
    if (st.kind === 'hire' && /^(не та |змінити |інша )?(локац|посад)/i.test(text)){ if (/локац/i.test(text)){ delete st.loc; delete st.legal; } else { delete st.pos; st.posRead = ''; } delete st.haw; return _hrHireNext(chat, st, u); }
    var sal = _hrSalary(text); if (!sal) return _hrSend(chat, '💵 Напишіть, будь ласка, оклад числом, наприклад 18000.');
    st.salary = sal; st.docs = []; st.warns = _hrHireLaw(st.from, today); if (!st.legal || st.legal === 'не внесено') st.warns.push('⚠️ юрособу не внесено');
    return _hrNextDoc(chat, st);
  }
  if (st.step === 'doc' || st.step === 'fdoc' || st.step === 'dfile') return _hrSend(chat, '📎 Тут чекаю на фото або файл. Якщо передумали, напишіть «скасувати».');
  return _hrSend(chat, '🙂 Не зовсім зрозумів. Натисніть, будь ласка, кнопку вище або напишіть «скасувати».');
}
// документ поза гілкою — перевірити, чи це не нова заява; альбом і заяву, яку бот сам попросив у справу, просто зберігаємо
function _hrHomeDoc(msg, st){ return !!msg.home && !msg.media_group_id && (st.step === 'doc' || (st.step === 'dfile' && !/^Заява про/.test(String(st.dn || '')))); }
// фото/файл у приваті
function _hrOnPrivateFile(msg, chat, tgId){
  var st = _hrState(tgId), was = null; if (st && st.kind === 'fire' && !(st.docs || []).length && (st.step === 'patr' || st.step === 'emp')){ was = st; st = null; }   // фото ще раз — почати з нього
  if ((!st && !was && _hrCtx() && _hrCtx() !== 'fire') || (st && st.kind === 'vac' && /^(loc|emp|patr)$/.test(st.step)) || (st && st.kind === 'hire' && HR_HIRE_EARLY.test(st.step))) return _hrReadOnce(msg, chat, tgId, function(){ return _hrCtxFile(msg, chat, tgId, st ? st.kind : _hrCtx()); });
  if (st && st.step === 'read' && Date.now() - (st.rt || 0) > 180000) st.step = st.kind === 'vac' ? 'confirm' : 'fdoc';   // читання обірвалось — приймаємо фото знову
  if (st && !msg.one && (st.step === 'fdoc' || _hrHomeDoc(msg, st) || (st.kind === 'vac' && st.step === 'confirm'))) return _hrReadOnce(msg, chat, tgId, function(){ msg.one = 1; return _hrOnPrivateFile(msg, chat, tgId); });
  var redo = !!st && st.kind === 'fire' && st.step === 'confirm', pre = !st || redo || (st.kind === 'fire' && st.step === 'loc');
  if (pre){   // фото заяви одразу — без вибору людини
    var pu = _hrUserByTg(tgId); if (!pu || !_hrSubmitRole(pu.role, pu.id)) return _hrSend(chat, '👋 Щоб увійти, надішліть, будь ласка, /start.');
    var pd = msg.document, pf = msg.photo && msg.photo.length ? msg.photo[msg.photo.length - 1].file_id : pd ? pd.file_id : '', pe = pd ? (/\.([A-Za-z0-9]{2,5})$/.exec(String(pd.file_name || '')) || ['', ''])[1].toLowerCase() : 'jpg';
    return _hrReadOnce(msg, chat, tgId, function(){ return _hrReadApp(chat, tgId, st && !redo ? st : {tg:tgId, kind:'fire', step:'loc', locs:_hrUserLocs(pu, _hrEmployees())}, pu, pf, pe, !st || redo, redo ? st : was, !pd); });
  }
  var vacApp = st.kind === 'vac' && st.step === 'confirm', hireApp = st.kind === 'hire' && st.step === 'confirm';
  if ((st.step !== 'doc' && st.step !== 'fdoc' && st.step !== 'dfile') && !vacApp && !hireApp) return _hrSend(chat, '🙂 Фото візьму трохи згодом. Спершу дайте, будь ласка, відповідь на запитання вище або напишіть «скасувати».');
  var fid = '', ext = '';
  if (msg.photo && msg.photo.length){ fid = msg.photo[msg.photo.length - 1].file_id; ext = 'jpg'; }
  else if (msg.document){ fid = msg.document.file_id; var m = /\.([A-Za-z0-9]{2,5})$/.exec(String(msg.document.file_name || '')); ext = m ? m[1].toLowerCase() : ''; }
  if (!fid) return _hrSend(chat, '📎 Не бачу файлу. Надішліть, будь ласка, фото або документ.');
  if (_hrHomeDoc(msg, st)){   // документ поза гілкою: чи це не нова заява
    var ho = /^(jpe?g|png|webp|pdf)$/.test(ext) ? _hrOcrOnly(fid, ext) : '-', ha = ho && _hrAppTxt(ho) ? _hrReadAsk(fid, ext, 'hire') : null; if (_hrStale(chat, tgId)) return null;
    if (ho === null) return _hrSend(chat, HR_OCR_FAIL);
    if (ho !== '-' && !ha && !_hrIsDoc(ho)) return _hrSend(chat, '📷 Не розібрав, що на фото. Якщо це документ для «' + _hrE(st.emp) + '», надішліть його, будь ласка, в гілку цієї заявки. Якщо нова заява, то в її гілку.');
    if (ha && !ha.ok && /прошу/.test(ha.text) && _hrMove(chat, tgId, ha.text, 'hire', fid, ext, !!msg.photo)) return null;
    if (ha && ha.ok && _hrOtherHire(ha.text, st.emp)) return _hrSend(chat, _hrOther(st));
  }
  if (st.step === 'fdoc' && /^(jpe?g|png|webp|pdf)$/.test(ext)){   // читаємо до збереження: чужу заяву в цю папку не кладемо
    _hrSend(chat, '🔎 Дякую, читаю заяву. Це займе кілька секунд.'); var fu = _hrUserByTg(tgId), f0 = _hrReadFire(fid, ext, fu ? _hrUserLocs(fu, _hrEmployees()) : [st.loc]); if (_hrStale(chat, tgId)) return null;
    if (f0 && !f0.fire && /прошу/.test(f0.raw || '') && _hrMove(chat, tgId, f0.raw, 'fire', fid, ext, !!msg.photo)) return null;
    if (f0 && f0.fire && f0.sure && _hrEmpName(f0.emps[0]) !== st.emp) return _hrSend(chat, _hrOther(st));
  }
  if (st.step === 'dfile') return _hrOnEmpDocFile(chat, tgId, st, fid, ext);
  if (vacApp){   // спершу читаємо: чи та сама людина; зберігаємо й замінюємо лише після цього
    st.step = 'read'; st.rt = Date.now(); _hrStateSet(tgId, st); _hrSend(chat, '🔎 Дякую, читаю заяву. Це займе кілька секунд.');
    var rv = _hrReadVac(fid, ext, st.locs && st.locs.length ? st.locs : [st.loc]), nv = _hrState(tgId); if (_hrStale(chat, tgId)) return null; if (!nv || nv.step !== 'read' || nv.rt !== st.rt) return null;
    st.step = 'confirm';
    if (rv && rv.p.ok && rv.emps.length && !rv.emps.some(function(e){ return _hrEmpName(e) === st.emp; })){ _hrStateSet(tgId, st); return _hrSend(chat, _hrOther(st)); }
    if (rv && !rv.p.ok && /прошу/.test(rv.p.text)){ _hrStateSet(tgId, st); if (_hrMove(chat, tgId, rv.p.text, 'vac', fid, ext, !!msg.photo)) return null; }
    var sv = _hrSaveTgFile(fid, ext, 'Заява про відпустку', st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp);
    if (sv.error){ _hrStateSet(tgId, st); return _hrSend(chat, _hrNoSave(sv.error)); }
    if ((st.docs || []).length) _hrTrashFiles({docs:st.docs});
    st.folderUrl = sv.folderUrl; st.docs = [{n:'Заява про відпустку', fid:sv.id}]; _hrDraftLink(st);
    if (_hrNoBtn(chat)){
      st.av = rv ? rv.p : null; var t1 = _hrToday(), f1 = rv ? _hrSane(rv.p.from, t1) : '', f2 = rv ? _hrSane(rv.p.to, t1) : '';
      if (f1 && f2 >= f1 && (f1 !== st.from || f2 !== st.to)){   // у новій заяві інші дати — беремо їх
        if (st.app) _hrTrashFiles({app:st.app}); delete st.app; delete st.appUrl; st.from = f1; st.to = f2; var c1 = _hrVacChecks(st);
        if (c1.block){ st.step = 'from'; st.noav = 1; delete st.from; delete st.to; _hrStateSet(tgId, st); return _hrAsk(chat, '☝️ ' + _hrE(c1.block) + '\nЗ якої дати відпустка? Напишіть, будь ласка, ще раз.'); }
        st.warns = c1.warns;
      }
    }
    st.warns = (st.warns || []).filter(function(x){ return !/^(⚠️ заява|👀)/.test(x); }).concat(_hrAskChk(rv && rv.p, st, _hrFullName(st.loc, st.emp), _hrToday()));
    return _hrSummary(chat, st);
  }
  if (hireApp) return _hrReadOnce(msg, chat, tgId, function(){
    var ix = 0; HR_HIRE_DOCS.forEach(function(d, i){ if (d.k === 'app') ix = i; }); _hrSend(chat, '🔎 Дякую, читаю заяву. Це займе кілька секунд.');
    var hoc = /^(jpe?g|png|webp|pdf)$/.test(ext) ? _hrOcrOnly(fid, ext) : ''; if (hoc === null) return _hrSend(chat, HR_OCR_FAIL);
    if (_hrIsDoc(hoc)) return _hrSend(chat, '📎 Це документ, а не заява. Тут чекаю на заяву про прийом або відповідь на запитання вище.');
    var pa = _hrReadAsk(fid, ext, 'hire'); if (pa && !pa.ok) return _hrMove(chat, tgId, pa.text, 'hire', fid, ext, !!msg.photo) ? null : _hrSend(chat, _hrNotAsk(pa.text, 'hire'));
    if (_hrStale(chat, tgId)) return null;
    if (pa && _hrOtherHire(pa.text, st.emp)) return _hrSend(chat, _hrOther(st));
    var sh = _hrSaveTgFile(fid, ext, HR_HIRE_DOCS[ix].n, st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp); if (sh.error) return _hrSend(chat, _hrNoSave(sh.error));
    if (st.docs[ix] && st.docs[ix].fid) _hrTrashFiles({docs:[st.docs[ix]]}); st.docs[ix] = {n:HR_HIRE_DOCS[ix].n, fid:sh.id};
    var hd = pa ? _hrSane(pa.from, _hrToday()) : ''; if (hd > _hrToday() && hd !== st.from){ st.from = hd; st.warns = _hrHireLaw(hd, _hrToday()).concat((st.warns || []).filter(function(x){ return !/^⚠️ (До |дата виходу)/.test(x); })); }
    st.hok = _hrHireOk(pa, st);
    st.warns = (st.warns || []).filter(function(x){ return !/^(⚠️ заява|👀)/.test(x); }).concat(_hrAskChk(pa, st, st.emp, _hrToday())); return _hrSummary(chat, st);
  });
  var dn = st.step === 'fdoc' ? 'Заява про звільнення' : HR_HIRE_DOCS[(st.docs || []).length].n;
  var s = _hrSaveTgFile(fid, ext, dn, st.legal && st.legal !== 'не внесено' ? st.legal : '', st.emp);
  if (s.error) return _hrSend(chat, _hrNoSave(s.error));
  if (st.step === 'fdoc' && st.docs && st.docs.length){ _hrTrashFiles({docs:st.docs}); st.docs = []; }   // нове фото замість попереднього
  st.folderUrl = s.folderUrl; st.docs = st.docs || [];
  st.docs.push({n:dn, fid:s.id});
  if (st.step === 'fdoc'){   // v1.19: заяву, надіслану через меню, теж читаємо й звіряємо
    _hrDraftLink(st); st.step = 'read'; st.rt = Date.now(); _hrStateSet(tgId, st);   // поки читає: друге фото не приймаємо, «Скасувати» бачить файл
    var rd = null; if (/^(jpe?g|png|webp|pdf)$/.test(ext))rd = _hrReadFire(fid, ext, [st.loc]);
    var nw = _hrState(tgId); if (_hrStale(chat, tgId)) return null; if (!nw || nw.step !== 'read' || !(nw.docs && nw.docs[0] && nw.docs[0].fid === s.id)) return null;
    st.ph = _hrPh(rd, fid, ext, msg.photo && msg.photo.length); return _hrFireNext(chat, st);
  }
  var isApp = dn === 'Заява про прийом', next = _hrNextDoc(chat, st);
  if (isApp){   // читаємо після запитання про наступний документ; результат — окремо від стану, щоб не затерти нові фото
    var oc = /^(jpe?g|png|webp|pdf)$/.test(ext) ? _hrOcrOnly(fid, ext) : null, pr = oc === null || _hrIsDoc(oc) ? null : _hrReadAsk(fid, ext, 'hire'), iss = _hrAskChk(pr, st, st.emp, _hrToday()); _hrSetProp('HRAPP_' + tgId, JSON.stringify({fid:s.id, w:iss, ok:_hrHireOk(pr, st)}));
    if (iss.length) _hrSend(chat, _hrE('📝 Заяву про прийом прочитав, гляньте, будь ласка:\n' + iss.map(function(x){ return x.replace(/^⚠️ заява: /, '• '); }).join('\n')));
  }
  return next;
}
// ── v1.5: документи працівника, який уже працює ───────────────────────────
var HR_FORMS = {pk_opys:'Внутрішній опис', pk_dog:'Трудовий договір', pk_list:'Особовий листок', pk_p2:'Картка П-2', pk_zgoda:'Згода на обробку даних'};
var HR_FORM_SET = ['pk_opys', 'pk_dog', 'pk_list', 'pk_p2', 'pk_zgoda'];
var HR_FORM_BTN = {text:'🖨 Бланки на підпис (PDF)', callback_data:'h|dp|'};
// v1.9: бланки особової справи. Юрособу, якої немає в HR, питає лише для бланків — в HR нічого не пише
function _hrAskForms(chat, st){
  if (!_hrFullName(st.loc, st.emp)){ st.step = 'patr'; _hrStateSet(st.tg, st); return _hrAsk(chat, _hrE(st.emp) + '\n✏️ Напишіть, будь ласка, <b>по батькові</b>. Це для документів, питаю лише один раз.', [[{text:'немає по батькові', callback_data:'h|np|'}]]); }
  if (!st.legal || /^не внесено/.test(st.legal)){
    st.legals = _hrLegalsForLoc(st.loc); st.step = 'flegal'; _hrStateSet(st.tg, st);
    return _hrAsk(chat, st.legals.length ? '🏢 На яку юрособу оформлюємо?' : '🙏 Для локації ' + _hrE(st.loc) + ' ще не внесено компанію. Напишіть, будь ласка, у кадри.', st.legals.map(function(n, i){ return [{text:n, callback_data:'h|fj|' + i}]; }));
  }
  st.step = 'form'; _hrStateSet(st.tg, st);
  return _hrSend(chat, '🖨 <b>' + _hrE(st.emp) + '</b> · ' + _hrE(st.legal) + '\nЯкий бланк підготувати?', {reply_markup:{inline_keyboard:[[{text:'📚 Усі для прийому (' + HR_FORM_SET.length + ')', callback_data:'h|df|all'}]]
    .concat(_hrGrid(Object.keys(HR_FORMS).map(function(k){ return {text:HR_FORMS[k], callback_data:'h|df|' + k}; }), 2), [[{text:'📎 Додати підписаний', callback_data:'h|dl|'}, {text:'✅ Готово', callback_data:'h|dd|'}]])}});
}
function _hrSendForms(chat, st, arg){
  var keys = arg === 'all' ? HR_FORM_SET : HR_FORMS[arg] ? [arg] : []; if (!keys.length) return null;
  var cache = CacheService.getScriptCache(), busy = 'hrform_' + st.tg; if (cache.get(busy)) return _hrSend(chat, '⏳ Ще готую попередні бланки. Зачекайте, будь ласка, хвилину.');
  cache.put(busy, '1', 180);
  var made = st.forms || {}, bad = [];
  try {
    if (keys.length > 1) _hrSend(chat, '⏳ Готую бланки: ' + keys.length + '. Це близько хвилини.');
    keys.forEach(function(k){
      var f = made[k];
      if (!f){
        var res = _hrDocBuild({'ID':_hrIsoToDmy(_hrToday()), 'Тип':'Бланк', 'Працівник':st.emp, 'Локація':st.loc, 'Юрособа':st.legal, 'Посада':st.pos}, k);
        if (res.error){ bad.push(HR_FORMS[k] + ' — ' + res.error); return; }
        f = made[k] = {fid:res.pdf, n:res.name, u:res.url};
      }
      var ok = false; try { ok = _hrSendPdf(chat, f.fid, f.n, '🖨 ' + HR_FORMS[k] + ' · ' + st.emp); } catch(e){ _hrLogErr('бланк у приват: ' + String(e && e.message || e).slice(0, 150)); }
      if (!ok) _hrSend(chat, '🖨 <a href="' + _hrE(f.u) + '">' + _hrE(HR_FORMS[k]) + '</a>');
    });
  } finally { cache.remove(busy); }
  var now = _hrState(st.tg); if (now && now.kind === 'docs' && now.emp === st.emp && now.loc === st.loc && now.legal === st.legal){ now.forms = made; _hrStateSet(st.tg, now); }
  return _hrSend(chat, (bad.length ? '🙏 Ці бланки не вдалося підготувати:\n' + _hrE(bad.join('\n')) + '\n\n' : '') + (bad.length < keys.length ? '✅ Бланки готові. Роздрукуйте, будь ласка, допишіть порожні рядки й дайте підписати. Потім натисніть «Додати підписаний» і надішліть фото.' : ''), {reply_markup:{inline_keyboard:[[{text:'📎 Додати підписаний', callback_data:'h|dl|'}, {text:'🖨 Ще бланк', callback_data:'h|dp|'}], [{text:'✅ Готово', callback_data:'h|dd|'}]]}});
}
// новий працівник ще не в HR — бланки за його заявкою на прийом: лише тому, хто подав, і HR/CFO
function _hrFormsByReq(chat, tgId, u, id){
  var r = _hrReqGet(id), o = r && _hrReqObj(r);
  if (!o || _hrKindOf(o['Тип']) !== 'hire' || (String(o['DirTgId']) !== String(tgId) && !_hrReviewerRole(u.role))) return _hrSend(chat, '🔍 Заявку на прийом не знайшов. Напишіть, будь ласка, у кадри.');
  if (o['Статус'] === HR_ST.NO) return _hrSend(chat, 'Заявку № ' + _hrE(id) + ' не прийнято, тому бланки не готую.');
  var lg = String(o['Юрособа'] || ''), pos = String(o['Посада'] || ''); if (/^не внесено/.test(lg)) lg = '';
  return _hrAskForms(chat, {tg:tgId, kind:'docs', loc:o['Локація'], emp:o['Працівник'], legalHr:lg, legal:lg, pos:pos});
}
var HR_DOCS_KB = {inline_keyboard:[[{text:'📎 Інший документ', callback_data:'h|dl|'}, {text:'✅ Готово', callback_data:'h|dd|'}]]};
// назви документів, які вже є в людини (локація + ПІБ)
function _hrSameEmp(a, b){   // «Прізвище Ім'я» з кадрів = «Прізвище Ім'я По батькові» із заявки
  var x = _nameFold(a).split(' '), y = _nameFold(b).split(' '), n = Math.min(x.length, y.length, 3); if (n < 2) return x.join() === y.join();
  for (var i = 0; i < n; i++) if (x[i] !== y[i]) return false; return true;
}
function _hrDocsHave(rows, loc, emp){
  var out = {}; (rows || []).forEach(function(r){ if (String(r[1]).trim() === String(loc) && _hrSameEmp(r[3], emp)) out[String(r[4])] = 1; }); return out;
}
function _hrAskEmpDoc(chat, st, note){
  var have = _hrDocsHave(_hrSheet(HR_DOCS_SHEET, HR_DOCS_HEADER).getDataRange().getValues().slice(1), st.loc, st.emp);
  st.step = 'dpick'; delete st.dn; _hrStateSet(st.tg, st);
  var rows = _hrGrid(HR_EMP_DOCS.map(function(n, i){ return {text:(have[n] ? '✅ ' : '▫️ ') + n, callback_data:'h|dt|' + i}; }), 2);
  return _hrSend(chat, note + '📎 <b>' + _hrE(st.emp) + '</b> · ' + _hrE(st.loc) + '\nОберіть, будь ласка, документ (✅ — уже є):', {reply_markup:{inline_keyboard:[[HR_FORM_BTN]].concat(rows, [[{text:'✅ Готово', callback_data:'h|dd|'}]])}});
}
function _hrOnEmpDocFile(chat, tgId, st, fid, ext){
  var u = _hrUserByTg(tgId); if (!u || !_hrSubmitRole(u.role, u.id)){ _hrStateSet(tgId, null); return _hrSend(chat, '🙂 Треба увійти ще раз. Надішліть, будь ласка, /start.'); }
  var s = _hrSaveTgFile(fid, ext, st.dn, st.legalHr, st.emp);
  if (s.error) return _hrSend(chat, _hrNoSave(s.error));
  var lock = LockService.getScriptLock(), done = false;
  try {
    lock.waitLock(20000);
    var sh = _hrSheet(HR_DOCS_SHEET, HR_DOCS_HEADER);
    sh.getRange(sh.getLastRow() + 1, 1, 1, HR_DOCS_HEADER.length).setNumberFormat('@').setValues([[_hrNow(), st.loc, st.legalHr || '', st.emp, st.dn, s.url, u.name, s.id].map(String)]);
    SpreadsheetApp.flush(); done = true;
  } catch(e){ _hrLogErr('Кадри_Документи: ' + String(e && e.message || e).slice(0, 150)); } finally { lock.releaseLock(); }
  if (!done){ _hrTrashFiles({docs:[{fid:s.id}]}); return _hrSend(chat, '🙏 Не вдалося зберегти файл. Надішліть його, будь ласка, ще раз за хвилину. Якщо не допоможе, напишіть у кадри.'); }
  _hrJ(tgId, u.name, 'Додано документ', st, st.dn);
  return _hrSend(chat, '✅ Дякую, зберіг: ' + _hrE(st.dn) + ' · ' + _hrE(st.emp), {reply_markup:HR_DOCS_KB});
}
function _hrCloseSick(chat, tgId, u, r, iso){
  var o = _hrReqObj(r), lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return _hrSend(chat, '⏳ Зараз багато запитів. Спробуйте, будь ласка, ще раз за хвилину.');
  try {
    var cf = _hrConflicts(_hrReqRows(), r.loc, r.emp, r.from, iso, r.id, r.legal), law = _hrSickLaw(r.from, iso, _hrToday(), cf.filter(_hrIsVac)); cf = cf.filter(function(x){ return !_hrIsVac(x); });
    if (cf.length){ return _hrSend(chat, '☝️ Ці дати перетинаються із заявкою № ' + _hrE(cf[0].id) + ' (' + _hrE(cf[0].type) + '). Напишіть, будь ласка, іншу дату закінчення.'); }
    var days = _hrDays(r.from, iso);
    _hrReqSet(r.row, r.H, {'Дата по':_hrIsoToDmy(iso), 'Днів':days});
    o['Дата по'] = _hrIsoToDmy(iso); o['Днів'] = days;
  } finally { lock.releaseLock(); }
  _hrJ(tgId, u.name, 'Лікарняний закрито', o, o['Дата з'] + ' – ' + o['Дата по']);
  _hrStateSet(tgId, null); if (r.status === HR_ST.OK) _hrRegPut(o);
  _hrRefreshGroupMsg(o);
  var p = _hrPost('sick', '🤒 Лікарняний № ' + _hrE(o['ID']) + ' <b>закрито</b>: ' + _hrE(o['Працівник']) + ' · ' + _hrE(o['Дата з']) + ' – ' + _hrIsoToDmy(iso) + ' (' + days + ' дн.)' + (law.length ? '\n' + _hrE(law.join('\n')) : '') + '\nЗакрив(ла): ' + _hrE(u.name) + ', ' + _hrNow(), null, o['TgMessageId']);
  return _hrSend(chat, '✅ Лікарняний № ' + _hrE(o['ID']) + ' закрито: ' + days + ' дн. Дякую!' + (law.length ? '\n' + _hrE(law.join('\n')) : '') + (p.ok ? '' : '\n⚠️ у групу не опубліковано: ' + _hrE(p.error)));
}

// кнопки в приваті
function _hrOnPrivateCb(cq, chat, tgId, parts){
  var a = parts[1], arg = parts.slice(2).join('|'), st = _hrState(tgId); if (cq && cq.id) _hrRejDrop(chat, tgId);
  if (a === 'x'){ _hrStopRead(tgId); if (st) _hrTrashFiles(st); if (_hrIsReq(st)) _hrJ(tgId, '', 'Скасовано, не подано', st); _hrDraftEnd(st, '✖️ не подано, скасовано'); _hrStateSet(tgId, null); return _hrSend(chat, '👌 Добре, скасував. Нічого не подано.'); }
  var u = _hrUserByTg(tgId);
  if (!u){ _hrStateSet(tgId, null); return _hrSend(chat, '👋 Спершу увійдіть, будь ласка: надішліть /start.'); }
  if (a === 'm'){
    if (!_hrSubmitRole(u.role, u.id)) return _hrSend(chat, '🙏 Заявки подають директори, кадри й CFO. Попросіть, будь ласка, директора подати заявку.');
    if (st) _hrTrashFiles(st);
    if (_hrIsReq(st)) _hrJ(tgId, '', 'Скасовано, не подано', st, 'почато іншу заявку'); _hrDraftEnd(st, '✖️ не подано, почато іншу заявку');
    if (arg === 'sickc') return _hrAskOpenSick(chat, tgId, u);
    if (!HR_KINDS[arg]) return null;
    return _hrAskLoc(chat, {tg:tgId, kind:arg}, u);
  }
  if (a === 'hf' && st && st.kind !== 'docs' && ((st.docs || []).length || st.app || st.ha)) return _hrSend(chat, '🙂 Спершу завершіть, будь ласка, заявку' + (st.emp ? ' «' + _hrE(st.emp) + '»' : '') + ' або напишіть «скасувати». Потім напишіть «документи».');
  if (a === 'hf'){
    if (!_hrSubmitRole(u.role, u.id)) return _hrSend(chat, '🙏 Заявки подають директори, кадри й CFO. Попросіть, будь ласка, директора подати заявку.');
    if (st) _hrTrashFiles(st);
    if (_hrIsReq(st)) _hrJ(tgId, '', 'Скасовано, не подано', st, 'почато іншу заявку'); _hrDraftEnd(st, '✖️ не подано, почато іншу заявку');
    return _hrFormsByReq(chat, tgId, u, arg);
  }
  if (!st) return _hrSend(chat, '🙂 Цю заявку вже завершено. Надішліть, будь ласка, нове фото.');
  if (a === 'w' && HR_NO_TXT[arg]) return _hrSend(chat, HR_NO_TXT[arg]);
  if (a === 's' && arg && st.step === 'confirm' && arg !== _hrSumSig(st)) return _hrSend(chat, '🙂 Це вже не актуально: заявку змінили. Гляньте, будь ласка, останнє повідомлення.');
  if (a === 'l' && st.step === 'loc'){ st.loc = st.locs[Number(arg)]; if (!st.loc) return null; return _hrAfterLoc(chat, st, u); }
  if (a === 'hn' && st.kind === 'hire' && st.step === 'pib' && st.guess) return _hrHirePib(chat, st, u, st.guess);
  if (a === 'p' && st.step === 'emp') return _hrAskEmp(chat, st, Number(arg) || 0);
  if (a === 'e' && st.step === 'emp'){
    var e = _hrEmployees().filter(function(x){ return String(x.rowNum) === String(arg) && (st.found ? st.found.indexOf(x.rowNum) >= 0 : x.loc === st.loc); })[0];
    if (!e) return _hrSend(chat, '🔍 Не знайшов працівника. Напишіть, будь ласка, прізвище ще раз.');
    return _hrPickEmp(chat, tgId, st, e);
  }
  if (a === 'ap' && ((st.kind === 'vac' && st.step === 'confirm') || (st.kind === 'fire' && (st.step === 'fdoc' || st.step === 'confirm')))) return _hrSendApp(chat, st);
  if (a === 'np' && st.step === 'patr'){ if (!_hrFullNameSave(st.loc, st.emp, st.emp, u.name)) return _hrSend(chat, '🙏 Не вдалося записати. Натисніть, будь ласка, кнопку ще раз.'); return _hrAfterEmp(chat, st); }
  if (a === 'fr' && st.step === 'ftype' && HR_FIRE_TYPES[arg]){ st.ftype = arg; return _hrFireNext(chat, st); }
  if (a === 'ld' && st.kind === 'fire' && st.step === 'last' && /^\d{4}-\d\d-\d\d$/.test(arg)){ st.from = arg; return _hrFireNext(chat, st); }
  if (a === 'fd' && st.kind === 'fire' && st.step === 'confirm' && st.fd){ if (st.app){ _hrTrashFiles({app:st.app}); delete st.app; delete st.appUrl; } st.from = st.fd; return _hrFireNext(chat, st); }
  if (a === 'ed' && st.kind === 'fire' && st.step === 'confirm'){ if (st.app){ _hrTrashFiles({app:st.app}); delete st.app; delete st.appUrl; } delete st.from; delete st.ftype; return _hrFireNext(chat, st); }
  if (a === 'fj' && st.kind === 'docs' && st.step === 'flegal'){ var fl = (st.legals || [])[Number(arg)]; if (!fl) return null; st.legal = st.legalHr = fl; delete st.legals; return _hrAskForms(chat, st); }
  if (st.kind === 'docs' && (st.step === 'dpick' || st.step === 'dfile' || st.step === 'form')){
    if (a === 'dp') return _hrAskForms(chat, st);
    if (a === 'df' && st.step === 'form') return _hrSendForms(chat, st, arg);
    if (a === 'dd'){ _hrStateSet(tgId, null); return _hrDocsDone(chat, st, u); }
    if (a === 'dl') return _hrAskEmpDoc(chat, st, '');
    if (a === 'dt' && HR_EMP_DOCS[Number(arg)]){
      _hrEmpFolder(st.legalHr, st.emp);   // папка — до фото: альбом приходить кількома викликами одночасно
      st.dn = HR_EMP_DOCS[Number(arg)]; st.step = 'dfile'; _hrStateSet(tgId, st);
      return _hrSend(chat, '📎 ' + _hrE(st.emp) + '\nНадішліть, будь ласка, фото або файл — <b>' + _hrE(st.dn) + '</b>. Можна кілька.', {reply_markup:HR_DOCS_KB});
    }
  }
  if (a === 't' && st.step === 'vtype' && HR_VAC_TYPES[arg]){ st.vtype = arg; if (st.av) return _hrVacNext(chat, st); st.step = 'from'; _hrStateSet(tgId, st); return _hrAsk(chat, '📅 З якої дати відпустка? Напишіть, наприклад, 12.01.2027.'); }
  if (a === 'o' && st.step === 'pos'){
    st.pos = Number(arg) >= 0 ? (st.posList || [])[Number(arg)] : 'не внесено (уточнять кадри)'; if (!st.pos) return null;
    delete st.posList; return _hrHireNext(chat, st, u);
  }
  if (a === 'j' && st.step === 'legal'){
    st.legal = Number(arg) >= 0 ? (st.legals || [])[Number(arg)] : 'не внесено'; if (!st.legal) return null;
    delete st.legals; return _hrHireNext(chat, st, u);
  }
  if (a === 'k' && st.step === 'doc'){
    var d = HR_HIRE_DOCS[(st.docs || []).length]; if (!d || !_hrDocSkip(d, st)) return _hrSend(chat, '🙂 Цей документ обов\'язковий, без нього заявку не подати. Надішліть, будь ласка, його фото.');
    st.docs.push({n:d.n, skip:true}); return _hrNextDoc(chat, st);
  }
  if (a === 'c' && st.step === 'sickpick'){
    var r = _hrReqGet(arg); if (!r) return _hrSend(chat, '🔍 Такої заявки не знайшов. Напишіть, будь ласка, у кадри.');
    st.reqId = r.id; st.step = 'end'; _hrStateSet(tgId, st);
    return _hrAsk(chat, '🤒 № ' + _hrE(r.id) + ' ' + _hrE(r.emp) + ' з ' + _hrIsoToDmy(r.from) + '\nКоли він закінчився? Напишіть, будь ласка, дату, наприклад 12.01.2027.');
  }
  if (a === 's' && st.step === 'confirm' && (st.kind === 'fire' || st.kind === 'vac') && st.v !== HRB_VER && st.ph && st.ph.fid) return _hrReread(chat, tgId, st, u);   // прочитано минулою версією
  if (a === 's' && st.step === 'confirm'){
    if (st.kind === 'hire'){
      var miss = HR_HIRE_DOCS.filter(function(d, i){ return !_hrDocSkip(d, st) && !(st.docs[i] && st.docs[i].fid); });
      if (miss.length) return _hrSend(chat, '📎 Майже все готово. Залишилось додати: ' + _hrE(miss.map(function(d){ return d.n; }).join(', ')) + '.');
      if (st.from <= _hrToday()) return _hrSend(chat, '📅 Дата виходу вже настала, а оформити прийом треба до неї. Напишіть, будь ласка, «скасувати» й почніть заново з новою датою.');
    }
    if (st.kind === 'fire' && !(st.docs && st.docs[0] && st.docs[0].fid)) return _hrSend(chat, '📎 Не бачу заяви. Надішліть, будь ласка, її фото.');
    if (st.kind === 'hire'){ _hrHireApp(st); _hrStateSet(tgId, st); }
    if (st.kind === 'vac' && !(st.docs || []).length) st.warns = (st.warns || []).concat('⚠️ немає підписаної заяви працівника');
    var kb = _hrMenuKb(), res = _hrSubmit(st, u, tgId); _hrJ(tgId, u.name, res.ok ? 'Подано' : 'Не подано', res.ok ? res.o : st, res.ok ? '' : res.error); if (st.kind === 'hire' && res.ok) kb.inline_keyboard.unshift([{text:'🖨 Бланки особової справи: ' + st.emp, callback_data:'h|hf|' + res.id}]);
    var sm = _HR_SUM; _HR_SUM = ''; if (!res.ok) return _hrSend(chat, '🙏 Поки не вдалося подати: ' + _hrE(res.error) + '.' + (_hrNoBtn(chat) ? '\nЩоб спробувати ще раз, напишіть «надіслати». Щоб прибрати, напишіть «скасувати».' : ''));
    _hrDraftEnd(st, '✅ подано, заявка № ' + res.id + ' нижче');
    _hrStateSet(tgId, null);
    var sr = _hrSend(chat, (sm ? sm + '\n\n' : '') + '📤 Заявку <b>№ ' + _hrE(res.id) + '</b> подано' + (res.posted ? (res.fallback ? ' (⚠️ у загальну гілку — гілку не знайдено)' : '') : ' — ⚠️ у групу не опубліковано: ' + _hrE(res.postErr)) + '. ' + (st.kind === 'hire' && res.o ? '\n\n' + _hrHireStep(res.o, _hrReviewerRole(u.role) || Number(u.id) === 1).t + '\nТим часом можна підготувати бланки, кнопка нижче.' : 'Щойно кадри її розглянуть, напишу сюди.'), {reply_markup:kb});
    if (!_HR_FAKE_FILE){ _hrKindLink(res.o, true); _hrDraftUnlink(st); }   // після відповіді людині — щоб не чекала
    return sr;
  }
  return _hrSend(chat, '🙂 Це вже не актуально. Надішліть, будь ласка, нове фото.');
}
function _hrAskOpenSick(chat, tgId, u){
  var locs = _hrUserLocs(u, _hrEmployees());
  var open = _hrReqRows().filter(function(r){ return _hrKindOf(r.type) === 'sick' && !r.to && r.status !== HR_ST.NO && locs.indexOf(r.loc) >= 0; });
  if (!open.length) return _hrSend(chat, '👌 Відкритих лікарняних немає.', {reply_markup:_hrMenuKb()});
  _hrStateSet(tgId, {tg:tgId, kind:'sickc', step:'sickpick'});
  return _hrAsk(chat, '🤒 Який лікарняний закрити? Оберіть, будь ласка:', open.slice(0, 50).map(function(r){ return [{text:r.emp + ' · ' + r.loc + ' · з ' + _hrIsoToDmy(r.from), callback_data:'h|c|' + r.id}]; }));
}

// ── група: команди, рішення, причина відхилення ───────────────────────────
function _hrOnGroupMessage(msg, chat){
  var text = String(msg.text || '').trim(), from = msg.from || {};
  var cmd = /^\/(bind|topics)(@\w+)?\b/.exec(text);
  if (cmd){
    var u = _hrUserByTg(from.id);
    var reply = function(t){ return _hrSend(chat, t, msg.message_thread_id ? {message_thread_id:msg.message_thread_id} : null); };
    if (!u || !(Number(u.id) === 1 || String(u.role).toLowerCase().trim() === 'cfo')) return reply('Команда лише для CFO (прив\'язка в приваті з ботом: /start).');
    var gc = _hrApi('getChat', {chat_id:chat});
    if (!(gc && gc.ok && gc.result && gc.result.is_forum)) return reply('Увімкніть Теми в налаштуваннях групи');
    if (cmd[1] === 'bind'){ _hrSetProp('HR_GROUP_CHAT_ID', chat); }
    else if (String(_hrProp('HR_GROUP_CHAT_ID')) !== String(chat)) return reply('Ця група не прив\'язана. Спершу /bind');
    var t = _hrEnsureTopics(chat, cmd[1] === 'topics');
    return reply((cmd[1] === 'bind' ? '✅ Групу прив\'язано.\n' : '') + 'Гілки:\n' + HR_TOPIC_ORDER.map(function(k){ return '• ' + t[k].name + ' — id ' + (t[k].id || '—') + ' (' + _hrE(t[k].status) + ')'; }).join('\n'));
  }
  if (String(chat) !== String(_hrProp('HR_GROUP_CHAT_ID'))) return {ok:true, ignored:'chat'};
  if (_hrPTon() && (msg.photo || msg.document)) return _hrGroupFile(msg, chat);
  var rt = msg.reply_to_message;
  if (text && text.charAt(0) !== '/'){   // v7.747: причина — reply на запит АБО наступне повідомлення того, хто натиснув «Відхилити»
    var pend = null;
    if (rt) pend = _hrJsonProp('HRREJ_' + rt.message_id);
    if (!pend){
      var uk = 'HRREJU_' + from.id, pu = _hrJsonProp(uk);
      if (pu && _hrRejMatch(pu, chat, msg.message_thread_id, Date.now())) pend = pu;
      else if (pu && !_hrRejFresh(pu, Date.now())) _hrDelProp(uk);
    }
    if (pend){
      var rv = _hrUserByTg(from.id); if (!rv || !_hrReviewerRole(rv.role) && Number(rv.id) !== 1) return {ok:true, ignored:'not-reviewer'};
      return _hrDecide(pend.id, rv, HR_ST.NO, text.slice(0, 500), chat, msg.message_thread_id);
    }
  }
  return {ok:true, ignored:'group-text'};
}
// v7.747: запит причини діє 10 хв; «наступне повідомлення» — той самий чат і та сама гілка
var HR_REJ_TTL_MS = 10 * 60 * 1000;
function _hrJsonProp(k){ try { return JSON.parse(_hrProp(k) || 'null'); } catch(_e){ return null; } }
function _hrRejFresh(p, now){ return !!(p && p.at && now - Number(p.at) < HR_REJ_TTL_MS); }
function _hrRejMatch(p, chat, thread, now){ return _hrRejFresh(p, now) && String(p.chat) === String(chat) && String(p.thread || '') === String(thread || ''); }
// прибрати все, що стосується запиту причини заявки id: службові повідомлення в групі й ключі очікування
function _hrRejCleanup(id){
  var P = PropertiesService.getScriptProperties(), all = P.getProperties(), group = _hrProp('HR_GROUP_CHAT_ID'), gone = [];
  Object.keys(all).forEach(function(k){
    if (!/^HRREJ(Q|U)?_/.test(k)) return;
    var v = null; try { v = JSON.parse(all[k]); } catch(_e){}
    if (!v || String(v.id) !== String(id)) return;
    if (/^HRREJ_\d+$/.test(k)){ var mid = Number(k.slice(6)); if (mid && gone.indexOf(mid) < 0){ _hrApi('deleteMessage', {chat_id:v.chat || group, message_id:mid}); gone.push(mid); } }
    if (/^HRREJU_/.test(k) && Number(v.chat) > 0){ v.done = 1; _hrSetProp(k, JSON.stringify(v)); return; }   // у боті: другий, хто саме пише причину, почує «уже опрацьовано»
    _hrDelProp(k);
  });
  return gone;
}
function _hrDecide(id, rv, status, reason, chat, thread){
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return {ok:false, error:'lock'};
  var o, old = [];
  try {
    SpreadsheetApp.flush();
    var r = _hrReqGet(id); if (!r) return {ok:false, error:'нема ' + id};
    if (r.status !== HR_ST.NEW) return {ok:true, already:r.status};
    o = _hrReqObj(r);
    var patch = {'Статус':status, 'Ким опрацьовано':rv.name, 'Коли опрацьовано':_hrNow()};
    if (status === HR_ST.NO) patch['Причина відхилення'] = reason || '';
    var evd = _hrDmyToIso(o['Дата з']), kd = _hrKindOf(o['Тип']), late = status === HR_ST.OK && evd && (kd === 'hire' ? _hrToday() >= evd : kd !== 'sick' && _hrToday() > evd);
    if (late) patch['Попередження'] = [String(o['Попередження'] || ''), '⚠️ наказ датовано ' + _hrIsoToDmy(_hrToday()) + ', а подія ' + o['Дата з'] + ': наказ має бути ' + (kd === 'hire' ? 'до початку роботи' : 'не пізніше цієї дати')].filter(Boolean).join('\n');
    _hrReqSet(r.row, r.H, patch); for (var k in patch) o[k] = patch[k];
    if (status === HR_ST.OK) old = _hrReplClose(r, o, rv);
  } finally { lock.releaseLock(); }
  _hrJ(rv.tgId, rv.name, status === HR_ST.OK ? 'Прийнято' : 'Відхилено', o, reason);
  if (status === HR_ST.OK && !_HR_FAKE_FILE) _hrMaking(id, 1);   // кнопку «Сформувати» не показуємо, поки формуємо самі
  _hrRefreshGroupMsg(o);
  old.forEach(function(x){ try { _hrJ(rv.tgId, rv.name, 'Замінено', x.o, x.o['Причина відхилення']); _hrRefreshGroupMsg(x.o); _hrRejCleanup(x.o['ID']); if (!_HR_FAKE_FILE) _hrKindLink(x.o, false); } catch(_ro){ _hrLogErr('заміна заявки: ' + String(_ro && _ro.message || _ro).slice(0, 150)); } });
  try { _hrRejCleanup(id); } catch(_rc){}   // v7.747: службові запити причини — геть із гілки
  var dth = o['DirTgId'] ? _hrThX(o['DirTgId'], kd) : '';
  if (o['DirTgId']) _hrSend(o['DirTgId'], _hrVerdict(o, status, rv, reason, kd) + old.map(function(x){ return '\n🔄 Попередню заявку № ' + _hrE(x.o['ID']) + ' закрито' + (_hrDocDone(x.o) ? ', її наказ не використовуйте' : '') + '.'; }).join(''), dth ? {message_thread_id:Number(dth)} : null);
  old.forEach(function(x){ if (x.was === HR_ST.OK) _hrRegPut(x.o, 'замінено заявкою № ' + id); }); if (status === HR_ST.OK){ try { var r2 = _hrReqGet(id); if (r2) _hrLegalFix(o, r2); if (kd !== 'hire') _hrPibKeep(o['Локація'], o['Працівник'], rv.name); } catch(_pk){ _hrLogErr('ПІБ: ' + String(_pk && _pk.message || _pk).slice(0, 150)); } var rn = _hrRegPut(o); if (rn) _hrPost(kd, _hrE(rn), null, o['TgMessageId']); }
  if (status === HR_ST.NO && !_HR_FAKE_FILE) _hrKindLink(o, false);
  if (status === HR_ST.OK && !_HR_FAKE_FILE){ var dm = null; try { dm = _hrDocMake(id); } catch(_dm){ _hrLogErr('наказ: ' + String(_dm && _dm.message || _dm).slice(0, 150)); } if (!dm || dm.error === 'lock'){ _hrMaking(id, 0); _hrRefreshGroupMsg(o); } }   // v1.4: наказ — після рішення; відмова рішення не скасовує, пояснення — у картці
  try { _hrTellCfo(id, o, rv); } catch(_tc){ _hrLogErr('рішення для CFO: ' + String(_tc && _tc.message || _tc).slice(0, 150)); }
  return {ok:true, id:id, status:status};
}
function _hrVerdict(o, status, rv, reason, kd){   // відповідь тому, хто подав
  var ok = status === HR_ST.OK; return (ok ? '✅ Гарна новина: заявку <b>№ ' : '🙏 Заявку <b>№ ') + _hrE(o['ID']) + (ok ? '</b> прийнято.' : '</b> поки не прийнято.') + '\n' + _hrE(o['Тип']) + ', ' + _hrE(o['Працівник']) + '\nРозглянуто: ' + _hrE(rv.name)
    + (ok ? (kd === 'sick' ? '' : '\nНаказ підготують кадри, і я надішлю його сюди.') : (reason ? '\nПричина: ' + _hrE(reason) : '') + '\nВиправте, будь ласка, і надішліть ще раз.');
}
function _hrOneHand(o){ return !!o['Ким опрацьовано'] && _nameFoldTight(o['Ким опрацьовано']) === _nameFoldTight(o['Директор']); }   // подав і прийняв той самий
function _hrTellCfo(id, o, rv){   // чуже рішення — CFO окремим повідомленням: зміну картки Телеграм показує без сповіщення
  if (_HR_FAKE_FILE || _HR_PRIV_STUB || _HR_STUB || Number(rv.id) === 1 || String(rv.role || '').trim().toLowerCase() === 'cfo') return;
  var ids = _hrCfoTgIds(); if (!ids.length) return; var q = _hrReqGet(id); if (q) o = _hrReqObj(q);
  var ok = o['Статус'] === HR_ST.OK, w = String(o['Попередження'] || '').split('\n').filter(function(x){ return /⚠️|👀/.test(x); });
  var t = (ok ? '✅ <b>Прийнято</b>' : '❌ <b>Відхилено</b>') + ' · № ' + _hrE(o['ID']) + '\n' + _hrE(o['Тип']) + ': <b>' + _hrE(o['Працівник']) + '</b>, ' + _hrE(o['Локація']) + '\nПодано: ' + _hrE(o['Директор']) + '\nРішення: ' + _hrE(o['Ким опрацьовано'])
    + (o['Причина відхилення'] ? '\nПричина: ' + _hrE(o['Причина відхилення']) : '') + (_hrOneHand(o) ? '\n⚠️ Подала й прийняла заявку одна людина. Гляньте самі.' : '')
    + (ok && w.length ? '\n' + _hrE(w.join('\n')) : '') + (ok ? '\n📄 Наказ: ' + (_hrDocDone(o) ? '<a href="' + _hrE(o['Наказ']) + '">відкрити</a>' : '⚠️ ще немає') : '') + '\n\nПобачити все, що чекає рішення: напишіть «контроль». Хто що робив: «журнал».';
  ids.forEach(function(tg){ var th = _hrThX(tg, _hrKindOf(o['Тип'])); var x = {reply_markup:_hrReqKb(o)}; if (th) x.message_thread_id = Number(th); _hrSend(tg, t, x); });
}
function _hrUnsent(){   // чернетки в гілках бота: хто почав і на чому зупинився
  var all = PropertiesService.getScriptProperties().getProperties(), out = [];
  Object.keys(all).forEach(function(k){ var m = /^HRST_(\d+)_/.exec(k), st = null; if (!m) return; try { st = JSON.parse(all[k]); } catch(_e){}
    if (!st || !HR_KINDS[st.kind] || !HR_KINDS[st.kind].topic) return;
    out.push({who:(_hrUserByTg(m[1]) || {}).name || '—', kind:st.kind, emp:st.emp || '', loc:st.loc || '', ms:Number(st.at) || 0, at:st.at ? Utilities.formatDate(new Date(Number(st.at)), 'Europe/Kiev', 'dd.MM HH:mm') : 'час невідомий',
      wait:st.step === 'confirm' ? (st.kind === 'fire' && st.bad ? 'бот чекає виправлену заяву' : 'бот чекає підтвердження') : st.step === 'doc' || st.step === 'fdoc' ? 'бот чекає документи' : 'бот чекає відповідь'}); });
  return out.sort(function(a, b){ return a.ms - b.ms; });
}
function _hrControl(chat){   // «контроль»: що чекає рішення, де немає наказу чи підписів, що вирішено за тиждень
  var rows = _hrReqRows().map(_hrReqObj), docs = _hrSheet(HR_DOCS_SHEET, HR_DOCS_HEADER).getDataRange().getValues().slice(1), today = _hrToday(), L = [], out = [];
  var who = function(o){ return '• № ' + _hrE(o['ID']) + ' ' + _hrE(String(o['Тип']).split(' · ')[0]) + ': ' + _hrE(o['Працівник']) + ', ' + _hrE(o['Локація']); };
  var sec = function(h, a){ if (a.length) out.push('<b>' + h + '</b>\n' + a.slice(0, 10).join('\n') + (a.length > 10 ? '\n…і ще ' + (a.length - 10) : '')); };
  var is = function(st){ return rows.filter(function(o){ return String(o['Статус'] || HR_ST.NEW) === st; }); }, ok = is(HR_ST.OK);
  sec('🔴 Чекають рішення', is(HR_ST.NEW).map(function(o){ return who(o) + ' — подано ' + _hrE(o['Коли']) + ', ' + _hrE(o['Директор']); }));
  sec('✏️ Почато, але не подано', _hrUnsent().map(function(x){ return '• ' + _hrE(x.who) + ': ' + _hrE([HR_KINDS[x.kind].title.toLowerCase(), x.emp, x.loc].filter(Boolean).join(', ')) + ' — ' + x.at + ', ' + x.wait; }));
  sec('🟠 Прийнято, а наказу немає', ok.filter(function(o){ return !_hrDocDone(o); }).map(who));
  sec('🟠 Прийом: ще немає підписаних', ok.filter(function(o){ return _hrKindOf(o['Тип']) === 'hire'; }).map(function(o){
    var m = _hrSignMiss(_hrDocsHave(docs, o['Локація'], o['Працівник']), _hrDocDone(o)); return m.length ? who(o) + ', вихід ' + _hrE(o['Дата з']) + ' — ' + _hrE(m.join(', ')) : ''; }).filter(Boolean));
  sec('🗓 Рішення за 7 днів', rows.filter(function(o){ var d = _hrDmyToIso(String(o['Коли опрацьовано'] || '').slice(0, 10)); return d && _hrDays(d, today) <= 7; }).reverse().map(function(o){
    return who(o) + ' — ' + _hrE(o['Статус']) + ', ' + _hrE(o['Ким опрацьовано']) + (_hrOneHand(o) ? ' ⚠️ та сама людина й подала' : '') + (_hrDocDone(o) ? ' · <a href="' + _hrE(o['Наказ']) + '">наказ</a>' : ''); }));
  var parts = [], cur = '🔎 <b>Контроль кадрів</b>', res = null; (out.length ? out : ['✅ Усе розглянуто, нічого не чекає.']).forEach(function(x){ if (cur.length + x.length > 3500){ parts.push(cur); cur = x; } else cur += '\n\n' + x; }); parts.push(cur);   // ліміт Телеграма — 4096
  var nb = ok.filter(function(o){ return !_hrDocDone(o) && !_hrMaking(o['ID']); }).slice(0, 10).map(function(o){ return [{text:'📄 Сформувати наказ № ' + o['ID'], callback_data:'h|doc|' + o['ID']}]; });
  parts.forEach(function(x, i){ res = _hrSend(chat, x, i === parts.length - 1 && nb.length ? {reply_markup:{inline_keyboard:nb}} : null); }); return res;
}
function _hrOnCallback(cq){
  var data = String(cq.data || ''), parts = data.split('|'), msg = cq.message || {}, chat = String((msg.chat && msg.chat.id) || ''), from = cq.from || {};
  var isPriv = !!(msg.chat && msg.chat.type === 'private'), rev = isPriv && /^(ok|no|doc)$/.test(parts[1]);   // rev — кнопки картки в гілці бота
  // v7.748: answerCallbackQuery — ПЕРШИМ, до читання аркушів (у приваті паралельно з прибиранням кнопок)
  var toast = parts[0] !== 'h' || isPriv ? '' : parts[1] === 'ok' ? 'Приймаю…' : parts[1] === 'doc' ? 'Формую наказ…' : parts[1] === 'no' ? 'Напишіть причину наступним повідомленням у гілці' : '';
  var left = {inline_keyboard:((msg.reply_markup || {}).inline_keyboard || []).map(function(r){ return r.filter(function(b){ return b.url; }); }).filter(function(r){ return r.length; })};   // кнопки-посилання лишаються
  var ans = toast ? {callback_query_id:cq.id, text:toast} : {callback_query_id:cq.id};
  if (_HR_ACQ) { if (isPriv && !rev && parts[0] === 'h') _hrApi('editMessageReplyMarkup', {chat_id:chat, message_id:msg.message_id, reply_markup:left}); }   // релей уже відповів (acq=1)
  else if (isPriv && !rev && parts[0] === 'h') _hrApiAll([['answerCallbackQuery', ans], ['editMessageReplyMarkup', {chat_id:chat, message_id:msg.message_id, reply_markup:left}]]);
  else _hrApi('answerCallbackQuery', ans);
  if (parts[0] !== 'h') return {ok:true, ignored:'cb'};
  _hrPtIn(msg);
  if (isPriv && !rev){
    _hrOnPrivateCb(cq, chat, String(from.id), parts);
    return {ok:true, kind:'private-cb'};
  }
  if (!isPriv && chat !== String(_hrProp('HR_GROUP_CHAT_ID'))) return {ok:true, ignored:'chat'};
  var rv = _hrUserByTg(from.id);
  if (!rv || !(_hrReviewerRole(rv.role) || Number(rv.id) === 1)){
    _hrSend(String(from.id), '🙏 Рішення по заявках приймають лише кадри, юрист або CFO. Якщо це ви, увійдіть, будь ласка: надішліть /start.');   // спливне вже відповіли — пояснення в приват (якщо бот у нього є)
    return {ok:true, denied:true};
  }
  var id = parts[2], r = _hrReqGet(id);
  if (!r){ if (isPriv) _hrSend(chat, 'Заявка № ' + _hrE(id) + ' ще записується або її видалено. Натисніть, будь ласка, ще раз за кілька секунд.'); return {ok:true, notFound:true}; }
  if (parts[1] === 'doc'){
    var dm = _hrDocMake(id, rv), od = isPriv ? _hrReqObj(_hrReqGet(id) || r) : null;
    if (isPriv && !dm.ok) _hrSend(chat, dm.error === 'lock' ? '⏳ Зараз багато запитів. Натисніть, будь ласка, ще раз за хвилину.' : '🙏 Наказ № ' + _hrE(id) + ' поки не вдалося сформувати: ' + _hrE(dm.error));
    else if (isPriv && (dm.already || String(od['DirTgId']) !== chat)) _hrSend(chat, '✅ Наказ № ' + _hrE(id) + (dm.already ? ' уже є: ' : ' сформовано: ') + '<a href="' + _hrE(dm.url) + '">відкрити</a>');
    return dm;
  }
  if (r.status !== HR_ST.NEW){ try { _hrRefreshGroupMsg(_hrReqObj(r)); } catch(_rf){} return {ok:true, already:true}; }
  if (parts[1] === 'ok'){ if (isPriv) _hrRejDrop(chat, String(from.id)); var dc = _hrDecide(id, rv, HR_ST.OK, '', chat); if (isPriv && dc && !dc.ok) _hrSend(chat, '⏳ Зараз багато запитів. Натисніть, будь ласка, «Прийнято» ще раз за хвилину.'); return dc; }
  if (parts[1] === 'no'){
    var now = Date.now(), thr = msg.message_thread_id || '', mine = {id:id, by:rv.id, chat:chat, thread:thr, at:now};
    var prev = _hrJsonProp('HRREJQ_' + id);
    _hrSetProp('HRREJU_' + from.id, JSON.stringify(mine));   // наступне повідомлення цього користувача в гілці = причина
    if (_hrRejFresh(prev, now) && String(prev.chat) === chat){ if (prev.qmid && Number(prev.by) === Number(rv.id)){ mine.qmid = prev.qmid; _hrSetProp('HRREJU_' + from.id, JSON.stringify(mine)); } return {ok:true, ask:'already'}; }   // v7.747: один запит на заявку — повторний натиск нового не шле
    if (prev && !_hrRejFresh(prev, now)) _hrRejCleanup(id), _hrSetProp('HRREJU_' + from.id, JSON.stringify(mine));   // старий (прострочений) запит — прибрати
    var ex = {reply_markup:{force_reply:true, selective:true}, reply_to_message_id:msg.message_id, allow_sending_without_reply:true};
    if (thr) ex.message_thread_id = thr;
    var q = _hrSend(chat, '✏️ ' + _hrE(rv.name) + ', чому відхиляємо заявку № ' + _hrE(id) + '? Напишіть, будь ласка, причину наступним повідомленням, протягом 10 хвилин.' + (isPriv ? '\nЯкщо передумали, напишіть «скасувати».' : ''), ex);
    if (q && q.ok){
      mine.qmid = q.result.message_id; _hrSetProp('HRREJU_' + from.id, JSON.stringify(mine));
      _hrSetProp('HRREJ_' + q.result.message_id, JSON.stringify(mine));
      _hrSetProp('HRREJQ_' + id, JSON.stringify({id:id, by:rv.id, chat:chat, thread:thr, at:now, qmid:q.result.message_id}));
    }
    return {ok:true, ask:'reason'};
  }
  return {ok:true};
}

// ── антидубль і вебхук ────────────────────────────────────────────────────
function _hrSeen(updateId){
  if (updateId == null) return false;
  // v7.748: без ScriptLock (його тримають і банк/рахунки — чекали до 8 с); релей відповідає 200 одразу, повтори Telegram рідкісні
  var cache = CacheService.getScriptCache(), key = 'hru_' + updateId;
  if (cache.get(key)) return true; cache.put(key, '1', 21600); return false;
}
// POST exec?action=tgHrWebhook&s=<HR_WEBHOOK_SECRET> (через релей /hr)
function tgHrWebhook(e){
  try {
    var secret = _hrProp('HR_WEBHOOK_SECRET');
    if (!secret || !e || !e.parameter || String(e.parameter.s) !== secret) return {ok:false, error:'bad secret'};
    var up = {}; try { up = JSON.parse(e.postData.contents); } catch(_p){ return {ok:true, note:'no body'}; }
    if (_hrSeen(up.update_id)) return {ok:true, dup:true};
    _HR_ACQ = String(e.parameter.acq || '') === '1';
    if (up.callback_query) return _hrOnCallback(up.callback_query);
    var msg = up.message; if (!msg || !msg.chat) return {ok:true, kind:'other'};
    var chat = String(msg.chat.id);
    if (msg.migrate_to_chat_id && chat === String(_hrProp('HR_GROUP_CHAT_ID'))){ _hrSetProp('HR_GROUP_CHAT_ID', String(msg.migrate_to_chat_id)); return {ok:true, migrated:true}; }
    _hrPtIn(msg, true);
    if (msg.chat.type === 'private'){
      var tgId = String((msg.from && msg.from.id) || chat);
      if (msg.photo || msg.document) { _hrOnPrivateFile(msg, chat, tgId); return {ok:true, kind:'file'}; }
      if (msg.contact){ _hrOnContact(msg, chat, tgId); return {ok:true, kind:'contact'}; }
      if (msg.text){ _hrOnPrivateText(msg, chat, tgId); return {ok:true, kind:'text'}; }   // текст (можливо пароль) нікуди не пишемо
      return {ok:true, kind:'ignored'};
    }
    return _hrOnGroupMessage(msg, chat);
  } catch(err){
    try { _hrLogErr(String(err && err.message || err).slice(0, 300)); } catch(_l){}   // без тіла апдейту (може бути пароль)
    return {ok:false, error:'hrbot error'};
  }
}

// ── налаштування: ЗАПУСТИТИ ОДИН РАЗ у редакторі (або POST {action:'hrBotSetup'} від CFO) ───
// Потрібно: HR_BOT_TOKEN у Script Properties; релей з маршрутом /hr. URL релею береться з вебхука бота рахунків
// (…/invoice → …/hr) або з властивості HR_HOOK_URL (повний https://<worker>/hr).
function hrBotSetup(){
  var me = _hrApi('getMe', {});
  if (!me || !me.ok){ var r0 = {ok:false, error:'Telegram не приймає HR_BOT_TOKEN: ' + ((me && me.description) || '?')}; Logger.log(JSON.stringify(r0)); return r0; }
  var secret = _hrProp('HR_WEBHOOK_SECRET');
  if (!secret){ secret = 'hr_' + Utilities.getUuid().replace(/-/g, '').slice(0, 24); _hrSetProp('HR_WEBHOOK_SECRET', secret); }
  _hrSheet(HR_USERS_SHEET, HR_USERS_HEADER); _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER); _hrSheet(HR_VAC_SHEET, HR_VAC_HEADER);
  var legalCol = _hrHrLegalCol(true);
  var base = _hrProp('HR_HOOK_URL');
  if (!base){ var r1 = {ok:false, error:'URL релею не знайдено: задайте HR_HOOK_URL = https://<worker>/hr', bot:'@' + me.result.username}; Logger.log(JSON.stringify(r1)); return r1; }
  var hook = base.replace(/[?&]s=[^&]*/, '') + (base.indexOf('?') >= 0 ? '&' : '?') + 's=' + encodeURIComponent(secret);
  var sw = _hrApi('setWebhook', {url:hook, allowed_updates:['message', 'callback_query'], drop_pending_updates:false, secret_token:secret});
  _hrApi('setMyCommands', {commands:[{command:'start', description:'Прив\'язка / меню'}, {command:'menu', description:'Нова заявка'}, {command:'cancel', description:'Скасувати'}, {command:'logout', description:'Зняти прив\'язку'}], scope:{type:'all_private_chats'}});
  _hrApi('setMyCommands', {commands:[{command:'bind', description:'Прив\'язати групу (CFO)'}, {command:'topics', description:'Гілки (CFO)'}], scope:{type:'all_group_chats'}});
  var info = _hrApi('getWebhookInfo', {});
  var out = {ok:!!(sw && sw.ok), bot:'@' + me.result.username, webhook:hook.replace(secret, '***'), telegram:sw && sw.description,
    pending:info && info.result && info.result.pending_update_count, lastError:info && info.result && info.result.last_error_message || '',
    hrLegalCol:legalCol, group:_hrProp('HR_GROUP_CHAT_ID') || '(не прив\'язано — /bind у групі)', folders:_hrFolders()};
  Logger.log(JSON.stringify(out));
  return out;
}
// v7.747: POST {action:'hrPurgeRequest', id:'K-1', sweep:true|false, dryRun} (CFO) — тестова/помилкова заявка:
//   рядок із «Кадри_Заявки», картка і службові запити причини з групи; sweep — ще й усі повідомлення групи ПІСЛЯ картки
//   (до 60; гілки-теми не чіпаються). Нумерація — max(K-n)+1, тож після видалення останньої заявки номер звільняється.
//   Табель / Salary / Payment заявки не пишуть — чіпати нічого.
function _hrOrdersOf(files, id){ return (files || []).filter(function(f){ return new RegExp('^Наказ — .+_' + id + '(\\.pdf)?$').test(f.name); }); }
function hrPurgeRequest(p){
  var id = String(p.id || '').trim(); if (!/^K-\d+$/.test(id)) return {ok:false, error:'id виду K-1'};
  var r = _hrReqGet(id); if (!r) return {ok:false, error:'заявки ' + id + ' немає'};
  var o = _hrReqObj(r), chat = String(o['TgChatId'] || _hrProp('HR_GROUP_CHAT_ID') || ''), card = Number(o['TgMessageId']) || 0, thread = String(o['TgThreadId'] || '');
  var keep = {}; HR_TOPIC_ORDER.forEach(function(k){ var t = Number(_hrProp(HR_KINDS[k].topic)); if (t) keep[t] = 1; });
  var out = {ok:true, id:id, row:r.row, chat:chat, card:card, thread:thread, dryRun:!!p.dryRun, deleted:[], failed:[], sweep:[]};
  if (p.sweep && card && chat && Number(chat) < 0){
    if (p.dryRun) out.sweep = 'після картки ' + card + ' (межа визначиться пробним повідомленням)';
    else {
      var probe = _hrSend(chat, '·', thread ? {message_thread_id:Number(thread)} : null), top = probe && probe.ok ? probe.result.message_id : 0;
      if (top){ for (var m = card + 1; m <= top && m <= card + 60; m++) if (!keep[m]) out.sweep.push(m); }
    }
  }
  var cards = _hrJsonProp('HRMSG_' + id) || []; out.cards = cards.length;
  var api = 'https://www.googleapis.com/drive/v3/files', orders = !p.orders ? [] : _hrOrdersOf(_hrDrive('get', api + '?pageSize=100&fields=files(id,name,createdTime)&q=' + encodeURIComponent("trashed = false and name contains 'Наказ' and name contains '" + id + "'")).files, id); if (p.orders) out.orders = orders.map(function(f){ return f.name + ' · ' + f.createdTime; });   // v1.34.3: накази цієї заявки — у кошик, фото й бланки лишаються
  if (p.dryRun) return out;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return {ok:false, error:'lock'};
  try { var rr = _hrReqGet(id); if (rr) _hrSheet(HR_REQ_SHEET, HR_REQ_HEADER).deleteRow(rr.row); } finally { lock.releaseLock(); }
  _hrJ('', 'адміністратор', 'Заявку видалено', o); _hrRegPut(o, 'видалено');
  cards.slice(1).forEach(function(x){ _hrApi('deleteMessage', {chat_id:x[0], message_id:Number(x[1])}); }); _hrDelProp('HRMSG_' + id); _hrDelProp('HRDOC_' + id);
  out.links = _hrKindLink(o, false); out.trashed = orders.filter(function(f){ try { _hrDrive('patch', api + '/' + f.id + '?fields=id', JSON.stringify({trashed:true})); return true; } catch(_t){ out.failed.push(f.name); return false; } }).length;
  out.deleted = out.deleted.concat(_hrRejCleanup(id));
  [card].concat(out.sweep).forEach(function(m){
    if (!m || !chat || keep[m] || out.deleted.indexOf(m) >= 0) return;
    var d = _hrApi('deleteMessage', {chat_id:chat, message_id:m});
    if (d && d.ok) out.deleted.push(m); else if (/not found/i.test(String(d && d.description))) (out.alreadyGone = out.alreadyGone || []).push(m); else out.failed.push(m + ': ' + ((d && d.description) || '?'));
  });
  return out;
}
// v7.748: POST {action:'hrBotBench', tgId} (CFO) — час кроків бота: як було (без кешу) і тепер (кеш прогрітий).
//   Telegram замінено заглушкою (нічого не надсилається), крім getMe; стан діалогу користувача зберігається і відновлюється.
function hrBotBench(p){
  var _entered = Date.now(), tg = String(p.tgId || ''), P = PropertiesService.getScriptProperties();
  if (!tg){ var ids = _hrCfoTgIds(); tg = ids[0] || ''; }
  if (!tg) return {ok:false, error:'немає прив\'язаного CFO'};
  var saved = P.getProperty('HRST_' + tg), res = {};
  P.deleteProperty('HRST_' + tg);   // без поточного діалогу: «m» не викидає його файли в кошик
  var t = function(f){ var a = Date.now(); f(); return Date.now() - a; };
  var flow = function(){
    var r = {}, u, e0, loc;
    _HR_STUB = [];
    r.props = t(function(){ _hrProp('HR_BOT_TOKEN'); _hrProp('HR_GROUP_CHAT_ID'); _hrProp('HR_TOPIC_VAC'); _hrState(tg); });
    r.user = t(function(){ u = _hrUserByTg(tg); });
    r.employees = t(function(){ _hrEmployees(); });
    r.clickMenu = t(function(){ _hrOnPrivateCb({id:'0', from:{id:tg}}, tg, tg, ['h', 'm', 'vac']); });
    var st = _hrState(tg) || {}; loc = (st.locs || [st.loc])[0];
    r.clickLoc = t(function(){ if (st.step === 'loc') _hrOnPrivateCb({id:'0', from:{id:tg}}, tg, tg, ['h', 'l', '0']); });
    e0 = _hrEmployees().filter(function(e){ return e.loc === (_hrState(tg) || {}).loc; })[0];
    r.clickEmp = t(function(){ if (e0) _hrOnPrivateCb({id:'0', from:{id:tg}}, tg, tg, ['h', 'e', String(e0.rowNum)]); });
    r.reqFind = t(function(){ _hrReqGet('K-999999'); });
    r.tgCalls = _HR_STUB.length; _HR_STUB = null;
    return r;
  };
  try {
    _HR_NOCACHE = true; _HR_PROPS = null; _HR_MEMO = {};
    res.before = flow();
    P.deleteProperty('HRST_' + tg);
    _HR_NOCACHE = false; _HR_PROPS = null; _HR_MEMO = {};
    flow();                                    // прогрів кешу
    P.deleteProperty('HRST_' + tg);
    _HR_PROPS = null; _HR_MEMO = {};           // нове виконання: пам'ять порожня, CacheService теплий
    res.after = flow();
    res.telegram = {getMe:t(function(){ _hrApi('getMe', {}); })};
    var c3 = t(function(){ _hrApiAll([['getMe', {}], ['getMe', {}], ['getMe', {}]]); }), s3 = t(function(){ _hrApi('getMe', {}); _hrApi('getMe', {}); _hrApi('getMe', {}); });
    res.telegram.three_parallel = c3; res.telegram.three_serial = s3;
    res.lock = t(function(){ var l = LockService.getScriptLock(); if (l.tryLock(10000)) l.releaseLock(); });
  } finally {
    _HR_STUB = null; _HR_NOCACHE = false;
    if (saved) P.setProperty('HRST_' + tg, saved); else P.deleteProperty('HRST_' + tg);
  }
  res.start = {loadT0:_HRB_T0, enteredAt:_entered, initMs:_entered - _HRB_T0};
  return {ok:true, ms:res};
}
// POST {action:'hrBotStatus', actorId} (CFO)
// v1.20 {key, q?} — лише читання: журнал помилок, незавершені заяви (що прочитано) і чи є працівник у таблиці
function hrReadDiag(p){
  var all = PropertiesService.getScriptProperties().getProperties(), out = {ok:true, err:JSON.parse(all.HR_ERRLOG || '[]').slice(0, 12), drafts:[], emps:[]};
  Object.keys(all).forEach(function(k){ if (k.indexOf('HRST_') !== 0) return; try { var st = JSON.parse(all[k]), ph = st.ph || {}; out.drafts.push({kind:st.kind, step:st.step, who:st.who, locs:(st.locs || []).length, loc:st.loc, emp:st.emp, from:st.from, read:ph.read, ext:ph.ext, text:ph.text, re:ph.text ? (function(d){ var e = d.emps[0]; return {pib:e ? _hrNameParts(ph.text, _hrEmpName(e)) : null, full:e ? _hrFullName(e.loc, _hrEmpName(e)) : '', emps:d.emps, sure:d.sure, from:d.from, wr:d.wr, ftype:d.ftype, legal:_hrLegalByCode(ph.text, _hrCodes())}; })(_hrAppParse(ph.text, _hrEmployees(), _hrToday())) : null, docs:(st.docs || []).length}); } catch(_s){} });
  if (p.all) return {ok:true, emps:_hrEmployees().map(function(e){ return {row:e.rowNum, loc:e.loc, last:e.last, first:e.first, pos:e.pos, legal:e.legal, full:_hrFullNameFrom(p.pibRows = p.pibRows || _hrSheet(HR_PIB_SHEET, HR_PIB_HEADER).getDataRange().getValues().slice(1), e.loc, _hrEmpName(e))}; })};   // звірка ПІБ, без окладів
  if (p.q) out.emps = _hrEmployees().filter(function(e){ return _hrLev(_nameFold(e.last), _nameFold(p.q)) <= 2; });
  return out;
}
function hrBotStatus(){
  var info = _hrApi('getWebhookInfo', {}), s = _hrProp('HR_WEBHOOK_SECRET');
  var me = _hrApi('getMe', {}), g = _hrProp('HR_GROUP_CHAT_ID'), adm = null;   // v7.747: чи бачить бот звичайні повідомлення групи
  if (g && me && me.ok){ var cm = _hrApi('getChatMember', {chat_id:g, user_id:me.result.id}); if (cm && cm.ok) adm = {status:cm.result.status, canDelete:!!cm.result.can_delete_messages}; }
  var t = {}; HR_TOPIC_ORDER.forEach(function(k){ t[HR_KINDS[k].topic] = _hrProp(HR_KINDS[k].topic) || ''; });
  return {ok:true, token:!!_hrProp('HR_BOT_TOKEN'), secret:!!s, readAllGroup:!!(me && me.ok && me.result.can_read_all_group_messages), botInGroup:adm, group:_hrProp('HR_GROUP_CHAT_ID'), topics:t, folders:_hrFolders(),
    webhook:info && info.result ? {url:String(info.result.url || '').replace(s || '@@', '***'), pending:info.result.pending_update_count, lastError:info.result.last_error_message || ''} : info};
}

// v1.1 hrSelfTest {key, loc?, keep?} — 4 заявки повним сценарієм від імені CFO (відпустка → прийнято, лікарняний → закрито → відхилено,
//   прийом з 9 документами, звільнення із заявою). Приват CFO — без надсилання (текст у відповіді), група — справжні картки й правки.
//   Документи — тестові .txt у «Особові справи»/<Юрособа>/<ПІБ>. Наприкінці (без keep): hrPurgeRequest кожної заявки, решта повідомлень групи, файли й порожні тестові папки — в кошик.
function hrSelfTest(p){
  if (_hrPTon()) return {ok:false, error:'сценарій старий, на бойовому не запускати: перевірка — _backend/tests/run.js, «гілка без кнопок»'};
  var tg = _hrCfoTgIds()[0]; if (!tg) return {ok:false, error:'немає прив\'язаного CFO'};
  var P = PropertiesService.getScriptProperties(), saved = P.getProperty('HRST_' + tg), out = {ok:true, steps:[], ids:[], files:[]};
  var u = _hrUserByTg(tg), cb = function(parts){ return _hrOnPrivateCb({id:'0', from:{id:tg}}, tg, tg, ['h'].concat(parts)); };
  var tx = function(t){ return _hrOnPrivateText({text:t, message_id:0, chat:{id:tg, type:'private'}}, tg, tg); };
  var file = function(){ return _hrOnPrivateFile({photo:[{file_id:'TEST'}], message_id:0}, tg, tg); };
  var st = function(){ return _hrState(tg) || {}; }, log = function(k){ out.steps.push(k + ': ' + (st().step || 'готово')); };
  var pickLoc = function(){ var s = st(); if (s.step === 'loc'){ var i = s.locs.indexOf(loc); cb(['l', String(i >= 0 ? i : 0)]); } };
  var lastId = function(){ var rows = _hrReqRows(); return rows.length ? rows[rows.length - 1].id : ''; };
  var loc = String(p.loc || 'Позняки');
  _HR_PRIV_STUB = String(tg); _HR_FAKE_FILE = true; _HR_GROUP_SENT = []; _HR_PRIV_LOG = []; _HR_NOCACHE = true; _HR_PROPS = null; _HR_MEMO = {};
  try {
    P.deleteProperty('HRST_' + tg);
    var emps = _hrEmployees().filter(function(e){ return e.loc === loc; }).sort(function(a, b){ return _hrEmpName(a) < _hrEmpName(b) ? -1 : 1; });
    if (emps.length < 2) return {ok:false, error:'у ' + loc + ' замало працівників'};
    var e1 = emps[0], e2 = emps[1];
    // 1. відпустка
    cb(['m', 'vac']); pickLoc(); cb(['e', String(e1.rowNum)]); cb(['t', 'a']); tx('01.06.2027'); tx('05.06.2027'); log('відпустка'); cb(['s', '']); var idV = lastId(); out.ids.push(idV);
    // 2. лікарняний + закриття
    cb(['m', 'sick']); pickLoc(); cb(['e', String(e1.rowNum)]); tx('10.06.2027'); log('лікарняний'); cb(['s', '']); var idS = lastId(); out.ids.push(idS);
    cb(['m', 'sickc']); cb(['c', idS]); tx('12.06.2027'); log('закриття лікарняного');
    // 3. прийом
    cb(['m', 'hire']); pickLoc(); tx('Тестовий Кандидат Іванович'); cb(['o', '0']); cb(['j', '0']); tx('15.06.2027'); tx('18000');
    for (var d = 0; d < HR_HIRE_DOCS.length; d++){ if (_hrDocSkip(HR_HIRE_DOCS[d], st())) cb(['k', '']); else file(); }
    log('прийом'); var hst = st(); (hst.docs || []).forEach(function(x){ if (x.fid) out.files.push(x.fid); }); cb(['s', '']); var idH = lastId(); out.ids.push(idH);
    // 4. звільнення
    cb(['m', 'fire']); pickLoc(); cb(['e', String(e2.rowNum)]); cb(['fr', 'v']); tx('20.06.2027'); file(); log('звільнення'); var fst = st(); (fst.docs || []).forEach(function(x){ if (x.fid) out.files.push(x.fid); }); cb(['s', '']); var idF = lastId(); out.ids.push(idF);
    // рішення
    out.decide = [_hrDecide(idV, u, HR_ST.OK, '', ''), _hrDecide(idS, u, HR_ST.NO, 'ТЕСТ: перевірка відхилення', '')];
    out.rows = out.ids.map(function(id){ var r = _hrReqGet(id); if (!r) return {id:id, missing:true}; var o = _hrReqObj(r);
      return {id:id, type:o['Тип'], emp:o['Працівник'], from:o['Дата з'], to:o['Дата по'], days:o['Днів'], status:o['Статус'], legal:o['Юрособа'], docs:String(o['Документи'] || '').split(',').length, folder:!!o['Папка документів'], card:!!o['TgMessageId'], warn:o['Попередження']}; });
    out.root = _hrFolderUrl(_hrFolderId('files'));
  } catch(err){ out.ok = false; out.error = String(err && err.message || err).slice(0, 300); }
  finally {
    out.priv = _HR_PRIV_LOG.slice(-6); _HR_PRIV_STUB = ''; _HR_FAKE_FILE = false; _HR_PRIV_LOG = null;
    var sent = _HR_GROUP_SENT || []; _HR_GROUP_SENT = null;
    if (!p.keep){
      out.purge = out.ids.filter(Boolean).map(function(id){ var r = hrPurgeRequest({id:id}); return id + ':' + (r.ok ? 'ok' : r.error); }); _HR_J = [];   // самоперевірка в журнал не пише
      out.extraDeleted = 0; sent.forEach(function(m){ var dd = _hrApi('deleteMessage', {chat_id:m.chat, message_id:m.mid}); if (dd && dd.ok) out.extraDeleted++; });
      var keepF = _hrFolders(), parents = {};
      out.files.forEach(function(fid){ try { var f = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files/' + fid + '?fields=parents'); (f.parents || []).forEach(function(x){ parents[x] = 1; });
        _hrDrive('patch', 'https://www.googleapis.com/drive/v3/files/' + fid + '?fields=id', JSON.stringify({trashed:true})); } catch(_t){} });
      out.foldersTrashed = 0;
      var tryTrash = function(id){ if (!id || Object.keys(keepF).some(function(n){ return keepF[n] === id; })) return; var l = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files?pageSize=1&fields=files(id)&q=' + encodeURIComponent("'" + id + "' in parents and trashed = false"));
        if (l.files && l.files.length) return; var f = _hrDrive('get', 'https://www.googleapis.com/drive/v3/files/' + id + '?fields=parents');
        _hrDrive('patch', 'https://www.googleapis.com/drive/v3/files/' + id + '?fields=id', JSON.stringify({trashed:true})); out.foldersTrashed++; (f.parents || []).forEach(tryTrash); };
      Object.keys(parents).forEach(function(id){ try { tryTrash(id); } catch(_f){} });
    }
    P.deleteProperty('HRST_' + tg); if (saved) P.setProperty('HRST_' + tg, saved);
    _HR_NOCACHE = false;
  }
  return out;
}
