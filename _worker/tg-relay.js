/**
 * m.kids · Telegram → Apps Script РЕЛЕЙ (Cloudflare Worker)
 * ═════════════════════════════════════════════════════════
 * НАВІЩО. Apps Script web app на POST відповідає 302-редіректом на
 * script.googleusercontent.com. Telegram за редіректами НЕ йде: він бачить
 * «Wrong response from the webhook: 302 Found», вважає доставку невдалою і
 * ретраїть той самий апдейт. Саме це показав getWebhookInfo бота рахунків
 * 22.09.2026. Воркер приймає POST від Telegram, ходить на exec САМ (fetch
 * слідує редіректу) і повертає Telegram чистий 200.
 *
 * ШВИДКА ВІДПОВІДЬ. Telegram чекає відповідь ~60 c, а холодний Apps Script
 * буває повільним. Тому воркер відповідає 200 ОДРАЗУ, а запит до exec
 * доопрацьовує у waitUntil — апдейт не ретраїться і не губиться.
 *
 * МАРШРУТИ (шлях вибирає бота, секрет у query лишається як є):
 *   POST /invoice?s=<INVOICE_WEBHOOK_SECRET>  → exec?action=tgInvoiceWebhook&s=…
 *   POST /leads?s=<TG_WEBHOOK_SECRET>         → exec?action=tgWebhook&s=…
 *   POST /hr?s=<HR_WEBHOOK_SECRET>            → exec?action=tgHrWebhook&s=…   (v7.746 бот «Кадри»)
 *
 * ЗМІННІ (Cloudflare → Worker → Settings → Variables):
 *   EXEC_URL — https://script.google.com/macros/s/<deployment-id>/exec
 *   HR_EXEC_URL — exec окремого проєкту бота «Кадри» (v7.749; маршрут /hr). Без неї /hr іде на EXEC_URL.
 *
 * ДЕПЛОЙ: Cloudflare dashboard → Workers & Pages → Create → Worker →
 * вставити цей файл → Deploy. URL виду https://<name>.<subdomain>.workers.dev.
 * Далі в Apps Script:
 *   POST {action:'tgInvoiceSetWebhook', hookUrl:'https://<worker>/invoice?s=<секрет>'}
 * Секрет — той самий INVOICE_WEBHOOK_SECRET зі Script Properties.
 */

const ROUTES = {
  '/invoice': 'tgInvoiceWebhook',   // бот рахунків
  '/leads':   'tgWebhook',          // бот лідів
  '/hr':      'tgHrWebhook',        // v7.746 бот «m.kids Кадри» (секрет HR_WEBHOOK_SECRET)
};

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    if (request.method === 'GET') {
      // Проба живучості: /health → 200. Нічого не проксює.
      return new Response(url.pathname === '/health' ? 'ok' : 'm.kids tg relay', { status: 200 });
    }
    if (request.method !== 'POST') return new Response('method not allowed', { status: 405 });

    const action = ROUTES[url.pathname];
    if (!action) return new Response('unknown route', { status: 404 });
    // v7.749: бот «Кадри» — окремий проєкт Apps Script (змінна HR_EXEC_URL); /invoice і /leads — як і раніше EXEC_URL (CRM)
    const execUrl = action === 'tgHrWebhook' && env.HR_EXEC_URL ? env.HR_EXEC_URL : env.EXEC_URL;
    if (!execUrl) return new Response('EXEC_URL not configured', { status: 500 });

    // Тіло читаємо ТУТ: після повернення відповіді стрім запиту вже недоступний.
    const body = await request.text();
    // Секрет: з query (?s=…) або із заголовка, який Telegram шле сам — ми передаємо
    // його в setWebhook як secret_token. Заголовок рятує, коли вебхук зареєстрували
    // без ?s= : Apps Script звіряє саме e.parameter.s і без нього відповідає
    // «bad secret», мовчки відкидаючи апдейт (доставка при цьому виглядає успішною).
    const secret = url.searchParams.get('s')
      || request.headers.get('x-telegram-bot-api-secret-token')
      || '';
    // v7.748 бот «Кадри»: Apps Script стартує 7–10 с, тому миттєву реакцію даємо тут — методом Bot API у ВІДПОВІДІ на вебхук
    //   (токен не потрібен): кнопка → answerCallbackQuery (знімає «годинник»), текст у приваті → «друкує…». Бекенд тоді не відповідає вдруге (acq=1).
    let instant = null;
    if (action === 'tgHrWebhook') instant = hrInstant(body);
    const target = `${execUrl}?action=${action}&s=${encodeURIComponent(secret)}` + (instant && instant.method === 'answerCallbackQuery' ? '&acq=1' : '');

    // Telegram отримує 200 негайно; Apps Script доопрацьовує у фоні.
    // v7.616: збій exec більше не ковтаємо мовчки — статус і текст ідуть у лог воркера
    //   (Cloudflare → Workers → <воркер> → Logs / `wrangler tail`). Відповідь Telegram і далі 200 (без ретраїв).
    ctx.waitUntil(
      fetch(target, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body,
        redirect: 'follow',          // ← те, чого не вміє Telegram
      }).then(async (r) => {
        const text = await r.text().catch(() => '');
        // Apps Script на помилку відповідає 200 з {"ok":false,…} (напр. «bad secret») — теж у лог
        if (!r.ok || /"ok"\s*:\s*false/.test(text)) {
          console.error(JSON.stringify({ relay: action, status: r.status, body: text.slice(0, 500) }));
        }
      }).catch((e) => {
        console.error(JSON.stringify({ relay: action, status: 'fetch-failed', error: String(e && e.message || e) }));
      })
    );

    if (instant) return new Response(JSON.stringify(instant), { status: 200, headers: { 'Content-Type': 'application/json' } });
    return new Response('ok', { status: 200 });
  },
};

// v7.748: миттєва відповідь Telegram для бота «Кадри» (тексти — як у бекенді _hrOnCallback)
export function hrInstant(body) {
  let up; try { up = JSON.parse(body); } catch (_) { return null; }
  const cq = up && up.callback_query;
  if (cq && cq.id) {
    const parts = String(cq.data || '').split('|'), priv = cq.message && cq.message.chat && cq.message.chat.type === 'private';
    const text = parts[0] !== 'h' || priv ? '' : parts[1] === 'ok' ? 'Приймаю…' : parts[1] === 'no' ? 'Напишіть причину наступним повідомленням у гілці' : '';
    return text ? { method: 'answerCallbackQuery', callback_query_id: cq.id, text } : { method: 'answerCallbackQuery', callback_query_id: cq.id };
  }
  const m = up && up.message;
  if (m && m.chat && m.chat.type === 'private' && (m.text || m.photo || m.document)) return { method: 'sendChatAction', chat_id: m.chat.id, action: 'typing' };
  return null;
}
