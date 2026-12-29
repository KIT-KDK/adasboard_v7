const dashboardOrigin = 'https://kit-kdk.github.io';
const upstream = 'https://api.join.su/wordstat/';
const periods = new Set(['PERIOD_DAILY', 'PERIOD_WEEKLY', 'PERIOD_MONTHLY']);
const dateTime = /^\d{4}-\d{2}-\d{2}T00:00:00Z$/;

export const config = {
  path: '/api/wordstat',
  rateLimit: { windowLimit: 20, windowSize: 60, aggregateBy: ['ip', 'domain'] }
};

function dynamicsQuery(query) {
  if (!query || typeof query.phrase !== 'string' || !query.phrase.trim() ||
      !periods.has(query.period) ||
      typeof query.fromDate !== 'string' || !dateTime.test(query.fromDate) ||
      typeof query.toDate !== 'string' || !dateTime.test(query.toDate) ||
      query.fromDate > query.toDate) return null;

  const { phrase, period, fromDate, toDate, regions } = query;
  const payload = { phrase: phrase.trim(), period, fromDate, toDate };
  if (regions != null) {
    if (!Array.isArray(regions) || !regions.every(id => typeof id === 'string' && /^\d+$/.test(id))) return null;
    if (regions.length) payload.regions = [...new Set(regions)];
  }
  return payload;
}

export default async function wordstat(request) {
  const origin = request.headers.get('origin');
  const serviceOrigin = new URL(request.url).origin;
  const allowed = origin === dashboardOrigin || origin === serviceOrigin;
  const headers = { 'Cache-Control': 'no-store', Vary: 'Origin' };
  if (allowed) headers['Access-Control-Allow-Origin'] = origin;
  const fail = (status, code, error) => Response.json({ ok: false, code, error }, { status, headers });

  if (!allowed) return fail(403, 'ORIGIN', 'Запросите данные из дашборда.');
  if (request.method === 'OPTIONS') {
    return new Response(null, { status: 204, headers: {
      ...headers, 'Access-Control-Allow-Methods': 'POST', 'Access-Control-Allow-Headers': 'Content-Type'
    } });
  }
  if (request.method !== 'POST') return fail(405, 'METHOD', 'Метод не поддерживается.');

  const token = process.env.WORDSTAT_API_TOKEN?.trim();
  const pin = process.env.WORDSTAT_PIN?.trim();
  if (!token || !/^\d{4}$/.test(pin || '')) {
    return fail(503, 'SETUP', 'Сервис Вордстата пока не настроен.');
  }

  let input;
  try { input = await request.json(); } catch { return fail(400, 'QUERY', 'Не удалось прочитать запрос.'); }
  if (input?.accessKey !== pin) return fail(401, 'ACCESS', 'Неверный код доступа к Вордстату.');
  const operation = input.operation;
  if (operation !== 'regions' && operation !== 'dynamics') return fail(400, 'QUERY', 'Неизвестный запрос.');

  const options = {
    method: 'GET', headers: { authorization: token },
    redirect: 'error', signal: AbortSignal.timeout(20000)
  };
  if (operation === 'dynamics') {
    const payload = dynamicsQuery(input.query);
    if (!payload) return fail(400, 'QUERY', 'Проверьте фразу, даты и коды регионов.');
    options.method = 'POST';
    options.headers['Content-Type'] = 'application/json';
    options.body = JSON.stringify(payload);
  }

  let remote;
  try { remote = await fetch(upstream + operation, options); }
  catch { return fail(502, 'NETWORK', 'Сервис не смог связаться с API Вордстата.'); }
  if (remote.status === 401 || remote.status === 403) {
    return fail(502, 'TOKEN', 'API Вордстата отклонил серверный токен.');
  }
  if (remote.status === 429) return fail(429, 'RATE', 'Лимит API — 60 запросов в минуту. Повторите через минуту.');
  const data = await remote.json().catch(() => null);
  if (remote.status === 400) {
    const message = typeof data?.message === 'string' ? data.message.replaceAll(token, '[скрыто]').slice(0, 240) : '';
    return fail(400, 'QUERY', 'API Вордстата отклонил параметры запроса.' + (message ? ' ' + message : ''));
  }
  if (!remote.ok) return fail(502, 'NETWORK', 'API Вордстата вернул HTTP ' + remote.status + '.');
  const rows = Array.isArray(data) ? data : data?.[operation === 'regions' ? 'regions' : 'results'];
  return Array.isArray(rows)
    ? Response.json({ ok: true, data: rows }, { headers })
    : fail(502, 'RESPONSE', 'API Вордстата вернул ответ неожиданного формата.');
}
