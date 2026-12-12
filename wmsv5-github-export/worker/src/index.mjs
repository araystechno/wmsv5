const API_METHODS = new Set([
  'login','logout','getSession','listData','getInventory','getStockCard',
  'saveMaster','saveUser','createPurchaseOrder','updatePurchaseOrder','cancelPurchaseOrder',
  'updateShipment','createShipment','createReceipt','completeQC','createStockOut',
  'cancelStockOut','createOpname','createAdjustment','reviewAdjustment','getDashboard','getReport'
]);

function allowedOrigins(env) {
  return String(env.ALLOWED_ORIGINS || '').split(',').map(x => x.trim()).filter(Boolean);
}
function corsHeaders(origin) {
  return {
    'Access-Control-Allow-Origin': origin,
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Max-Age': '600',
    'Vary': 'Origin'
  };
}
function jsonResponse(body, status, origin) {
  const headers = new Headers({
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store'
  });
  if (origin) for (const [key, value] of Object.entries(corsHeaders(origin))) headers.set(key, value);
  return new Response(JSON.stringify(body), { status: status || 200, headers });
}
function gasUrl(env) {
  const value = String(env.GAS_WEBAPP_URL || '').trim();
  if (!value) throw new Error('GAS_WEBAPP_URL belum dikonfigurasi.');
  const url = new URL(value);
  if (url.protocol !== 'https:' || url.hostname !== 'script.google.com' || !/^\/macros\/s\/[^/]+\/exec$/.test(url.pathname)) {
    throw new Error('GAS_WEBAPP_URL harus berupa URL deployment HTTPS /macros/s/.../exec.');
  }
  return url.toString();
}
async function callGas(env, method, args) {
  const secret = String(env.WMS_PROXY_SECRET || '');
  if (secret.length < 32) throw new Error('WMS_PROXY_SECRET belum diatur atau terlalu pendek.');
  const upstream = await fetch(gasUrl(env), {
    method: 'POST',
    redirect: 'follow',
    headers: { 'Content-Type': 'text/plain;charset=UTF-8' },
    body: JSON.stringify({ proxy_secret: secret, method, args })
  });
  const text = await upstream.text();
  let result;
  try { result = JSON.parse(text); }
  catch (_) { throw new Error('GAS mengembalikan respons non-JSON. Periksa URL dan izin deployment web app.'); }
  if (!result || result.ok !== true) {
    const error = new Error(result && result.error ? String(result.error) : 'Request backend gagal.');
    error.status = result && [400,401,404].includes(Number(result.status)) ? Number(result.status) : 400;
    throw error;
  }
  return result.result;
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const origin = request.headers.get('Origin') || '';

    if (url.pathname === '/health' && request.method === 'GET') {
      if (origin && !allowedOrigins(env).includes(origin)) return jsonResponse({ error: 'Origin tidak diizinkan.' }, 403);
      const configured = Boolean(env.GAS_WEBAPP_URL && String(env.WMS_PROXY_SECRET || '').length >= 32);
      return jsonResponse({ ok: configured, service: 'import-wms-v5-worker', backend: 'gas-sheets', note: 'Worker configuration only; this does not verify GAS connectivity.' }, configured ? 200 : 503, origin);
    }

    if (!url.pathname.startsWith('/api/pwa/')) return jsonResponse({ error: 'Not found.' }, 404, origin);
    const originList = allowedOrigins(env);
    if (!origin || !originList.includes(origin)) return jsonResponse({ error: 'Origin tidak diizinkan.' }, 403);

    if (request.method === 'OPTIONS') {
      const requestedMethod = request.headers.get('Access-Control-Request-Method');
      const requestedHeaders = String(request.headers.get('Access-Control-Request-Headers') || '')
        .split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
      if ((requestedMethod && requestedMethod.toUpperCase() !== 'POST') || requestedHeaders.some(x => x !== 'content-type')) {
        return jsonResponse({ error: 'Preflight request tidak diizinkan.' }, 403, origin);
      }
      return new Response(null, { status: 204, headers: corsHeaders(origin) });
    }
    if (request.method !== 'POST') return jsonResponse({ error: 'Method tidak diizinkan.' }, 405, origin);

    const method = decodeURIComponent(url.pathname.slice('/api/pwa/'.length));
    if (!method || method.includes('/') || !API_METHODS.has(method)) return jsonResponse({ error: 'API method tidak diizinkan.' }, 404, origin);
    const contentType = String(request.headers.get('Content-Type') || '').toLowerCase();
    if (!contentType.startsWith('application/json')) return jsonResponse({ error: 'Content-Type harus application/json.' }, 415, origin);

    try {
      const raw = await request.text();
      if (new TextEncoder().encode(raw).length > 1000000) return jsonResponse({ error: 'Request terlalu besar.' }, 413, origin);
      const body = JSON.parse(raw || '{}');
      const args = Array.isArray(body.args) ? body.args : [];
      const result = await callGas(env, method, args);
      return jsonResponse({ result }, 200, origin);
    } catch (error) {
      const status = [400,401,404].includes(Number(error.status)) ? Number(error.status) : (error instanceof SyntaxError ? 400 : 502);
      return jsonResponse({ error: error.message || 'Request gagal.' }, status, origin);
    }
  }
};
