// @ts-nocheck
// fletes-bot · Bot de Telegram para el proceso semanal de proformas de flete (La Cabaña).
// Proyecto paralelo: NO modifica la app ni guarda nada en Firebase (solo lectura).
import * as XLSX from 'npm:xlsx@0.18.5';
import { inflateSync, deflateSync } from 'npm:fflate@0.8.2';
import { createClient } from 'npm:@supabase/supabase-js@2';
import * as PDFLib from 'npm:pdf-lib@1.17.1';
import { pdfProformas, nombrePDF } from './pdf.js';
import { leerInforme, leerSupervisor, procesarSemana, resumenHTML, excelConCarguios, hojasXlsx } from './core.js';
const ff = { inflateSync, deflateSync };

const TG_TOKEN   = Deno.env.get('FLETES_BOT_TOKEN') ?? '';
const TG_SECRET  = Deno.env.get('FLETES_WEBHOOK_SECRET') ?? '';
const CHATS_OK   = (Deno.env.get('FLETES_CHAT_ID') ?? '').split(',').map(s => s.trim()).filter(Boolean);
const FB_KEY     = Deno.env.get('FB_API_KEY') ?? '';
const FB_PROJECT = Deno.env.get('FB_PROJECT') ?? 'proformafletes';
const FB_EMAIL   = Deno.env.get('FB_EMAIL') ?? '';
const FB_PASS    = Deno.env.get('FB_PASSWORD') ?? '';
const APP_URL    = Deno.env.get('APP_URL') ?? '';
const CORTE_FACT = '2026-10-01';
const TABLA = 'fletes_bot_sesion';      // resultado del último /procesar (carguíos)
const ARCHIVOS = 'fletes_bot_archivos';  // un registro por archivo recibido

const sb = createClient(Deno.env.get('SUPABASE_URL')!, Deno.env.get('SUPABASE_SERVICE_ROLE_KEY')!, { auth: { persistSession: false } });
const esc = (v: unknown) => String(v ?? '').replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]!));
const miles = (n: number) => Math.round(n).toLocaleString('es-CL');

/* ───── Telegram ───── */
async function tg(method: string, body: Record<string, unknown>) {
  const r = await fetch(`https://api.telegram.org/bot${TG_TOKEN}/${method}`, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) });
  const j = await r.json();
  if (!j.ok) console.error('telegram', method, j.description);
  return j;
}
async function enviar(chat: number, html: string, extra: Record<string, unknown> = {}) {
  // Telegram admite 4096 caracteres por mensaje: se corta por líneas
  const partes: string[] = []; let buf = '';
  for (const l of html.split('\n')) { if ((buf + l).length > 3800) { partes.push(buf); buf = ''; } buf += l + '\n'; }
  if (buf.trim()) partes.push(buf);
  for (let i = 0; i < partes.length; i++)
    await tg('sendMessage', Object.assign({ chat_id: chat, text: partes[i], parse_mode: 'HTML', disable_web_page_preview: true }, i === partes.length - 1 ? extra : {}));
}
async function enviarArchivo(chat: number, bytes: Uint8Array, nombre: string, caption: string) {
  const fd = new FormData();
  fd.append('chat_id', String(chat)); fd.append('caption', caption);
  const tipo = /\.pdf$/i.test(nombre) ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  fd.append('document', new Blob([bytes], { type: tipo }), nombre);
  const r = await fetch(`https://api.telegram.org/bot${TG_TOKEN}/sendDocument`, { method: 'POST', body: fd });
  const j = await r.json(); if (!j.ok) throw new Error(j.description);
}
async function bajarArchivo(fileId: string): Promise<Uint8Array> {
  const j = await tg('getFile', { file_id: fileId });
  if (!j.ok) throw new Error('no se pudo obtener el archivo de Telegram (máx. 20 MB)');
  const r = await fetch(`https://api.telegram.org/file/bot${TG_TOKEN}/${j.result.file_path}`);
  return new Uint8Array(await r.arrayBuffer());
}

/* ───── Firebase (solo lectura, con un usuario propio del bot) ───── */
let fbToken = '', fbVence = 0;
async function fbAuth() {
  if (fbToken && Date.now() < fbVence) return fbToken;
  if (!FB_KEY || !FB_EMAIL || !FB_PASS) throw new Error('faltan FB_API_KEY / FB_EMAIL / FB_PASSWORD en los secretos de la función');
  const r = await fetch(`https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=${FB_KEY}`, {
    method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ email: FB_EMAIL, password: FB_PASS, returnSecureToken: true }) });
  const j = await r.json();
  if (!r.ok) throw new Error('Firebase: no se pudo iniciar sesión (' + (j.error?.message ?? r.status) + ')');
  fbToken = j.idToken; fbVence = Date.now() + (Number(j.expiresIn) - 120) * 1000;
  return fbToken;
}
const BASE_DOCS = `projects/${FB_PROJECT}/databases/(default)/documents`;
function valor(v: any): any {
  if (!v) return null;
  if ('stringValue' in v) return v.stringValue;
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return Number(v.doubleValue);
  if ('booleanValue' in v) return v.booleanValue;
  if ('timestampValue' in v) return v.timestampValue;
  if ('nullValue' in v) return null;
  if ('arrayValue' in v) return (v.arrayValue.values ?? []).map(valor);
  if ('mapValue' in v) return campos(v.mapValue.fields ?? {});
  return null;
}
const campos = (f: Record<string, any>) => Object.fromEntries(Object.entries(f).map(([k, v]) => [k, valor(v)]));
const firestore = {
  async batchGet(paths: string[]) {
    const res = new Map<string, any>();
    const tok = await fbAuth();
    const uniq = [...new Set(paths)];
    for (let i = 0; i < uniq.length; i += 100) {
      const r = await fetch(`https://firestore.googleapis.com/v1/${BASE_DOCS}:batchGet`, {
        method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer ' + tok },
        body: JSON.stringify({ documents: uniq.slice(i, i + 100).map(p => `${BASE_DOCS}/${p}`) }) });
      if (r.status === 429) throw new Error('Firebase alcanzó la cuota diaria (se libera a las 05:00)');
      if (!r.ok) throw new Error('Firebase ' + r.status + ': ' + (await r.text()).slice(0, 200));
      for (const d of await r.json()) {
        if (d.found) res.set(d.found.name.split('/documents/')[1], campos(d.found.fields ?? {}));
        else if (d.missing) res.set(d.missing.split('/documents/')[1], null);
      }
    }
    return res;
  },
  async consulta(coleccion: string, campo: string, op: string, v: string | number) {
    const tok = await fbAuth();
    const r = await fetch(`https://firestore.googleapis.com/v1/${BASE_DOCS}:runQuery`, {
      method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer ' + tok },
      body: JSON.stringify({ structuredQuery: { from: [{ collectionId: coleccion }],
        where: { fieldFilter: { field: { fieldPath: campo }, op, value: typeof v === 'number' ? { integerValue: String(v) } : { stringValue: v } } } } }) });
    if (r.status === 429) throw new Error('Firebase alcanzó la cuota diaria (se libera a las 05:00)');
    if (!r.ok) throw new Error('Firebase ' + r.status);
    return (await r.json()).filter((x: any) => x.document).map((x: any) => campos(x.document.fields ?? {}));
  }
};

/* ───── Sesión (tabla propia del bot en este proyecto) ───── */
async function sesion(chat: number) {
  const [{ data: ses }, { data: arch, error }] = await Promise.all([
    sb.from(TABLA).select('carguios').eq('chat_id', chat).maybeSingle(),
    sb.from(ARCHIVOS).select('nombre,tipo,file_id,datos').eq('chat_id', chat).order('creado')]);
  if (error) throw new Error('no se pudo leer la sesión: ' + error.message);
  const inf = (arch ?? []).find((a: any) => a.tipo === 'informe');
  return {
    chat_id: chat, carguios: ses?.carguios ?? null,
    informe: inf?.datos ?? null, informe_file_id: inf?.file_id ?? null,
    supervisores: (arch ?? []).filter((a: any) => a.tipo === 'supervisor').map((a: any) => a.datos),
  };
}
async function guardarCarguios(chat: number, carguios: any) {
  const { error } = await sb.from(TABLA).upsert({ chat_id: chat, carguios, actualizado: new Date().toISOString() });
  if (error) throw new Error('no se pudo guardar la sesión: ' + error.message);
}
async function guardarArchivo(chat: number, tipo: string, nombre: string, fileId: string, datos: any) {
  if (tipo === 'informe') await sb.from(ARCHIVOS).delete().eq('chat_id', chat).eq('tipo', 'informe');
  const { error } = await sb.from(ARCHIVOS).upsert({ chat_id: chat, nombre, tipo, file_id: fileId, datos, creado: new Date().toISOString() });
  if (error) throw new Error('no se pudo guardar el archivo: ' + error.message);
  if (tipo === 'informe') await guardarCarguios(chat, null);
}

/* ───── Comandos ───── */
const AYUDA = `<b>🚛 Bot de Fletes · La Cabaña</b>

1️⃣ Envíame el <b>informe del mes</b> (Excel con hoja Base y Carguios).
2️⃣ Envíame los <b>informes de supervisores</b> (opcional, uno o varios).
3️⃣ /procesar → resumen de la semana más reciente.

/procesar 49 → otra semana
/estado → archivos cargados
/limpiar → borrar los archivos cargados
/pendientes → proformas sin N° de factura
/pdf 50 → PDF de las proformas guardadas de la semana
/pdf 10377 → PDF de una proforma

El bot solo consulta: el guardado de proformas se hace en la app.`;

async function cmdProcesar(chat: number, arg: string) {
  const s = await sesion(chat);
  if (!s.informe) return enviar(chat, 'Primero envíame el informe del mes (Excel con la hoja Base).');
  await tg('sendChatAction', { chat_id: chat, action: 'typing' });
  const r = await procesarSemana(s.informe, s.supervisores ?? [], arg || null, firestore);
  await guardarCarguios(chat, r.propuestas.length
    ? { semana: r.semana, propuestas: r.propuestas.map((g: any) => ({ num: g.num, cargador: g.cargador, mr: g.mr, fila: g.fila })) }
    : null);
  const extra = r.propuestas.length
    ? { reply_markup: { inline_keyboard: [[{ text: '📎 Excel con las líneas de carguío', callback_data: 'excel' }]] } } : {};
  await enviar(chat, resumenHTML(r, s.informe, s.supervisores ?? [], APP_URL), r.guardados ? {} : extra);
  // Lo que ya está guardado de esa semana: detalle completo si no queda nada nuevo, o un resumen breve si hay de ambos
  if (r.guardados) {
    const lista = await proformasGuardadas(r.semana, r.desdeISO);
    if (lista.length) await enviar(chat, r.proformas.length
      ? `📋 Además hay <b>${lista.length}</b> proforma(s) de la semana ${r.semana} ya guardadas (folios ${lista[0].folio} a ${lista[lista.length - 1].folio}, total $${miles(lista.reduce((t, p) => t + (p.total || 0), 0))}).`
      : guardadasHTML(lista, r.semana),
      Object.keys(extra).length ? extra : { reply_markup: { inline_keyboard: [[{ text: '📄 PDF de la semana ' + r.semana, callback_data: 'pdf:' + r.semana }]] } });
    else if (Object.keys(extra).length) await enviar(chat, '👇', extra);
  }
}

// Proformas ya guardadas en la app para una semana (incluye las mensuales que la contienen)
async function proformasGuardadas(W: number, desdeISO: string) {
  const [a, b] = await Promise.all([
    firestore.consulta('proformas', 'semana', 'EQUAL', W),
    firestore.consulta('proformas', 'semanas', 'ARRAY_CONTAINS', W)]);
  const porFolio = new Map<number, any>();
  [...a, ...b].forEach((p: any) => porFolio.set(p.folio, p));
  // El N° de semana se repite cada año: se deja solo lo de este año (fecha de referencia hasta 6 semanas antes)
  let todas = [...porFolio.values()];
  if (desdeISO) {
    const min = new Date(new Date(desdeISO).getTime() - 42 * 86400000).toISOString().slice(0, 10);
    todas = todas.filter(p => (p.fechaRef || '') >= min);
  } else {
    // Sin fecha de referencia: la semana con ese número más reciente (por fecha)
    const max = todas.reduce((m, p) => (p.fechaRef || '') > m ? p.fechaRef : m, '');
    if (max) { const min = new Date(new Date(max).getTime() - 200 * 86400000).toISOString().slice(0, 10); todas = todas.filter(p => (p.fechaRef || '') >= min); }
  }
  return todas.sort((x, y) => x.folio - y.folio);
}
function guardadasHTML(lista: any[], W: number) {
  const neto = lista.reduce((t, p) => t + (p.neto || 0), 0), total = lista.reduce((t, p) => t + (p.total || 0), 0);
  const sinFact = lista.filter(p => !p.nFactura);
  const folios = lista.map(p => p.folio);
  const L = [`<b>📋 Guardadas en la app · semana ${W}</b>`,
    `${lista.length} proforma(s) · folios ${folios[0]} a ${folios[folios.length - 1]}`,
    `Neto <b>$${miles(neto)}</b> · Total $${miles(total)}`,
    sinFact.length ? `🧾 ${sinFact.length} sin N° de factura` : '✓ Todas con N° de factura', ''];
  lista.forEach(p => L.push(`• <b>${p.folio}</b> · ${esc(p.proveedor)}${(p.semanas || []).length > 1 ? ' <i>(mensual)</i>' : ''} · $${miles(p.total || 0)} · ${p.nFactura ? 'Fact. ' + esc(p.nFactura) : '⏳ sin factura'}`));
  return L.join('\n');
}

async function cmdExcel(chat: number) {
  const s = await sesion(chat);
  if (!s.carguios?.propuestas?.length || !s.informe_file_id) return enviar(chat, 'No hay líneas de carguío nuevas. Usa /procesar primero.');
  await tg('sendChatAction', { chat_id: chat, action: 'upload_document' });
  const bytes = await bajarArchivo(s.informe_file_id);
  const out = excelConCarguios(ff, bytes, s.informe, s.carguios.propuestas);
  const nombre = String(s.informe.nombre).replace(/\.xlsx?$/i, '') + '_CON_CARGUIOS.xlsx';
  const g = s.carguios.propuestas;
  await enviarArchivo(chat, out, nombre,
    `Semana ${s.carguios.semana}: ${g.length} línea(s) de carguío CRGI00 (guías ${g[0].num} a ${g[g.length - 1].num}, provisionales hasta guardar en la app).`);
}

// Logo para los PDF: se toma de la app publicada (APP_URL), que lo trae incrustado
let logoCache: Uint8Array | null | undefined;
async function logoApp() {
  if (logoCache !== undefined) return logoCache;
  try {
    const html = await (await fetch(APP_URL)).text();
    const m = html.match(/const LOGO = 'data:image\/[a-z]+;base64,([^']+)'/);
    logoCache = m ? Uint8Array.from(atob(m[1]), c => c.charCodeAt(0)) : null;
  } catch { logoCache = null; }
  return logoCache;
}

// PDF de proformas guardadas: /pdf 50 (semana) o /pdf 10377 (folio)
async function cmdPdf(chat: number, arg: string) {
  let n = Number(arg);
  let lista: any[] = [];
  if (!arg) {
    const s = await sesion(chat);
    const sems = s.informe?.semanasArchivo ?? [];
    if (!sems.length) return enviar(chat, 'Indica la semana o el folio. Ejemplos: <code>/pdf 50</code> o <code>/pdf 10377</code>');
    n = sems[sems.length - 1];
  }
  if (!n) return enviar(chat, 'Indica la semana o el folio. Ejemplos: <code>/pdf 50</code> o <code>/pdf 10377</code>');
  await tg('sendChatAction', { chat_id: chat, action: 'upload_document' });
  const esFolio = n >= 1000;
  if (esFolio) {
    const d = await firestore.batchGet(['proformas/' + n]);
    if (d.get('proformas/' + n)) lista = [d.get('proformas/' + n)];
  } else lista = await proformasGuardadas(n, '');
  if (!lista.length) return enviar(chat, esFolio ? `No encontré la proforma ${n} en la app.` : `No hay proformas guardadas de la semana ${n}.`);
  const det = await firestore.batchGet(lista.map(p => 'proformas_detalle/' + p.folio));
  const completas = lista.map(p => Object.assign({}, p, det.get('proformas_detalle/' + p.folio) ?? {}));
  const bytes = await pdfProformas(PDFLib, completas, APP_URL ? await logoApp() : null);
  const nombre = esFolio ? nombrePDF(completas[0]) : `Proformas_Fletes_Sem${n}.pdf`;
  const total = completas.reduce((t, p) => t + (p.total || 0), 0);
  await enviarArchivo(chat, bytes, nombre, esFolio
    ? `Proforma ${n} · ${completas[0].proveedor} · $${miles(completas[0].total || 0)}`
    : `Semana ${n}: ${completas.length} proforma(s), folios ${completas[0].folio} a ${completas[completas.length - 1].folio} · Total $${miles(total)}`);
}

async function cmdPendientes(chat: number) {
  const docs = await firestore.consulta('proformas', 'fechaRef', 'GREATER_THAN_OR_EQUAL', CORTE_FACT);
  const pend = docs.filter((p: any) => !p.nFactura).sort((a: any, b: any) => a.folio - b.folio);
  if (!pend.length) return enviar(chat, '✓ No hay proformas pendientes de factura desde el 01-10-2026.');
  const tot = pend.reduce((a: number, p: any) => a + (p.total || 0), 0);
  const L = [`<b>🧾 ${pend.length} proforma(s) sin N° de factura</b> · Total $${miles(tot)}`, ''];
  pend.forEach((p: any) => L.push(`• <b>${p.folio}</b> · ${esc(p.proveedor)} · Sem ${esc(p.semanaTxt || p.semana)} · $${miles(p.total || 0)}`));
  await enviar(chat, L.join('\n'));
}

async function recibirArchivo(chat: number, doc: any) {
  const nombre = doc.file_name ?? 'archivo.xlsx';
  if (!/\.(xlsx|xls|csv)$/i.test(nombre)) return enviar(chat, 'Envíame archivos Excel (.xlsx o .xls).');
  await tg('sendChatAction', { chat_id: chat, action: 'typing' });
  const bytes = await bajarArchivo(doc.file_id);
  const nombres = hojasXlsx(ff, bytes);  // null si no es .xlsx (por ejemplo .xls)
  if (nombres && nombres.some((n: string) => n.trim().toUpperCase() === 'BASE')) {
    const inf = leerInforme(ff, bytes, nombre);
    await guardarArchivo(chat, 'informe', nombre, doc.file_id, inf);
    const sems = inf.semanasArchivo;
    await enviar(chat, `✓ <b>Informe recibido:</b> ${esc(nombre)}\n${inf.totalFilas} registros marcados, semanas ${sems[0]} a ${sems[sems.length - 1]}.` +
      `${inf.carguios ? '' : '\n⚠️ No trae la hoja Carguios: no podré consolidar carguíos.'}\n\nEnvía los informes de supervisores (opcional) o usa /procesar.`);
  } else {
    const sup = leerSupervisor(XLSX, bytes, nombre);
    await guardarArchivo(chat, 'supervisor', nombre, doc.file_id, sup);
    const s = await sesion(chat);
    await enviar(chat, `✓ <b>Informe de supervisor:</b> ${esc(nombre)} (${sup.gd.length} guías)\nTotal cargados: ${s.supervisores.length}.` +
      (s.informe ? ' Usa /procesar cuando estés listo.' : ' Falta el informe del mes.'));
  }
}

async function manejar(update: any) {
  const msg = update.message ?? update.callback_query?.message;
  const chat: number | undefined = msg?.chat?.id;
  if (!chat) return;
  if (!CHATS_OK.length) return enviar(chat, `Tu chat ID es <code>${chat}</code>. Agrégalo al secreto FLETES_CHAT_ID de la función para activar el bot.`);
  if (!CHATS_OK.includes(String(chat))) return enviar(chat, 'No autorizado.');
  try {
    if (update.callback_query) {
      await tg('answerCallbackQuery', { callback_query_id: update.callback_query.id, text: String(update.callback_query.data).startsWith('pdf') ? 'Preparando PDF…' : 'Preparando Excel…' });
      if (update.callback_query.data === 'excel') return await cmdExcel(chat);
      if (String(update.callback_query.data).startsWith('pdf:')) return await cmdPdf(chat, String(update.callback_query.data).slice(4));
      return;
    }
    if (msg.document) return await recibirArchivo(chat, msg.document);
    const [cmd, ...args] = String(msg.text ?? '').trim().split(/\s+/);
    switch (cmd.split('@')[0].toLowerCase()) {
      case '/start': case '/ayuda': case '/help': return await enviar(chat, AYUDA);
      case '/procesar': case '/semana': return await cmdProcesar(chat, args[0] ?? '');
      case '/excel': return await cmdExcel(chat);
      case '/pendientes': return await cmdPendientes(chat);
      case '/pdf': return await cmdPdf(chat, args[0] ?? '');
      case '/estado': {
        const s = await sesion(chat);
        return await enviar(chat, `<b>Informe:</b> ${s.informe ? esc(s.informe.nombre) : '—'}\n<b>Supervisores:</b> ${(s.supervisores ?? []).map((x: any) => esc(x.nombre)).join(', ') || '—'}`);
      }
      case '/limpiar':
        await sb.from(TABLA).delete().eq('chat_id', chat);
        await sb.from(ARCHIVOS).delete().eq('chat_id', chat);
        return await enviar(chat, '🧹 Archivos borrados. Envíame el informe del mes para empezar.');
      default: return await enviar(chat, AYUDA);
    }
  } catch (e) {
    console.error(e);
    await enviar(chat, '⚠️ ' + esc((e as Error).message));
  }
}

let cola: Promise<unknown> = Promise.resolve();
Deno.serve(async (req) => {
  const url = new URL(req.url);
  // Configuración única: GET ...?setup=<FLETES_WEBHOOK_SECRET> registra el webhook y los comandos
  if (req.method === 'GET' && url.searchParams.get('setup')) {
    if (!TG_SECRET || url.searchParams.get('setup') !== TG_SECRET) return new Response('No autorizado', { status: 401 });
    const hook = `${Deno.env.get('SUPABASE_URL')}/functions/v1/fletes-bot`;
    const a = await tg('setWebhook', { url: hook, secret_token: TG_SECRET, allowed_updates: ['message', 'callback_query'], drop_pending_updates: true });
    const b = await tg('setMyCommands', { commands: [
      { command: 'procesar', description: 'Resumen de la semana (o /procesar 49)' },
      { command: 'pendientes', description: 'Proformas sin N° de factura' },
      { command: 'pdf', description: 'PDF de proformas guardadas (/pdf 50 o /pdf 10377)' },
      { command: 'estado', description: 'Archivos cargados' },
      { command: 'limpiar', description: 'Borrar archivos cargados' },
      { command: 'ayuda', description: 'Cómo usar el bot' } ] });
    return new Response(`Webhook: ${a.ok ? 'OK' : a.description}\nComandos: ${b.ok ? 'OK' : b.description}`);
  }
  if (req.method !== 'POST') return new Response('fletes-bot');
  if (!TG_SECRET || req.headers.get('x-telegram-bot-api-secret-token') !== TG_SECRET) return new Response('No autorizado', { status: 401 });
  const update = await req.json();
  // Se responde de inmediato a Telegram y el trabajo sigue en segundo plano
  // Un mensaje a la vez: si llegan varios Excel juntos se procesan en fila (no en paralelo)
  cola = cola.then(() => manejar(update)).catch(e => console.error(e));
  // @ts-ignore EdgeRuntime existe en Supabase
  EdgeRuntime.waitUntil(cola);
  return new Response('ok');
});
