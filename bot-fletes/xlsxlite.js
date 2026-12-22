// @ts-nocheck
// Lector y editor liviano de .xlsx: descomprime solo las partes necesarias (no el libro completo),
// para caber en la memoria de una Edge Function.
// Recibe { inflateSync, deflateSync } de fflate.

const td = new TextDecoder(), te = new TextEncoder();

/* ── ZIP ── */
function u16(b, o) { return b[o] | (b[o + 1] << 8); }
function u32(b, o) { return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0; }
export function listarZip(b) {
  let e = b.length - 22;
  while (e >= 0 && u32(b, e) !== 0x06054b50) e--;
  if (e < 0) throw new Error('el archivo no es un .xlsx válido');
  const n = u16(b, e + 10), cdOff = u32(b, e + 16);
  const entradas = [];
  let p = cdOff;
  for (let i = 0; i < n; i++) {
    if (u32(b, p) !== 0x02014b50) throw new Error('zip dañado');
    const nl = u16(b, p + 28), xl = u16(b, p + 30), cl = u16(b, p + 32);
    entradas.push({
      flags: u16(b, p + 8), metodo: u16(b, p + 10), hora: u16(b, p + 12), fecha: u16(b, p + 14),
      crc: u32(b, p + 16), comp: u32(b, p + 20), descomp: u32(b, p + 24), local: u32(b, p + 42),
      nombre: td.decode(b.subarray(p + 46, p + 46 + nl)),
    });
    p += 46 + nl + xl + cl;
  }
  return entradas;
}
function datosComprimidos(b, en) {
  const ini = en.local + 30 + u16(b, en.local + 26) + u16(b, en.local + 28);
  return b.subarray(ini, ini + en.comp);
}
export function leerTexto(ff, b, entradas, nombre) {
  const en = entradas.find(x => x.nombre === nombre);
  if (!en) return null;
  const d = datosComprimidos(b, en);
  return td.decode(en.metodo === 0 ? d : ff.inflateSync(d));
}
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(d) { let c = 0xffffffff; for (let i = 0; i < d.length; i++) c = CRC[(c ^ d[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
// Copia el zip tal cual y reemplaza solo las partes indicadas (Map nombre → texto)
export function reescribirZip(ff, b, entradas, cambios) {
  const partes = [], cd = [];
  let off = 0;
  const w16 = (a, o, v) => { a[o] = v & 255; a[o + 1] = (v >>> 8) & 255; };
  const w32 = (a, o, v) => { a[o] = v & 255; a[o + 1] = (v >>> 8) & 255; a[o + 2] = (v >>> 16) & 255; a[o + 3] = (v >>> 24) & 255; };
  for (const en of entradas) {
    let data, crc = en.crc, comp = en.comp, descomp = en.descomp, metodo = en.metodo;
    if (cambios.has(en.nombre)) {
      const raw = te.encode(cambios.get(en.nombre));
      data = ff.deflateSync(raw, { level: 6 }); crc = crc32(raw); comp = data.length; descomp = raw.length; metodo = 8;
    } else data = datosComprimidos(b, en);
    const nb = te.encode(en.nombre);
    const lh = new Uint8Array(30 + nb.length);
    w32(lh, 0, 0x04034b50); w16(lh, 4, 20); w16(lh, 6, en.flags & ~8); w16(lh, 8, metodo); w16(lh, 10, en.hora); w16(lh, 12, en.fecha);
    w32(lh, 14, crc); w32(lh, 18, comp); w32(lh, 22, descomp); w16(lh, 26, nb.length); w16(lh, 28, 0); lh.set(nb, 30);
    const ch = new Uint8Array(46 + nb.length);
    w32(ch, 0, 0x02014b50); w16(ch, 4, 20); w16(ch, 6, 20); w16(ch, 8, en.flags & ~8); w16(ch, 10, metodo); w16(ch, 12, en.hora); w16(ch, 14, en.fecha);
    w32(ch, 16, crc); w32(ch, 20, comp); w32(ch, 24, descomp); w16(ch, 28, nb.length); w32(ch, 42, off); ch.set(nb, 46);
    partes.push(lh, data); cd.push(ch); off += lh.length + data.length;
  }
  const cdSize = cd.reduce((a, c) => a + c.length, 0);
  const eocd = new Uint8Array(22);
  w32(eocd, 0, 0x06054b50); w16(eocd, 8, cd.length); w16(eocd, 10, cd.length); w32(eocd, 12, cdSize); w32(eocd, 16, off);
  const out = new Uint8Array(off + cdSize + 22);
  let p = 0; for (const x of [...partes, ...cd, eocd]) { out.set(x, p); p += x.length; }
  return out;
}

/* ── Hojas ── */
const ent = s => s.indexOf('&') < 0 ? s : s.replace(/&(amp|lt|gt|quot|apos|#x[0-9a-fA-F]+|#\d+);/g, (m, e) =>
  e === 'amp' ? '&' : e === 'lt' ? '<' : e === 'gt' ? '>' : e === 'quot' ? '"' : e === 'apos' ? "'" :
  String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)));
const textoT = s => { let r = ''; for (const m of s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) r += m[1]; return ent(r); };
export function colNum(l) { let n = 0; for (let i = 0; i < l.length; i++) n = n * 26 + l.charCodeAt(i) - 64; return n - 1; }
export function colLetra(n) { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// Ruta interna de cada hoja (nombre → xl/worksheets/sheetN.xml)
export function rutasHojas(ff, b, entradas) {
  const wb = leerTexto(ff, b, entradas, 'xl/workbook.xml') || '';
  const rels = leerTexto(ff, b, entradas, 'xl/_rels/workbook.xml.rels') || '';
  const res = {};
  for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
    const nombre = ent((m[0].match(/name="([^"]*)"/) || [])[1] || ''), rid = (m[0].match(/r:id="([^"]+)"/) || [])[1];
    const rel = rels.match(new RegExp('<Relationship\\b[^>]*Id="' + rid + '"[^>]*>'));
    if (!rel) continue;
    const t = rel[0].match(/Target="([^"]+)"/)[1];
    res[nombre] = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
  }
  return res;
}

// Formato de número similar a SheetJS (General) y fechas m/d/yy
function numTexto(v) { const n = Number(v); if (!isFinite(n)) return v; return Number.isInteger(n) ? String(n) : String(parseFloat(n.toPrecision(11))); }
function serialFecha(v) {
  const n = Math.floor(Number(v)); const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
  return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + '/' + String(d.getUTCFullYear()).slice(-2);
}

// Devuelve { aoa, inicio } con la hoja como arreglo de filas de texto. colsFecha: índices de columnas con fechas.
export function leerHoja(ff, b, entradas, ruta, sst, colsFechaPorEncabezado) {
  const xml = leerTexto(ff, b, entradas, ruta);
  if (xml == null) return null;
  const filas = new Map(); let min = Infinity, max = 0;
  let colsFecha = null;
  for (const m of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const rn = Number((m[1].match(/\br="(\d+)"/) || [])[1]);
    const fila = [];
    if (m[2]) for (const c of m[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const ref = (c[1].match(/\br="([A-Z]+)\d+"/) || [])[1]; if (!ref) continue;
      const t = (c[1].match(/\bt="([^"]+)"/) || [])[1], cuerpo = c[2] || '';
      const v = (cuerpo.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/) || [])[1];
      let val = '';
      if (t === 's') val = v != null ? (sst[Number(v)] ?? '') : '';
      else if (t === 'inlineStr') val = textoT(cuerpo);
      else if (t === 'str') val = v != null ? ent(v) : '';
      else if (t === 'e') val = '';   // errores (#N/A) quedan vacíos, igual que en la app
      else if (t === 'b') val = v === '1' ? 'TRUE' : 'FALSE';
      else if (v != null) val = v;
      fila[colNum(ref)] = val;
    }
    for (let i = 0; i < fila.length; i++) if (fila[i] === undefined) fila[i] = '';
    filas.set(rn, fila); if (rn < min) min = rn; if (rn > max) max = rn;
  }
  if (!filas.size) return { aoa: [], inicio: 0 };
  const aoa = [];
  for (let r = min; r <= max; r++) aoa.push(filas.get(r) || []);
  // Números como texto, y columnas de fecha (según encabezado) a m/d/yy
  const hi = aoa.findIndex(f => f.some(x => colsFechaPorEncabezado.test(String(x))));
  colsFecha = hi >= 0 ? aoa[hi].map((h, j) => colsFechaPorEncabezado.test(String(h)) ? j : -1).filter(j => j >= 0) : [];
  aoa.forEach((f, i) => f.forEach((x, j) => {
    if (x === '' || !/^-?\d+(\.\d+)?(E[-+]?\d+)?$/i.test(x)) return;
    f[j] = i > hi && colsFecha.includes(j) ? serialFecha(x) : numTexto(x);
  }));
  return { aoa, inicio: min - 1 };
}

export function leerSST(ff, b, entradas) {
  const xml = leerTexto(ff, b, entradas, 'xl/sharedStrings.xml');
  if (!xml) return [];
  return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => textoT(m[1]));
}
