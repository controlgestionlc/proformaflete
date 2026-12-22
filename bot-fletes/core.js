// @ts-nocheck
import { listarZip, leerTexto, reescribirZip, rutasHojas, leerHoja, leerSST, colLetra } from './xlsxlite.js';
// Núcleo de cálculo del bot de fletes. Misma lógica que la app Proformas Fletes (index.html):
// las funciones marcadas como "copiadas" se extraen tal cual de la app para que los resultados coincidan.
export const IVA = 0.19;
export const MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
export const PATENTE_CARGUIO = 'CRGI00';
const CARGADOR_PROPIO = /LA\s*CABA[ÑN]A/i;
let semanaRangos = {};
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

/* ───── Funciones copiadas de la app ───── */
function str(v) { if (v === null || v === undefined) return ''; if (typeof v === 'number' && isNaN(v)) return ''; return String(v).trim(); }

function num_(v) { const n = parseFloat(String(v).replace(/[^\d.\-]/g, '')); return isNaN(n) ? 0 : n; }

function normNum(v) { return str(v).replace(/\.0+$/, '').replace(/\D/g, '').replace(/^0+/, ''); }

function fmtMiles(n) { if (!n && n !== 0) return '—'; return Math.round(n).toLocaleString('es-CL'); }

function fmtD2(n) { if (n === undefined || n === null) return '—'; return Number(n).toLocaleString('es-CL', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }

function fmtSD(n) { if (!n && n !== 0) return '—'; return Math.round(n).toLocaleString('es-CL'); }

function fmtFecha(d) { return String(d.getDate()).padStart(2, '0') + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + d.getFullYear(); }

function hashClave(s) {
  const h = seed => {
    let h1 = 0xdeadbeef ^ seed, h2 = 0x41c6ce57 ^ seed;
    for (let i = 0; i < s.length; i++) { const ch = s.charCodeAt(i); h1 = Math.imul(h1 ^ ch, 2654435761); h2 = Math.imul(h2 ^ ch, 1597334677); }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (h2 >>> 0).toString(16).padStart(8, '0') + (h1 >>> 0).toString(16).padStart(8, '0');
  };
  return h(1) + h(2);
}

function claveRegistro(r) {
  const norm = v => str(v).toUpperCase().replace(/\s+/g, ' ');
  const gd = norm(r['NºG/D']);
  const partes = [norm(r['PROVEEDOR']), gd, norm(r['NºGMM']), norm(r['CONCEPTO']), norm(r['UM'])];
  if (!gd) partes.push(norm(r['Fecha Ing']), norm(r['GLOSA']), norm(r['DESDE-HASTA']), norm(r['MR Recep.']), norm(r['Camión/ Carro']));
  return hashClave(partes.join('|'));
}

function parseFechaFlexible(s) {
  if (!s) return null;
  s = String(s).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) {
    const a = +m[1], b = +m[2], y = +m[3];
    if (a > 12) return new Date(y, b - 1, a);
    if (b > 12) return new Date(y, a - 1, b);
    return new Date(y, b - 1, a);
  }
  m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function lunesDe(d) {
  const dow = d.getDay();
  const l = new Date(d); l.setDate(d.getDate() + ((dow === 0) ? -6 : 1 - dow));
  return l;
}

function fmtRango(sem) {
  const r = semanaRangos[sem];
  if (!r) return '';
  const lunes = lunesDe(new Date(r.desde));
  const domingo = new Date(lunes); domingo.setDate(lunes.getDate() + 6);
  return 'del ' + fmtFecha(lunes) + ' al ' + fmtFecha(domingo);
}

function isoFecha(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }

function resumirSemanas(lista) {
  const out = [];
  for (let i = 0; i < lista.length; i++) {
    let j = i;
    while (j + 1 < lista.length && (lista[j + 1] === lista[j] + 1 || (lista[j] >= 52 && lista[j + 1] === 1))) j++;
    out.push(i === j ? String(lista[i]) : lista[i] + '-' + lista[j]); i = j;
  }
  return out.join(', ');
}

function resumirFolios(lista) {
  const a = [...new Set(lista)].sort((x, y) => x - y), out = [];
  for (let i = 0; i < a.length; i++) {
    let j = i; while (j + 1 < a.length && a[j + 1] === a[j] + 1) j++;
    out.push(i === j ? String(a[i]) : a[i] + '-' + a[j]); i = j;
  }
  return out.join(', ');
}

function construirProforma(rows, fecha, mesDefault) {
  const rowsFlete   = rows.filter(r => str(r['CONCEPTO']).toUpperCase() !== 'CARGUIO');
  const rowsCarguio = rows.filter(r => str(r['CONCEPTO']).toUpperCase() === 'CARGUIO');
  const r0 = rowsFlete.length ? rowsFlete[0] : rows[0];
  const semNum = Number(r0['SEMANA']);

  // Líneas FLETE: GLOSA + precio efectivo
  const gmap = {};
  rowsFlete.forEach(r => {
    const glosaBase = str(r['GLOSA']) || str(r['DESDE-HASTA']) || '—';
    const cargui = str(r['CARGUIO']).toUpperCase();
    const esCargui = cargui === 'SI' || cargui === 'S';
    const vFlete = num_(r['VALOR FLETE']), vCargui = num_(r['VALOR CARGUI']);
    const cant = num_(r['MR Recep.']);
    const um = str(r['UM']);
    const precioEfectivo = esCargui ? (vFlete + vCargui) : vFlete;
    const g = glosaBase + '||' + precioEfectivo;
    const neto = precioEfectivo * cant, iva = neto * IVA;
    if (!gmap[g]) gmap[g] = { glosa: glosaBase, um, vFlete, vCargui, esCargui, cant: 0, neto: 0, iva: 0, total: 0 };
    gmap[g].cant += cant; gmap[g].neto += neto; gmap[g].iva += iva; gmap[g].total += neto + iva;
  });
  // Líneas CARGUIO: GLOSA + VALOR CARGUI + DESDE-HASTA
  const cgmap = {};
  rowsCarguio.forEach(r => {
    const glosaBase = str(r['GLOSA']) || 'CARGUÍO';
    const desdeHasta = str(r['DESDE-HASTA']);
    const um = str(r['UM']) || 'CARGUÍO';
    const cant = num_(r['MR Recep.']);
    const vF = num_(r['VALOR FLETE']), vC = num_(r['VALOR CARGUI']);
    const g = glosaBase + '||' + vC + '||' + desdeHasta;
    const neto = vC * cant, iva = neto * IVA;
    if (!cgmap[g]) cgmap[g] = { glosa: glosaBase, um, vFlete: vF, vCargui: vC, esCargui: true, cant: 0, neto: 0, iva: 0, total: 0 };
    cgmap[g].cant += cant; cgmap[g].neto += neto; cgmap[g].iva += iva; cgmap[g].total += neto + iva;
  });
  const lineas = [...Object.values(gmap), ...Object.values(cgmap)];

  const guiasDetalle = rows.filter(r => str(r['NºG/D'])).map(r => {
    const pfCol = num_(r['PRECIO FLETE']);
    const vF = num_(r['VALOR FLETE']), vC = num_(r['VALOR CARGUI']);
    const cf = str(r['CARGUIO']).toUpperCase();
    const precioCalc = (cf === 'SI' || cf === 'S') ? (vF + vC) : vF;
    return {
      fecha: str(r['Fecha Ing']), numGD: str(r['NºG/D']), gmm: str(r['NºGMM']),
      patente: str(r['Camión/ Carro']) || str(r['PATENTE']) || str(r['Patente']),
      eepp: str(r['EE/PP']), cant: num_(r['MR Recep.']), um: str(r['UM']),
      rol: str(r['Rol Predio']) || str(r['ROL']),
      origen: str(r['Rol Predio']) || str(r['ROL']) || '',
      destino: str(r['Nombre Destino']) || str(r['DESTINO']) || str(r['Destino']) || '',
      precioFlete: pfCol > 0 ? pfCol : precioCalc,
      desdeHasta: str(r['DESDE-HASTA']),
      semana: Number(r['SEMANA']) || 0
    };
  }).sort((a, b) => {
    const fa = parseFechaFlexible(a.fecha), fb = parseFechaFlexible(b.fecha);
    if (fa && fb && fa.getTime() !== fb.getTime()) return fa - fb;
    return String(a.numGD).localeCompare(String(b.numGD), undefined, { numeric: true });
  });

  // Semanas incluidas (una en la proforma semanal, varias en la mensual), ordenadas por fecha
  const ordSem = n => semanaRangos[n] ? semanaRangos[n].desde.getTime() : n;
  const semanas = [...new Set(rows.map(r => Number(r['SEMANA'])).filter(n => n > 0))].sort((a, b) => ordSem(a) - ordSem(b));
  if (!semanas.length) semanas.push(semNum || 0);
  const rgIni = semanaRangos[semanas[0]], rgFin = semanaRangos[semanas[semanas.length - 1]];
  let mesPf = mesDefault, fechaRef = '', fechaHasta = '', semanaRango = fmtRango(semanas[0]);
  if (rgIni && rgFin) {
    const lunes = lunesDe(new Date(rgIni.desde));
    const dom = lunesDe(new Date(rgFin.desde)); dom.setDate(dom.getDate() + 6);
    mesPf = MESES[lunes.getMonth()].toUpperCase() + ' ' + lunes.getFullYear();
    fechaRef = isoFecha(lunes); fechaHasta = isoFecha(dom);
    semanaRango = 'del ' + fmtFecha(lunes) + ' al ' + fmtFecha(dom);
  }

  return {
    num: 0,
    proveedor: str(r0['PROVEEDOR']),
    concepto:  str(r0['CONCEPTO']),
    semana: semanas[0],
    semanas,
    semanaTxt: semanas.length > 1 ? resumirSemanas(semanas) : String(semanas[0]),
    semanaRango,
    razon: str(r0['RAZON SOCIAL']), rut: str(r0['RUT']), dir: str(r0['DIRECCION']),
    comuna: str(r0['COMUNA']), tel: str(r0['TELEFONO']), giro: str(r0['GIRO']), email: str(r0['E-MAIL']),
    guias: [...new Set(rows.map(r => str(r['NºG/D'])).filter(Boolean))].join(', '),
    guiasDetalle, lineas,
    neto:  lineas.reduce((a, l) => a + l.neto, 0),
    iva:   lineas.reduce((a, l) => a + l.iva, 0),
    total: lineas.reduce((a, l) => a + l.total, 0),
    fecha, mes: mesPf, fechaRef, fechaHasta,
    rowKeys: [...new Set([...rows.map(r => r._key), ...rows.flatMap(r => r._cKeys || [])])],
    _rows: rows
  };
}
/* ───── Lectura del informe (hoja Base + hoja Carguios) ───── */
const KEEP = ['NºGMM','Fecha Ing','NºG/D','Camión/ Carro','EE/PP','MR Recep.','Comuna Ctto.','Nombre Destino','Rol Predio','Descrip. Predio',
  'PREDIO 2','DESTINO2','DESDE-HASTA','VALOR FLETE','VALOR CARGUI','PRECIO FLETE','CARGUIO','CONCEPTO','UM','GLOSA','PROVEEDOR',
  'RAZON SOCIAL','RUT','DIRECCION','COMUNA','TELEFONO','GIRO','E-MAIL','SEMANA','PROFORMA','N° PROF'];

// Nombres de hojas de un .xlsx sin descomprimir el libro (null si no es .xlsx)
export function hojasXlsx(ff, bytes) {
  try { return Object.keys(rutasHojas(ff, bytes, listarZip(bytes))); } catch { return null; }
}

// ff = { inflateSync, deflateSync } de fflate. Solo se descomprimen las hojas Base y Carguios.
export function leerInforme(ff, bytes, nombre) {
  const entradas = listarZip(bytes);
  const rutas = rutasHojas(ff, bytes, entradas), nombres = Object.keys(rutas);
  const hojaBase = nombres.find(n => n.trim().toUpperCase() === 'BASE') || nombres[0];
  const hojaCarg = nombres.find(n => /^CARGU?IOS?$/i.test(n.trim()));
  const sst = leerSST(ff, bytes, entradas);
  const base = leerHoja(ff, bytes, entradas, rutas[hojaBase], sst, /^Fecha Ing$/i);
  const aoa = base.aoa;
  if (aoa.slice(0, 5).some(r => r.some(c => /NUM_GUIA|FCH_RECEPCION|NOMBRE_SERIE_C/.test(String(c)))))
    throw new Error('es el detalle crudo de Arauco; primero pásalo al Formato Informe Guías');
  let hdrIdx = -1;
  for (let i = 0; i < Math.min(aoa.length, 5); i++)
    if (aoa[i].some(c => String(c).trim().toUpperCase().includes('GMM') || String(c).trim() === 'N° PROF')) { hdrIdx = i; break; }
  if (hdrIdx < 0) throw new Error('no se encontró el encabezado de la base en la hoja "' + hojaBase + '"');
  const hdrs = aoa[hdrIdx].map(h => String(h).trim());
  const faltan = ['PROVEEDOR', 'SEMANA', 'CONCEPTO', 'VALOR FLETE', 'MR Recep.', 'NºG/D'].filter(c => !hdrs.some(h => h.toUpperCase() === c.toUpperCase()));
  if (faltan.length) throw new Error(hdrs.includes('Nombre Transp.') ? 'es la exportación cruda de CMPC; primero pásala al Formato Informe Guías' : 'faltan columnas del formato: ' + faltan.join(', '));
  const curada = hdrs.some(h => h.toUpperCase() === 'PROFORMA');
  const rows = [];
  for (let i = hdrIdx + 1; i < aoa.length; i++) {
    const row = aoa[i];
    if (row.every(c => c === '' || c === null || c === undefined)) continue;
    const obj = {};
    hdrs.forEach((h, j) => { if (KEEP.includes(h)) obj[h] = row[j] ?? ''; });
    // EE/PP es un código de 4 dígitos (formato 0000 en el Excel)
    if (/^\d{1,3}$/.test(str(obj['EE/PP']))) obj['EE/PP'] = str(obj['EE/PP']).padStart(4, '0');
    if (curada && str(obj['PROFORMA']).toUpperCase() !== 'SI') continue;
    obj._idx = i; obj._key = claveRegistro(obj);
    rows.push(obj);
  }
  if (!rows.length) throw new Error('no se encontraron registros válidos');
  // Para no guardar todo el año: se conservan las últimas 8 semanas (más las líneas CRGI00 y la última fila de carguío,
  // que sirven para el correlativo y como plantilla del Excel)
  calcularRangosSemana(rows);
  const sems = semanasDelArchivo(rows), ult = new Set(sems.slice(-8).map(String));
  const plantilla = rows.filter(r => str(r['CONCEPTO']).toUpperCase() === 'CARGUIO').pop();
  const recientes = rows.filter(r => ult.has(str(r['SEMANA'])) || str(r['Camión/ Carro']).toUpperCase() === PATENTE_CARGUIO || r === plantilla);
  // Hoja Carguios: quién cargó cada guía
  let carguios = null;
  if (hojaCarg) {
    const ca = leerHoja(ff, bytes, entradas, rutas[hojaCarg], sst, /^Fecha Ing$/i).aoa;
    const hi = ca.findIndex(r => r.some(c => /GMM/i.test(String(c))));
    if (hi >= 0) {
      const h = ca[hi].map(c => String(c).trim().toUpperCase());
      const cGMM = h.findIndex(x => /GMM/.test(x)), cGD = h.findIndex(x => /G\/D/.test(x));
      const cCarg = h.findIndex(x => /^CARGU?I?O$/.test(x) || x === 'CARGIO' || x === 'CARGADOR');
      if (cCarg >= 0) {
        carguios = {};
        for (let i = hi + 1; i < ca.length; i++) {
          const r = ca[i], c = str(r[cCarg]);
          if (cGMM >= 0 && normNum(r[cGMM])) carguios['M' + normNum(r[cGMM])] = c;
          if (cGD >= 0 && normNum(r[cGD])) carguios['G' + normNum(r[cGD])] = c;
        }
      }
    }
  }
  return { nombre, hojaBase, inicioFila: base.inicio, hdrs, curada, rows: recientes, totalFilas: rows.length, semanasArchivo: sems, carguios };
}

/* ───── Lectura de un informe de supervisor ───── */
export function leerSupervisor(XLSX, bytes, nombre) {
  const wb = XLSX.read(bytes, { type: 'array', cellDates: true, dense: true, cellFormula: false, cellHTML: false });
  const filas = [];
  let hallado = false, esBase = false;
  const esGD  = h => /G\s*\/\s*D|GU[IÍ]A|DESPACHO/i.test(h) && !/FECHA|TIPO/i.test(h);
  const esGMM = h => /GMM/i.test(h);
  wb.SheetNames.forEach(sn => {
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
    let hi = -1;
    for (let i = 0; i < Math.min(aoa.length, 15); i++) if (aoa[i].some(c => esGD(String(c)) || esGMM(String(c)))) { hi = i; break; }
    if (hi < 0) return;
    hallado = true;
    const hdr = aoa[hi].map(c => String(c).trim());
    if (hdr.includes('MR Recep.') && hdr.some(h => h.toUpperCase() === 'PROVEEDOR') && hdr.some(h => /VALOR FLETE/i.test(h))) { esBase = true; return; }
    const cGD = hdr.map((h, j) => esGD(h) && !esGMM(h) ? j : -1).filter(j => j >= 0);
    const cGMM = hdr.map((h, j) => esGMM(h) ? j : -1).filter(j => j >= 0);
    for (let i = hi + 1; i < aoa.length; i++) {
      const gds = cGD.map(j => normNum(aoa[i][j])).filter(Boolean), gmms = cGMM.map(j => normNum(aoa[i][j])).filter(Boolean);
      if (gds.length || gmms.length) filas.push({ gds, gmms });
    }
  });
  if (esBase) throw new Error('parece ser la base de recepciones, no un informe de supervisor');
  if (!hallado || !filas.length) throw new Error('no se encontró una columna de guía (G/D, Guía) ni GMM con datos');
  return { nombre, gd: [...new Set(filas.flatMap(f => f.gds))], gmm: [...new Set(filas.flatMap(f => f.gmms))] };
}

/* ───── Rango de semanas (lunes más frecuente, igual que la app) ───── */
function calcularRangosSemana(rows) {
  const conteo = {};
  rows.forEach(r => {
    const sem = Number(r['SEMANA']); if (!sem) return;
    const d = parseFechaFlexible(str(r['Fecha Ing'])); if (!d) return;
    const k = isoFecha(lunesDe(d));
    (conteo[sem] = conteo[sem] || {})[k] = (conteo[sem][k] || 0) + 1;
  });
  semanaRangos = {};
  Object.entries(conteo).forEach(([sem, m]) => {
    const lunes = Object.entries(m).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))[0][0];
    const [y, mo, d] = lunes.split('-').map(Number);
    semanaRangos[sem] = { desde: new Date(y, mo - 1, d), hasta: new Date(y, mo - 1, d + 6) };
  });
}
function semanasDelArchivo(rows) {
  const ord = n => semanaRangos[n] ? semanaRangos[n].desde.getTime() : n;
  return [...new Set(rows.map(r => Number(r['SEMANA'])).filter(n => n > 0))].sort((a, b) => ord(a) - ord(b));
}

/* ───── Proceso de una semana ─────
   fs.batchGet(paths) → Map(path → datos | null). Solo lectura. */
export async function procesarSemana(informe, supervisores, semArg, fs) {
  const rows = informe.rows.map(r => Object.assign({}, r));
  calcularRangosSemana(rows);
  const semanas = semanasDelArchivo(rows);
  const W = semArg && semanas.includes(Number(semArg)) ? Number(semArg) : semanas[semanas.length - 1];
  const enTrabajo = r => { const s = Number(r['SEMANA']); return s === W || (str(r['CONCEPTO']).toUpperCase() === 'CARGUIO' && Math.abs(s - W) <= 1); };
  const sup = supervisores.length ? { gd: new Set(supervisores.flatMap(s => s.gd)), gmm: new Set(supervisores.flatMap(s => s.gmm)) } : null;

  // Faenas propias (misma regla que la app)
  rows.forEach(r => {
    const informada = !!sup && (sup.gd.has(normNum(r['NºG/D'])) || sup.gmm.has(normNum(r['NºGMM'])));
    r._noInformada = !!sup && !informada;
    if (Number(str(r['N° PROF'])) > 0 || str(r['CONCEPTO']).toUpperCase() === 'CARGUIO' || informe.curada) r._faena = true;
    else r._faena = informada;
  });
  const trabajo = rows.filter(enTrabajo);

  // Duplicados contra Firebase (solo la semana): proformas por N° PROF y registros por clave
  const folios = [...new Set(trabajo.map(r => Number(str(r['N° PROF']))).filter(n => n > 0))];
  const sinFolio = trabajo.filter(r => !(Number(str(r['N° PROF'])) > 0));
  const cargCand = trabajo.filter(r => r._faena && str(r['CONCEPTO']).toUpperCase() === 'FLETE' && /^NO?$/i.test(str(r['CARGUIO'])) && Number(r['SEMANA']) === W);
  const cKey = r => hashClave(r._key + '|CARG');
  const docs = await fs.batchGet([
    'config/carguio',
    ...folios.map(f => 'proformas/' + f),
    ...sinFolio.map(r => 'registros/' + r._key),
    ...cargCand.map(r => 'registros/' + cKey(r)),
  ]);
  const vistos = new Set();
  trabajo.forEach(r => {
    const f = Number(str(r['N° PROF']));
    const ex = f > 0 ? (docs.get('proformas/' + f) ? { folio: f } : null) : docs.get('registros/' + r._key);
    r._dupDB = ex ? ex.folio : null;
    r._dupArchivo = !ex && vistos.has(r._key);
    vistos.add(r._key);
  });
  let nuevas = trabajo.filter(r => r._faena && !r._dupDB && !r._dupArchivo);

  // ── Carguíos ──
  const avisos = [], propuestas = [];
  let propios = 0, sinCargador = 0, sinValor = 0;
  const semNuevas = new Set(nuevas.map(r => str(r['SEMANA'])));
  if (informe.carguios && semNuevas.has(String(W))) {
    const grupos = {};
    cargCand.forEach(r => {
      if (docs.get('registros/' + cKey(r)) || r._dupArchivo) return;
      const carg = informe.carguios['M' + normNum(r['NºGMM'])] || informe.carguios['G' + normNum(r['NºG/D'])] || '';
      if (!carg) { sinCargador++; return; }
      if (CARGADOR_PROPIO.test(carg)) { propios++; return; }
      const vc = num_(r['VALOR CARGUI']);
      if (!vc) { sinValor++; return; }
      const k = [carg, W, str(r['Rol Predio']), str(r['Descrip. Predio']), str(r['Nombre Destino']), vc].join('||');
      (grupos[k] = grupos[k] || { cargador: carg, semana: String(W), valor: vc, fuentes: [] }).fuentes.push(r);
    });
    let props = Object.values(grupos).map(g => {
      const r0 = g.fuentes[0], fechas = g.fuentes.map(r => parseFechaFlexible(str(r['Fecha Ing']))).filter(Boolean);
      return Object.assign(g, { mr: Math.round(g.fuentes.reduce((a, r) => a + num_(r['MR Recep.']), 0) * 100) / 100,
        predio: str(r0['Descrip. Predio']), rol: str(r0['Rol Predio']), destino: str(r0['Nombre Destino']),
        fecha: fechas.length ? new Date(Math.max(...fechas)) : null });
    }).sort((a, b) => a.cargador.localeCompare(b.cargador, 'es') || a.predio.localeCompare(b.predio, 'es'));

    // Líneas de carguío que ya están en el Excel (por MR, semana ±1)
    const manual = rows.filter(r => str(r['CONCEPTO']).toUpperCase() === 'CARGUIO' && Math.abs(Number(r['SEMANA']) - W) <= 1)
      .map(r => ({ gd: str(r['NºG/D']), sem: Number(r['SEMANA']) || 0, mr: num_(r['MR Recep.']), prov: str(r['PROVEEDOR']), usado: false, row: r }))
      .sort((a, b) => Math.abs(a.sem - W) - Math.abs(b.sem - W));
    const usadas = [], difCarg = [];
    let resto = [];
    props.forEach(p => {
      const m = manual.find(x => !x.usado && Math.abs(x.mr - p.mr) <= 0.02);
      if (m) { m.usado = true; usadas.push(m); if (m.prov && m.prov.toUpperCase() !== p.cargador.toUpperCase()) difCarg.push(`línea ${m.gd} a nombre de ${m.prov}; la hoja Carguios dice ${p.cargador}`); }
      else resto.push(p);
    });
    if (resto.length) {
      const objetivo = resto.reduce((a, p) => a + p.mr, 0), libres = manual.filter(x => !x.usado).slice(0, 16);
      let mejor = null;
      for (let mask = 1; mask < (1 << libres.length) && !mejor; mask++) {
        let suma = 0; for (let i = 0; i < libres.length; i++) if (mask & (1 << i)) suma += libres[i].mr;
        if (Math.abs(suma - objetivo) <= 0.05) mejor = libres.filter((_, i) => mask & (1 << i));
      }
      if (mejor) {
        mejor.forEach(m => { m.usado = true; usadas.push(m); });
        const cargs = new Set(resto.map(p => p.cargador.toUpperCase()));
        mejor.filter(m => m.prov && !cargs.has(m.prov.toUpperCase())).forEach(m => difCarg.push(`línea ${m.gd} a nombre de ${m.prov}; la hoja Carguios dice ${[...new Set(resto.map(p => p.cargador))].join(' / ')}`));
        resto = [];
      }
    }
    usadas.filter(m => m.sem !== W).forEach(m => { m.row['SEMANA'] = String(W); });
    if (usadas.length) avisos.push(resto.length
      ? `Ya ingresaste ${usadas.length} línea(s) de carguío (${usadas.map(m => m.gd).join(', ')}); faltan ${resto.length}.`
      : `✓ Carguíos ya ingresados en el Excel (líneas ${usadas.map(m => m.gd).join(', ')}).`);
    difCarg.forEach(d => avisos.push('Cargador distinto: ' + d + '.'));

    // Líneas nuevas con correlativo provisional (el bot no reserva números: es solo lectura)
    const maxExcel = rows.filter(r => str(r['Camión/ Carro']).toUpperCase() === PATENTE_CARGUIO)
      .reduce((m, r) => Math.max(m, Number(normNum(r['NºG/D'])) || 0, Number(normNum(r['NºGMM'])) || 0), 0);
    const cfg = docs.get('config/carguio');
    let num = Math.max(maxExcel, cfg ? Number(cfg.ultimo) || 0 : 0);
    const r0base = rows[0] || {};
    resto.forEach(g => {
      num++;
      const f0 = g.fuentes[0];
      const fila = {
        'NºGMM': String(num), 'NºG/D': String(num), 'Camión/ Carro': PATENTE_CARGUIO,
        'Fecha Ing': g.fecha ? fmtFecha(g.fecha) : str(f0['Fecha Ing']), 'EE/PP': str(f0['EE/PP']), 'MR Recep.': String(g.mr),
        'Comuna Ctto.': str(f0['Comuna Ctto.']), 'Nombre Destino': g.destino, 'Rol Predio': g.rol, 'Descrip. Predio': g.predio,
        'PREDIO 2': str(f0['PREDIO 2']), 'DESTINO2': str(f0['DESTINO2']), 'DESDE-HASTA': str(f0['DESDE-HASTA']),
        'VALOR FLETE': String(g.valor), 'VALOR CARGUI': String(g.valor), 'PRECIO FLETE': String(g.valor),
        'CARGUIO': 'No', 'CONCEPTO': 'CARGUIO', 'UM': 'CARGUIO', 'GLOSA': 'CARGUIO', 'PROVEEDOR': g.cargador,
        'RAZON SOCIAL': str(f0['RAZON SOCIAL'] || r0base['RAZON SOCIAL']), 'RUT': str(f0['RUT'] || r0base['RUT']),
        'DIRECCION': str(f0['DIRECCION'] || r0base['DIRECCION']), 'COMUNA': str(f0['COMUNA'] || r0base['COMUNA']),
        'TELEFONO': str(f0['TELEFONO'] || r0base['TELEFONO']), 'GIRO': str(f0['GIRO'] || r0base['GIRO']), 'E-MAIL': str(f0['E-MAIL'] || r0base['E-MAIL']),
        'SEMANA': String(W), 'PROFORMA': 'SI', _gen: true, _faena: true, _fechaISO: g.fecha ? isoFecha(g.fecha) : ''
      };
      fila._key = hashClave('CARG|' + g.fuentes.map(cKey).sort().join(','));
      g.num = num; g.fila = fila;
      propuestas.push(g);
      nuevas.push(fila);
    });
  }
  if (propios) avisos.push(`${propios} flete(s) cargados por La Cabaña (carguío propio, sin línea).`);
  if (sinCargador) avisos.push(`${sinCargador} flete(s) con CARGUIO = No sin cargador en la hoja Carguios.`);
  if (sinValor) avisos.push(`${sinValor} flete(s) sin VALOR CARGUI.`);
  // Las líneas manuales reasignadas a esta semana entran a la proforma
  nuevas = nuevas.filter(r => r._gen || enTrabajo(r));

  // ── Proformas de la semana (misma agrupación que la app, sin proforma mensual) ──
  const fecha = fmtFecha(new Date());
  const tieneNum = r => { const v = str(r['N° PROF']); return v !== '' && !isNaN(Number(v)) && Number(v) > 0; };
  const grupos = {};
  nuevas.filter(r => str(r['CONCEPTO']).toUpperCase() !== 'CARGUIO').forEach(r => {
    const k = tieneNum(r) ? ('N' + Number(r['N° PROF'])) : (str(r['PROVEEDOR']) + '||' + str(r['SEMANA']));
    (grupos[k] = grupos[k] || []).push(r);
  });
  nuevas.filter(r => str(r['CONCEPTO']).toUpperCase() === 'CARGUIO').forEach(r => {
    if (tieneNum(r)) { const k = 'N' + Number(r['N° PROF']); (grupos[k] = grupos[k] || []).push(r); return; }
    const prov = str(r['PROVEEDOR']), sem = str(r['SEMANA']);
    const mk = Object.keys(grupos).find(k => grupos[k].length && str(grupos[k][0]['PROVEEDOR']) === prov && str(grupos[k][0]['SEMANA']) === sem);
    if (mk) grupos[mk].push(r); else { const k = prov + '||' + sem; (grupos[k] = grupos[k] || []).push(r); }
  });
  const proformas = Object.values(grupos).map(g => construirProforma(g, fecha, ''))
    .filter(p => p.semanas.includes(W))
    .sort((a, b) => b.neto - a.neto);

  // Control: marcadas PROFORMA = SI sin informe de supervisor
  const noInformadas = informe.curada && sup
    ? nuevas.filter(r => !r._gen && r._noInformada && str(r['CONCEPTO']).toUpperCase() !== 'CARGUIO' && !tieneNum(r)) : [];

  return {
    semana: W, semanas, rango: fmtRango(W),
    desdeISO: semanaRangos[W] ? isoFecha(semanaRangos[W].desde) : '', hastaISO: semanaRangos[W] ? isoFecha(semanaRangos[W].hasta) : '',
    registros: trabajo.filter(r => Number(r['SEMANA']) === W).length,
    guardados: trabajo.filter(r => r._dupDB && Number(r['SEMANA']) === W).length,
    nuevas: nuevas.length, proformas, propuestas, avisos, noInformadas,
    neto: proformas.reduce((a, p) => a + p.neto, 0), total: proformas.reduce((a, p) => a + p.total, 0),
    lecturas: docs.size
  };
}

/* ───── Mensaje de resumen para Telegram (HTML) ───── */
export function resumenHTML(r, informe, supervisores, urlApp) {
  const L = [];
  L.push(`<b>📦 Semana ${r.semana}</b> · ${esc(r.rango)}`);
  L.push(`<i>${esc(informe.nombre)}</i>${supervisores.length ? ` + ${supervisores.length} informe(s) de supervisor` : ''}`);
  L.push('');
  if (!r.proformas.length) {
    L.push(r.guardados ? `✓ Todo lo de la semana ${r.semana} ya está guardado (${r.guardados} registros).` : 'No hay registros nuevos para esta semana.');
  } else {
    L.push(`<b>${r.proformas.length} proformas</b> · Neto <b>$${fmtMiles(r.neto)}</b> · Total $${fmtMiles(r.total)}`);
    if (r.guardados) L.push(`(${r.guardados} registro(s) de la semana ya estaban guardados y se excluyeron)`);
    L.push('');
    r.proformas.forEach(p => {
      const carg = p.lineas.filter(l => l.um === 'CARGUIO').reduce((a, l) => a + l.cant, 0);
      L.push(`• ${esc(p.proveedor)}: $${fmtMiles(p.neto)} <i>(${p.guiasDetalle.length} guías${carg ? ', carguío ' + fmtD2(carg) + ' MR' : ''})</i>`);
    });
  }
  if (r.propuestas.length) {
    L.push(''); L.push(`<b>🔗 ${r.propuestas.length} línea(s) de carguío nuevas</b> (guías provisionales ${resumirFolios(r.propuestas.map(g => g.num))}):`);
    r.propuestas.forEach(g => L.push(`• ${g.num} · ${esc(g.cargador)} · ${esc(g.predio)} → ${esc(g.destino)} · ${fmtD2(g.mr)} MR × $${fmtMiles(g.valor)}`));
  }
  if (r.avisos.length) { L.push(''); r.avisos.forEach(a => L.push('ℹ️ ' + esc(a))); }
  if (r.noInformadas.length) {
    const por = {}; r.noInformadas.forEach(x => { const k = str(x['PROVEEDOR']); por[k] = (por[k] || 0) + 1; });
    L.push(''); L.push(`<b>📝 Marcadas para proforma sin informe de supervisor (${r.noInformadas.length})</b>`);
    Object.entries(por).forEach(([p, n]) => L.push(`• ${esc(p)}: ${n} guía(s)`));
  }
  if (r.proformas.length) { L.push(''); L.push(`Para guardar, revisa y confirma en la app${urlApp ? `: ${esc(urlApp)}` : '.'}`); }
  return L.join('\n');
}

/* ───── Excel de vuelta con las líneas de carguío (misma técnica que la app) ───── */
export function excelConCarguios(ff, bytes, informe, propuestas) {
  const entradas = listarZip(bytes);
  const cambios = new Map();
  const leer = n => leerTexto(ff, bytes, entradas, n);
  const wbXml = leer('xl/workbook.xml');
  const relsXml = leer('xl/_rels/workbook.xml.rels');
  const escRe = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const sheetTag = wbXml.match(new RegExp('<sheet [^>]*name="' + escRe(informe.hojaBase.replace(/&/g, '&amp;')) + '"[^>]*>'));
  if (!sheetTag) throw new Error('no se encontró la hoja ' + informe.hojaBase);
  const rid = sheetTag[0].match(/r:id="([^"]+)"/)[1];
  const target = relsXml.match(new RegExp('<Relationship [^>]*Id="' + rid + '"[^>]*>'))[0].match(/Target="([^"]+)"/)[1];
  const sheetPath = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
  let sx = leer(sheetPath);
  const nums = [...sx.matchAll(/<row r="(\d+)"/g)].map(m => Number(m[1]));
  const ultima = Math.max(...nums);
  const plant = informe.rows.filter(r => str(r['CONCEPTO']).toUpperCase() === 'CARGUIO').pop();
  const filaPlant = plant ? plant._idx + informe.inicioFila + 1 : ultima;
  const ini = sx.indexOf('<row r="' + filaPlant + '"');
  const rowXml = sx.slice(ini, sx.indexOf('</row>', ini) + 6);
  const spans = (rowXml.match(/spans="([^"]+)"/) || [])[1];
  const maestras = {};
  for (const m of sx.matchAll(/<c r="[A-Z]+(\d+)"[^>]*>\s*<f ([^>]*)>([^<]+)<\/f>/g)) {
    const si = (m[2].match(/si="(\d+)"/) || [])[1];
    if (si && /t="shared"/.test(m[2])) maestras[si] = { f: m[3], fila: Number(m[1]) };
  }
  const celdas = {};
  for (const m of rowXml.matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const st = (m[2].match(/s="(\d+)"/) || [])[1];
    let f = null, fFila = filaPlant;
    const fm = m[3] ? m[3].match(/<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/) : null;
    if (fm) {
      if (fm[2]) f = fm[2];
      else { const si = (fm[1].match(/si="(\d+)"/) || [])[1]; if (si && maestras[si]) { f = maestras[si].f; fFila = maestras[si].fila; } }
    }
    celdas[m[1]] = { s: st, f, fFila };
  }
  const ENTRADA = ['NºGMM', 'Fecha Ing', 'NºG/D', 'Camión/ Carro', 'EE/PP', 'MR Recep.', 'Comuna Ctto.', 'Nombre Destino', 'Rol Predio',
    'Descrip. Predio', 'CARGUIO', 'CONCEPTO', 'UM', 'PROVEEDOR', 'RAZON SOCIAL', 'DIRECCION', 'COMUNA', 'PROFORMA'];
  const xmlEsc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const mover = (f, d) => f.replace(/(^|[^A-Za-z0-9_.\[$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g,
    (all, pre, d1, col, d2, row) => pre + d1 + col + d2 + (d2 ? row : Number(row) + d));
  const serial = iso => { const [y, m, d] = iso.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
  let nuevas = '';
  propuestas.forEach((g, i) => {
    const rn = ultima + 1 + i, fila = g.fila;
    let cs = '';
    informe.hdrs.forEach((h, j) => {
      const col = colLetra(j), ref = col + rn, c = celdas[col] || {}, sAttr = c.s ? ' s="' + c.s + '"' : '';
      if (ENTRADA.some(x => x.toUpperCase() === h.toUpperCase())) {
        let v = fila[h];
        if (h === 'Fecha Ing' && fila._fechaISO) v = serial(fila._fechaISO);
        if (v === undefined || v === '') { cs += `<c r="${ref}"${sAttr}/>`; return; }
        const esNum = typeof v === 'number' || (/^-?\d+(\.\d+)?$/.test(String(v)) && !/^0\d/.test(String(v)));
        cs += esNum ? `<c r="${ref}"${sAttr}><v>${v}</v></c>` : `<c r="${ref}"${sAttr} t="inlineStr"><is><t>${xmlEsc(v)}</t></is></c>`;
      } else if (c.f) cs += `<c r="${ref}"${sAttr}><f>${mover(c.f, rn - c.fFila)}</f></c>`;
      else cs += `<c r="${ref}"${sAttr}/>`;
    });
    nuevas += `<row r="${rn}"${spans ? ' spans="' + spans + '"' : ''}>${cs}</row>`;
  });
  const fin = ultima + propuestas.length;
  sx = sx.replace('</sheetData>', nuevas + '</sheetData>')
         .replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, (m, a, b) => `<dimension ref="${a}:${b}${fin}"/>`);
  cambios.set(sheetPath, sx);
  const sheetRelsPath = sheetPath.replace(/([^/]+)$/, '_rels/$1.rels');
  const sr = leer(sheetRelsPath);
  if (sr) {
    for (const m of sr.matchAll(/Target="([^"]*tables\/[^"]+)"/g)) {
      const tPath = 'xl/' + m[1].replace(/^(\.\.\/)+/, '');
      let tx = leer(tPath);
      if (tx == null) continue;
      tx = tx.replace(/(<table [^>]*ref=")([A-Z]+\d+):([A-Z]+)(\d+)(")/, (all, a, b, c, d, e) => Number(d) === ultima ? a + b + ':' + c + fin + e : all)
             .replace(/(<autoFilter [^>]*ref=")([A-Z]+\d+):([A-Z]+)(\d+)(")/, (all, a, b, c, d, e) => Number(d) === ultima ? a + b + ':' + c + fin + e : all);
      cambios.set(tPath, tx);
    }
  }
  cambios.set('xl/workbook.xml', wbXml.replace(/<calcPr([^>]*?)\/>/, (m, a) => a.includes('fullCalcOnLoad') ? m : '<calcPr' + a + ' fullCalcOnLoad="1"/>'));
  return reescribirZip(ff, bytes, entradas, cambios);
}
