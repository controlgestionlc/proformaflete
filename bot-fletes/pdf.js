// @ts-nocheck
// PDF de proformas de flete con el mismo contenido y orden que la app (carta horizontal).
// Recibe la librería pdf-lib como parámetro para poder usarse en Deno y en Node.

const W = 792, H = 612, M = 28;          // carta horizontal, margen
const GRIS = [0.94, 0.94, 0.94], LINEA = [0.67, 0.67, 0.67], TXT = [0.07, 0.07, 0.07], MUTE = [0.47, 0.47, 0.47];

const str = v => (v === null || v === undefined) ? '' : String(v).trim();
const miles = n => (!n && n !== 0) ? '—' : Math.round(Number(n)).toLocaleString('es-CL');
const d2 = n => Number(n || 0).toLocaleString('es-CL', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
// Solo caracteres que admite la fuente estándar (WinAnsi)
const limpio = s => str(s).replace(/[→➝]/g, '-').replace(/[–—]/g, '-').replace(/[“”]/g, '"').replace(/[‘’]/g, "'")
  .replace(/[^\x20-\x7E\u00A0-\u00FF]/g, '');
function fecha(s) {
  s = str(s);
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return `${m[3].padStart(2, '0')}-${m[2].padStart(2, '0')}-${m[1]}`;
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) { const y = m[3].length === 2 ? '20' + m[3] : m[3]; let a = +m[1], b = +m[2];
    // con año de 4 dígitos el formato es día/mes; con 2 dígitos (Excel) es mes/día
    const [d, mo] = m[3].length === 4 ? (a > 12 ? [a, b] : b > 12 ? [b, a] : [a, b]) : (a > 12 ? [a, b] : [b, a]);
    return `${String(d).padStart(2, '0')}-${String(mo).padStart(2, '0')}-${y}`; }
  return s.slice(0, 10);
}

// logoBytes: imagen JPG o PNG (opcional)
export async function pdfProformas(PDFLib, proformas, logoBytes) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.create();
  const f = await doc.embedFont(StandardFonts.Helvetica), fb = await doc.embedFont(StandardFonts.HelveticaBold);
  let logo = null;
  try { if (logoBytes) logo = logoBytes[0] === 0xFF ? await doc.embedJpg(logoBytes) : await doc.embedPng(logoBytes); } catch { logo = null; }
  const c = a => rgb(a[0], a[1], a[2]);

  for (const pf of proformas) {
    let page, y;
    const T = (t, x, yy, o = {}) => {
      const font = o.b ? fb : f, size = o.s || 8.5;
      let s = limpio(t);
      if (o.w) while (s.length > 1 && font.widthOfTextAtSize(s, size) > o.w) s = s.slice(0, -1);
      const ancho = font.widthOfTextAtSize(s, size);
      const xx = o.a === 'r' ? x - ancho : o.a === 'c' ? x - ancho / 2 : x;
      page.drawText(s, { x: xx, y: yy, size, font, color: c(o.c || TXT) });
    };
    const caja = (x, yy, w, h, fill, borde) => page.drawRectangle({ x, y: yy, width: w, height: h, color: fill ? c(fill) : undefined, borderColor: borde ? c(borde) : undefined, borderWidth: borde ? 0.6 : 0 });
    const linea = (x1, y1, x2, y2, col = LINEA, g = 0.6) => page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: g, color: c(col) });
    const wrap = (t, w, size, font) => {
      const pal = limpio(t).split(/\s+/), out = []; let cur = '';
      for (const p of pal) { const prueba = cur ? cur + ' ' + p : p; if (font.widthOfTextAtSize(prueba, size) > w && cur) { out.push(cur); cur = p; } else cur = prueba; }
      if (cur) out.push(cur); return out.slice(0, 3);
    };
    const semTxt = ((pf.semanas || []).length > 1 ? 'Semanas ' : 'Semana ') + (pf.semanaTxt || pf.semana) + (pf.semanaRango ? '  ·  ' + pf.semanaRango : '');
    const pie = () => {
      linea(M, 30, W - M, 30, [0.9, 0.9, 0.9]);
      T([pf.razon, 'RUT: ' + str(pf.rut), str(pf.dir) + ', ' + str(pf.comuna), pf.tel, pf.email].filter(Boolean).join('   |   '), W / 2, 19, { s: 7.5, c: MUTE, a: 'c' });
      caja(0, 0, W, 4, [0.88, 0.88, 0.88]);
    };
    const nuevaPagina = (titulo) => {
      page = doc.addPage([W, H]);
      caja(0, H - 5, W, 5, [0.88, 0.88, 0.88]);
      pie();
      if (titulo) { T(titulo, M, H - 30, { b: true, s: 9.5 }); y = H - 42; }
    };

    // ── Encabezado ──
    nuevaPagina();
    const lh = 52, lw = logo ? logo.width * lh / logo.height : 40;
    if (logo) page.drawImage(logo, { x: M + 4, y: H - 22 - lh, width: lw, height: lh });
    linea(M + lw + 18, H - 22, M + lw + 18, H - 22 - lh, [0.88, 0.88, 0.88], 1.2);
    const cx = (M + lw + 18 + W - M) / 2;
    T('PROFORMA FLETE N°: ' + pf.folio, cx, H - 36, { b: true, s: 14, a: 'c' });
    T(pf.proveedor, cx, H - 52, { b: true, s: 13, a: 'c', w: W - lw - 120 });
    T(`${str(pf.mes)}  ·  ${semTxt}  ·  Fecha de emisión: ${str(pf.fecha)}`, cx, H - 66, { s: 8.5, c: MUTE, a: 'c' });
    y = H - 84;
    linea(M, y, W - M, y, LINEA, 1.4);

    // ── Datos del emisor / transportista ──
    const colW = (W - 2 * M) / 2, filasKV = 7, alto = 14 + filasKV * 11 + 6;
    caja(M, y - alto, W - 2 * M, alto, [0.98, 0.98, 0.98]);
    linea(M + colW, y, M + colW, y - alto, [0.8, 0.8, 0.8]);
    const kv = (x, titulo, pares) => {
      caja(x, y - 13, colW, 13, GRIS); T(titulo, x + 10, y - 9.5, { b: true, s: 8, c: [0.27, 0.27, 0.27] });
      pares.forEach(([k, v], i) => { const yy = y - 25 - i * 11; T(k, x + 12, yy, { b: true, s: 8.5, c: [0.4, 0.4, 0.4] }); T(v, x + 100, yy, { s: 8.5, w: colW - 110 }); });
    };
    kv(M, 'DATOS DEL EMISOR', [['Razón Social', pf.razon], ['RUT', pf.rut], ['Dirección', `${str(pf.dir)}, ${str(pf.comuna)}`], ['Teléfono', pf.tel], ['Giro', pf.giro], ['E-Mail', pf.email]]);
    kv(M + colW, 'DATOS DEL TRANSPORTISTA', [['Transportista', pf.proveedor], ['Concepto', pf.concepto || 'FLETE'], ['N° Proforma', String(pf.folio)],
      ['Semana', semTxt], ['Mes / Período', pf.mes], ['Fecha Emisión', pf.fecha], ...(pf.nFactura ? [['N° Factura', pf.nFactura]] : [])]);
    y -= alto; linea(M, y, W - M, y, LINEA, 1.4);

    // ── Detalle de fletes ──
    const seccion = t => { y -= 4; caja(M, y - 14, W - 2 * M, 14, GRIS); T(t, M + 10, y - 10, { b: true, s: 8.5, c: [0.2, 0.2, 0.2] }); y -= 14; };
    seccion('DETALLE DE FLETES');
    const tw = W - 2 * M - 20, x0 = M + 10;
    const cols = [['N° Prof.', 46, 'c'], ['UM', 58, 'l'], ['Glosa / Trayecto', 0, 'l'], ['V. Flete', 62, 'r'], ['Cantidad', 62, 'r'], ['Neto', 74, 'r'], ['IVA', 66, 'r'], ['Total', 76, 'r']];
    cols[2][1] = tw - cols.reduce((a, k) => a + k[1], 0);
    const xs = []; let acc = x0; cols.forEach(k => { xs.push(acc); acc += k[1]; });
    const celda = (i, t, yy, o = {}) => { const [_, w, al] = cols[i]; T(t, al === 'r' ? xs[i] + w - 4 : al === 'c' ? xs[i] + w / 2 : xs[i] + 4, yy, Object.assign({ a: al === 'l' ? undefined : al, w: w - 8 }, o)); };
    caja(x0, y - 15, tw, 15, GRIS, LINEA);
    cols.forEach((k, i) => celda(i, k[0].toUpperCase(), y - 10.5, { b: true, s: 7.5, c: [0.2, 0.2, 0.2] }));
    y -= 15;
    const esCarg = l => l.um === 'CARGUIO' || l.glosa === 'CARGUÍO' || l.glosa === 'CARGUIO';
    for (const l of pf.lineas || []) {
      const lines = wrap(l.glosa, cols[2][1] - 8, 8, f), h = Math.max(14, lines.length * 10 + 4);
      const precio = esCarg(l) ? miles(l.vCargui) : l.esCargui === true ? miles(l.vFlete + l.vCargui) : l.esCargui === 'MIXTO' ? '—' : miles(l.vFlete);
      const ym = y - h / 2 - 3;
      celda(0, pf.folio, ym, { b: true, c: [0.33, 0.33, 0.33] }); celda(1, l.um || '—', ym, { b: true });
      lines.forEach((t, k) => T(t, xs[2] + 4, y - 10 - k * 10, { s: 8 }));
      celda(3, precio, ym); celda(4, d2(l.cant), ym); celda(5, miles(l.neto), ym); celda(6, miles(l.iva), ym); celda(7, miles(l.total), ym);
      linea(x0, y - h, x0 + tw, y - h, [0.8, 0.8, 0.8]); y -= h;
    }
    const lin = pf.lineas || [];
    const cantT = lin.filter(l => !esCarg(l)).reduce((a, l) => a + l.cant, 0), cantC = lin.filter(esCarg).reduce((a, l) => a + l.cant, 0);
    if (cantC > 0) {
      [['Subtotal transportado', cantT], ['Subtotal carguío', cantC]].forEach(([t, v]) => { T(t, xs[3] - 6, y - 10, { s: 8, c: [0.33, 0.33, 0.33], a: 'r' }); celda(4, d2(v), y - 10, { s: 8, c: [0.33, 0.33, 0.33] }); y -= 13; });
    }
    caja(x0, y - 16, tw, 16, GRIS, LINEA);
    T('TOTAL GENERAL', xs[2] + 4, y - 11, { b: true, s: 8.5 });
    celda(4, d2(cantT), y - 11, { b: true }); celda(5, miles(pf.neto), y - 11, { b: true }); celda(6, miles(pf.iva), y - 11, { b: true }); celda(7, miles(pf.total), y - 11, { b: true });
    y -= 22;

    // ── Detalle de guías (con salto de página) ──
    const gd = pf.guiasDetalle || [];
    if (gd.length) {
      const gc = [['Fecha', 8, 'c'], ['N° G/D', 8, 'c'], ['GMM', 7, 'c'], ['Patente', 8, 'c'], ['EE/PP', 6, 'c'], ['Cant.', 6, 'r'], ['UM', 6.5, 'c'], ['Rol', 8.5, 'c'], ['Origen', 14, 'l'], ['Destino', 15, 'l'], ['Precio Flete', 13, 'r']]
        .map(([t, p, a]) => [t, tw * p / 100, a]);
      const gx = []; let a2 = x0; gc.forEach(k => { gx.push(a2); a2 += k[1]; });
      const gcel = (i, t, yy, o = {}) => { const [_, w, al] = gc[i]; T(t, al === 'r' ? gx[i] + w - 3 : al === 'c' ? gx[i] + w / 2 : gx[i] + 3, yy, Object.assign({ a: al === 'l' ? undefined : al, w: w - 6, s: 7.5 }, o)); };
      const cabG = () => { caja(x0, y - 14, tw, 14, GRIS, LINEA); gc.forEach((k, i) => gcel(i, k[0].toUpperCase(), y - 10, { b: true, s: 7, c: [0.2, 0.2, 0.2] })); y -= 14; };
      if (y < 120) nuevaPagina(`Proforma ${pf.folio} · ${limpio(pf.proveedor)} (continuación)`);
      seccion(`DETALLE DE GUÍAS DE DESPACHO (${gd.length})`); cabG();
      for (const g of gd) {
        if (y < 60) { nuevaPagina(`Proforma ${pf.folio} · ${limpio(pf.proveedor)} · guías (continuación)`); cabG(); }
        let origen = g.origen, destino = g.destino;
        if ((!origen || !destino) && g.desdeHasta) { const p = String(g.desdeHasta).split(/\s*[-–→>]\s*/).map(s => s.trim()).filter(Boolean); if (p.length >= 2) { origen = origen || p[0]; destino = destino || p[p.length - 1]; } }
        const yy = y - 9;
        [fecha(g.fecha) || '—', g.numGD || '—', g.gmm || '—', g.patente || '—', g.eepp || '—', d2(g.cant), g.um || '—', g.rol || '—', origen || '—', destino || '—', miles(g.precioFlete)]
          .forEach((t, i) => gcel(i, t, yy));
        linea(x0, y - 12, x0 + tw, y - 12, [0.85, 0.85, 0.85]); y -= 12;
      }
      y -= 8;
    }

    // ── Totales ──
    if (y < 110) nuevaPagina(`Proforma ${pf.folio} · ${limpio(pf.proveedor)} (continuación)`);
    const bx = W - M - 230;
    [['NETO', miles(pf.neto)], ['IVA (19%)', miles(pf.iva)]].forEach(([k, v]) => {
      T(k, bx + 8, y - 12, { b: true, s: 8.5, c: [0.53, 0.53, 0.53] }); T('$ ' + v, W - M - 8, y - 12, { b: true, s: 9, a: 'r' });
      linea(bx, y - 17, W - M, y - 17, [0.8, 0.8, 0.8]); y -= 18;
    });
    caja(bx, y - 22, 230, 20, [0.23, 0.23, 0.23]);
    T('TOTAL A PAGAR', bx + 8, y - 15, { b: true, s: 9, c: [0.75, 0.75, 0.75] });
    T('$ ' + miles(pf.total), W - M - 8, y - 15.5, { b: true, s: 11, c: [1, 1, 1], a: 'r' });
  }
  return await doc.save();
}

export function nombrePDF(pf) {
  return (pf.folio + ' – ' + pf.proveedor + ' – Sem' + (pf.semanaTxt || pf.semana)).replace(/[/\\?%*:|"<>]/g, '-') + '.pdf';
}
