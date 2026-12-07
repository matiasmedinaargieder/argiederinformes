/* ===== Renovaciones · lectura del Excel =====
   Diferencia con el resto de herramientas: aquí la situación ACTUAL es la columna D
   y las ofertas con las que se compara son las columnas E, F, G… (todo lo que hay a la derecha).
   La columna C del Excel no se usa. Para cambiarlo, basta con tocar ACT_COL. */
const N = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toLowerCase().replace(/[_\-]{3,}/g, '').replace(/\s+/g, ' ').trim();
const cellOf = (ws, r, c) => ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
const numAt = (ws, r, c) => { const x = cellOf(ws, r, c); return x && x.t === 'n' && isFinite(x.v) ? x.v : null; };
const strAt = (ws, r, c) => { const x = cellOf(ws, r, c); return x && typeof x.v === 'string' ? x.v.trim() : ''; };

function findRow(ws, re, maxR) {
  for (let r = 1; r <= maxR; r++)
    for (const c of [1, 2]) { const s = strAt(ws, r, c); if (s && re.test(N(s))) return r; }
  return 0;
}

function typeOf(text) { return /index|omie/i.test(text || '') ? 'idx' : 'fix'; }

/* =====================================================================
   V2 · Comparativa de comercializadoras (Excel de Verónica)
   - Fila 7: CCAA / SSAA (servicios de ajuste incluidos / aparte)
   - Fila 8: duración del contrato (y "FIN DE CONTRATO" del actual en A8)
   - Fila 9: nombre de la comercializadora
   - Se ignoran las columnas ocultas (ofertas que se han descartado)
   - Lee las líneas extra: reactiva, exceso de potencia, costes de mercado,
     alquiler de equipo, bono social, servicios de ajuste, descuento,
     precios por periodo, consumo anual / medio, CUPS, periodo de consumo…
   ===================================================================== */

// Textos que se muestran para CCAA / SSAA (cámbialos aquí si quieres otra redacción)
const ACT_COL = 4;   // columna D = situación actual; E, F, G… = ofertas con las que se compara (la C no se usa)

const V2_SS_TXT = { CCAA: 'Incluidos', SSAA: 'Aparte' };
const V2_SS_NOTE = 'Servicios de ajuste: «Incluidos» (CCAA) significa que el precio de la oferta ya los recoge; «Aparte» (SSAA), que se facturan además del precio de la oferta.';

const V2_ROW_RE = {
  elec: { tpot: /^total pot/, tte: /^total (te|energia)/, tdto: /^total dto/, react: /^reactiva/, exc: /^exceso pot/,
          cm: /^costes? (de )?mercad/, serv: /^servicios? de ajuste/, ie: /^(i\. ?electrico|impuesto electrico)/,
          alq: /^alquiler (de )?equipo/, bono: /^bono social/, asist: /^asistencia/, iva: /^iva$/,
          total: /^total factura/, sav: /^ahorro (en esta )?factura/, ann: /^ahorro anual/, dtoP: /^dto ?%/, dtoF: /^descuento$/ },
  gas:  { ttf: /^total (tf|termino fijo)/, ttv: /^total (tv|termino variable)/, hid: /hidrocarb/, alq: /^alquiler (de )?equipo/,
          serv: /^servigas/, iva: /^iva$/, total: /^total factura/, sav: /^ahorro (en esta )?factura/, ann: /^ahorro anual/,
          tf: /^termino fijo/, gp: /^consumo gas/, dtoTF: /^dto tf/, dtoTV: /^dto tv/ }
};

// Clasifica el texto de una celda de cabecera
function v2Kind(s) {
  const t = N(s);
  if (!t) return '';
  if (/^(ccaa|ssaa)$/.test(t)) return 'ss';
  if (/\d\s*(€|eur)?\s*\/\s*servicio/.test(t)) return 'ssx';
  if (/^\d+\s*(mes|meses|ano|anos)$/.test(t) || /^(19|20)\d\d\s*[-–]\s*(19|20)\d\d$/.test(t)) return 'dur';
  if (/fijo|index|omie|^f\.? ?i\.?(\s|$)/.test(t)) return 'prod';
  return 'txt';
}

function v2Pretty(t) {
  t = String(t || '').replace(/\s+/g, ' ').trim();
  if (!t) return '';
  if (t === t.toUpperCase()) t = t.toLowerCase().replace(/(^|[\s(+\-\/])([a-záéíóúñ])/g, (m, a, b) => a + b.toUpperCase());
  return t.replace(/\b(\d+)(hs|h|q|kw|mwh)\b/gi, (m, n, u) => n + u.toUpperCase())
          .replace(/\bhs\b/gi, 'HS').replace(/(\d)(meses?)\b/gi, '$1 $2').replace(/\bF\.i\./g, 'F.I.');
}

// Texto debajo del nombre de la oferta: "Precio fijo · 24HS", "Indexado", "F.I. 4Q (12 meses)"…
function v2Sub(o) {
  if (/^f\.? ?i\./i.test(String(o.typeText || '').trim())) return v2Pretty(o.typeText);
  const base = o.type === 'idx' ? 'Indexado' : 'Precio fijo';
  const extra = String(o.typeText || '').replace(/\b(fijo|indexado)\b/ig, '').replace(/\s+/g, ' ').trim();
  return extra ? base + ' · ' + v2Pretty(extra) : base;
}

// Servicios de ajuste de una oferta: { short, txt, cost } o null si no hay dato
function v2SsInfo(o) {
  const s = String(o.ss || '').trim().toUpperCase();
  const cost = o.serv > 0.005 ? o.serv : 0;
  if (s === 'CCAA') return { short: 'CCAA', txt: V2_SS_TXT.CCAA, cost };
  if (s === 'SSAA') return { short: 'SSAA', txt: V2_SS_TXT.SSAA, cost };
  if (s) return { short: v2Pretty(o.ss), txt: v2Pretty(o.ss), cost };
  if (cost) return { short: '', txt: V2_SS_TXT.SSAA, cost };
  return null;
}
const v2Dur = o => String(o.dur || '').trim().toLowerCase();

function buildModelV2(sheet, opts) {
  opts = opts || {};
  const actual = sheet.cols[0];
  const offers = sheet.cols.slice(1).map(o => ({
    ...o,
    type: (opts.types && opts.types[o.letter]) || typeOf(o.typeText),
    saving: actual.total - o.total,
    pct: actual.total ? (actual.total - o.total) / actual.total : 0,
    annual: (actual.total - o.total) > 0 ? (actual.total - o.total) * (sheet.annualFactor || 12) : null
  }));
  offers.sort((a, b) => b.saving - a.saving);
  offers.forEach((o, i) => {
    o.rank = i + 1;
    o.label = (opts.showNames !== false && o.brand) ? o.brand : `Oferta ${i + 1}`;
    o.sub = v2Sub(o);
  });
  actual.type = typeOf(actual.typeText);
  actual.sub = v2Sub(actual);
  const bestOf = t => offers.filter(x => x.type === t)[0] || null;
  return { sheet, actual, offers, bestFix: bestOf('fix'), bestIdx: bestOf('idx'), kind: sheet.kind };
}

function parseSheetV2(name, ws) {
  if (!ws || !ws['!ref']) return null;
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const maxR = rg.e.r + 1, maxC = rg.e.c + 1;
  const hid = ws['!cols'] || [];
  const colHidden = c => !!(hid[c - 1] && hid[c - 1].hidden);
  const merges = ws['!merges'] || [];
  const wide = (r, c) => merges.some(m => m.e.c > m.s.c && r - 1 >= m.s.r && r - 1 <= m.e.r && c - 1 >= m.s.c && c - 1 <= m.e.c);

  // ---- luz o gas
  const rg_ = {};
  for (const k in V2_ROW_RE.gas) rg_[k] = findRow(ws, V2_ROW_RE.gas[k], maxR);
  const gas = !!(rg_.ttf && rg_.ttv && rg_.total);
  let rows;
  if (gas) rows = rg_;
  else {
    rows = {};
    for (const k in V2_ROW_RE.elec) rows[k] = findRow(ws, V2_ROW_RE.elec[k], maxR);
    if (!(rows.tpot && rows.tte && rows.total)) return null;
  }
  const kind = gas ? 'gas' : 'elec';
  if (numAt(ws, rows.total, ACT_COL) === null) return { name, kind, error: 'sin_valores' };
  const g = (r, c) => (r ? (numAt(ws, r, c) || 0) : 0);
  const pctOf = x => { x = Math.abs(x || 0); return x <= 1 ? x * 100 : x; };

  // ---- cabeceras por columna (filas 7-10 aprox.): CCAA/SSAA, duración, tipo y nombre
  let typeRow = 0, best = 0;
  for (let r = 1; r <= 14; r++) {
    let n = 0;
    for (let c = ACT_COL; c <= maxC; c++) if (!wide(r, c) && /fijo|index|omie/i.test(strAt(ws, r, c))) n++;
    if (n > best) { best = n; typeRow = r; }
  }
  const lo = typeRow ? Math.max(1, typeRow - 3) : 5, hi = typeRow ? typeRow + 1 : 11;
  const hdr = {};
  for (let c = ACT_COL; c <= maxC; c++) for (let r = lo; r <= hi; r++) {
    const s = strAt(ws, r, c);
    if (!s || wide(r, c)) continue;
    (hdr[c] = hdr[c] || []).push({ r, s, k: v2Kind(s) });
  }
  // fila de nombres de comercializadora (la 9 en el Excel de Verónica)
  let brandRow = 0, bn = 0;
  for (let r = lo; r <= hi; r++) {
    if (r === typeRow) continue;
    let n = 0;
    for (const c in hdr) if (hdr[c].some(x => x.r === r && x.k === 'txt' && /[a-záéíóúñ]{2}/i.test(x.s) && !/^(actual|periodo)/.test(N(x.s)))) n++;
    if (n > bn || (n === bn && n && r === 9)) { bn = n; brandRow = r; }
  }
  if (bn < 3) brandRow = 0;
  // Hojas con otro diseño (p. ej. GAS RL5, con logos entre la fila de tipos y la de nombres): si no se ha
  // encontrado la fila de nombres, se busca entre las filas 5 y 12 (preferida la 9, la del Excel de Verónica)
  let brandFb = 0;
  if (!brandRow) {
    let bn2 = 0;
    for (let r = 5; r <= 12; r++) {
      if (r === typeRow) continue;
      let n = 0;
      for (let c = ACT_COL; c <= maxC; c++) {
        const s = strAt(ws, r, c);
        if (s && !wide(r, c) && v2Kind(s) === 'txt' && /[a-záéíóúñ]{2}/i.test(s) && !/^(actual|periodo)/.test(N(s))) n++;
      }
      if (n > bn2 || (n === bn2 && n && r === 9)) { bn2 = n; brandFb = r; }
    }
    if (bn2 < 3) brandFb = 0;
  }

  // ---- precios por periodo (potencia en €/kW·mes y energía en €/kWh) y kW / kWh de cada periodo
  const pPrice = {}, pKw = {}, ePrice = {}, eKwh = {};
  if (!gas) for (let r = 1; r <= maxR; r++) {
    const a = N(strAt(ws, r, 1)), b = N(strAt(ws, r, 2));
    let m;
    if ((m = /^pot\.? ?periodo (\d)/.exec(b))) pPrice[+m[1]] = r;
    if ((m = /^pot\.? ?periodo (\d)/.exec(a))) pKw[+m[1]] = r;
    if ((m = /^energia periodo (\d)/.exec(b))) ePrice[+m[1]] = r;
    if ((m = /^energia periodo (\d)/.exec(a))) eKwh[+m[1]] = r;
  }
  const periods = [];
  for (let n = 1; n <= 6; n++) {
    const kwv = pKw[n] ? numAt(ws, pKw[n], 2) : null, khv = eKwh[n] ? numAt(ws, eKwh[n], 2) : null;
    if (kwv !== null || khv !== null) periods.push({ n, label: 'P' + n, kw: kwv, kwh: khv });
  }

  // ---- columnas (la C es la situación actual; el resto, ofertas)
  const cols = [];
  for (let c = ACT_COL; c <= maxC; c++) {
    const t = numAt(ws, rows.total, c);
    if (t === null || t <= 0) continue;
    if (c > ACT_COL && colHidden(c)) continue;                       // oferta oculta en el Excel → no se muestra
    const h = hdr[c] || [];
    const pick = k => { const x = h.find(y => y.k === k); return x ? x.s : ''; };
    const tc = h.find(y => y.r === typeRow);
    const prod = tc && (tc.k === 'prod' || tc.k === 'txt') ? tc.s : pick('prod');
    let brand = brandRow ? ((h.find(y => y.r === brandRow && y.k === 'txt') || {}).s || '') : (brandFb ? strAt(ws, brandFb, c) : '');
    brand = brand.replace(/^actual\s*/i, '').trim();
    if (/^oferta [a-z0-9]$/i.test(brand)) brand = '';
    const ss = pick('ss') || pick('ssx'), dur = pick('dur');

    let pot, ene, serv, ie, alq, react = 0, exc = 0, cm = 0, bono = 0, dtoPct = 0, dtoAmt = 0;
    if (gas) {
      pot = g(rows.ttf, c); ene = g(rows.ttv, c); ie = g(rows.hid, c); alq = g(rows.alq, c); serv = g(rows.serv, c);
      dtoPct = Math.max(rows.dtoTV ? pctOf(numAt(ws, rows.dtoTV, c)) : 0, rows.dtoTF ? pctOf(numAt(ws, rows.dtoTF, c)) : 0);
      const a = rows.dtoTV ? numAt(ws, rows.dtoTV + 1, c) : null; dtoAmt = a !== null && a < -0.005 ? -a : 0;
    } else {
      const tdto = g(rows.tdto, c);
      pot = g(rows.tpot, c); ene = g(rows.tte, c) + tdto;          // el descuento va dentro de la energía
      serv = g(rows.serv, c); react = g(rows.react, c); exc = g(rows.exc, c); cm = g(rows.cm, c);
      ie = g(rows.ie, c); alq = g(rows.alq, c) + g(rows.asist, c); bono = g(rows.bono, c);
      dtoPct = (rows.dtoF ? Math.abs(g(rows.dtoF, c)) * 100 : 0) || (rows.dtoP ? pctOf(numAt(ws, rows.dtoP, c)) : 0);
      dtoAmt = tdto < -0.005 ? -tdto : 0;
    }
    const iva = g(rows.iva, c);
    let otros = t - (pot + ene + serv + react + exc + cm + ie + alq + bono + iva);
    if (Math.abs(otros) < 0.005) otros = 0;
    const potP = {}, eneP = {};
    periods.forEach(p => {
      potP[p.n] = pPrice[p.n] ? numAt(ws, pPrice[p.n], c) : null;
      eneP[p.n] = ePrice[p.n] ? numAt(ws, ePrice[p.n], c) : null;
    });
    cols.push({ c, letter: XLSX.utils.encode_col(c - 1), total: t, pot, ene, serv, react, exc, cm, ie, alq, bono, iva, otros,
                typeText: prod, brand, ss, dur, dtoPct, dtoAmt, potP, eneP,
                fixedP: gas && rows.tf ? numAt(ws, rows.tf, c) : null, gasP: gas && rows.gp ? numAt(ws, rows.gp, c) : null,
                annual: rows.ann ? numAt(ws, rows.ann, c) : null });
  }
  if (!cols.length || cols[0].c !== ACT_COL || cols.length < 2) return null;
  // El «Ahorro anual» de la hoja se calcula contra otra columna (la C), así que no vale aquí: se recalcula contra la D.
  // Se usa el mismo factor que trae la hoja (ahorro anual ÷ ahorro de la factura; normalmente 12).
  const ratios = [];
  if (rows.ann && rows.sav) cols.forEach(o => {
    const a = numAt(ws, rows.ann, o.c), v = numAt(ws, rows.sav, o.c);
    if (a !== null && v !== null && Math.abs(v) > 1) ratios.push(a / v);
  });
  ratios.sort((x, y) => x - y);
  const annualFactor = ratios.length ? ratios[Math.floor(ratios.length / 2)] : 12;

  // ---- datos del cliente, asesor, contrato y consumo
  // (en las hojas de gas con otra disposición la fila 6 ya no es la del cliente)
  const kwRow = findRow(ws, /^kwh anuales/, maxR), infoOk = !kwRow || kwRow > 6;
  const client = infoOk ? strAt(ws, 6, 1).replace(/^cliente\s*:?\s*/i, '').trim() : '';
  const address = infoOk ? strAt(ws, 6, 4) : '';
  const adv = {};
  for (let r = 2; r <= 4; r++) {
    const l = N(strAt(ws, r, 3));
    if (l.startsWith('asesor')) { adv.name = strAt(ws, r, 4); adv.email = strAt(ws, r, 5); }
    else if (l.startsWith('movil')) adv.mobile = strAt(ws, r, 4) || (numAt(ws, r, 4) || '');
    else if (l.startsWith('oficina')) adv.office = strAt(ws, r, 4) || (numAt(ws, r, 4) || '');
  }
  const textAfter = re => {
    for (let r = 1; r <= 12; r++) for (let c = 1; c <= 3; c++) {
      const m = re.exec(strAt(ws, r, c) || '');
      if (!m) continue;
      let v = (m[1] || '').trim();
      if (!v) for (let k = c + 1; k <= Math.min(c + 2, maxC); k++) { const t = strAt(ws, r, k); if (t && v2Kind(t) === 'txt') { v = t; break; } }
      if (v) return v;
    }
    return '';
  };
  let periodTxt = '';
  for (let r = 1; r <= 12 && !periodTxt; r++) for (let c = 1; c <= maxC; c++) {
    const m = /^periodo de consumo\s*:?\s*(.*)$/i.exec(strAt(ws, r, c) || '');
    if (m && m[1].trim()) { periodTxt = m[1].trim(); break; }
  }
  const kv = re => { for (let r = 1; r <= maxR; r++) if (re.test(N(strAt(ws, r, 1)))) return numAt(ws, r + 1, 1); return null; };
  let label = '';
  for (let r = 1; r <= 14 && !label; r++) for (const c of [1, 2]) if (/^tarifa/i.test(strAt(ws, r, c) || '')) { label = strAt(ws, r, c); break; }
  let tariff = '';
  if (!gas) {
    const m = /(\d)\s*\.?\s*(\d)\s*TD/i.exec(label) || /(\d)\s*\.?\s*(\d)\s*TD/i.exec(name);
    tariff = m ? `${m[1]}.${m[2]}TD` : name;
  } else {
    const m = /RL\s*\.?\s*0?(\d)/i.exec(name + ' ' + label);
    tariff = m ? `RL${m[1]}` : name;
  }
  const dm = gas ? null : /(\d+)/.exec(strAt(ws, rows.tpot, 2) || '');
  return { name, kind, tariff, client, address, advisor: adv, periods: periods.filter(p => (p.kw || 0) > 0 || (p.kwh || 0) > 0),
           cups: textAfter(/^cups\s*:?\s*(.*)$/i), contractEnd: textAfter(/^fin de contrato\s*:?\s*(.*)$/i), periodTxt,
           kwh: kv(/^(kwh factura|consumo de la factura)/), kwhYear: kv(/^kwh anuales/), kwhAvg: kv(/^kwh media/),
           days: dm ? +dm[1] : null, hasBrands: !!(brandRow || brandFb), annualFactor, cols };
}

// Lista de asesores (hoja "COMERCIALES": ASESOR / MOVIL / OFICINA)
function parseAdvisorsV2(wb) {
  const nm = wb.SheetNames.find(n => /comercial|asesor/i.test(n));
  const ws = nm && wb.Sheets[nm];
  if (!ws || !ws['!ref']) return [];
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const maxR = rg.e.r + 1, maxC = rg.e.c + 1, out = [];
  const val = (r, c) => strAt(ws, r, c) || (numAt(ws, r, c) !== null ? String(numAt(ws, r, c)) : '');
  for (let r = 1; r <= maxR; r++) for (let c = 1; c <= maxC; c++) {
    if (!/^asesor\s*:?$/.test(N(strAt(ws, r, c)))) continue;
    const name = strAt(ws, r, c + 1);
    if (!name) continue;
    const em = strAt(ws, r, c + 2);
    const a = { name, email: em.includes('@') ? em : '', mobile: '', office: '' };
    for (let k = 1; k <= 3; k++) {
      const l = N(strAt(ws, r + k, c));
      if (l.startsWith('movil')) a.mobile = val(r + k, c + 1);
      else if (l.startsWith('oficina')) a.office = val(r + k, c + 1);
    }
    out.push(a);
  }
  return out;
}

function parseWorkbookV2(wb) {
  const out = [];
  const meta = (wb.Workbook && wb.Workbook.Sheets) || [];
  wb.SheetNames.forEach((nm, i) => {
    if (meta[i] && meta[i].Hidden) return;                    // hojas ocultas del Excel
    let p = null;
    try { p = parseSheetV2(nm, wb.Sheets[nm]); } catch (e) { p = null; }
    if (p) out.push(p);
  });
  try { out.advisors = parseAdvisorsV2(wb); } catch (e) { out.advisors = []; }
  return out;
}
