/* ===== Renovaciones · interfaz e informe =====
   Un único Excel (formato de Verónica). La columna D es la oferta actual y de la E en adelante, las ofertas comparadas. */

/* ===== Formato ===== */
const nf = (v, d) => v.toLocaleString('de-DE', { minimumFractionDigits: d, maximumFractionDigits: d });
const fmtP = v => nf(Math.abs(v) * 100, 1);
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
const COL = { fix: '#2a9d8f', neg: '#e5484d' };
const EPS = 0.005;
const E = v => nf(v, 2) + ' €';
const kw = v => nf(v, Number.isInteger(v) ? 0 : 2);
const $ = id => document.getElementById(id);
const fmtSize = b => (b < 1048576 ? Math.max(1, Math.round(b / 1024)) + ' KB' : (b / 1048576).toFixed(1).replace('.', ',') + ' MB');

const S = { file: null, sheets: [], sel: null, opts: { client: '', period: '', showNames: true, types: {}, pick: '' } };

/* ===== Piezas del informe ===== */
function squares(m, best, period, annualTxt, gas) {
  const sv = best.saving, good = sv > EPS, bad = sv < -EPS;
  const brand = S.opts.showNames ? m.actual.brand : '';
  const actSub = [period ? esc(period) : '', brand ? esc(brand) : '', esc(m.actual.sub), 'IVA incluido'].filter(Boolean).join(' · ');
  return `<div class="trio">
    <div class="sq"><div class="l">Tu oferta actual</div><div class="v">${E(m.actual.total)}</div><div class="s">${actSub}</div></div>
    <div class="sq"><div class="l">Con ${esc(best.label)}</div><div class="v">${E(best.total)}</div><div class="s">${esc(best.sub)} · IVA incluido</div></div>
    <div class="sq ${good ? 'win' : bad ? 'bad' : ''}"><div class="l">${good ? 'Ahorras' : bad ? 'Pagarías de más' : 'Sin ahorro'}</div>
      <div class="v">${good || bad ? E(Math.abs(sv)) : '—'}</div>
      <div class="s">${good ? fmtP(best.pct) + '% menos que tu oferta actual' : bad ? fmtP(best.pct) + '% más que tu oferta actual' : 'El importe no cambia'}${annualTxt ? `<br><b>${annualTxt}</b>` : ''}</div></div>
  </div>`;
}

function compModel() { return buildModelV2(S.sel, { types: S.opts.types, showNames: S.opts.showNames }); }
function chosenOffer(m) {
  if (S.opts.pick) { const o = m.offers.find(x => x.letter === S.opts.pick); if (o) return o; }
  return m.offers[0] || null;
}

function compParts() {
  const sh = S.sel, m = compModel(), best = chosenOffer(m);
  const gas = m.kind === 'gas', period = (S.opts.period || '').trim();
  const sv = best.saving, annual = best.annual && best.annual > 0 ? best.annual : null;
  const isTop = best === m.offers[0];
  const desc = sv <= EPS && isTop
    ? `Ninguna de las ${m.offers.length} ofertas comparadas mejora tu oferta actual${period ? ' · ' + esc(period) : ''}.`
    : `${isTop ? 'La oferta que más ahorra' : 'Oferta elegida'} entre las ${m.offers.length} comparadas con tu oferta actual${period ? ' · ' + esc(period) : ''}.`;
  const alts = [['Mejor precio fijo', m.bestFix], ['Mejor indexado', m.bestIdx]]
    .filter(([, o]) => o && o !== best && o.saving > EPS)
    .map(([t, o]) => `<span class="pill">${t}: <b>${esc(o.label)}</b> ahorra ${E(o.saving)}</span>`).join('');

  const ss = v2SsInfo(best);
  const kws = sh.periods.filter(p => p.kw > 0);
  const conds = [
    ['Servicios de ajuste', ss ? ss.txt + (ss.short && ss.short !== ss.txt ? ' (' + ss.short + ')' : '') + (ss.cost ? ' · ' + E(ss.cost) : '') : ''],
    ['Duración', v2Dur(best)],
    ['Descuento', best.dtoPct > 0.0001 ? nf(best.dtoPct, 0) + ' %' : ''],
    ['Fin del contrato actual', sh.contractEnd],
    ['Consumo anual', sh.kwhYear ? nf(sh.kwhYear, 0) + ' kWh' : ''],
    ['Potencia contratada', kws.length ? kws.map(p => `${p.label} ${kw(p.kw)}`).join(' · ') + ' kW' : '']
  ].filter(x => x[1]).map(([t, v]) => `<span class="pill">${t}: <b>${esc(v)}</b></span>`).join('');

  const top = `<div class="blk"><div class="box">
    <h2>Renovación del contrato de ${gas ? 'gas' : 'luz'}</h2><p class="d">${desc}</p>
    ${squares(m, best, period, annual ? `≈ ${nf(annual, 0)} € al año` : '', gas)}
    ${alts ? `<div class="pills">${alts}</div>` : ''}
    ${conds ? `<div class="pills">${conds}</div>` : ''}
  </div></div>`;

  return { top, saving: sv, annual, gas, tariff: sh.tariff, cups: sh.cups, today: m.actual.total, after: best.total, label: best.label };
}

/* ===== ¿De dónde sale el ahorro? — gráfico ===== */
function chipSav(today, after) {
  const sav = today - after, pct = today ? Math.abs(sav) / today : 0;
  if (sav > EPS) return `<div class="chip2 pos">Ahorras <b>${E(sav)}</b><small>${fmtP(pct)}% menos que tu oferta actual</small></div>`;
  if (sav < -EPS) return `<div class="chip2 neg">Pagarías <b>${E(-sav)}</b> más<small>${fmtP(pct)}% más que tu oferta actual</small></div>`;
  return `<div class="chip2">Sin ahorro<small>El importe no cambia</small></div>`;
}

function barsChart(title, today, after, afterLabel) {
  const max = Math.max(today, after, 0.01), H = 118;
  const h = v => Math.max(4, Math.round(Math.max(v, 0) / max * H));
  const worse = after > today + EPS;
  return `<div class="ch"><div class="cht">${title}</div><div class="chs">IVA incluido</div>
    <div class="bars2">
      <div class="bc"><div class="bv">${E(today)}</div><div class="bb act" style="height:${h(today)}px"></div></div>
      <div class="bc"><div class="bv">${E(after)}</div><div class="bb ${worse ? 'neg' : 'ok'}" style="height:${h(after)}px"></div></div>
    </div>
    <div class="bls"><div class="bl">Oferta actual</div><div class="bl">${afterLabel}</div></div>
    ${chipSav(today, after)}</div>`;
}

function chartsBlock(c) {
  return `<div class="blk"><div class="box"><h2>¿De dónde sale el ahorro?</h2>
    <p class="d">El gráfico compara lo que pagarías con tu oferta actual (barra gris) y con la oferta elegida.</p>
    <div class="charts n1">${barsChart(`Precio ${c.gas ? 'gas' : 'luz'}`, c.today, c.after, 'Con ' + esc(c.label))}</div></div></div>`;
}

/* ===== Informe (una hoja) ===== */
function renderReport() {
  if (!S.sel) return;
  const c = compParts();
  const period = (S.opts.period || '').trim();
  const sub = [(S.opts.client || '').trim(), c.cups ? 'CUPS ' + c.cups : '', 'Tarifa ' + c.tariff, period].filter(Boolean).join(' · ');
  const bad = c.saving < -EPS;
  const hero = `<div class="blk"><div class="hero${bad ? ' bad' : ''}">
      <div class="ht"><h1>Resumen de tu renovación de ${c.gas ? 'gas' : 'luz'}</h1><div class="sub">${esc(sub)}</div></div>
      <div class="big">${bad ? '−' : ''}${E(Math.abs(c.saving))}${c.annual ? `<small>≈ ${nf(c.annual, 0)} € al año</small>` : '<small>IVA incluido</small>'}</div>
    </div></div>`;

  $('report').innerHTML = `<div class="rep one">
    <div class="blk"><div class="logoRow"><img class="logo" src="../resumido/img/logo.png" onerror="this.onerror=null;this.src=LOGO" alt=""></div></div>
    ${hero}
    ${c.top}
    ${chartsBlock(c)}
  </div>`;
  $('previewWrap').hidden = false;
}

/* ===== Paginación A4: los cortes de página solo se hacen entre bloques ===== */
function pageRanges(rep, maxPx) {
  const base = rep.getBoundingClientRect().top;
  const units = [];
  const collect = el => {
    const r = el.getBoundingClientRect();
    const top = r.top - base, bottom = r.bottom - base;
    if (bottom - top > maxPx && el.children.length) { [...el.children].forEach(collect); return; }
    units.push({
      top, bottom,
      keepNext: el.matches('h2, .d, .legend, .sh'),
      foot: el.classList.contains('foot') || !!el.querySelector('.foot')
    });
  };
  [...rep.children].forEach(collect);
  const groups = [];
  let carry = null;
  for (const u of units) {
    let g = u;
    if (carry) { g = { top: carry.top, bottom: u.bottom, keepNext: u.keepNext, foot: u.foot }; carry = null; }
    if (g.foot && groups.length) {
      const prev = groups[groups.length - 1];
      if (g.bottom - prev.top <= maxPx) { prev.bottom = g.bottom; continue; }
    }
    if (g.keepNext) { carry = g; continue; }
    groups.push(g);
  }
  if (carry) groups.push(carry);
  const pages = [];
  let cur = null;
  for (const g of groups) {
    if (!cur) cur = { top: g.top, bottom: g.bottom };
    else if (g.bottom - cur.top <= maxPx) cur.bottom = g.bottom;
    else { pages.push(cur); cur = { top: g.top, bottom: g.bottom }; }
  }
  if (cur) pages.push(cur);
  return pages;
}

/* ===== PDF (hoja A4) ===== */
async function makePdf() {
  if (!window.html2canvas || !window.jspdf) throw new Error('lib');
  if (document.fonts && document.fonts.ready) await document.fonts.ready;
  const { jsPDF } = window.jspdf;
  const rep = document.querySelector('#report > .rep');
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  const W = 210, H = 297, M = 12, contentW = W - 2 * M, maxH = H - 2 * M;
  let first = true;
  const cv = await html2canvas(rep, { scale: 2, backgroundColor: '#f5f6f8', useCORS: true, logging: false });
  const rr = rep.getBoundingClientRect();
  const mmPerPx = contentW / rr.width, ratio = cv.height / rr.height;
  let ranges = pageRanges(rep, maxH / mmPerPx);
  // Si solo se pasa un poco de una hoja, se ajusta a una única hoja (reducción máx. ~10 %)
  if (ranges.length > 1 && rr.height * mmPerPx <= maxH * 1.1) ranges = [{ top: 0, bottom: rr.height }];
  for (const r of ranges) {
    const sy = Math.max(0, Math.round(r.top * ratio));
    const sh = Math.min(cv.height - sy, Math.round((r.bottom - r.top) * ratio));
    const piece = document.createElement('canvas');
    piece.width = cv.width; piece.height = sh;
    const ctx = piece.getContext('2d');
    ctx.fillStyle = '#f5f6f8'; ctx.fillRect(0, 0, piece.width, piece.height);
    ctx.drawImage(cv, 0, sy, cv.width, sh, 0, 0, cv.width, sh);
    let w = contentW, h = sh * contentW / cv.width;
    if (h > maxH) { const k = maxH / h; w *= k; h = maxH; }
    if (!first) doc.addPage('a4', 'p');
    first = false;
    doc.setFillColor(245, 246, 248);
    doc.rect(0, 0, W, H, 'F');
    doc.addImage(piece.toDataURL('image/jpeg', 0.95), 'JPEG', (W - w) / 2, M, w, h);
  }

  const slug = (S.opts.client || (S.sel && S.sel.client) || 'cliente').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'cliente';
  const filename = `Renovacion_ahorro_${slug}.pdf`;
  let dl = null;
  try { if (window.claude && typeof window.claude.use === 'function') dl = await window.claude.use('downloads'); } catch (e) { dl = null; }
  if (dl) { await dl.save({ filename, data: doc.output('blob') }); }
  else { doc.save(filename); }
}
function pdfError(e) {
  if (e && e.code === 'declined') return ['Descarga cancelada.', ''];
  if (e && e.message === 'lib') return ['No se han podido cargar las herramientas de PDF. Revisa la conexión y recarga la página.', 'err'];
  return ['No he podido generar el PDF. Inténtalo de nuevo.', 'err'];
}

/* ===== Interfaz ===== */
function status(msg, cls) { const s = $('status'); s.textContent = msg || ''; s.className = cls || ''; }

function refreshState() {
  $('adv').hidden = true; $('dlRow').hidden = true; $('previewWrap').hidden = true; $('go').disabled = !S.sheets.length;
}
function resetAll() {
  S.file = null; S.sheets = []; S.sel = null; S.opts = { client: '', period: '', showNames: true, types: {}, pick: '' };
  $('file').value = ''; $('fileInfo').hidden = true; $('picker').hidden = true;
  refreshState(); status('');
}

async function loadFile(f) {
  if (!f) return;
  if (!/\.(xlsx|xlsm|xls)$/i.test(f.name)) { status('Ese archivo no es un Excel (.xls / .xlsx). Prueba con otro.', 'err'); return; }
  resetAll(); S.file = f;
  $('fnm').textContent = f.name; $('fsz').textContent = fmtSize(f.size); $('fileInfo').hidden = false;
  if (!window.XLSX) { status('No se ha podido cargar el lector de Excel. Revisa la conexión y recarga la página.', 'err'); return; }
  status('Leyendo el Excel…');
  try {
    const buf = await f.arrayBuffer();
    const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellStyles: true });
    const all = parseWorkbookV2(wb);
    S.sheets = all.filter(s => !s.error);
    if (!S.sheets.length) {
      status(all.some(s => s.error)
        ? 'El Excel no trae los importes calculados. Ábrelo en Excel, guárdalo (Ctrl+G) y vuelve a subirlo.'
        : 'No he encontrado ninguna simulación de luz o gas. Recuerda: la columna D es la oferta actual y de la E en adelante, las ofertas a comparar.', 'err');
      return;
    }
    status(`${S.sheets.length === 1 ? 'Simulación encontrada' : S.sheets.length + ' simulaciones encontradas'}. Pulsa “Continuar”.`);
    $('go').disabled = false;
  } catch (e) { status('No he podido leer el archivo. ¿Está dañado o protegido con contraseña?', 'err'); }
}

function showPicker(msg) {
  $('pickMsg').textContent = msg;
  $('chips').innerHTML = S.sheets.map((s, i) => `<button class="chip${S.sel === s ? ' on' : ''}" data-i="${i}">${esc(s.name)} <small>· ${esc(s.client || (s.cols.length - 1) + ' ofertas')}</small></button>`).join('');
  $('picker').hidden = false;
}

function prepareOptions() {
  const sh = S.sel;
  S.opts.client = S.opts.client || sh.client || '';
  if (!S.opts.period && sh.periodTxt) S.opts.period = sh.periodTxt;
  $('oClient').value = S.opts.client; $('oPeriod').value = S.opts.period || '';
  $('namesRow').hidden = !sh.hasBrands; $('oNames').checked = S.opts.showNames;
  const mv = buildModelV2(sh, { types: S.opts.types, showNames: false });
  $('typesTbl').innerHTML = `<thead><tr><th>Oferta</th><th>Columna</th><th>Tipo</th></tr></thead><tbody>` + mv.offers.map(o =>
    `<tr><td>${esc(o.label)}${o.brand ? ` <span class="tag">(${esc(o.brand)})</span>` : ''}</td><td>${o.letter}${o.typeText ? ` <span class="tag">· ${esc(v2Pretty(o.typeText))}</span>` : ''}</td>
     <td><select data-col="${o.letter}"><option value="fix"${o.type === 'fix' ? ' selected' : ''}>Precio fijo</option><option value="idx"${o.type === 'idx' ? ' selected' : ''}>Indexado</option></select></td></tr>`).join('') + '</tbody>';
  const mm = compModel();
  $('oPick').innerHTML = `<option value="">La que más ahorra (recomendada)</option>` + mm.offers.map(o =>
    `<option value="${o.letter}">${esc(o.label)} · ${esc(o.sub)} · ${o.saving > 0 ? 'ahorra ' + E(o.saving) : 'sin ahorro'}</option>`).join('');
  $('oPick').value = S.opts.pick;
  $('pickRow').hidden = mm.offers.length < 2;
  $('adv').hidden = false; $('dlRow').hidden = false;
}
function prepareOptionsKeep() { const c = $('oClient').value, p = $('oPeriod').value; prepareOptions(); $('oClient').value = c; $('oPeriod').value = p; }

async function convert() {
  const btn = $('go'); btn.disabled = true;
  try {
    if (S.sheets.length && !S.sel) {
      const named = S.sheets.filter(s => s.client);
      if (S.sheets.length === 1) S.sel = S.sheets[0];
      else if (named.length === 1) S.sel = named[0];
      else { showPicker('Hay varias simulaciones en este Excel. ¿Cuál quieres convertir?'); status(''); btn.disabled = false; return; }
    }
    $('picker').hidden = S.sheets.length < 2;
    if (S.sheets.length > 1 && S.sel) showPicker('Simulación elegida (puedes cambiarla):');
    status('Generando la vista previa…');
    prepareOptions(); renderReport();
    $('adv').open = true;
    status('Revisa la simulación y los ajustes del informe. Cuando esté todo, pulsa «Descargar PDF».', 'ok');
  } catch (e) { const [m, c] = pdfError(e); status(m, c); }
  btn.disabled = false;
}

const drop = $('drop'), fin = $('file');
drop.addEventListener('click', () => fin.click());
drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fin.click(); } });
['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => loadFile(e.dataTransfer.files[0]));
document.addEventListener('dragover', e => e.preventDefault());
document.addEventListener('drop', e => { if (!drop.contains(e.target)) e.preventDefault(); });
fin.addEventListener('change', () => loadFile(fin.files[0]));
$('rm').addEventListener('click', resetAll);
$('go').addEventListener('click', convert);
$('chips').addEventListener('click', e => {
  const b = e.target.closest('.chip'); if (!b) return;
  S.sel = S.sheets[+b.dataset.i]; S.opts.client = ''; S.opts.period = ''; S.opts.types = {}; S.opts.pick = ''; convert();
});
$('oClient').addEventListener('input', e => { S.opts.client = e.target.value; renderReport(); });
$('oPeriod').addEventListener('input', e => { S.opts.period = e.target.value; renderReport(); });
$('oNames').addEventListener('change', e => { S.opts.showNames = e.target.checked; prepareOptionsKeep(); renderReport(); });
$('oPick').addEventListener('change', e => { S.opts.pick = e.target.value; renderReport(); });
$('typesTbl').addEventListener('change', e => {
  const s = e.target.closest('select'); if (!s) return;
  S.opts.types[s.dataset.col] = s.value; prepareOptionsKeep(); renderReport();
});
async function downloadNow() { status('Generando el PDF…'); try { await makePdf(); status('PDF descargado ✓', 'ok'); } catch (e) { const [m, c] = pdfError(e); status(m, c); } }
$('regen').addEventListener('click', () => { renderReport(); downloadNow(); });
$('dl').addEventListener('click', downloadNow);
