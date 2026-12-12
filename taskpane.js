/* Irrigation Checkbook – setup panel (Excel add-in).
   Reads and writes the yellow answer cells of the workbook's Questions tab; the workbook does all the calculations. */
'use strict';
const COLS = ['C', 'D', 'E', 'F', 'G'];
const S = { lang: 0, col: 0, adv: false, wb: null };
let busy = 0, refreshTimer = null;

const $ = (sel, el = document) => el.querySelector(sel);
const tx = k => { const v = T[k]; return v ? (v[S.lang] || v[0]) : k; };
const px = k => P[k][S.lang] || P[k][0];

/* ---------- dates: Excel serial <-> yyyy-mm-dd ---------- */
const EPOCH = Date.UTC(1899, 11, 30);
function serialToIso(n) { if (typeof n !== 'number' || !isFinite(n)) return ''; const d = new Date(EPOCH + Math.round(n) * 86400000); return d.toISOString().slice(0, 10); }
function isoToSerial(s) { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s); return m ? Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / 86400000) : null; }
function serialToUs(n) { const s = serialToIso(n); return s ? `${s.slice(5, 7)}/${s.slice(8, 10)}/${s.slice(0, 4)}` : ''; }

/* ---------- question lists ---------- */
function specs(w) {
  const A = w.fam === 'alfalfa';
  const season = [
    { k: 'start', t: 'date', q: 'qStart', h: A ? 'hStartA' : (w.winter ? 'hStartW' : 'hStart') },
    { k: 'weather', t: 'text', q: 'qWeather', h: 'hWeather' },
    { k: 'minRain', t: 'num', min: 0, max: 5, q: 'qMinRain', h: 'hMinRain' },
    { k: 'effRain', t: 'num', min: 0, max: 100, q: 'qEffRain', h: 'hEffRain' },
  ];
  if (A) season.push({ k: 'regrow', t: 'num', min: 0, max: 100, q: 'qRegrow', h: 'hRegrow' });
  const field = [
    { k: 'name', t: 'text', q: 'qName', h: 'hName' },
    { k: 'acres', t: 'num', min: 0.01, q: 'qAcres', h: 'hAcres' },
    { k: 'crop', t: 'list', list: 'crops', q: 'qCrop', h: 'hCrop' },
    { k: 'plant', t: 'date', q: A ? 'qPlantA' : 'qPlant', h: 'hPlant', usual: 'usualPlant' },
    { k: 'harv', t: 'date', q: A ? 'qHarvA' : 'qHarv', h: 'hHarv', usual: 'usualHarv' },
    { k: 'soil', t: 'list', list: 'soils', q: 'qSoil', h: 'hSoil' },
    { k: 'full', t: 'list', list: 'start', q: A ? 'qFullA' : 'qFull', h: 'hFull' },
    { k: 'fullV', t: 'num', min: 0, q: 'qFullV', h: 'hFullV', sub: true, show: v => listIndex('start', v('full')) > 0 },
    { k: 'sys', t: 'list', list: 'sys', q: 'qSys', h: 'hSys' },
    { k: 'wet', t: 'num', min: 5, max: 100, q: 'qWet', h: 'hWet', sub: true, show: v => /drip|micro/i.test(canonOf('sys', v('sys'))) },
    { k: 'flow', t: 'num', min: 0, q: 'qFlow', h: 'hFlow' },
    { k: 'unit', t: 'list', list: 'units', q: 'qUnit', h: 'hUnit' },
  ];
  if (A) field.push({ k: 'hours', t: 'num', min: 0.1, q: 'qHours', h: 'hHours', sub: true, show: v => /border|flood/i.test(canonOf('sys', v('sys'))) });
  const target = [
    { k: 'root', t: 'num', min: 1, max: 180, q: 'qRoot', h: 'hRoot', usual: 'recRoot', uLabel: 'rec' },
    { k: 'mad', t: 'num', min: 5, max: 100, q: 'qMad', h: 'hMad', usual: 'recMad', uLabel: 'rec' },
    { k: 'eff', t: 'num', min: 30, max: 100, q: 'qEff', h: 'hEff', usual: 'recEff', uLabel: 'rec' },
  ];
  const cut = A ? [
    { k: 'last', t: 'list', list: 'last', q: 'qLast', h: 'hLast' },
    { k: 'share', t: 'num', min: 10, max: 100, q: 'qShare', h: 'hShare', sub: true },
    { k: 'dry', t: 'num', min: 0, max: 30, q: 'qDryD', h: 'hDryD', usual: 'usualDry', uLabel: 'usual' },
    { k: 'hay', t: 'num', min: 0, max: 21, q: 'qHayD', h: 'hHayD', usual: 'usualHay', uLabel: 'usual' },
  ] : [];
  const adv = [
    { k: 'fc', t: 'num', min: 0, max: 60, q: 'aFc', h: 'hFc' },
    { k: 'wp', t: 'num', min: 0, max: 60, q: 'aWp', h: 'hWp' },
    { k: 'kc1', t: 'num', min: 0.05, max: 2, q: A ? 'aKc1A' : 'aKc1', h: 'hKc' },
    { k: 'kc2', t: 'num', min: 0.05, max: 2, q: 'aKc2', h: 'hKc' },
    { k: 'kc3', t: 'num', min: 0.05, max: 2, q: A ? 'aKc3A' : 'aKc3', h: 'hKc' },
  ];
  if (A) adv.push({ k: 'low', t: 'num', min: 0, max: 30, q: 'aLow', h: 'hLow' }, { k: 'fullD', t: 'num', min: 1, max: 60, q: 'aFull', h: 'hFullD' }, { k: 'fall', t: 'num', min: 0, max: 30, q: 'aFall', h: 'hFall' });
  else adv.push({ k: 'dryH', t: 'num', min: 0, max: 30, q: 'aDry', h: 'hDry' });
  adv.push({ k: 'rini', t: 'num', min: 1, max: 180, q: 'aRini', h: 'hRini' }, { k: 'p', t: 'num', min: 10, max: 80, q: 'aP', h: 'hP' });
  return { season, field, target, cut, adv };
}

/* ---------- workbook access ---------- */
const LIST_ROWS = { crops: [5, 18], soils: [20, 31], sys: [33, 42], start: [44, 47], last: [49, 52] };

async function readWorkbook() {
  return Excel.run(async ctx => {
    const q = ctx.workbook.worksheets.getItemOrNullObject('Questions');
    const ql = ctx.workbook.worksheets.getItemOrNullObject('QLists');
    await ctx.sync();
    if (q.isNullObject || ql.isNullObject) return null;
    const qr = q.getRange('A1:G80'); qr.load('values');
    const lr = ql.getRange('B1:E52'); lr.load('values');
    await ctx.sync();
    const vals = qr.values, lv = lr.values;
    const helper = vals.findIndex(r => r[0] === 'helper: irrigation system') + 1;
    let fam = null, mode = null;
    for (const f of ['annual', 'alfalfa']) for (const m of ['en', 'ml']) if (LAYOUT[f][m].hSys === helper) { fam = f; mode = m; }
    if (!fam) return null;
    const lists = {};
    for (const [name, [a, b]] of Object.entries(LIST_ROWS)) {
      lists[name] = [];
      for (let r = a; r <= b; r++) {
        const [canon, en, es, pa] = lv[r - 1];
        if (canon !== '' && canon !== null && en !== '' && en !== null) lists[name].push({ canon: String(canon), en: String(en), es: String(es || ''), pa: String(pa || '') });
      }
    }
    lists.units = [{ canon: 'gpm', en: 'gpm', es: '', pa: '' }, { canon: 'cfs', en: 'cfs', es: '', pa: '' }];
    const winter = lists.crops.some(o => /^winter/i.test(o.canon)) && !lists.crops.some(o => /^corn/i.test(o.canon));
    return { fam, mode, winter, R: LAYOUT[fam][mode], vals, lists };
  });
}

async function writeCell(addr, value) {
  busy++;
  try {
    await Excel.run(async ctx => {
      const r = ctx.workbook.worksheets.getItem('Questions').getRange(addr);
      if (value === null || value === '') r.clear('Contents'); else r.values = [[value]];
      await ctx.sync();
    });
  } finally { busy--; }
}

/* ---------- values ---------- */
function cell(key, col) { const w = S.wb, row = w.R[key]; if (!row) return ''; const v = w.vals[row - 1][col === undefined ? 2 : 2 + col]; return v === null ? '' : v; }
function optLabel(o) { const t = OPT_TR[o.en]; return (t && t[S.lang]) || [o.en, o.es, o.pa][S.lang] || o.en; }
function findOpt(list, v) {
  if (v === '' || v === null) return null;
  const s = String(v).trim();
  return S.wb.lists[list].find(o => [o.en, o.es, o.pa, o.canon].concat(OPT_TR[o.en] || []).some(x => x && String(x).trim() === s)) || null;
}
function listIndex(list, v) { const o = findOpt(list, v); return o ? S.wb.lists[list].indexOf(o) : -1; }
function canonOf(list, v) { const o = findOpt(list, v); return o ? o.canon : ''; }
function fmtNum(v, d = 2) { return typeof v === 'number' ? (Math.round(v * 10 ** d) / 10 ** d).toString() : String(v || ''); }

/* ---------- rendering ---------- */
function el(tag, attrs = {}, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) { if (k === 'class') e.className = v; else if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (v !== undefined && v !== null) e.setAttribute(k, v); }
  for (const c of kids) if (c !== null && c !== undefined) e.append(c.nodeType ? c : document.createTextNode(c));
  return e;
}

function render() {
  const app = $('#app'); app.innerHTML = '';
  const w = S.wb;
  if (!w) { CD.render(app, false); return; }   // no Questions tab: the crop-data screen works on any workbook with a Crops tab
  $('#title').textContent = tx(w.fam === 'alfalfa' ? 'titleA' : 'title');
  const sp = specs(w);
  app.append(el('p', { class: 'intro' }, tx('intro')));
  if (w.mode === 'en' && S.lang > 0) app.append(el('p', { class: 'note' }, px('enOnly')));

  app.append(el('h2', {}, tx('secSeason')));
  const sec1 = el('section'); sp.season.forEach(s => sec1.append(question(s, null))); app.append(sec1);

  app.append(el('h2', {}, tx('secFields')));
  const tabs = el('div', { class: 'tabs', id: 'tabs' });
  COLS.forEach((c, i) => tabs.append(el('button', { 'data-i': i, onclick: () => { S.col = i; render(); } }, '')));
  app.append(tabs);
  const sec2 = el('section'); sp.field.forEach(s => sec2.append(question(s, S.col))); app.append(sec2);
  app.append(el('h2', {}, tx('secTarget')));
  const sec3 = el('section'); sp.target.forEach(s => sec3.append(question(s, S.col))); app.append(sec3);
  if (sp.cut.length) {
    app.append(el('h2', {}, tx('secCut')));
    const sec4 = el('section'); sp.cut.forEach(s => sec4.append(question(s, S.col))); app.append(sec4);
  }
  app.append(el('h2', {}, tx(w.fam === 'alfalfa' ? 'secResultA' : 'secResult')));
  app.append(el('div', { class: 'result', id: 'result' }));
  app.append(el('button', { class: 'linkbtn', id: 'advBtn', onclick: () => { S.adv = !S.adv; render(); } }, px(S.adv ? 'hideAdv' : 'showAdv')));
  if (S.adv) {
    app.append(el('h2', {}, tx(w.fam === 'alfalfa' ? 'secAdvA' : 'secAdv')));
    const sec5 = el('section'); sp.adv.forEach(s => sec5.append(question(s, S.col))); app.append(sec5);
  }
  app.append(el('button', { class: 'primary', onclick: goSummary }, px('goSummary')));
  app.append(el('button', { class: 'linkbtn', onclick: () => CD.render($('#app'), true) }, 'Update crop data from GitHub (crop-data)'));
  update();
}

function question(s, col) {
  const id = `f_${s.k}`;
  let input;
  if (s.t === 'list') {
    input = el('select', { id });
    input.append(el('option', { value: '' }, px('pick')));
    S.wb.lists[s.list].forEach((o, i) => input.append(el('option', { value: String(i) }, optLabel(o))));
  } else {
    input = el('input', { id, type: s.t === 'date' ? 'date' : 'text', inputmode: s.t === 'num' ? 'decimal' : null, autocomplete: 'off' });
  }
  input.addEventListener('change', () => save(s, col, input));
  const box = el('div', { class: 'q' + (s.sub ? ' sub' : ''), 'data-k': s.k },
    el('label', { for: id }, tx(s.q).trim()), input, el('span', { class: 'err' }), el('span', { class: 'help' }, tx(s.h)));
  box._spec = s; box._col = col;
  return box;
}

function update() {
  const w = S.wb; if (!w) return;
  const valOf = k => cell(k, S.col);
  document.querySelectorAll('.q').forEach(box => {
    const s = box._spec, col = box._col, input = box.querySelector('input,select');
    const v = cell(s.k, col === null ? undefined : col);
    if (document.activeElement !== input && !box.classList.contains('invalid')) {
      if (s.t === 'list') { const i = listIndex(s.list, v); input.value = i >= 0 ? String(i) : ''; }
      else if (s.t === 'date') input.value = typeof v === 'number' ? serialToIso(v) : '';
      else input.value = v === '' ? '' : (typeof v === 'number' ? fmtNum(v, 4) : String(v));
    }
    if (s.usual) {
      const u = cell(s.usual, col);
      const shown = s.t === 'date' ? serialToUs(u) : fmtNum(u, 1);
      if (s.t !== 'date') input.placeholder = shown ? px('blankUsual') + shown : '';
      box.querySelector('.help').textContent = tx(s.h) + (shown ? `  (${(s.uLabel ? tx(s.uLabel) : tx(s.k === 'plant' ? (w.fam === 'alfalfa' ? 'uPlantA' : 'uPlant') : (w.fam === 'alfalfa' ? 'uHarvA' : 'uHarv'))).trim()}: ${shown})` : '');
    }
    if (s.show) box.style.display = s.show(valOf) ? '' : 'none';
  });
  // field tabs
  document.querySelectorAll('#tabs button').forEach(b => {
    const i = +b.dataset.i, name = cell('name', i), chk = cell('check', i);
    b.textContent = `F0${i + 1}${name ? ' · ' + name : ''}`;
    b.title = String(name || '');
    b.classList.toggle('on', i === S.col);
    b.classList.toggle('ok', chk === 'OK');
  });
  // result
  const res = $('#result'); if (res) {
    res.innerHTML = '';
    const chk = String(cell('check', S.col) || '');
    if (chk) res.append(el('div', { class: 'check ' + (chk === 'OK' ? 'ok' : 'bad') }, `${tx('rCheck').trim()}: ${chk}`));
    const rows = [['rNet', 'net'], ['rGross', 'gross'], ['rHours', 'hoursRes']];
    if (w.fam === 'alfalfa') rows.push(['rNote', 'note']);
    for (const [lab, k] of rows) {
      const v = cell(k, S.col);
      if (v !== '' && v !== null) res.append(el('div', { class: 'row' }, el('span', {}, tx(lab).trim()), el('b', {}, typeof v === 'number' ? fmtNum(v, 2) : String(v))));
    }
    if (!res.children.length) res.append(el('div', { class: 'muted' }, tx('hCheck')));
  }
}

/* ---------- saving ---------- */
function validate(s, raw) {
  if (raw === '') return { ok: true, value: '' };
  if (s.t === 'date') { const n = isoToSerial(raw); return n ? { ok: true, value: n } : { ok: false, msg: px('num') }; }
  if (s.t === 'num') {
    const n = Number(String(raw).replace(',', '.').replace('%', '').trim());
    if (!isFinite(n)) return { ok: false, msg: px('num') };
    if (s.max !== undefined && (n < s.min || n > s.max)) return { ok: false, msg: px('range').replace('{a}', s.min).replace('{b}', s.max) };
    if (s.min !== undefined && n < s.min) return { ok: false, msg: px('min').replace('{a}', s.min) };
    return { ok: true, value: n };
  }
  if (s.t === 'list') { const o = S.wb.lists[s.list][+raw]; return { ok: true, value: o ? o.en : '' }; }
  return { ok: true, value: String(raw).trim() };
}

async function save(s, col, input) {
  const box = input.closest('.q'), err = box.querySelector('.err');
  const r = validate(s, input.value);
  if (!r.ok) { box.classList.add('invalid'); err.textContent = r.msg; return; }
  box.classList.remove('invalid'); err.textContent = '';
  const addr = `${col === null ? 'C' : COLS[col]}${S.wb.R[s.k]}`;
  try {
    await writeCell(addr, r.value);
    await refresh();
    toast(px('saved'));
  } catch (e) { toast(px('error') + (e && e.message ? e.message : e)); }
}

async function setLanguage(i) {
  S.lang = i;
  try { localStorage.setItem('checkbookLang', String(i)); } catch (e) { /* storage may be unavailable */ }
  if (S.wb && S.wb.mode === 'ml') { try { await writeCell(`C${S.wb.R.lang}`, LANGS[i]); await refresh(false); } catch (e) { toast(px('error') + e.message); } }
  render();
}

async function goSummary() {
  try { await Excel.run(async ctx => { ctx.workbook.worksheets.getItem('Summary').activate(); await ctx.sync(); }); } catch (e) { /* no Summary tab */ }
}

async function refresh(redraw) {
  const fresh = await readWorkbook();
  const changedShape = !S.wb || !fresh || fresh.fam !== S.wb.fam || fresh.mode !== S.wb.mode;
  S.wb = fresh;
  if (fresh && fresh.mode === 'ml') {
    const li = LANGS.indexOf(String(cell('lang')));
    if (li >= 0 && li !== S.lang) { S.lang = li; $('#lang').value = String(li); redraw = true; }
  }
  if (redraw || changedShape) render(); else update();
}

function toast(msg) { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('show'), 1800); }

window.renderSetup = () => { $('#title').textContent = tx('title'); render(); };

/* ---------- start ---------- */
Office.onReady(async () => {
  try { const v = localStorage.getItem('checkbookLang'); if (v !== null) S.lang = +v || 0; } catch (e) { /* ignore */ }
  $('#lang').value = String(S.lang);
  $('#lang').addEventListener('change', e => setLanguage(+e.target.value));
  $('#msg').textContent = px('loading');
  try { await refresh(true); }
  catch (e) { S.wb = null; CD.render($('#app'), false); return; }
  // keep the panel in step when someone types in the Questions tab directly
  try {
    await Excel.run(async ctx => {
      ctx.workbook.worksheets.getItem('Questions').onChanged.add(async () => {
        if (busy) return;
        clearTimeout(refreshTimer); refreshTimer = setTimeout(() => refresh().catch(() => {}), 400);
      });
      await ctx.sync();
    });
  } catch (e) { /* older Excel: the panel refreshes after each answer instead */ }
});
