/* Irrigation Checkbook – "Update crop data" (Excel add-in).
   Brings the values on a workbook's Crops tab up to date with the published California crop table
   (github.com/shawnCIT/crop-data). Works on any workbook with a Crops tab; no Questions tab needed.
   Only value cells change: formula cells (e.g. MAD = p) and crop names are never overwritten. */
'use strict';
const CD = (() => {
  const SRC = 'https://raw.githubusercontent.com/shawnCIT/crop-data/main/dist/crops_california.json';
  const REPO = 'https://github.com/shawnCIT/crop-data';
  const DIST = 'https://raw.githubusercontent.com/shawnCIT/crop-data/main/dist/';
  // Lookups tab blocks: header (start, lower case) of the name column, value columns, published list
  const LK = [
    { key: 'soil', file: 'soil_textures.json', list: 'textures', name: 'texture', title: 'Soil textures', prop: 'SoilData',
      head: 'soil texture', cols: [['saturation', 'sat', 'Saturation (vol %)'], ['field capacity', 'fc', 'Field capacity (vol %)'], ['permanent wilting', 'pwp', 'Wilting point (vol %)']] },
    { key: 'irr', file: 'irrigation_systems.json', list: 'systems', name: 'system', title: 'Irrigation systems', prop: 'IrrigationData',
      head: 'irrigation system', cols: [['application efficiency', 'eff', 'Application efficiency']] }];
  // Crops-tab header (start of text, lower case) -> crop-data field. The longest match wins.
  const MAP = [
    ['crop', 'crop'], ['group', 'group'], ['kc initial', 'kc_ini'], ['kc full cover', 'kc_mid'], ['kc mid', 'kc_mid'], ['kc end', 'kc_end'],
    ['planting', 'start'], ['leafout', 'start'], ['end of initial stage', 'end_ini'], ['start of mid-season', 'mid'],
    ['start of late season', 'late'], ['harvest / end of season', 'end'], ['end of season', 'end'],
    ['max root depth', 'root_max_in'], ['initial root depth', 'root_ini_in'], ['p –', 'p'], ['p -', 'p'], ['p (', 'p'],
    ['days with no irrigation before harvest', 'dry_days'], ['days at low kc after cutting', 'cut_low_days'],
    ['days from cutting to full cover', 'cut_full_days'], ['days kc falls before cutting', 'cut_fall_days'],
    ['days to dry after irrigation', 'cut_dry_days'], ['hay on field after cutting', 'hay_days'],
    ['mad', 'mad'], ['notes', 'notes']];
  const LABEL = { group: 'Group', kc_ini: 'Kc initial', kc_mid: 'Kc full cover', kc_end: 'Kc end', start: 'Planting / leafout',
    end_ini: 'End of initial stage', mid: 'Start of mid-season', late: 'Start of late season', end: 'End of season',
    root_max_in: 'Max root depth (in)', root_ini_in: 'Initial root depth (in)', p: 'p', mad: 'MAD',
    dry_days: 'Days with no irrigation before harvest', cut_low_days: 'Days at low Kc after cutting',
    cut_full_days: 'Days from cutting to full cover', cut_fall_days: 'Days Kc falls before cutting',
    cut_dry_days: 'Days to dry before cutting', hay_days: 'Hay on field (days)', notes: 'Notes' };
  const DATES = new Set(['start', 'end_ini', 'mid', 'late', 'end']);
  const TEXT = new Set(['group', 'notes', 'crop']);
  let S = null;          // last check: { pub, sh, items, adds }
  let back = false;      // show "back to setup questions"

  const pad = n => String(n).padStart(2, '0');
  function keyOf(h) {
    h = String(h || '').trim().toLowerCase();
    let best = null;
    for (const [t, k] of MAP) if (h.startsWith(t) && (!best || t.length > best[0].length)) best = [t, k];
    return best ? best[1] : null;
  }
  function norm(k, v) {
    if (v === null || v === undefined || v === '') return '';
    if (DATES.has(k)) {
      if (typeof v === 'number') { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5); return `${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; }
      const m = /^\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*$/.exec(String(v));
      return m ? `${pad(+m[1])}-${pad(+m[2])}` : String(v).trim();
    }
    if (TEXT.has(k)) return String(v).trim();
    const n = typeof v === 'number' ? v : Number(String(v).trim());
    return isFinite(n) ? Math.round(n * 1e6) / 1e6 : String(v).trim();
  }
  const same = (a, b) => (typeof a === 'number' && typeof b === 'number') ? Math.abs(a - b) < 1e-6 : a === b;
  function shown(k, v) {
    if (v === '' || v === null || v === undefined) return '(blank)';
    if ((k === 'p' || k === 'mad') && typeof v === 'number' && v <= 1) return Math.round(v * 100) + '%';
    if (k === 'notes') { const s = String(v); return s.length > 60 ? s.slice(0, 57) + '…' : s; }
    return String(v);
  }

  /* ---------- read ---------- */
  async function fetchPublished() {
    const r = await fetch(SRC + '?t=' + Date.now(), { cache: 'no-store' });
    if (!r.ok) throw new Error('GitHub answered ' + r.status);
    const d = await r.json();
    if (!d || !Array.isArray(d.crops)) throw new Error('unexpected file format');
    d.byId = new Map(d.crops.map(c => [c.id, c]));
    d.byName = new Map(d.crops.map(c => [c.crop.trim().toLowerCase(), c]));
    return d;
  }

  async function readSheet() {
    return Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject('Crops');
      const fd = ctx.workbook.worksheets.getItemOrNullObject('Field Data');
      await ctx.sync();
      if (ws.isNullObject) return null;
      const r = ws.getRange('A1:Z80'); r.load('values,formulas');
      let fdr = null;
      if (!fd.isNullObject) { fdr = fd.getUsedRangeOrNullObject(true); fdr.load('formulas'); }
      let props = null;
      try { props = ctx.workbook.properties.custom; props.load('items/key,items/value'); } catch (e) { props = null; }
      await ctx.sync();
      const V = r.values, F = r.formulas;
      const h = V.findIndex(row => String(row[0]).trim().toLowerCase() === 'crop');
      if (h < 0) return { bad: 'The Crops tab has no header row starting with "Crop".' };
      const keys = V[h].map(keyOf);
      // Last usable crop row: the largest Crops!$A$n:$A$m range used by Field Data, else 24 rows.
      let lastRow = h + 24;  // 0-based index of the last slot
      if (fdr && !fdr.isNullObject) {
        let m, best = 0; const re = /Crops!\$A\$(\d+):\$A\$(\d+)/g;
        for (const row of fdr.formulas) for (const f of row) if (typeof f === 'string' && f.includes('Crops!')) { re.lastIndex = 0; while ((m = re.exec(f))) best = Math.max(best, +m[2]); }
        if (best > h + 1) lastRow = best - 1;
      }
      const rows = [], free = [];
      for (let i = h + 1; i <= Math.min(lastRow, V.length - 1); i++) {
        const name = String(V[i][0]).trim();
        if (name) rows.push({ i, name, V: V[i], F: F[i] }); else if (!String(F[i][0]).startsWith('=')) free.push(i);
      }
      const prop = k => { if (!props) return null; const p = props.items.find(x => x.key === k); return p ? p.value : null; };
      let ids = {}; try { ids = JSON.parse(prop('CropDataIds') || '{}'); } catch (e) { ids = {}; }
      const blankF = {}; free.forEach(i => { blankF[i] = F[i]; });
      return { h, keys, rows, free, blankF, ids, ver: prop('CropDataVersion'), date: prop('CropDataDate'), propsOk: !!props };
    });
  }

  async function fetchLookups() {
    const out = {};
    await Promise.all(LK.map(async L => {
      try { const r = await fetch(DIST + L.file + '?t=' + Date.now(), { cache: 'no-store' }); if (r.ok) out[L.key] = await r.json(); }
      catch (e) { /* table not published: skip it */ }
    }));
    return out;
  }

  // Read the soil and irrigation blocks of the Lookups tab and compare them with the published tables.
  async function readLookups(pubL) {
    return Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject('Lookups');
      await ctx.sync();
      if (ws.isNullObject) return null;
      const r = ws.getRange('A1:Z60'); r.load('values,formulas');
      let props = null;
      try { props = ctx.workbook.properties.custom; props.load('items/key,items/value'); } catch (e) { props = null; }
      await ctx.sync();
      const V = r.values, F = r.formulas;
      const prop = k => { if (!props) return null; const p = props.items.find(x => x.key === k); return p ? p.value : null; };
      const blocks = [];
      for (const L of LK) {
        const pub = pubL[L.key]; if (!pub) continue;
        let hr = -1, hc = -1;
        for (let i = 0; i < V.length && hr < 0; i++) for (let j = 0; j < V[i].length; j++)
          if (String(V[i][j]).trim().toLowerCase().startsWith(L.head)) { hr = i; hc = j; break; }
        if (hr < 0) continue;
        const cols = L.cols.map(([h, k, lab]) => {
          for (let j = hc + 1; j < Math.min(hc + 8, V[hr].length); j++) if (String(V[hr][j]).trim().toLowerCase().startsWith(h)) return { j, k, lab };
          return null;
        }).filter(Boolean);
        const byName = new Map(pub[L.list].map(x => [String(x[L.name]).trim().toLowerCase(), x]));
        const diffs = [], seen = new Set(), notPub = [];
        for (let i = hr + 1; i < V.length; i++) {
          const nm = String(V[i][hc]).trim(); if (!nm) break;
          const x = byName.get(nm.toLowerCase());
          if (!x) { notPub.push(nm); continue; }
          seen.add(x.id);
          for (const c of cols) {
            if (String(F[i][c.j]).startsWith('=') || x[c.k] === null || x[c.k] === undefined) continue;
            const a = norm('n', V[i][c.j]), b = norm('n', x[c.k]);
            if (!same(a, b)) diffs.push({ i, j: c.j, name: nm, lab: c.lab, old: a, nv: b });
          }
        }
        const notWb = pub[L.list].filter(x => !seen.has(x.id)).map(x => x[L.name]);
        blocks.push({ L, pub, diffs, notPub, notWb, ver: prop(L.prop + 'Version') });
      }
      return { blocks, propsOk: !!props };
    });
  }

  function compare(pub, sh) {
    const items = [], matched = new Set(), groups = new Set();
    for (const row of sh.rows) {
      const c = (sh.ids[row.name] && pub.byId.get(sh.ids[row.name])) || pub.byName.get(row.name.toLowerCase());
      if (!c) { items.push({ row, c: null, diffs: [] }); continue; }
      matched.add(c.id); groups.add(c.group);
      const diffs = [];
      sh.keys.forEach((k, j) => {
        if (!k || k === 'crop') return;
        const nv = c[k];
        if (nv === null || nv === undefined) return;               // crop-data has no value: leave the cell
        if (String(row.F[j]).startsWith('=')) return;              // never overwrite a formula
        const a = norm(k, row.V[j]), b = norm(k, nv);
        if (!same(a, b)) diffs.push({ j, k, old: a, nv: b });
      });
      items.push({ row, c, diffs, renamed: c.crop !== row.name });
    }
    for (const row of sh.rows) { const g = String(row.V[sh.keys.indexOf('group')] || '').trim(); if (g) groups.add(g); }
    const adds = pub.crops.filter(c => !matched.has(c.id) && !sh.rows.some(r => r.name.toLowerCase() === c.crop.toLowerCase()) && groups.has(c.group));
    return { items, adds };
  }

  /* ---------- write ---------- */
  async function apply() {
    const pick = [...document.querySelectorAll('#cdList input[type=checkbox]:checked')];
    const upd = pick.filter(x => x.dataset.t === 'u').map(x => S.items[+x.dataset.n]);
    const add = pick.filter(x => x.dataset.t === 'a').map(x => S.adds[+x.dataset.n]);
    const lkPick = pick.filter(x => x.dataset.t === 'l').map(x => S.lk.blocks[+x.dataset.n]);
    if (add.length > S.sh.free.length) { toast(`Only ${S.sh.free.length} empty crop rows – untick some crops to add.`); return; }
    const btn = $('#cdApply'); if (btn) btn.disabled = true;
    try {
      await Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem('Crops');
        const put = (i, j, k, v) => {
          const cell = ws.getCell(i, j);
          if (DATES.has(k)) cell.numberFormat = [['@']];
          cell.values = [[v === null || v === undefined ? '' : v]];
        };
        for (const it of upd) for (const d of it.diffs) put(it.row.i, d.j, d.k, it.c[d.k]);
        const free = S.sh.free.slice();
        for (const c of add) {
          const i = free.shift();
          ws.getCell(i, 0).values = [[c.crop]];
          S.sh.keys.forEach((k, j) => {
            if (!k || k === 'crop' || c[k] === null || c[k] === undefined) return;
            if (String((S.sh.blankF[i] || [])[j] || '').startsWith('=')) return;
            put(i, j, k, c[k]);
          });
        }
        if (S.lk) {
          const lw = ctx.workbook.worksheets.getItem('Lookups');
          for (const b of lkPick) for (const d of b.diffs) lw.getCell(d.i, d.j).values = [[d.nv]];
          if (S.lk.propsOk) for (const b of S.lk.blocks) if (!b.diffs.length || lkPick.includes(b)) {
            ctx.workbook.properties.custom.add(b.L.prop + 'Version', String(b.pub.version));
          }
        }
        if (S.sh.propsOk) {
          const ids = Object.assign({}, S.sh.ids);
          for (const it of S.items) if (it.c) ids[it.row.name] = it.c.id;
          for (const c of add) ids[c.crop] = c.id;
          const pc = ctx.workbook.properties.custom;
          pc.add('CropDataVersion', String(S.pub.version));
          pc.add('CropDataDate', String(S.pub.date));
          pc.add('CropDataIds', JSON.stringify(ids));
        }
        await ctx.sync();
      });
      const n = upd.reduce((a, it) => a + it.diffs.length, 0) + lkPick.reduce((a, b) => a + b.diffs.length, 0);
      toast(`Crop data ${S.pub.version}: ${n} value${n === 1 ? '' : 's'} updated${add.length ? `, ${add.length} crop${add.length === 1 ? '' : 's'} added` : ''}.`);
      await check();
    } catch (e) {
      toast('Could not write to the workbook: ' + (e && e.message ? e.message : e));
      if (btn) btn.disabled = false;
    }
  }

  /* ---------- screen ---------- */
  async function check() {
    const box = $('#cdBody'); if (!box) return;
    box.innerHTML = ''; box.append(el('p', { class: 'muted' }, 'Checking…'));
    let pub, sh;
    let lk = null;
    try {
      let pubL;
      [pub, sh, pubL] = await Promise.all([fetchPublished(), readSheet(), fetchLookups()]);
      try { lk = await readLookups(pubL); } catch (e) { lk = null; }
    }
    catch (e) { box.innerHTML = ''; box.append(el('p', { class: 'check bad' }, 'Could not check: ' + (e && e.message ? e.message : e))); return; }
    box.innerHTML = '';
    if (!sh) { box.append(el('p', { class: 'muted' }, 'This workbook has no Crops tab. Open an Irrigation Checkbook and click the button again.')); return; }
    if (sh.bad) { box.append(el('p', { class: 'check bad' }, sh.bad)); return; }
    const { items, adds } = compare(pub, sh);
    S = { pub, sh, items, adds, lk };

    const st = el('div', { class: 'result' },
      el('div', { class: 'row' }, el('span', {}, 'Published crop table'), el('b', {}, `${pub.version} (${pub.date})`)),
      el('div', { class: 'row' }, el('span', {}, 'This workbook'), el('b', {}, sh.ver ? `${sh.ver} (${sh.date || ''})` : 'not yet updated')));
    if (lk) for (const b of lk.blocks) st.append(el('div', { class: 'row' }, el('span', {}, `${b.L.title}: published / here`), el('b', {}, `${b.pub.version} / ${b.ver || '–'}`)));
    box.append(st);
    if (pub.change) box.append(el('p', { class: 'muted' }, `Latest change: ${pub.change}`));

    const list = el('div', { id: 'cdList' });
    const changed = items.filter(it => it.c && it.diffs.length);
    const nChanges = changed.reduce((a, it) => a + it.diffs.length, 0);
    list.append(el('h2', {}, `Crops on this workbook (${items.length})`));
    if (!changed.length) list.append(el('div', { class: 'check ok' }, 'All crop values match the published table.'));
    items.forEach((it, n) => {
      if (!it.c) { list.append(el('div', { class: 'cd-crop muted' }, `${it.row.name} – not in crop-data (left as is)`)); return; }
      const head = el('label', { class: 'cd-head' });
      if (it.diffs.length) head.append(el('input', { type: 'checkbox', checked: 'checked', 'data-t': 'u', 'data-n': String(n) }));
      head.append(el('b', {}, it.row.name), el('span', { class: 'muted' }, ` ${it.c.id}` + (it.diffs.length ? ` · ${it.diffs.length} change${it.diffs.length === 1 ? '' : 's'}` : ' · up to date')));
      const c = el('div', { class: 'cd-crop' }, head);
      if (it.renamed) c.append(el('div', { class: 'muted' }, `Called "${it.c.crop}" in crop-data. The name here is kept, so fields that use it still work.`));
      it.diffs.forEach(d => c.append(el('div', { class: 'cd-diff' }, el('span', {}, LABEL[d.k] || d.k), el('span', {}, `${shown(d.k, d.old)} → `, el('b', {}, shown(d.k, d.nv))))));
      list.append(c);
    });
    if (adds.length) {
      list.append(el('h2', {}, `Other crops in crop-data (${adds.length})`));
      list.append(el('p', { class: 'muted' }, sh.free.length
        ? `Tick a crop to add it to the Crops tab (${sh.free.length} empty row${sh.free.length === 1 ? '' : 's'}). It then appears in the crop list on Field Data.`
        : 'The Crops tab has no empty rows, so crops cannot be added here.'));
      adds.forEach((c, n) => {
        const lab = el('label', { class: 'cd-head' });
        if (sh.free.length) lab.append(el('input', { type: 'checkbox', 'data-t': 'a', 'data-n': String(n) }));
        lab.append(el('b', {}, c.crop), el('span', { class: 'muted' }, ` ${c.id} · Kc ${c.kc_ini} / ${c.kc_mid} / ${c.kc_end}`));
        list.append(el('div', { class: 'cd-crop' }, lab));
      });
    }
    let nLk = 0, lkVer = false;
    if (lk && lk.blocks.length) {
      list.append(el('h2', {}, 'Lookups tab: soil textures and irrigation systems'));
      lk.blocks.forEach((b, n) => {
        nLk += b.diffs.length; if (b.ver !== String(b.pub.version)) lkVer = true;
        const head = el('label', { class: 'cd-head' });
        if (b.diffs.length) head.append(el('input', { type: 'checkbox', checked: 'checked', 'data-t': 'l', 'data-n': String(n) }));
        head.append(el('b', {}, b.L.title), el('span', { class: 'muted' }, b.diffs.length ? ` · ${b.diffs.length} change${b.diffs.length === 1 ? '' : 's'}` : ' · up to date'));
        const c = el('div', { class: 'cd-crop' }, head);
        b.diffs.forEach(d => c.append(el('div', { class: 'cd-diff' }, el('span', {}, `${d.name}: ${d.lab}`), el('span', {}, `${shown('n', d.old)} → `, el('b', {}, shown('n', d.nv))))));
        if (b.notWb.length) c.append(el('div', { class: 'muted' }, `In crop-data but not on this tab (not added): ${b.notWb.join(', ')}`));
        if (b.notPub.length) c.append(el('div', { class: 'muted' }, `On this tab but not in crop-data (left as is): ${b.notPub.join(', ')}`));
        list.append(c);
      });
    }
    box.append(list);
    const needVer = sh.ver !== String(pub.version) || lkVer;
    const allChanges = nChanges + nLk;
    if (allChanges || (adds.length && sh.free.length) || needVer) {
      box.append(el('button', { class: 'primary', id: 'cdApply', onclick: apply },
        allChanges ? `Apply ticked changes` : (needVer ? `Record the versions (no value changes)` : 'Add ticked crops')));
      box.append(el('p', { class: 'muted' }, 'Only value cells on the Crops and Lookups tabs change. Formulas, crop names and your entries on Field Data are not touched. Excel recalculates the fields at once; use Undo history or a saved copy to go back.'));
    }
    if (!sh.propsOk) box.append(el('p', { class: 'note' }, 'This Excel version cannot store the crop-data version in the workbook; the values are still updated.'));
  }

  function render(app, canGoBack) {
    back = !!canGoBack;
    app.innerHTML = '';
    $('#title').textContent = 'Crop data – update from GitHub';
    app.append(el('p', { class: 'intro' }, 'Brings the values on this workbook\'s Crops tab (Kc, stage dates, root depths, p / MAD, days) and Lookups tab (soil textures, irrigation efficiencies) up to date with the published tables in crop-data. You see every change before anything is written.'));
    app.append(el('div', { id: 'cdBody' }));
    app.append(el('button', { class: 'linkbtn', onclick: check }, 'Check again'));
    app.append(el('a', { class: 'linkbtn', href: REPO, target: '_blank', rel: 'noopener' }, ' Open the crop table on GitHub'));
    if (back) app.append(el('button', { class: 'primary', onclick: () => { S = null; window.renderSetup(); } }, '← Back to the setup questions'));
    check();
  }

  return { render, keyOf, norm, compare };
})();
