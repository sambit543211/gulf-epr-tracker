/* Gulf RRBO & EPR Tracker: rendering and interaction. Depends on EPRParser, XLSX, Chart. */
(function () {
  'use strict';

  const STORE_KEY = 'gulfEprTracker.workbook.v1';
  const AGE_ALERT_DAYS = 30; // PO awaiting dispatch longer than this is flagged
  const WEEKS_AHEAD = 8;
  const DAY = 86400000;
  const $ = (sel, el) => (el || document).querySelector(sel);
  const app = $('#app');
  let root = app; // views render into root (the pack view swaps it per section)
  const charts = [];
  const state = {
    model: null, source: 'bundled', tab: 'summary',
    filters: { plant: '', refiner: '', month: '' },
    po: { stage: '', q: '', sort: 'poDate', dir: -1, scope: 'month' },
    oem: { years: 0 }, // 0 = all years in the liability period
    home: { mo: null }, // null = current month (as-of); 'all' = every open order
    vendors: { scope: 'all' },
    live: null, // { at: Date, src: 'OneDrive' | 'Google Sheet' } once the live workbook has loaded
  };
  const LIVE_URL = 'api/sheet';
  const LIVE_EVERY = 5 * 60 * 1000;

  // ---------- formatting ----------
  const inr = (v, d) => (v == null || isNaN(v) ? '–' : Number(v).toLocaleString('en-IN', { minimumFractionDigits: d, maximumFractionDigits: d }));
  const lakh = (v) => (v == null ? '–' : '₹' + inr(v, Math.abs(v) >= 1000 ? 0 : 2) + ' L');
  /** Rupee figure from a ₹ lakh value: crore for overall views, lakh for a single month (or anything under ₹1 Cr). */
  const money = (v, crore) => (v == null || isNaN(v) ? '–' : crore && Math.abs(v) >= 100 ? '₹' + inr(v / 100, 2) + ' Cr' : '₹' + inr(v, Math.abs(v) >= 100 ? 1 : 2) + ' L');
  const mt = (v, d) => (v == null ? '–' : inr(v, d != null ? d : (Math.abs(v) < 10 && v % 1 ? 2 : 1)) + ' MT');
  const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const fdate = (d) => (d ? String(d.getUTCDate()).padStart(2, '0') + '-' + MONTHS[d.getUTCMonth()] + '-' + d.getUTCFullYear() : '–');
  const fshort = (d) => (d ? String(d.getUTCDate()).padStart(2, '0') + '-' + MONTHS[d.getUTCMonth()] : '–');
  const fmonth = (ts) => { const d = new Date(ts); return MONTHS[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); };
  const monthOf = (d) => (d ? Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1) : null);
  const addMonths = (ts, n) => { const d = new Date(ts); return Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + n, 1); };
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const sum = (arr, f) => arr.reduce((t, r) => t + (f(r) || 0), 0);
  const daysBetween = (a, b) => Math.round((b - a) / DAY);
  const cssVar = (n) => getComputedStyle(document.documentElement).getPropertyValue(n).trim();

  const ICON = { good: '✓', warning: '!', serious: '!', critical: '!', neutral: '•', info: 'i' };
  const pill = (kind, label) => `<span class="status st-${kind}"><span class="ic" aria-hidden="true">${ICON[kind]}</span>${esc(label)}</span>`;
  const STAGE_KIND = {
    'Completed': 'good', 'Delivered – EPR pending': 'warning', 'Arrived – confirm delivery': 'warning',
    'In transit': 'info', 'Partly dispatched': 'info', 'Part arrived': 'info', 'Awaiting dispatch': 'neutral', 'Cancelled': 'neutral',
  };
  const STAGE_ORDER = ['Awaiting dispatch', 'Partly dispatched', 'In transit', 'Part arrived', 'Arrived – confirm delivery', 'Delivered – EPR pending', 'Completed', 'Cancelled'];
  const REAL_KIND = { 'Realised': 'good', 'Partly realised': 'warning', 'Not yet realised': 'neutral', 'Cancelled': 'neutral' };

  // ---------- data loading ----------
  function b64ToBuf(b64) {
    const bin = atob(b64); const u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u.buffer;
  }
  function bufToB64(buf) {
    const u = new Uint8Array(buf); let s = '';
    for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    return btoa(s);
  }

  function load(buf, name, source) {
    const model = EPRParser.parse(buf, name);
    applyExtras(model);
    if (!model.oemLiability && window.OEM_SHEET) model.oemLiability = window.OEM_SHEET;
    if (!model.oemLiability && window.OEM_LIABILITY_SEED) model.oemLiability = window.OEM_LIABILITY_SEED;
    const first = !state.model;
    state.model = model; state.source = source;
    if (first) state.filters.month = ''; // leaders land on the overall picture; a live refresh keeps the selection
    buildFilters();
    setInfo();
    $('#resetBtn').hidden = source !== 'upload';
    const review = model.checks.filter((c) => c.status !== 'PASS').length;
    $('#checksBadge').textContent = review ? review : '';
    $('#checksBadge2').textContent = review ? review : '';
    $('#moreDot').hidden = !review;
    render();
  }

  const hhmm = (d) => String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  function setInfo(msg) {
    const m = state.model, el = $('#dataInfo');
    if (!m) { el.textContent = msg || 'Loading data…'; return; }
    const src = state.source === 'live' ? `<span class="live-dot" aria-hidden="true"></span>Live from ${esc(state.live.src)} · ${hhmm(state.live.at)}`
      : state.source === 'upload' ? 'Your upload, ' + esc(m.fileName) : 'Saved copy of the workbook';
    el.innerHTML = `As of ${fdate(m.asOf)} · ${src}${msg ? ' · <span class="info-warn">' + esc(msg) + '</span>' : ''}`;
    el.title = state.source === 'live' ? `Read from the ${state.live.src}. Edit it there and press refresh.${state.live.note ? ' ' + state.live.note : ''}` : m.fileName;
  }

  /** Read the live workbook (OneDrive or Google Sheet) through the site's /api/sheet function. Keeps what is on screen if it fails. */
  let liveBusy = false;
  async function loadLive(manual) {
    if (liveBusy || (state.source === 'upload' && !manual)) return;
    liveBusy = true;
    const btn = $('#refreshBtn'); btn.classList.add('spin');
    try {
      const r = await fetch(LIVE_URL + (manual ? '?t=' + Date.now() : ''), { cache: manual ? 'no-store' : 'default' });
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'HTTP ' + r.status);
      const buf = await r.arrayBuffer();
      const srcName = r.headers.get('X-Source') === 'sharepoint' ? 'OneDrive' : 'Google Sheet';
      state.live = { at: new Date(), src: srcName, note: r.headers.get('X-Source-Note') || '' };
      await Promise.all([loadOemSheet(), loadExtras()]);
      load(buf, srcName, 'live');
    } catch (e) {
      console.warn('Live sheet not loaded', e);
      if (state.model) setInfo(manual ? 'Live workbook not reachable, showing saved copy' : '');
      else useFallback();
    } finally { liveBusy = false; btn.classList.remove('spin'); }
  }
  /** Separate OEM liability sheet; kept as window.OEM_SHEET and used when the main sheet has no OEM table. */
  async function loadOemSheet() {
    try {
      const r = await fetch(LIVE_URL + '?part=oem');
      if (r.ok) window.OEM_SHEET = EPRParser.parseOem(await r.arrayBuffer());
    } catch (e) { console.warn('OEM sheet not loaded', e); }
  }
  /** Side files on OneDrive: batch-wise consumption (?part=cons) and the monthly SAP summary (?part=sap). */
  async function loadExtras() {
    const one = async (part, fn) => {
      try { const r = await fetch(LIVE_URL + '?part=' + part); if (r.ok) return { data: fn(await r.arrayBuffer()), src: 'live' }; } catch (e) { console.warn(part + ' file not loaded', e); }
      return null;
    };
    const [c, s] = await Promise.all([one('cons', EPRParser.parseBatchFile), one('sap', EPRParser.parseSapSummary)]);
    if (c) window.LIVE_CONS = c;
    if (s) window.LIVE_SAP = s;
  }
  function extrasNow() {
    const get = (live, def, fn) => /* def: optional local copy from tools/bundle-extras.js, not deployed */ { if (live) return live; if (def) { try { return { data: fn(b64ToBuf(def.base64)), src: 'saved' }; } catch (e) { console.warn('saved side file unreadable', e); } } return null; };
    return { cons: get(window.LIVE_CONS, window.DEFAULT_CONS, EPRParser.parseBatchFile), sap: get(window.LIVE_SAP, window.DEFAULT_SAP, EPRParser.parseSapSummary) };
  }
  const tankersAt = (model, pl, from, to) => model.procurement.filter((r) => !r.cancelled).flatMap((r) => r.tankers.filter((t) => t.arrived && !t.cancelled && (t.plant || r.plant) === pl && (from == null ? !t.actual : t.actual && +t.actual >= from && +t.actual < to)));
  /**
   * Consumption comes from the batch file when there is one (it replaces the blend table on Plant Stock).
   * Stock is anchored on the latest SAP month-end closing stock: closing + arrivals since - blends since.
   */
  function applyExtras(model) {
    const { cons, sap } = extrasNow(), st = model.stock;
    st.usageSrc = 'Plant Stock sheet';
    if (cons && cons.data.length) {
      st.usage = cons.data; st.usageSrc = cons.src === 'live' ? 'batch consumption file' : 'batch consumption file (saved copy)';
      st.plants.forEach((p) => { const u = sum(cons.data.filter((x) => x.plant === p.plant && x.date <= model.asOf), (x) => x.mt); p.stock += p.used - u; p.used = u; });
    }
    st.plants.forEach((p) => { p.calcStock = p.stock; });
    // Where a SAP month shows more consumption than the batch log has, add the gap as one month-total line,
    // so months the batch file has not caught up with still count (Consumption tab, run-rate).
    st.sapFill = [];
    if (sap) sap.data.forEach((mo) => mo.plants.forEach((sp) => {
      const have = sum(st.usage.filter((u) => u.plant === sp.plant && u.month === mo.month), (u) => u.mt);
      const gap = sp.consumed - have;
      if (gap > 0.5) {
        const d = new Date(mo.periodEnd - DAY);
        const row = { id: 'SAP ' + fmonth(mo.month), date: d, month: mo.month, plant: sp.plant, product: 'SAP month total (not split by batch)', batch: 'RRBO Summary', mt: gap, src: 'sap' };
        st.usage.push(row); st.sapFill.push(row);
      }
    }));
    const s = sap && sap.data.length ? sap.data[sap.data.length - 1] : null;
    model.sap = s ? Object.assign({ src: sap.src }, s) : null;
    if (s) {
      const now = +model.asOf + DAY;
      st.plants.forEach((p) => {
        const sp = s.plants.find((x) => x.plant === p.plant);
        if (!sp || now < s.periodEnd) return;
        const arrAfter = sum(tankersAt(model, p.plant, s.periodEnd, now), (t) => t.received || t.qty);
        const useAfter = sum(st.usage.filter((u) => u.plant === p.plant && +u.date >= s.periodEnd && +u.date < now), (u) => u.mt);
        p.sapAnchor = { closing: sp.closing, at: new Date(s.periodEnd), arrAfter, useAfter };
        p.stock = sp.closing + arrAfter - useAfter;
      });
    }
    st.plants.forEach((p) => { p.free = p.capacity - p.stock; p.projected = p.stock + p.pipeline; });
  }
  /** Tracker vs the SAP month-end summary. */
  function sapCheck() {
    const m = state.model, s = m.sap;
    if (!s) return null;
    const from = s.month, to = s.periodEnd;
    const rows = s.plants.filter(inPlant).map((sp) => {
      const p = m.stock.plants.find((x) => x.plant === sp.plant);
      const recv = sum(tankersAt(m, sp.plant, from, to), (t) => t.received || t.qty);
      const undated = sum(tankersAt(m, sp.plant, null), (t) => t.received || t.qty);
      const used = sum(m.stock.usage.filter((u) => u.src !== 'sap' && u.plant === sp.plant && +u.date >= from && +u.date < to), (u) => u.mt);
      const close = p ? p.calcStock - (p.sapAnchor ? p.sapAnchor.arrAfter - p.sapAnchor.useAfter : 0) : null;
      const lastUse = m.stock.usage.filter((u) => u.src !== 'sap' && u.plant === sp.plant).reduce((a, u) => (!a || u.date > a ? u.date : a), null);
      return { plant: sp.plant, sap: sp, recv, undated, used, close, lastUse };
    });
    const key = (po) => String(po || '').replace(/\D/g, '');
    const byPo = new Map(m.procurement.filter((r) => !r.cancelled).map((r) => [key(r.po), r]));
    const pend = s.pending.filter(inPlant).map((x) => { const r = byPo.get(key(x.po)); return { x, r, diff: r ? r.balance - x.balance : null }; });
    const listed = new Set(s.pending.map((x) => key(x.po)));
    const extra = m.procurement.filter((r) => !r.cancelled && !r.delivered && inPlant(r) && !listed.has(key(r.po)));
    const off = (a, b) => Math.abs(a - b) >= 0.5;
    const issues = rows.filter((o) => off(o.recv, o.sap.received) || off(o.used, o.sap.consumed) || (o.close != null && off(o.close, o.sap.closing))).length
      + pend.filter((o) => !o.r || off(o.diff, 0)).length + extra.length;
    return { s, rows, pend, extra, issues, off };
  }
  function sapCard(c) {
    if (!c) return '';
    const { s, rows, pend, extra, off } = c, mo = fmonth(s.month), end = fdate(new Date(s.periodEnd));
    const cmp = (t, sv, what) => `<td class="n" data-label="${what}: SAP">${inr(sv, 1)}</td><td class="n" data-label="${what}: tracker">${t == null ? '–' : inr(t, 1)}</td><td data-label="">${t == null ? '' : off(t, sv) ? pill('warning', (t > sv ? '+' : '') + inr(t - sv, 1)) : pill('good', 'Match')}</td>`;
    const notes = [];
    rows.forEach((o) => {
      if (off(o.used, o.sap.consumed)) notes.push(`<b>${esc(o.plant)} consumption:</b> SAP shows ${inr(o.sap.consumed, 1)} MT used in ${esc(mo)}, the ${esc(state.model.stock.usageSrc)} has ${inr(o.used, 1)} MT${o.lastUse ? ` (last batch ${fshort(o.lastUse)})` : ''}. The tracker counts the ${inr(o.sap.consumed - o.used, 1)} MT gap as one SAP month-total line until the batches are added.`);
      if (off(o.recv, o.sap.received)) notes.push(`<b>${esc(o.plant)} receipts:</b> SAP ${inr(o.sap.received, 1)} MT vs ${inr(o.recv, 1)} MT with an arrival date in ${esc(mo)} on PO Deliveries${o.undated > 0.01 ? `; ${inr(o.undated, 1)} MT more has arrived with no date` : ''}. Check the arrival dates and quantities.`);
    });
    if (extra.length) notes.push(`<b>Closed in SAP, still open here:</b> ${extra.map((r) => `${esc(r.id)} (${inr(r.balance, 2)} MT left)`).join(', ')}. If nothing more is coming, set Delivered? = Yes on RRBO Procurement.`);
    return `<div class="card sap section">
      <div class="card-head"><div><h3>SAP month-end check · ${esc(mo)}</h3><p class="hint">SAP figures from the RRBO Summary file${s.src === 'saved' ? ' (saved copy)' : ''}. Tracker figures from PO Deliveries and the ${esc(state.model.stock.usageSrc)}. Stock shown across the tracker starts from SAP's closing stock on ${end}.</p></div>
        ${c.issues ? pill('warning', c.issues + ' to check') : pill('good', 'All match')}</div>
      <div class="table-wrap"><table class="sap-t"><thead>
        <tr><th rowspan="2">Plant</th><th colspan="3" class="grp">Received in ${esc(mo)} (MT)</th><th colspan="3" class="grp">Consumed in ${esc(mo)} (MT)</th><th colspan="3" class="grp">Stock on ${esc(end)} (MT)</th></tr>
        <tr>${'<th class="n">SAP</th><th class="n">Tracker</th><th></th>'.repeat(3)}</tr></thead>
        <tbody>${rows.map((o) => `<tr><td data-label="Plant"><b>${esc(o.plant)}</b></td>${cmp(o.recv, o.sap.received, 'Received')}${cmp(o.used, o.sap.consumed, 'Consumed')}${cmp(o.close, o.sap.closing, 'Stock ' + fshort(new Date(s.periodEnd)))}</tr>`).join('')}</tbody></table></div>
      ${notes.length ? `<ul class="sap-notes">${notes.map((n) => `<li>${n}</li>`).join('')}</ul>` : ''}
      <details class="sap-po"><summary>Pending POs: SAP vs tracker (${pend.length} in SAP${extra.length ? `, ${extra.length} more open here` : ''})</summary>
      <div class="table-wrap"><table><thead><tr><th>PO</th><th>Vendor</th><th>Plant</th><th class="n">PO qty</th><th class="n">Balance in SAP</th><th class="n">Balance here</th><th></th></tr></thead>
        <tbody>${pend.map((o) => `<tr${o.r ? ` class="clickable" data-id="${esc(o.r.id)}" tabindex="0"` : ''}><td>${o.r ? `<b>${esc(o.r.id)}</b> · ` : ''}${esc(o.x.po)}</td><td>${esc(o.r ? o.r.supplier : o.x.supplier)}</td><td>${esc(o.x.plant)}</td><td class="n">${inr(o.x.qty, 0)}</td><td class="n">${inr(o.x.balance, 2)}</td><td class="n">${o.r ? inr(o.r.balance, 2) : '–'}</td><td>${!o.r ? pill('warning', 'Not in tracker') : off(o.diff, 0) ? pill('warning', 'Differs') : pill('good', 'Match')}</td></tr>`).join('')}
        ${extra.map((r) => `<tr class="clickable" data-id="${esc(r.id)}" tabindex="0"><td><b>${esc(r.id)}</b> · ${esc(r.po)}</td><td>${esc(r.supplier)}</td><td>${esc(r.plant)}</td><td class="n">${inr(r.poQty, 0)}</td><td class="n">closed</td><td class="n">${inr(r.balance, 2)}</td><td>${pill('warning', 'Close here?')}</td></tr>`).join('')}</tbody></table></div></details>
    </div>`;
  }
  function useFallback() {
    try {
      const saved = localStorage.getItem(STORE_KEY);
      if (saved) {
        const s = JSON.parse(saved);
        try { load(b64ToBuf(s.base64), s.name, 'upload'); return; } catch (e) { console.warn('Saved workbook unreadable, using bundled', e); }
      }
    } catch (e) { /* storage blocked */ }
    if (window.DEFAULT_WORKBOOK) load(b64ToBuf(window.DEFAULT_WORKBOOK.base64), window.DEFAULT_WORKBOOK.name, 'bundled');
    else app.innerHTML = '<div class="error">No data. Check the live workbook link, or use “Update data (Excel)”.</div>';
  }
  function init() {
    const local = location.protocol === 'file:';
    if (local) { useFallback(); return; }
    loadLive(false);
    setInterval(() => { if (document.visibilityState === 'visible') loadLive(false); }, LIVE_EVERY);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && state.live && Date.now() - state.live.at > LIVE_EVERY) loadLive(false); });
  }
  $('#refreshBtn').addEventListener('click', () => { if (state.source === 'upload') { try { localStorage.removeItem(STORE_KEY); } catch (e) { /* ignore */ } state.source = 'live'; } loadLive(true); });

  async function onFile(e) {
    const f = e.target.files[0]; if (!f) return;
    try {
      const buf = await f.arrayBuffer();
      load(buf, f.name, 'upload');
      try { localStorage.setItem(STORE_KEY, JSON.stringify({ name: f.name, base64: bufToB64(buf), savedAt: Date.now() })); }
      catch (err) { console.warn('Could not keep the upload for next visit', err); }
    } catch (err) {
      app.insertAdjacentHTML('afterbegin', `<div class="error"><b>Could not read “${esc(f.name)}”.</b> ${esc(err.message)}<br>Please upload the RRBO &amp; EPR tracking workbook (same column headings as v17).</div>`);
    }
    e.target.value = '';
    closeSheet();
  }
  $('#fileInput').addEventListener('change', onFile);
  $('#fileInput2').addEventListener('change', onFile);
  $('#resetBtn').addEventListener('click', () => {
    try { localStorage.removeItem(STORE_KEY); } catch (e) { /* ignore */ }
    state.source = 'live'; loadLive(true);
  });
  const FRAMED = (() => { try { return window.self !== window.top; } catch (e) { return true; } })();
  if (FRAMED) { ['#printBtn', '#packBtn', '#packBtn2'].forEach((s) => { $(s).hidden = true; $(s).classList.remove('desk-only'); }); } // print & downloads are blocked inside embedded previews
  $('#printBtn').addEventListener('click', () => window.print());
  $('#packBtn').addEventListener('click', printPack);
  $('#packBtn2').addEventListener('click', () => { closeSheet(); printPack(); });

  // ---------- theme ----------
  const THEME_KEY = 'gulfEprTracker.theme';
  const theme = () => document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
  function applyTheme(t, save) {
    document.documentElement.setAttribute('data-theme', t);
    $('#themeBtn').setAttribute('aria-label', t === 'dark' ? 'Switch to light theme' : 'Switch to dark theme');
    const meta = document.querySelector('meta[name="theme-color"]'); if (meta) meta.content = t === 'dark' ? '#050A1F' : '#192C76';
    if (save) { try { localStorage.setItem(THEME_KEY, t); } catch (e) { /* ignore */ } }
    if (state.model) render();
  }
  $('#themeBtn').addEventListener('click', () => applyTheme(theme() === 'dark' ? 'light' : 'dark', true));
  applyTheme(theme(), false);
  if (window.matchMedia) {
    const mq = matchMedia('(prefers-color-scheme: dark)');
    const follow = (e) => { let saved = null; try { saved = localStorage.getItem(THEME_KEY); } catch (err) { /* ignore */ } if (!saved) applyTheme(e.matches ? 'dark' : 'light', false); };
    if (mq.addEventListener) mq.addEventListener('change', follow);
  }

  // ---------- "More" sheet (phones) ----------
  const sheet = $('#moreSheet');
  function closeSheet() { if (sheet.open) sheet.close(); }
  sheet.addEventListener('click', (e) => {
    if (e.target === sheet) { closeSheet(); return; }
    const b = e.target.closest('button[data-tab]'); if (b) { closeSheet(); setTab(b.dataset.tab); }
  });

  // ---------- tabs & filters ----------
  function setTab(tab) {
    state.tab = tab;
    document.querySelectorAll('#tabs button').forEach((x) => x.setAttribute('aria-selected', String(x.dataset.tab === tab)));
    const inMore = ['vendors', 'consumption', 'collection', 'checks', 'oem'].includes(tab);
    document.querySelectorAll('#bottomnav button, #moreSheet button[data-tab]').forEach((x) => {
      const on = x.dataset.tab === tab || (x.dataset.tab === 'more' && inMore);
      if (on) x.setAttribute('aria-current', 'page'); else x.removeAttribute('aria-current');
    });
    render();
    window.scrollTo({ top: 0 });
  }
  $('#tabs').addEventListener('click', (e) => { const b = e.target.closest('button[data-tab]'); if (b) setTab(b.dataset.tab); });
  $('#bottomnav').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-tab]'); if (!b) return;
    if (b.dataset.tab === 'more') { if (typeof sheet.showModal === 'function') sheet.showModal(); else sheet.setAttribute('open', ''); return; }
    if (b.dataset.tab === state.tab) { window.scrollTo({ top: 0, behavior: 'smooth' }); return; }
    setTab(b.dataset.tab);
  });

  function allMonths() {
    const m = state.model, set = new Set();
    m.procurement.forEach((r) => r.month && set.add(r.month));
    m.procurement.forEach((r) => r.arrivalDate && set.add(monthOf(r.arrivalDate)));
    m.collections.forEach((c) => c.month && set.add(c.month));
    m.stock.usage.forEach((u) => set.add(u.month));
    m.plan.forEach((p) => set.add(p.month));
    set.add(monthOf(m.asOf));
    return [...set].sort((a, b) => a - b);
  }

  function buildFilters() {
    const m = state.model, p = m.procurement;
    const plants = [...new Set(p.map((r) => r.plant).concat(m.stock.plants.map((x) => x.plant)).filter(Boolean))].sort();
    const refs = new Map(); p.forEach((r) => { if (!refs.has(r.supplierKey)) refs.set(r.supplierKey, r.supplier); });
    const months = allMonths();
    const opt = (v, l, sel) => `<option value="${esc(v)}"${sel ? ' selected' : ''}>${esc(l)}</option>`;
    const f = state.filters;
    if (!plants.includes(f.plant)) f.plant = '';
    if (!refs.has(f.refiner)) f.refiner = '';
    if (!months.includes(+f.month)) f.month = '';
    $('#fPlant').innerHTML = opt('', 'All plants') + plants.map((x) => opt(x, x, x === f.plant)).join('');
    $('#fRefiner').innerHTML = opt('', 'All re-refiners') + [...refs].sort((a, b) => a[1].localeCompare(b[1])).map(([k, n]) => opt(k, n, k === f.refiner)).join('');
    $('#fMonth').innerHTML = opt('', 'All months') + months.slice().reverse().map((x) => opt(x, fmonth(x) + (x === monthOf(m.asOf) ? ' (current)' : ''), String(x) === String(f.month))).join('');
  }
  ['fPlant', 'fRefiner', 'fMonth'].forEach((id) => $('#' + id).addEventListener('change', (e) => {
    state.filters[{ fPlant: 'plant', fRefiner: 'refiner', fMonth: 'month' }[id]] = e.target.value; render();
  }));
  $('#fReset').addEventListener('click', () => { state.filters = { plant: '', refiner: '', month: '' }; buildFilters(); render(); });

  const selMonth = () => (state.filters.month ? +state.filters.month : null);
  const monthLabel = () => (selMonth() ? fmonth(selMonth()) : 'all months');
  const inPlant = (x) => !state.filters.plant || x.plant === state.filters.plant;
  const inMonth = (ts) => !selMonth() || ts === selMonth();
  /** POs in the plant + re-refiner selection (month is applied per view). */
  const posInScope = () => state.model.procurement.filter((r) => inPlant(r) && (!state.filters.refiner || r.supplierKey === state.filters.refiner));
  const openPOs = (rows) => rows.filter((r) => !r.cancelled && !r.delivered && r.balance > 0);

  // ---------- charts ----------
  function destroyCharts() { while (charts.length) charts.pop().destroy(); }
  function barChart(canvas, labels, series, opts) {
    if (!canvas) return;
    opts = opts || {};
    const surface = cssVar('--surface-1'), grid = cssVar('--grid'), text2 = cssVar('--text-secondary');
    if (Chart.defaults) {
      Chart.defaults.color = text2;
      Chart.defaults.font.family = cssVar('--font-body') || 'Inter, sans-serif';
      Chart.defaults.font.size = window.innerWidth < 560 ? 11 : 12;
    }
    const horizontal = !!opts.horizontal;
    const nBars = series.filter((x) => !x.line).length;
    let bi = -1;
    const datasets = series.map((s, i) => {
      if (s.line) {
        return { type: 'line', label: s.label, data: s.data, borderColor: cssVar(s.color), backgroundColor: cssVar(s.color),
          borderWidth: 2, borderDash: s.dash ? [6, 4] : [], pointRadius: s.dash ? 0 : 3, order: 0, stack: 'line-' + i };
      }
      bi++;
      return {
        label: s.label, data: s.data, backgroundColor: cssVar(s.color), order: 1,
        borderColor: surface, borderWidth: opts.stacked ? (horizontal ? { right: 2, left: 0, top: 0, bottom: 0 } : { top: 2, bottom: 0, left: 0, right: 0 }) : 0,
        borderSkipped: 'start',
        borderRadius: !opts.stacked || bi === nBars - 1 ? 4 : 0,
        maxBarThickness: horizontal ? 22 : 40, categoryPercentage: 0.7, barPercentage: opts.stacked ? 0.9 : 0.85,
      };
    });
    const fmtV = (v) => (opts.unit === 'L' ? lakh(v) : mt(v));
    const valueAxis = { stacked: !!opts.stacked, beginAtZero: true, grid: { color: grid, drawTicks: false }, border: { display: false },
      ticks: { color: text2, padding: 6, callback: (v) => (opts.unit === 'L' ? '₹' + inr(v, 0) : inr(v, 0)) } };
    const catAxis = { stacked: !!opts.stacked, grid: { display: false }, border: { color: grid }, ticks: { color: text2, autoSkip: false,
      callback: function (v) { const l = this.getLabelForValue(v); return l.length > 26 ? l.slice(0, 25) + '…' : l; } } };
    const c = new Chart(canvas, {
      type: 'bar',
      data: { labels, datasets },
      options: {
        indexAxis: horizontal ? 'y' : 'x', responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
        interaction: { mode: 'index', intersect: false, axis: horizontal ? 'y' : 'x' },
        plugins: {
          legend: { display: false },
          tooltip: {
            backgroundColor: '#1A1A1A', padding: 10, boxPadding: 4, usePointStyle: true,
            callbacks: {
              label: (ctx) => ` ${ctx.dataset.label}: ${fmtV(ctx.parsed[horizontal ? 'x' : 'y'])}`,
              footer: opts.stacked && nBars > 1 ? (items) => 'Total: ' + fmtV(sum(items.filter((i) => i.dataset.type !== 'line'), (i) => i.parsed[horizontal ? 'x' : 'y'])) : undefined,
            },
          },
        },
        scales: horizontal ? { x: valueAxis, y: catAxis } : { x: catAxis, y: valueAxis },
      },
    });
    charts.push(c);
  }
  const legendHtml = (series) => `<div class="legend">${series.map((s) => `<span><i class="swatch${s.line ? ' line' : ''}" style="background:var(${s.color})"></i>${esc(s.label)}</span>`).join('')}</div>`;
  let pendingCharts = [];
  /** Card with a chart, a legend and a "Show as table" toggle. The chart is drawn by drawCharts() once the HTML is in place. */
  function chartCard(id, title, hint, labels, series, opts, tall) {
    pendingCharts.push([id, labels, series, opts]);
    const unit = opts.unit === 'L' ? '₹ lakh' : 'MT';
    const bars = series.filter((s) => !s.line);
    const showTotal = opts.stacked && bars.length > 1;
    const rows = labels.map((l, i) => `<tr><td>${esc(l)}</td>${series.map((s) => `<td class="n">${inr(s.data[i], 2)}</td>`).join('')}${showTotal ? `<td class="n"><b>${inr(sum(bars, (s) => s.data[i]), 2)}</b></td>` : ''}</tr>`).join('');
    return `<div class="card" id="card-${id}">
      <div class="card-head"><div><h3>${esc(title)}</h3><p class="hint">${hint}</p></div>
      <button class="btn btn-link toggle-table no-print" data-card="card-${id}">Show as table</button></div>
      ${series.length > 1 ? legendHtml(series) : ''}
      <div class="chart-box${tall ? ' tall' : ''}"><canvas id="${id}" role="img" aria-label="${esc(title)}"></canvas></div>
      <div class="chart-table table-wrap"><table><thead><tr><th></th>${series.map((s) => `<th class="n">${esc(s.label)} (${unit})</th>`).join('')}${showTotal ? `<th class="n">Total</th>` : ''}</tr></thead><tbody>${rows}</tbody></table></div>
    </div>`;
  }
  function drawCharts() { pendingCharts.forEach(([id, l, s, o]) => barChart(document.getElementById(id), l, s, o)); pendingCharts = []; }
  app.addEventListener('click', (e) => {
    const t = e.target.closest('.toggle-table');
    if (t) {
      const card = document.getElementById(t.dataset.card);
      card.classList.toggle('show-table');
      t.textContent = card.classList.contains('show-table') ? 'Show as chart' : 'Show as table';
      return;
    }
    const g = e.target.closest('[data-goto]');
    if (g) {
      e.preventDefault();
      const [tab, stage, scope] = g.dataset.goto.split('|');
      if (tab === 'sourcing') { state.po.stage = stage || ''; state.po.scope = scope || state.po.scope; }
      setTab(tab);
    }
  });
  app.addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.matches('[data-goto]')) e.target.click(); });

  // ---------- shared pieces ----------
  function kpi(label, value, foot, meterPct, goto, delta) {
    return `<div class="card kpi${goto ? ' tile' : ''}"${goto ? ` data-goto="${esc(goto)}" tabindex="0" role="link"` : ''}>
      <div class="label">${esc(label)}</div><div class="value">${value}</div>${delta ? `<div class="delta-row">${delta}</div>` : ''}<div class="kfoot">${foot}</div>
      ${meterPct != null ? `<div class="meter" role="img" aria-label="${Math.round(meterPct)}%"><span style="width:${Math.min(100, meterPct)}%"></span></div>` : ''}</div>`;
  }
  /** Small "▲ 12 MT vs Oct" badge. */
  function deltaBadge(cur, prev, prevLabel, fmt) {
    if (prev == null || !selMonth()) return '';
    const d = cur - prev;
    if (Math.abs(d) < 0.005) return `<span class="delta flat">same as ${esc(prevLabel)}</span>`;
    return `<span class="delta ${d > 0 ? 'up' : 'down'}">${d > 0 ? '▲' : '▼'} ${fmt(Math.abs(d))} vs ${esc(prevLabel)}</span>`;
  }
  const plainMT = (v) => inr(v, v < 10 && v % 1 ? 1 : 0) + ' MT';
  const miniStat = (label, value) => `<div class="mini"><div class="label">${esc(label)}</div><div class="v">${value}</div></div>`;

  function plantStatus(p) {
    if (p.stock > p.capacity) return pill('critical', 'Over capacity now');
    if (p.projected > p.capacity) return pill('serious', 'Open POs exceed free space');
    if (p.capacity && p.projected / p.capacity > 0.85) return pill('warning', 'Nearly full');
    return pill('good', 'Within capacity');
  }
  function plantMini(p) {
    return `<div class="plant-card card tile" data-goto="plant" tabindex="0" role="link"><div class="head"><b>${esc(p.plant)} <span class="muted small" style="font-family:var(--font-body);font-weight:500">· ${mt(p.capacity, 0)} tank</span></b>${plantStatus(p)}</div>
      ${capMeter(p)}</div>`;
  }
  function capMeter(p) {
    const scale = Math.max(p.capacity, p.projected, p.stock, 1);
    const w = (v) => (v / scale) * 100;
    return `<div class="meter-label" style="margin-top:6px"><span>Stock now: <b>${mt(p.stock)}</b> (${pct(p.stock, p.capacity)}% full)</span><span>${mt(Math.max(0, p.capacity - p.stock), 1)} free</span></div>
      <div class="cap-meter" role="img" aria-label="Stock ${mt(p.stock)} of ${mt(p.capacity)} capacity">
        <div class="fill" style="width:${w(p.stock)}%;background:var(--series-1)"></div>
        <div class="cap-line" style="left:${w(p.capacity)}%" title="Capacity ${mt(p.capacity)}"></div></div>
      <div class="meter-label" style="margin-top:10px"><span>If all open POs arrive: <b>${mt(p.projected, 0)}</b> (${mt(p.pipeline, 0)} incoming)</span>
        <span>${p.projected > p.capacity ? `<b style="color:var(--critical)">${mt(p.projected - p.capacity, 0)} over</b>` : `${mt(p.capacity - p.projected, 0)} free`}</span></div>
      <div class="cap-meter" role="img" aria-label="Projected ${mt(p.projected)} against ${mt(p.capacity)} capacity">
        <div class="fill" style="width:${w(p.stock)}%;background:var(--series-1)"></div>
        <div class="fill" style="left:calc(${w(p.stock)}% + 2px);width:max(0px, calc(${w(p.pipeline)}% - 2px));background:var(--series-2);border-radius:0 6px 6px 0"></div>
        <div class="cap-line" style="left:${w(p.capacity)}%" title="Capacity ${mt(p.capacity)}"></div></div>
      <div class="legend" style="margin-top:6px"><span><i class="swatch" style="background:var(--series-1)"></i>In tank</span><span><i class="swatch" style="background:var(--series-2)"></i>Open POs</span><span><i class="swatch" style="background:var(--text-primary);width:3px"></i>Capacity</span></div>`;
  }

  /** Average monthly RRBO use per plant over the last 3 months that have blend entries. */
  function runRate(plant) {
    const u = state.model.stock.usage.filter((x) => !plant || x.plant === plant);
    const months = [...new Set(u.map((x) => x.month))].sort((a, b) => b - a).slice(0, 3);
    if (!months.length) return { perMonth: 0, months: [] };
    return { perMonth: sum(u.filter((x) => months.includes(x.month)), (x) => x.mt) / months.length, months };
  }

  /** Week-by-week stock projection for a plant: open POs arrive on their expected dates, use continues at the run-rate. */
  function projection(p) {
    const m = state.model, start = +m.asOf;
    const open = pendingTankers(m.procurement).filter((t) => t.plant === p.plant);
    const perWeek = (runRate(p.plant).perMonth * 12) / 52;
    const weeks = [];
    let stock = p.stock;
    for (let i = 0; i < WEEKS_AHEAD; i++) {
      const from = start + i * 7 * DAY, to = from + 7 * DAY;
      const arr = open.filter((tk) => { const t = tk.expected ? +tk.expected : null; return t != null && (i === 0 ? t < to : t >= from && t < to); });
      const inQty = sum(arr, (t) => t.qty);
      const use = Math.min(stock + inQty, perWeek);
      const end = stock + inQty - use;
      weeks.push({ from: new Date(from), start: stock, inQty, use, end, pos: arr, over: end > p.capacity });
      stock = end;
    }
    return { weeks, perWeek };
  }

  /** Things to act on, most urgent first. Each: { k: severity, title, value, ids: [PO ids], note, go }. */
  function attentionItems(rows) {
    const m = state.model, items = [];
    const add = (k, title, value, opt) => items.push(Object.assign({ k, title, value, ids: [], note: '', go: '' }, opt || {}));
    const idsOf = (l) => l.map((r) => r.id);
    m.stock.plants.filter(inPlant).forEach((p) => {
      const first = projection(p).weeks.find((w) => w.over);
      if (p.stock > p.capacity) add('critical', `${esc(p.plant)} tank is over capacity now`, `${mt(p.stock, 0)} in ${mt(p.capacity, 0)}`, { note: 'Check the stock figure or blend log; the tank cannot hold this.', go: 'plant' });
      if (first) add('critical', `${esc(p.plant)} will overflow from w/c ${fshort(first.from)}`, `~${mt(Math.max(0, first.end - p.capacity), 0)} over`, { note: 'On expected arrival dates. Stagger deliveries or arrange extra storage.', go: 'plant' });
      else if (p.projected > p.capacity) add('serious', `${esc(p.plant)}: open POs exceed free tank space`, `${mt(p.pipeline, 0)} vs ${mt(Math.max(0, p.capacity - p.stock), 0)} free`, { go: 'plant' });
    });
    const overdue = rows.filter((r) => r.overdue);
    if (overdue.length) add('serious', `${overdue.length} PO${overdue.length > 1 ? 's' : ''} past expected arrival`, mt(sum(overdue, (r) => r.balance), 0) + ' to come', { ids: idsOf(overdue), go: 'sourcing|overdue|all' });
    const stale = rows.filter((r) => r.stage === 'Awaiting dispatch' && r.poDate && daysBetween(r.poDate, m.asOf) > AGE_ALERT_DAYS);
    if (stale.length) add('serious', `${stale.length} PO${stale.length > 1 ? 's' : ''} not dispatched after ${AGE_ALERT_DAYS}+ days`, mt(sum(stale, (r) => r.poQty), 0), { ids: idsOf(stale), go: 'sourcing|Awaiting dispatch|all' });
    const active = rows.filter((r) => !r.cancelled);
    const knownRates = m.procurement.filter((r) => r.eprRate);
    const avgRate = knownRates.length ? sum(knownRates, (r) => r.eprRate) / knownRates.length : 8;
    const missingRate = active.filter((r) => r.eprCommitted > 0 && !r.eprRate);
    if (missingRate.length) add('serious', `EPR rate missing on ${missingRate.length} PO${missingRate.length > 1 ? 's' : ''}`, '~' + lakh(sum(missingRate, (r) => r.eprCommitted) * avgRate / 100) + ' understated', { ids: idsOf(missingRate), note: `Their EPR saving shows as ₹0 (at ₹${inr(avgRate, 0)}/kg).`, go: 'checks' });
    const eprPend = rows.filter((r) => r.stage === 'Delivered – EPR pending');
    if (eprPend.length) add('warning', `EPR credits awaited on ${eprPend.length} delivered PO${eprPend.length > 1 ? 's' : ''}`, mt(sum(eprPend, (r) => r.eprPending), 0), { ids: idsOf(eprPend), go: 'sourcing|Delivered – EPR pending|all' });
    const confirm = rows.filter((r) => r.stage === 'Arrived – confirm delivery');
    if (confirm.length) add('warning', `Mark Delivered? = Yes on ${confirm.length} arrived PO${confirm.length > 1 ? 's' : ''}`, mt(sum(confirm, (r) => r.received), 0), { ids: idsOf(confirm), note: 'Until then the stock is not counted at the plant.', go: 'sourcing|Arrived – confirm delivery|all' });
    const lastBlend = m.stock.usage.filter((u) => inPlant(u) && u.src !== 'sap').reduce((a, u) => (!a || u.date > a ? u.date : a), null);
    if (lastBlend && daysBetween(lastBlend, m.asOf) > 14) add('warning', `No blends logged${state.filters.plant ? ' at ' + esc(state.filters.plant) : ''} since ${fshort(lastBlend)}`, daysBetween(lastBlend, m.asOf) + ' days', { note: 'Plant stock is overstated until the blend log is brought up to date.', go: 'consumption' });
    const sc = sapCheck();
    if (sc && sc.issues) add('warning', `Tracker differs from SAP month-end (${fmonth(sc.s.month)})`, `${sc.issues} item${sc.issues === 1 ? '' : 's'}`, { note: 'Receipts, consumption, stock or open POs do not agree with the RRBO Summary.', go: 'plant' });
    const review = m.checks.filter((c) => c.status !== 'PASS');
    if (review.length) add('info', 'Workbook checks need review', `${review.length} of ${m.checks.length}`, { go: 'checks' });
    return items;
  }
  const SEV = { critical: 'Critical', serious: 'Act now', warning: 'Follow up', info: 'Info', good: 'All clear' };
  function attentionList(items) {
    if (!items.length) return `<p class="att-clear">${pill('good', 'All clear')} Nothing needs attention for this selection.</p>`;
    const counts = ['critical', 'serious', 'warning', 'info'].map((k) => [k, items.filter((i) => i.k === k).length]).filter(([, n]) => n);
    return `<div class="att-sum">${counts.map(([k, n]) => `<span class="att-n ${k}"><b>${n}</b> ${SEV[k].toLowerCase()}</span>`).join('')}</div>
      <ul class="att">${items.map((i) => `<li class="${i.k}">
        <span class="sev ${i.k}" aria-hidden="true"></span>
        <div class="att-main"><div class="att-head"><span class="att-title">${i.title}</span><span class="att-val">${i.value}</span></div>
          ${i.ids.length ? `<div class="att-ids">${i.ids.slice(0, 8).map((id) => `<button type="button" class="po-chip" data-id="${esc(id)}">${esc(id)}</button>`).join('')}${i.ids.length > 8 ? `<span class="muted small">+${i.ids.length - 8} more</span>` : ''}</div>` : ''}
          ${i.note ? `<div class="att-note">${i.note}</div>` : ''}</div>
        ${i.go ? `<a href="#" class="att-go no-print" data-goto="${esc(i.go)}" aria-label="View"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg></a>` : '<span></span>'}
      </li>`).join('')}</ul>`;
  }

  // ---------- savings by month + insights (Home) ----------
  /** Committed and realised savings per PO month, for non-cancelled POs in the plant / re-refiner selection. */
  function savingsByMonth(rows) {
    const map = new Map();
    rows.filter((r) => !r.cancelled && r.month).forEach((r) => {
      const o = map.get(r.month) || { mo: r.month, n: 0, mt: 0, kg: 0, base: 0, epr: 0, tot: 0, real: 0 };
      o.n++; o.mt += r.poQty || 0; o.kg += (r.delivered && r.received ? r.received : r.poQty || 0) * 1000;
      o.base += r.baseCommitted; o.epr += r.eprSavCommitted; o.tot += r.totalCommitted; o.real += r.totalRealised;
      map.set(r.month, o);
    });
    const list = [...map.values()].sort((a, b) => a.mo - b.mo);
    const t = list.reduce((a, x) => ({ n: a.n + x.n, mt: a.mt + x.mt, kg: a.kg + x.kg, base: a.base + x.base, epr: a.epr + x.epr, tot: a.tot + x.tot, real: a.real + x.real }), { n: 0, mt: 0, kg: 0, base: 0, epr: 0, tot: 0, real: 0 });
    return { list, t };
  }
  const perKg = (x) => (x.kg ? (x.tot * 1e5) / x.kg : 0); // ₹ lakh → ₹, per kg
  const INSIGHT_ICON = { up: '▲', down: '▼', star: '★', info: 'i', warn: '!' };
  /** Plain-language trend notes for the Home insights card. Each item: [kind, html]. */
  function savingsInsights(S, sm, cur, prev, pmL) {
    const out = [], t = S.t, L = S.list;
    if (!L.length) return [['info', 'No POs with savings in this selection yet.']];
    const avgKg = perKg(t);
    if (!sm) {
      const best = L.reduce((a, x) => (x.tot > a.tot ? x : a));
      out.push(['star', `<b>${fmonth(best.mo)}</b> was the biggest month: ${money(best.tot)} on ${plainMT(best.mt)}, <b>${pct(best.tot, t.tot)}%</b> of all savings.`]);
      out.push(['info', `Every kg of RRBO saves about <b>₹${inr(avgKg, 1)}</b> against virgin base oil: ₹${inr(t.kg ? t.base * 1e5 / t.kg : 0, 1)} from the price gap and ₹${inr(t.kg ? t.epr * 1e5 / t.kg : 0, 1)} from EPR credits.`]);
      const pend = L.map((x) => ({ mo: x.mo, p: x.tot - x.real })).reduce((a, x) => (x.p > a.p ? x : a));
      out.push([pct(t.real, t.tot) < 50 ? 'warn' : 'up', `<b>${pct(t.real, t.tot)}%</b> realised so far. ${money(t.tot - t.real, true)} is still to come${pend.p > 0 ? `, ${pct(pend.p, t.tot - t.real)}% of it from ${fmonth(pend.mo)} POs` : ''}.`]);
      if (L.length >= 4) {
        const h = Math.floor(L.length / 2), a = L.slice(0, h), b = L.slice(L.length - h);
        const ma = sum(a, (x) => x.mt) / a.length, mb = sum(b, (x) => x.mt) / b.length;
        out.push([mb >= ma ? 'up' : 'down', `Buying is ${mb >= ma ? 'picking up' : 'slowing'}: ${plainMT(Math.round(mb))} a month lately against ${plainMT(Math.round(ma))} a month earlier.`]);
      }
    } else {
      const x = L.find((y) => y.mo === sm) || { tot: 0, mt: 0, kg: 0, base: 0, epr: 0, real: 0, n: 0 };
      const p = L.find((y) => y.mo === addMonths(sm, -1));
      if (!x.n) out.push(['info', `No POs raised in ${fmonth(sm)}.`]);
      else if (p && p.tot) {
        const d = x.tot - p.tot;
        out.push([d >= 0 ? 'up' : 'down', `${money(x.tot)} committed, ${d >= 0 ? 'up' : 'down'} <b>${Math.abs(pct(d, p.tot))}%</b> on ${esc(pmL)} (${money(p.tot)}). Volume ${plainMT(x.mt)} against ${plainMT(p.mt)}.`]);
      }
      if (sm === monthOf(state.model.asOf) && x.n) out.push(['info', `The month is still open: figures run to ${fdate(state.model.asOf)}, so compare with care.`]);
      if (x.n) {
        const k = perKg(x);
        out.push([k >= avgKg ? 'up' : 'down', `Saving of <b>₹${inr(k, 1)}/kg</b> on these POs, ${k >= avgKg ? 'above' : 'below'} the ₹${inr(avgKg, 1)}/kg average across all months.`]);
        if (!x.epr && t.epr) out.push(['warn', `None of these POs carry an EPR saving yet. EPR credits add ₹${inr(t.kg ? t.epr * 1e5 / t.kg : 0, 1)}/kg on average.`]);
        else if (x.epr) out.push(['info', `EPR credits are <b>${pct(x.epr, x.tot)}%</b> of this month's saving, against ${pct(t.epr, t.tot)}% overall.`]);
      }
      const rank = L.slice().sort((a, b) => b.tot - a.tot).findIndex((y) => y.mo === sm);
      if (x.n && L.length > 2) out.push(['star', `${fmonth(sm)} ranks <b>${rank + 1} of ${L.length}</b> months by savings.`]);
    }
    const byRef = new Map();
    cur.forEach((r) => { if (!r.cancelled) byRef.set(r.supplier, (byRef.get(r.supplier) || 0) + r.totalCommitted); });
    const tot = sum([...byRef.values()], (v) => v), top = [...byRef].sort((a, b) => b[1] - a[1])[0];
    if (top && tot && byRef.size > 1) out.push(['info', `<b>${esc(top[0])}</b> brings ${pct(top[1], tot)}% of the savings${sm ? ' this month' : ''}.`]);
    return out.slice(0, 5);
  }

  // ---------- tankers, spend (shared) ----------
  /** ₹ lakh value of an MT quantity at the PO's RRBO price (₹/kg). */
  const valueL = (r, q) => (r.price != null && q ? (r.price * q) / 100 : 0);
  const pendingTankers = (rows) => rows.filter((r) => !r.cancelled).flatMap((r) => r.tankers.filter((t) => !t.arrived && !t.cancelled && t.qty > 0));
  const byDate = (a, b) => (a.expected ? +a.expected : Infinity) - (b.expected ? +b.expected : Infinity);
  const weekStart = (d) => { const x = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); const k = (x.getUTCDay() + 6) % 7; return +x - k * DAY; };
  function tankerKind(t) {
    if (t.arrived) return ['good', 'Arrived'];
    if (t.cancelled) return ['neutral', 'Cancelled'];
    if (t.overdue) return ['critical', 'Late'];
    if (/transit|dispatch/i.test(t.status)) return ['info', 'On the way'];
    return ['neutral', t.estimated ? 'Planned · date estimated' : 'Planned'];
  }
  const lotName = (t) => (/^\d+$/.test(t.lot) ? 'Tanker ' + t.lot : t.lot);
  /** One arrival line: date block, vendor → plant, qty, status. Opens the PO. */
  function tankerRow(t) {
    const r = t.po, [k, l] = tankerKind(t), d = t.arrived ? t.actual : t.expected;
    return `<button class="arr-row" type="button" data-id="${esc(r.id)}">
      <span class="arr-date${t.overdue ? ' late' : ''}${t.estimated ? ' est' : ''}">${d ? `<b>${String(d.getUTCDate()).padStart(2, '0')}</b><small>${MONTHS[d.getUTCMonth()]}</small>` : '<b>?</b><small>no date</small>'}</span>
      <span class="arr-main"><b>${esc(r.supplier)}</b><span class="muted small"> → ${esc(t.plant || r.plant)}</span>
        <span class="arr-sub">${esc(r.id)} · ${esc(lotName(t))}${r.tankers.length > 1 ? ` of ${r.tankers.length}` : ''}${t.vehicle ? ' · ' + esc(t.vehicle) : ''}</span></span>
      <span class="arr-qty"><b>${inr(t.arrived ? t.received || t.qty : t.qty, 1)}</b><small>MT</small></span>
      <span class="arr-st">${pill(k, l)}</span>
    </button>`;
  }
  /** Pending tankers grouped as Late / This week / Next week / w/c … */
  function arrivalGroups(tankers, asOf) {
    const w0 = weekStart(asOf), groups = new Map();
    tankers.slice().sort(byDate).forEach((t) => {
      let key, label;
      if (t.overdue) { key = -1; label = 'Late, past expected date'; }
      else if (!t.expected) { key = 1e15; label = 'No date yet'; }
      else {
        key = weekStart(t.expected); const n = Math.round((key - w0) / (7 * DAY));
        label = n <= 0 ? 'This week' : n === 1 ? 'Next week' : 'Week of ' + fshort(new Date(key));
      }
      const g = groups.get(key) || { key, label, list: [] }; g.list.push(t); groups.set(key, g);
    });
    return [...groups.values()].sort((a, b) => a.key - b.key);
  }
  /** Received / on the way / not yet dispatched bar for a set of POs. */
  function flowOf(rows) {
    const act = rows.filter((r) => !r.cancelled);
    const ordered = sum(act, (r) => r.poQty), recv = sum(act, (r) => r.received);
    const open = act.filter((r) => !r.delivered);
    const transit = sum(open, (r) => Math.min(r.inTransit, r.balance));
    // Pending = still with the vendor, not dispatched. Delivered POs that came in short are closed, not pending.
    const rest = sum(open, (r) => Math.max(0, r.balance - Math.min(r.inTransit, r.balance)));
    return { act, ordered, recv, transit, rest, short: Math.max(0, ordered - recv - transit - rest), toCome: transit + rest };
  }
  const flowBar = (f, label) => `<div class="bar3 big" role="img" aria-label="${esc(label || '')} ${pct(f.recv, f.ordered)}% arrived, ${pct(f.transit, f.ordered)}% on the way">
      ${[[f.recv, 1], [f.transit, 3], [f.rest, 2]].filter(([v]) => v > 0.01).map(([v, c]) => `<div style="flex:${v};background:var(--series-${c})"></div>`).join('')}</div>`;

  /** Home centrepiece: what is still to come, week by week, stacked by plant. Independent of the month chips. */
  function arrivalsBoard(scope) {
    const m = state.model, w0 = weekStart(m.asOf), d0 = Date.UTC(m.asOf.getUTCFullYear(), m.asOf.getUTCMonth(), m.asOf.getUTCDate());
    const pend = pendingTankers(openPOs(scope)).sort(byDate);
    const qty = (l) => sum(l, (t) => t.qty);
    // Late = an entered expected date has passed. An estimate that has passed (or no date at all) means a date is needed.
    const late = pend.filter((t) => t.overdue && !t.estimated);
    const undated = pend.filter((t) => !t.expected || (t.overdue && t.estimated));
    const dated = pend.filter((t) => t.expected && !t.overdue);
    const within = (days) => dated.filter((t) => +t.expected < d0 + days * DAY);
    const WEEKS = 8;
    const cols = [{ key: 'late', label: 'Late', sub: 'past due', list: late, late: true }];
    for (let i = 0; i < WEEKS; i++) {
      const from = w0 + i * 7 * DAY;
      cols.push({ key: 'w' + i, label: i === 0 ? 'This week' : i === 1 ? 'Next week' : fshort(new Date(from)), sub: i < 2 ? fshort(new Date(from)) : 'w/c', list: dated.filter((t) => weekStart(t.expected) === from) });
    }
    const later = dated.filter((t) => weekStart(t.expected) >= w0 + WEEKS * 7 * DAY);
    if (later.length) cols.push({ key: 'later', label: 'Later', sub: 'after ' + fshort(new Date(w0 + WEEKS * 7 * DAY)), list: later });
    if (undated.length) cols.push({ key: 'nodate', label: 'Date needed', sub: 'ask re-refiner', list: undated, nodate: true });
    const plants = [...new Set(pend.map((t) => t.plant))].sort();
    const PC = ['var(--series-1)', 'var(--series-3)', 'var(--series-2)', 'var(--good)'];
    const pc = (pl) => PC[Math.max(0, plants.indexOf(pl)) % PC.length];
    const max = Math.max(1, ...cols.map((c) => qty(c.list)));
    const firstSel = (cols.find((c) => c.late && c.list.length) || cols.find((c) => !c.nodate && c.list.length) || cols.find((c) => c.list.length) || cols[0]).key;
    const nEst = (l) => l.filter((t) => t.estimated).length;
    const kpi = (cls, label, l, note) => `<div class="ab-k ${cls}"><span>${label}</span><b>${inr(qty(l), 0)}<small> MT</small></b><em>${l.length} tanker${l.length === 1 ? '' : 's'}${note ? ' · ' + note : ''}</em></div>`;
    if (!pend.length) return `<div class="card ab section"><div class="card-head"><div><h3>Expected arrivals</h3><p class="hint">Nothing is still to come for this selection.</p></div></div></div>`;
    return `<div class="card ab section">
      <div class="card-head"><div><h3>Expected arrivals</h3><p class="hint">${inr(qty(pend), 0)} MT still to come in ${pend.length} tankers, by expected arrival week. Tap a bar for the tankers.</p></div></div>
      <div class="ab-kpis">
        ${kpi(late.length ? 'bad' : '', 'Late', late, late.length ? 'past the agreed date' : 'none past an agreed date')}
        ${kpi('', 'Next 7 days', within(7), nEst(within(7)) ? nEst(within(7)) + ' estimated' : '')}
        ${kpi('', 'Next 30 days', within(30), nEst(within(30)) ? nEst(within(30)) + ' estimated' : '')}
        ${kpi(undated.length ? 'warn' : '', 'Date needed', undated, undated.length ? 'no agreed date yet' : 'all have dates')}
      </div>
      <div class="ab-chart" role="tablist" aria-label="Expected arrivals by week">
        ${cols.map((c) => { const q = qty(c.list); const byP = plants.flatMap((pl) => [[pl, false], [pl, true]].map(([p2, e]) => [p2, e, qty(c.list.filter((t) => t.plant === p2 && !!t.estimated === e))])).filter(([, , v]) => v > 0.01);
          return `<button type="button" role="tab" class="ab-col${c.late ? ' late' : ''}${c.nodate ? ' nodate' : ''}${q > 0.01 ? '' : ' empty'}" data-ab="${c.key}" aria-selected="${c.key === firstSel}" ${q > 0.01 ? '' : 'disabled'}>
            <span class="ab-v">${q > 0.01 ? inr(q, 0) : ''}</span>
            <span class="ab-bar" style="height:${q > 0.01 ? Math.max(6, (q / max) * 100) : 0}%">${byP.map(([pl, e, v]) => `<i class="${e || c.nodate ? 'est' : ''}" style="flex:${v};--c:${c.late ? 'var(--critical)' : pc(pl)}" title="${esc(pl)}${e ? ' (estimated date)' : ''}: ${inr(v, 1)} MT"></i>`).join('')}</span>
            <span class="ab-l"><b>${esc(c.label)}</b><small>${esc(c.sub)}</small></span>
          </button>`; }).join('')}
      </div>
      <div class="legend ab-leg">${plants.map((pl) => `<span><i class="swatch" style="background:${pc(pl)}"></i>${esc(pl)}</span>`).join('')}<span><i class="swatch" style="background:var(--critical)"></i>Late</span>${pend.some((t) => t.estimated) ? '<span><i class="swatch est-sw"></i>Striped = estimated date (no date entered on PO Deliveries)</span>' : ''}</div>
      ${cols.filter((c) => c.list.length).map((c) => `<div class="ab-list" data-ab-list="${c.key}" ${c.key === firstSel ? '' : 'hidden'}>
        <div class="arr-gh${c.late ? ' late' : ''}"><span>${esc(c.label === 'Late' ? 'Late, past expected date' : c.label === 'Date needed' ? 'Date needed: no agreed arrival date (estimate shown if any)' : c.label.startsWith('This') || c.label.startsWith('Next') ? c.label + ' (w/c ' + c.sub + ')' : 'Week of ' + c.label)}</span><span>${inr(qty(c.list), 1)} MT</span></div>
        ${c.list.map(tankerRow).join('')}</div>`).join('')}
    </div>`;
  }

  // ---------- 1. Home: this month's orders ----------
  /** Tankers that arrived in month `mo` (by arrival date), split by the month their PO was placed. */
  function arrivalsInMonth(scope, mo) {
    const end = addMonths(mo, 1), prev = addMonths(mo, -1);
    const tk = scope.filter((r) => !r.cancelled).flatMap((r) => r.tankers.filter((t) => t.arrived && !t.cancelled && t.actual && +t.actual >= mo && +t.actual < end).map((t) => ({ r, mt: t.received || t.qty })));
    const undated = scope.filter((r) => !r.cancelled && r.month <= mo).flatMap((r) => r.tankers.filter((t) => t.arrived && !t.cancelled && !t.actual).map((t) => ({ r, mt: t.received || t.qty })));
    const part = (fn, key, label, color) => { const l = tk.filter(fn); return { key, label, color, mt: sum(l, (x) => x.mt), ids: [...new Set(l.map((x) => x.r.id))] }; };
    const parts = [
      part((x) => x.r.month === mo, 'this', `${MONTHS[new Date(mo).getUTCMonth()]} POs`, 'var(--series-1)'),
      part((x) => x.r.month === prev, 'prev', `${MONTHS[new Date(prev).getUTCMonth()]} POs`, 'var(--series-3)'),
      part((x) => x.r.month !== mo && x.r.month !== prev, 'older', 'earlier POs', 'rgba(255,255,255,.55)'),
    ];
    return { total: sum(tk, (x) => x.mt), n: tk.length, parts, undated: sum(undated, (x) => x.mt), undatedIds: [...new Set(undated.map((x) => x.r.id))] };
  }
  function arrivalsBlock(a, mo) {
    const name = fmonth(mo);
    const shown = a.parts.filter((p) => p.mt > 0.01);
    return `<div class="arr-mo">
      <div class="arr-mo-h"><span>Arrived at plants in ${esc(name)}</span><b>${inr(a.total, 1)}<small> MT</small></b></div>
      ${a.total > 0.01 ? `<div class="arr-mo-bar" role="img" aria-label="Arrivals in ${esc(name)} by PO month">${shown.map((p) => `<i style="flex:${p.mt};background:${p.color}" title="${esc(p.label)}: ${inr(p.mt, 1)} MT"></i>`).join('')}</div>
      <ul class="arr-mo-l">${shown.map((p) => `<li><i style="background:${p.color}"></i><span>from ${esc(p.label)}</span><b>${inr(p.mt, 1)} MT</b><small>${p.ids.map(esc).join(', ')}</small></li>`).join('')}</ul>` : `<p class="arr-mo-none">No tanker has arrived in ${esc(name)} yet.</p>`}
      ${a.undated > 0.01 ? `<p class="arr-mo-note">${inr(a.undated, 1)} MT arrived with no arrival date (${a.undatedIds.map(esc).join(', ')}), so not counted in a month. Add the date on PO Deliveries.</p>` : ''}
    </div>`;
  }

  function renderHome() {
    const m = state.model, cm = monthOf(m.asOf), lm = addMonths(cm, -1);
    const scope = posInScope();
    // Default to this month's POs; early in a month with none placed yet, show all open POs instead.
    const sel = state.home.mo === 'all' || state.home.mo === 'every' ? state.home.mo : state.home.mo || (scope.some((r) => !r.cancelled && r.month === cm) ? cm : scope.some((r) => !r.cancelled && r.month === lm) ? lm : 'all');
    const rows = sel === 'all' ? openPOs(scope) : sel === 'every' ? scope : scope.filter((r) => r.month === sel);
    const f = flowOf(rows);
    const value = sum(f.act, (r) => valueL(r, r.poQty)), valueRecv = sum(f.act, (r) => valueL(r, r.received));
    const openA = f.act.filter((r) => !r.delivered);
    const valueTransit = sum(openA, (r) => valueL(r, Math.min(r.inTransit, r.balance)));
    const valuePend = sum(openA, (r) => valueL(r, Math.max(0, r.balance - Math.min(r.inTransit, r.balance))));
    const nOf = (fn) => f.act.filter(fn).length;
    const four = [
      { k: 'ordered', label: 'Contracted', mt: f.ordered, color: 'var(--hero-fg-2)', sub: `${f.act.length} PO${f.act.length === 1 ? '' : 's'}${value ? ' · ' + money(value) : ''}` },
      { k: 'delivered', label: 'Arrived', mt: f.recv, color: 'var(--series-1)', sub: `${pct(f.recv, f.ordered)}%${valueRecv ? ' · ' + money(valueRecv) : ''}` },
      { k: 'transit', label: 'In transit', mt: f.transit, color: 'var(--series-3)', sub: f.transit > 0.01 ? `${nOf((r) => !r.delivered && r.inTransit > 0.01)} PO${nOf((r) => !r.delivered && r.inTransit > 0.01) === 1 ? '' : 's'}${valueTransit ? ' · ' + money(valueTransit) : ''}` : 'nothing dispatched' },
      { k: 'pending', label: 'Yet to dispatch', mt: f.rest, color: 'var(--series-2)', sub: `not left the re-refiner${valuePend ? ' · ' + money(valuePend) : ''}` },
    ];
    const pend = pendingTankers(rows).sort(byDate);
    const late = pend.filter((t) => t.overdue && !t.estimated);
    const next = pend.find((t) => !t.overdue && t.expected);
    const selName = sel === 'all' ? 'All open POs' : sel === 'every' ? 'All POs to date' : 'POs placed in ' + fmonth(sel);
    const chip = (v, label, sub) => `<button class="chip" data-home-mo="${v}" aria-pressed="${String(sel) === String(v)}">${label}<small>${sub}</small></button>`;
    const nPO = (fn) => scope.filter(fn).filter((r) => !r.cancelled).length;

    // by vendor and by plant
    const group = (keyFn, nameFn) => {
      const map = new Map();
      f.act.forEach((r) => { const k = keyFn(r); const o = map.get(k) || { name: nameFn(r), rows: [] }; o.rows.push(r); map.set(k, o); });
      return [...map.values()].map((o) => Object.assign(o, flowOf(o.rows), { next: pendingTankers(o.rows).sort(byDate)[0], value: sum(o.rows, (r) => valueL(r, r.poQty)) })).sort((a, b) => b.ordered - a.ordered);
    };
    const vendors = group((r) => r.supplierKey, (r) => r.supplier);
    const plantsG = group((r) => r.plant, (r) => r.plant);
    const maxV = Math.max(1, ...vendors.map((v) => v.ordered));
    const vendorRow = (v) => `<div class="vrow tile" data-vendor="${esc(v.rows[0].supplierKey)}" tabindex="0" role="link">
        <div class="vhead"><b>${esc(v.name)}</b><span class="muted small">${v.rows.length} PO${v.rows.length === 1 ? '' : 's'} · ${inr(v.ordered, 0)} MT${v.value ? ' · ' + money(v.value) : ''}</span></div>
        <div class="vbar" style="width:${Math.max(18, (v.ordered / maxV) * 100)}%">${flowBar(v, v.name)}</div>
        <div class="vfoot small"><span><b>${inr(v.recv, 1)}</b> arrived</span>${v.transit ? `<span><b>${inr(v.transit, 1)}</b> on the way</span>` : ''}<span><b>${inr(v.toCome, 1)}</b> to come</span>
          <span class="muted">${v.next ? `next ${v.next.expected ? fshort(v.next.expected) : 'date ?'} → ${esc(v.next.plant)}` : v.toCome > 0.01 ? '' : 'all in'}</span></div>
      </div>`;
    const plantCard = (g) => {
      const p = m.stock.plants.find((x) => x.plant === g.name);
      return `<div class="card plant-arr tile" data-goto="plant" tabindex="0" role="link">
        <div class="head"><b>${esc(g.name)}</b>${p ? plantStatus(p) : ''}</div>
        <div class="pa-big">${inr(g.toCome, 0)} <span class="unit">MT to come</span></div>
        ${flowBar(g, g.name)}
        <div class="vfoot small"><span><b>${inr(g.recv, 1)}</b> arrived of ${inr(g.ordered, 0)} MT</span><span class="muted">${g.next ? 'next ' + (g.next.expected ? fshort(g.next.expected) : '?') + ', ' + inr(g.next.qty, 0) + ' MT' : ''}</span></div>
        ${p ? `<div class="muted small" style="margin-top:6px">Tank ${mt(p.capacity, 0)} · in stock ${mt(p.stock, 0)} · ${mt(Math.max(0, p.capacity - p.stock), 0)} free now</div>` : ''}
      </div>`;
    };
    const end = cm, trendMonths = Array.from({ length: 6 }, (_, i) => addMonths(end, i - 5));
    const trend = [
      { label: 'Ordered (POs placed)', color: '--series-1', data: trendMonths.map((mo) => sum(scope.filter((r) => !r.cancelled && r.month === mo), (r) => r.poQty)) },
      { label: 'Arrived at plants', color: '--series-3', data: trendMonths.map((mo) => sum(scope.filter((r) => r.received > 0 && r.arrivalDate && monthOf(r.arrivalDate) === mo), (r) => r.received)) },
    ];

    root.innerHTML = `
      <div class="section">
        <div class="pulse orders wide"><div class="pw-l">
          <div class="seg hero-seg no-print" role="group" aria-label="Which orders">
            ${chip(cm, 'This month', MONTHS[new Date(cm).getUTCMonth()] + ' · ' + nPO((r) => r.month === cm))}${chip(lm, 'Last month', MONTHS[new Date(lm).getUTCMonth()] + ' · ' + nPO((r) => r.month === lm))}${chip('all', 'All open', String(openPOs(scope).length) + ' POs')}${chip('every', 'All POs', String(nPO(() => true)) + ' total')}
          </div>
          <div class="eyebrow">${esc(selName)}${state.filters.plant ? ' · ' + esc(state.filters.plant) : ''}${state.filters.refiner ? ' · ' + esc(f.act[0] ? f.act[0].supplier : '') : ''}</div>
          <div class="four">
            ${four.map((x) => `<div class="four-k k-${x.k}"><span class="fl"><i style="background:${x.color}"></i>${x.label}</span><b>${x.mt < 0.05 ? "0" : inr(x.mt, x.mt >= 100 ? 0 : 1)}<small> MT</small></b><span class="fs">${x.sub}</span></div>`).join('')}
          </div>
          ${flowBar(f, 'Orders')}
          <div class="line">Yet to arrive <b>${inr(f.toCome, 1)} MT</b>${f.toCome > 0.01 ? ` (${inr(f.transit, 1)} in transit + ${inr(f.rest, 1)} yet to dispatch)` : ''}</div>
          <div class="line">${next ? `Next tanker <b>${fshort(next.expected)}</b>` : f.toCome > 0.01 ? 'No tanker dates yet' : 'All delivered'}${late.length ? ` · <b class="late-txt">${late.length} late</b>` : ''}${f.short > 0.5 ? ` · ${inr(f.short, 1)} MT short-closed on delivered POs` : ''}</div>
          <button class="go-pill no-print" data-goto="sourcing||${sel === 'all' || sel === 'every' ? 'all' : 'month'}">See these POs <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12h14M13 6l6 6-6 6"/></svg></button>
        </div><div class="pw-r">${(() => { const amo = sel !== 'all' && sel !== 'every' ? sel : (arrivalsInMonth(scope, cm).total > 0.01 ? cm : lm); return arrivalsBlock(arrivalsInMonth(scope, amo), amo); })()}</div></div>
      </div>
      ${arrivalsBoard(scope)}
      <div class="grid g-2 section">
        <div class="card fromwhom"><div class="card-head"><div><h3>From whom</h3><p class="hint">Per vendor: arrived, on the way and still to come. Select one to see its POs.</p></div></div>
          <div class="vlist">${vendors.map(vendorRow).join('') || '<p class="muted">No orders in this selection.</p>'}</div>
          <div class="legend" style="margin-top:8px"><span><i class="swatch" style="background:var(--series-1)"></i>Arrived</span><span><i class="swatch" style="background:var(--series-3)"></i>On the way</span><span><i class="swatch" style="background:var(--series-2)"></i>Yet to dispatch</span></div>
        </div>
        <div><h2 class="sub-title" style="margin-top:4px">To which plant</h2>${plantsG.map(plantCard).join('') || '<p class="muted">No orders in this selection.</p>'}</div>
      </div>

      <div class="grid g-2 section">
        <div class="card"><h3>Needs attention</h3><p class="hint">As of ${fdate(m.asOf)}</p>${attentionList(attentionItems(scope))}</div>
        ${chartCard('chTrend', 'Ordered vs arrived, last 6 months', 'RRBO ordered (by PO month) and arrived at plants (by arrival date), MT', trendMonths.map(fmonth), trend, {})}
      </div>
      ${complianceStrip()}`;
    root.querySelectorAll('.ab-col[data-ab]').forEach((b) => b.addEventListener('click', () => {
      root.querySelectorAll('.ab-col').forEach((x) => x.setAttribute('aria-selected', String(x === b)));
      root.querySelectorAll('.ab-list').forEach((l) => { l.hidden = l.dataset.abList !== b.dataset.ab; });
    }));
    root.querySelectorAll('[data-home-mo]').forEach((b) => b.addEventListener('click', () => { state.home.mo = /^(all|every)$/.test(b.dataset.homeMo) ? b.dataset.homeMo : +b.dataset.homeMo; render(); }));
    root.querySelectorAll('[data-vendor]').forEach((el) => {
      const go = () => { state.filters.refiner = el.dataset.vendor; state.po.stage = ''; state.po.scope = 'all'; state.filters.month = ''; buildFilters(); setTab('sourcing'); };
      el.addEventListener('click', go); el.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); });
    });
    root.querySelectorAll('.go-pill[data-goto^="sourcing"]').forEach((b) => b.addEventListener('click', () => { if (sel !== 'all') { state.filters.month = String(sel); buildFilters(); } }, true));
    bindPoRows();
  }

  // ---------- Vendors (CRM) ----------
  function renderVendors() {
    const m = state.model, vs = state.vendors, cm = monthOf(m.asOf);
    const base = m.procurement.filter((r) => inPlant(r) && !r.cancelled);
    const rows = vs.scope === 'month' ? base.filter((r) => r.month === cm) : vs.scope === 'open' ? openPOs(base) : base;
    const by = new Map();
    rows.forEach((r) => { const o = by.get(r.supplierKey) || { key: r.supplierKey, name: r.supplier, rows: [] }; o.rows.push(r); by.set(r.supplierKey, o); });
    const list = [...by.values()].map((o) => {
      const l = o.rows, fl = flowOf(l), priced = l.filter((r) => r.price != null && r.poQty);
      const leads = l.filter((r) => r.leadDays != null);
      const all = m.procurement.filter((r) => r.supplierKey === o.key);
      return Object.assign(o, fl, {
        spend: sum(l, (r) => valueL(r, r.poQty)), spentRecv: sum(l, (r) => valueL(r, r.received)), spendToCome: sum(l, (r) => valueL(r, r.balance)),
        price: priced.length ? sum(priced, (r) => r.price * r.poQty) / sum(priced, (r) => r.poQty) : null,
        saving: sum(l, (r) => r.totalCommitted), realised: sum(l, (r) => r.totalRealised),
        eprC: sum(l, (r) => r.eprCommitted), eprT: sum(l, (r) => Math.min(r.eprTransferred, r.eprCommitted)),
        lead: leads.length ? sum(leads, (r) => r.leadDays) / leads.length : null,
        open: openPOs(l).length, late: l.filter((r) => r.overdue).length,
        next: pendingTankers(l).sort(byDate)[0], last: all.reduce((a, r) => (r.poDate && (!a || r.poDate > a) ? r.poDate : a), null),
        plants: [...new Set(l.map((r) => r.plant))],
      });
    }).sort((a, b) => b.ordered - a.ordered);
    const T = flowOf(rows), spend = sum(list, (v) => v.spend), spentRecv = sum(list, (v) => v.spentRecv);
    const chip = (v, l, n) => `<button class="chip" data-vscope="${v}" aria-pressed="${vs.scope === v}">${l}<b>${n}</b></button>`;
    const card = (v) => `<div class="card vcard tile" data-vendor="${esc(v.key)}" tabindex="0" role="link">
      <div class="vc-head"><div><b class="vc-name">${esc(v.name)}</b><div class="muted small">${v.rows.length} PO${v.rows.length === 1 ? '' : 's'} · ${esc(v.plants.join(', '))}${v.last ? ' · last PO ' + fdate(v.last) : ''}</div></div>
        ${v.late ? pill('critical', v.late + ' late') : v.open ? pill('info', v.open + ' open') : pill('good', 'All delivered')}</div>
      ${flowBar(v, v.name)}
      <div class="vc-grid">
        <div><small>Ordered</small><b>${inr(v.ordered, 0)} MT</b></div>
        <div><small>Received</small><b>${inr(v.recv, 1)} MT</b></div>
        <div><small>Still to come</small><b>${inr(v.toCome, 1)} MT</b></div>
        <div><small>Order value</small><b>${v.spend ? money(v.spend) : '–'}</b></div>
        <div><small>Value received</small><b>${v.spentRecv ? money(v.spentRecv) : '–'}</b></div>
        <div><small>Avg price</small><b>${v.price != null ? '₹' + inr(v.price, 2) + '/kg' : '–'}</b></div>
        <div><small>Saving committed</small><b>${money(v.saving)}</b></div>
        <div><small>Avg days to arrive</small><b>${v.lead != null ? inr(v.lead, 0) : '–'}</b></div>
        <div><small>Next tanker</small><b>${v.next ? (v.next.expected ? fshort(v.next.expected) : 'no date') + ', ' + inr(v.next.qty, 0) + ' MT' : '–'}</b></div>
      </div>
      ${v.eprC ? `<div class="muted small">EPR credits ${inr(v.eprT, 0)} of ${inr(v.eprC, 0)} MT transferred</div>` : ''}
    </div>`;
    root.innerHTML = `
      <div class="seg section no-print" role="group" aria-label="Which POs">${chip('all', 'All POs', base.length)}${chip('month', 'Placed in ' + MONTHS[new Date(cm).getUTCMonth()], base.filter((r) => r.month === cm).length)}${chip('open', 'Open only', openPOs(base).length)}</div>
      <div class="grid g-kpi section">
        ${kpi('Vendors', String(list.length), `${rows.length} PO${rows.length === 1 ? '' : 's'}`)}
        ${kpi('Ordered', mt(T.ordered, 0), `${mt(T.recv, 1)} received`, pct(T.recv, T.ordered))}
        ${kpi('Still to come', mt(T.toCome, 0), `${mt(T.transit, 1)} on the way`)}
        ${kpi('Order value', money(spend, true), `${money(spentRecv, true)} received · ${money(spend - spentRecv, true)} to come`, pct(spentRecv, spend))}
      </div>
      <div class="vcards section">${list.map(card).join('') || '<p class="muted">No POs in this selection.</p>'}</div>
      ${list.length ? chartCard('chVend', 'Order value by vendor', 'RRBO price × quantity, ₹ lakh: received so far and still to come', list.map((v) => v.name), [
        { label: 'Received', color: '--series-1', data: list.map((v) => v.spentRecv) }, { label: 'Still to come', color: '--series-2', data: list.map((v) => v.spend - v.spentRecv) }], { stacked: true, unit: 'L', horizontal: true }) : ''}
      <h2 class="section-title">Scorecard <small>delivery and price performance</small></h2>
      ${scorecard(rows)}
      <p class="muted small">Order value = RRBO price (₹/kg) × PO quantity. Value received uses the quantity received. Select a vendor to see its POs.</p>`;
    root.querySelectorAll('[data-vscope]').forEach((b) => b.addEventListener('click', () => { vs.scope = b.dataset.vscope; render(); }));
    root.querySelectorAll('[data-vendor]').forEach((el) => {
      const go = () => { state.filters.refiner = el.dataset.vendor; state.po.stage = vs.scope === 'open' ? 'open' : ''; state.po.scope = 'all'; state.filters.month = vs.scope === 'month' ? String(cm) : ''; if (vs.scope === 'month') state.po.scope = 'month'; buildFilters(); setTab('sourcing'); };
      el.addEventListener('click', go); el.addEventListener('keydown', (e) => { if (e.key === 'Enter') go(); });
    });
  }

  // ---------- Savings ----------
  function renderSavings() {
    const m = state.model, all = posInScope(), sm = selMonth();
    const pm = sm ? addMonths(sm, -1) : null, pmL = pm ? MONTHS[new Date(pm).getUTCMonth()] : '';
    const raised = (mo) => all.filter((r) => !r.cancelled && (mo == null || r.month === mo));
    const arrived = (mo) => all.filter((r) => r.received > 0 && (mo == null || (r.arrivalDate && monthOf(r.arrivalDate) === mo)));
    const cur = raised(sm), prev = pm ? raised(pm) : null;
    const arrCur = arrived(sm), arrPrev = pm ? arrived(pm) : null;
    const open = openPOs(all), overdue = open.filter((r) => r.overdue);
    const coll = m.collections.filter((c) => inMonth(c.month));
    const committed = sum(cur, (r) => r.totalCommitted), realised = sum(cur, (r) => r.totalRealised);
    const eprC = sum(cur, (r) => r.eprCommitted), eprT = sum(cur, (r) => Math.min(r.eprTransferred, r.eprCommitted));
    const scopeTxt = sm ? 'month' : 'all';
    const end = sm || monthOf(m.asOf);
    const trendMonths = Array.from({ length: 6 }, (_, i) => addMonths(end, i - 5));
    const trend = [
      { label: 'Ordered (POs raised)', color: '--series-1', data: trendMonths.map((mo) => sum(raised(mo), (r) => r.poQty)) },
      { label: 'Arrived at plants', color: '--series-3', data: trendMonths.map((mo) => sum(arrived(mo), (r) => r.received)) },
    ];
    const byRef = new Map();
    cur.forEach((r) => { const o = byRef.get(r.supplierKey) || { name: r.supplier, r: 0, p: 0 }; o.r += r.totalRealised; o.p += r.pendingSaving; byRef.set(r.supplierKey, o); });
    const refs = [...byRef.values()].filter((o) => o.r + o.p > 0).sort((a, b) => (b.r + b.p) - (a.r + a.p));
    const plants = m.stock.plants.filter(inPlant);

    const rp = pct(realised, committed);
    const crore = !sm, baseC = sum(cur, (r) => r.baseCommitted), eprS = sum(cur, (r) => r.eprSavCommitted);
    const S = savingsByMonth(all), cm0 = monthOf(m.asOf), lm0 = addMonths(cm0, -1);
    const prevTot = pm ? sum(prev, (r) => r.totalCommitted) : null;
    const scopeChip = (v, label, sub) => `<button class="chip" data-scope-month="${v}" aria-pressed="${String(state.filters.month) === String(v)}">${label}<small>${sub}</small></button>`;
    const vsPrev = prevTot != null ? (prevTot ? `<span class="vs ${committed >= prevTot ? 'up' : 'down'}">${committed >= prevTot ? '▲' : '▼'} ${Math.abs(pct(committed - prevTot, prevTot))}% vs ${esc(pmL)}</span>` : '') : '';
    const sMonths = S.list.map((x) => x.mo);
    const savSeries = [
      { label: 'Base oil price saving', color: '--series-1', data: S.list.map((x) => x.base) },
      { label: 'EPR credit saving', color: '--series-2', data: S.list.map((x) => x.epr) },
      { label: 'Realised so far', color: '--series-3', line: true, data: S.list.map((x) => x.real) },
    ];
    root.innerHTML = `
      <div class="home-top section">
        <div class="pulse">
          <div class="seg hero-seg no-print" role="group" aria-label="Savings period">
            ${scopeChip('', 'Overall', 'to date')}${scopeChip(cm0, 'This month', MONTHS[new Date(cm0).getUTCMonth()])}${scopeChip(lm0, 'Last month', MONTHS[new Date(lm0).getUTCMonth()])}
          </div>
          <div class="eyebrow">Net savings committed · ${sm ? 'POs raised in ' + esc(monthLabel()) : 'all POs to ' + fshort(m.asOf)}${state.filters.plant ? ' · ' + esc(state.filters.plant) : ''}</div>
          <div class="big">${money(committed, crore)}${vsPrev}</div>
          <div class="line"><b>${rp}% realised</b> · ${cur.length} PO${cur.length === 1 ? '' : 's'}, ${plainMT(sum(cur, (r) => r.poQty))}${eprC ? ` · EPR credits ${pct(eprT, eprC)}% transferred` : ''}</div>
          <div class="track" role="img" aria-label="${rp}% of committed savings realised"><i style="width:${Math.min(100, rp)}%"></i></div>
          <div class="legs"><div>Realised<b>${money(realised, crore)}</b></div><div>Still to realise<b>${money(committed - realised, crore)}</b></div></div>
          <div class="split" role="img" aria-label="Base oil saving ${pct(baseC, committed)}%, EPR saving ${pct(eprS, committed)}%"><i class="b" style="width:${pct(baseC, committed)}%"></i><i class="e" style="width:${committed ? 100 - pct(baseC, committed) : 0}%"></i></div>
          <div class="split-key"><span><i class="b"></i>Base oil price gap <b>${money(baseC, crore)}</b></span><span><i class="e"></i>EPR credits <b>${money(eprS, crore)}</b></span></div>
          <details class="how no-print"><summary>How is this worked out?</summary>
            <ul>
              <li><b>Base oil saving</b> per PO = quantity × (virgin base oil reference price on the negotiation date − RRBO price). Quantity is the received MT once delivered, else the PO MT.</li>
              <li><b>EPR saving</b> = EPR credits tied to the PO (MT) × EPR credit value (₹/kg).</li>
              <li><b>Committed</b> is both together, counted in the month the PO was raised. <b>Realised</b> is base saving on POs delivered by ${fdate(m.asOf)} plus EPR credits actually transferred.</li>
              <li>From the RRBO Procurement sheet. Overall is shown in ₹ crore, a single month in ₹ lakh.</li>
            </ul>
          </details>
          <button class="go-pill no-print" data-goto="sourcing||${scopeTxt}">See the POs <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12h14M13 6l6 6-6 6"/></svg></button>
        </div>
        <div class="grid g-kpi">
          ${kpi('RRBO ordered', mt(sum(cur, (r) => r.poQty), 0), `${cur.length} PO${cur.length === 1 ? '' : 's'} raised`, null, `sourcing||${scopeTxt}`, prev ? deltaBadge(sum(cur, (r) => r.poQty), sum(prev, (r) => r.poQty), pmL, plainMT) : '')}
          ${kpi('Arrived at plants', mt(sum(arrCur, (r) => r.received), 1), `${arrCur.length} deliver${arrCur.length === 1 ? 'y' : 'ies'}`, null, 'plant', arrPrev ? deltaBadge(sum(arrCur, (r) => r.received), sum(arrPrev, (r) => r.received), pmL, plainMT) : '')}
          ${kpi('Still to arrive', mt(sum(open, (r) => r.balance), 0), `${open.length} open PO${open.length === 1 ? '' : 's'}${overdue.length ? ` · <b class="overdue">${overdue.length} late</b>` : ''}`, null, 'sourcing|open|all')}
          ${kpi('EPR transferred', mt(eprT, 0), `of ${mt(eprC, 0)} committed`, pct(eprT, eprC), `sourcing||${scopeTxt}`)}
        </div>
      </div>

      <div class="grid g-2 section">
        ${S.list.length ? chartCard('chSav', 'Savings and procurement by month', 'Committed net savings by PO month, ₹ lakh. The line is what has been realised so far.', sMonths.map(fmonth), savSeries, { stacked: true, unit: 'L' }) : ''}
        <div class="card insights"><h3>What the numbers say</h3><p class="hint">${sm ? esc(monthLabel()) + ' against the months before it' : 'Trends across all POs to date'}</p>
          <ul>${savingsInsights(S, sm, cur, prev, pmL).map(([k, t]) => `<li><span class="ib ${k}" aria-hidden="true">${INSIGHT_ICON[k]}</span><span>${t}</span></li>`).join('')}</ul>
        </div>
      </div>

      <div class="section">
        ${refs.length ? chartCard('chRef', 'Savings by re-refiner', `Committed net savings on POs raised in ${esc(monthLabel())} (₹ lakh)`, refs.map((o) => o.name), [
          { label: 'Realised', color: '--series-1', data: refs.map((o) => o.r) }, { label: 'Pending realisation', color: '--series-2', data: refs.map((o) => o.p) }], { stacked: true, unit: 'L', horizontal: true }) : ''}
      </div>`;
    root.querySelectorAll('[data-scope-month]').forEach((b) => b.addEventListener('click', () => { state.filters.month = b.dataset.scopeMonth; buildFilters(); render(); }));
  }

  // ---------- EPR compliance model (shared by Home and the Compliance view) ----------
  const fyOf = (d) => { if (!d) return null; const y = d.getUTCMonth() >= 3 ? d.getUTCFullYear() : d.getUTCFullYear() - 1; return 'FY' + String(y % 100).padStart(2, '0') + '-' + String((y + 1) % 100).padStart(2, '0'); };
  const fyRange = (fy) => { const y = EPRParser.fyStart(fy); return [Date.UTC(y, 3, 1), Date.UTC(y + 1, 3, 1)]; };
  const STATUS_NOT = /to be|not |yet|pending|due|awaited|upcoming/i;
  const STATUS_FILED = /filed|submitted|complete|closed|done/i, STATUS_WAIT = /await|pending|due|open|in progress/i;

  /** One entry per EPR year: liability, credits filed (closed years) or secured so far (open years), filing status. */
  function eprYears() {
    const m = state.model, L = m.oemLiability || { rows: [] }, seed = (window.OEM_LIABILITY_SEED && window.OEM_LIABILITY_SEED.years) || [];
    const wb = m.eprYears || [];
    let fys = [...new Set([...wb.map((y) => y.fy), ...(L.yearList || []), ...(L.years || seed).map((y) => y.fy)])].filter(Boolean);
    if (!fys.length && L.periodLabel) {
      const all = (L.periodLabel.match(/FY\s?\d{2}[-–]\d{2}/gi) || []).map(EPRParser.fyLabel).filter(Boolean);
      if (all.length >= 2) for (let y = EPRParser.fyStart(all[0]); y <= EPRParser.fyStart(all[all.length - 1]); y++) fys.push('FY' + String(y % 100).padStart(2, '0') + '-' + String((y + 1) % 100).padStart(2, '0'));
    }
    fys.sort((a, b) => EPRParser.fyStart(a) - EPRParser.fyStart(b));
    const asOf = m.asOf.getTime();
    return fys.map((fy, i) => {
      const w = wb.find((y) => y.fy === fy) || {}, sd = (L.years || seed).find((y) => y.fy === fy) || {};
      const withYear = L.rows.filter((r) => r.byYear && r.byYear[fy] != null);
      const liability = w.liability != null ? w.liability : withYear.length ? sum(withYear, (r) => r.byYear[fy]) : sd.liability != null ? sd.liability : null;
      const [from, to] = fyRange(fy);
      const inFy = (d) => d != null && d >= from && d < to;
      const pos = m.procurement.filter((r) => !r.cancelled && inFy(r.poDate ? r.poDate.getTime() : null));
      const cols = m.collections.filter((c) => inFy(c.date ? c.date.getTime() : c.month));
      const secured = sum(pos, (r) => r.eprCommitted) + sum(cols, (c) => c.eprCommitted);
      const transferred = sum(pos, (r) => Math.min(r.eprTransferred, r.eprCommitted)) + sum(cols, (c) => c.eprTransferred);
      const raw = w.status || sd.status || '';
      const when0 = asOf >= from && asOf < to ? 'current' : to <= asOf ? 'past' : 'future';
      const kind = STATUS_NOT.test(raw) ? (to <= asOf || when0 === 'current' ? 'awaited' : 'upcoming') : STATUS_FILED.test(raw) ? 'filed' : STATUS_WAIT.test(raw) ? 'awaited' : to <= asOf ? 'awaited' : 'upcoming';
      const when = asOf >= from && asOf < to ? 'current' : to <= asOf ? 'past' : 'future';
      const assumed = w.fulfilled == null && sd.fulfilled == null && !!sd.fulfilledAssumed && kind === 'filed' && liability != null;
      const oemFromTable = withYear.length ? sum(withYear, (r) => r.byYear[fy]) : null;
      const oemShare = w.oem != null ? w.oem : oemFromTable;
      const total = w.liability != null ? w.liability : null;
      const direct = w.direct != null && !w.directDerived ? w.direct : total != null && oemShare != null ? Math.max(0, total - oemShare) : null;
      const gsplit = L.genuine && L.genuine[fy] != null ? L.genuine[fy] : null, csplit = L.coBranded && L.coBranded[fy] != null ? L.coBranded[fy] : null;
      return { fy, n: i + 1, liability, fulfilled: w.fulfilled != null ? w.fulfilled : sd.fulfilled != null ? sd.fulfilled : assumed ? liability : null, assumed,
        genuine: gsplit != null ? gsplit : sd.genuine != null ? sd.genuine : null, coBranded: csplit != null ? csplit : sd.coBranded != null ? sd.coBranded : null,
        secured, transferred, kind, when, filedOn: w.filedOn || null, daysLeft: when === 'current' ? daysBetween(asOf, to) : null,
        direct, oem: oemShare, viaRrbo: w.viaRrbo != null ? w.viaRrbo : null, bought: w.bought != null ? w.bought : null,
        remarks: w.remarks || '', rate: w.rate != null ? w.rate : null, target: w.target != null ? w.target : null, collected: sum(cols, (c) => c.usedOilMT), rrboMT: sum(pos, (r) => r.received) };
    });
  }
  const yearPill = (y) => (y.kind === 'filed' ? pill('good', 'Filed') : y.kind === 'awaited' ? pill('warning', 'Filing awaited') : pill('neutral', 'Upcoming'));
  const yearTag = (y) => (y.when === 'current' ? 'Current year' : y.when === 'future' ? 'Ahead' : 'Closed');
  const fyFull = (fy) => fy.replace(/^FY(\d{2})-(\d{2})$/, 'FY 20$1-$2');

  /** Home: the leadership answer in one card. Years filed, the open year's progress, tap for detail. */
  function complianceStrip() {
    if (!state.model.oemLiability && !(state.model.eprYears || []).length) return '';
    const ys = eprYears();
    if (!ys.length) return '';
    const filed = ys.filter((y) => y.kind === 'filed').length, cur = ys.find((y) => y.when === 'current');
    const curLine = cur ? (cur.liability ? `<b>${fyFull(cur.fy)}</b>: ${mt(cur.secured, 0)} of ${mt(cur.liability, 0)} secured (${pct(cur.secured, cur.liability)}%) · ${cur.daysLeft} days left`
      : `<b>${fyFull(cur.fy)}</b>: ${mt(cur.secured, 0)} of EPR credits secured so far · ${cur.daysLeft} days left in the year`) : '';
    return `<div class="card comp-strip tile section" data-goto="oem" tabindex="0" role="link">
      <div class="comp-head"><div><div class="label">EPR compliance</div><div class="comp-big">${filed} of ${ys.length} <span>years filed</span></div></div>
        <div class="yr-dots">${ys.map((y) => `<span class="yr-dot k-${y.kind}${y.when === 'current' ? ' now' : ''}" title="${esc(y.fy)}: ${y.kind}"><i aria-hidden="true">${y.kind === 'filed' ? '✓' : y.n}</i><small>${esc(y.fy.slice(2))}</small></span>`).join('')}</div></div>
      ${cur ? `<p class="small" style="margin:8px 0 0">${curLine}</p>${cur.liability ? `<div class="meter"><span style="width:${Math.min(100, pct(cur.secured, cur.liability))}%;background:var(--orange)"></span></div>` : ''}` : ''}
    </div>`;
  }

  // ---------- 2. Sourcing (POs) ----------
  const expCell = (r) => {
    if (r.cancelled) return '–';
    if (r.delivered) return `<span class="nowrap">${fdate(r.arrivalDate)}</span><div class="muted small">arrived${r.leadDays != null ? ` · ${r.leadDays} days` : ''}</div>`;
    if (!r.expectedDate) return '–';
    return `<span class="nowrap${r.overdue ? ' overdue' : ''}">${fdate(r.expectedDate)}</span><div class="muted small">${r.overdue ? '<b class="overdue">past due</b> · ' : ''}${r.expectedEst ? 'estimate' : 'from workbook'}</div>`;
  };
  function stepsHtml(r) {
    if (r.cancelled) return '';
    const fullySent = r.delivered || (r.dispatched && r.dispatched >= r.poQty * 0.97);
    const eprDone = r.eprCommitted > 0 && r.eprPending <= 0.01;
    const eprPart = r.eprTransferred > 0 && !eprDone;
    const dot = (done, part, label) => `<span class="dot ${done ? 'done' : part ? 'part' : ''}" title="${label}: ${done ? 'done' : part ? 'partly' : 'not yet'}"></span>`;
    const bar = (done) => `<span class="bar ${done ? 'done' : ''}"></span>`;
    return `<span class="steps" aria-label="PO released, dispatched ${fullySent ? 'yes' : r.dispatched ? 'partly' : 'no'}, delivered ${r.delivered ? 'yes' : 'no'}, EPR ${eprDone ? 'transferred' : eprPart ? 'partly transferred' : 'pending'}">
      ${dot(true, false, 'PO released')}${bar(fullySent || r.dispatched)}${dot(fullySent, !!r.dispatched, 'Dispatched')}${bar(r.delivered)}${dot(r.delivered, r.stage === 'Arrived – confirm delivery', 'Delivered')}${bar(eprDone)}${dot(eprDone, eprPart, 'EPR transferred')}</span>`;
  }
  /** Small received / on-the-way / to-come bar for one PO. */
  function miniFlow(r) {
    if (r.cancelled) return '';
    const recv = r.received || 0, transit = r.delivered ? 0 : Math.min(r.inTransit || 0, r.balance), rest = r.delivered ? 0 : Math.max(0, r.balance - transit);
    return `<div class="bar3 thin" role="img" aria-label="${pct(recv, r.poQty)}% received">${[[recv, 1], [transit, 3], [rest, 2]].filter(([v]) => v > 0.01).map(([v, c]) => `<div style="flex:${v};background:var(--series-${c})"></div>`).join('')}</div>`;
  }
  const PO_COLS = [
    ['id', 'PO', (r) => `<b>${esc(r.id)}</b>${r.flags.length ? ` <span class="flag" title="${esc(r.flags.join('\n'))}" aria-label="Data issue">⚑</span>` : ''}<div class="muted small nowrap">${esc(r.po) || '–'}</div>`],
    ['supplier', 'Re-refiner → plant', (r) => `${esc(r.supplier)}<div class="muted small">${esc(r.plant)} · Grade ${esc(r.grade) || '–'}</div>`],
    ['poDate', 'PO date', (r) => `<span class="nowrap">${r.poDate ? fdate(r.poDate) : esc(r.poDateRaw) || '–'}</span>`],
    ['received', 'Received of ordered (MT)', (r) => r.cancelled ? '<span class="muted">cancelled</span>' : `<div class="qty-cell"><span><b>${inr(r.received || 0, 1)}</b> of ${inr(r.poQty, 1)}</span>${miniFlow(r)}<span class="muted small">${r.delivered ? (r.balance > 0.5 ? inr(r.balance, 1) + ' short, closed' : 'complete') : r.balance > 0.01 ? inr(r.balance, 1) + ' to come' : 'all in'}</span></div>`],
    ['expectedDate', 'Arrival', expCell],
    ['stage', 'Status', (r) => pill(STAGE_KIND[r.stage], r.stage) + `<div style="margin-top:6px">${stepsHtml(r)}</div>`],
    ['eprCommitted', 'EPR credits (MT)', (r) => r.eprCommitted ? `<div class="qty-cell"><span><b>${inr(Math.min(r.eprTransferred, r.eprCommitted), 0)}</b> of ${inr(r.eprCommitted, 0)}</span><div class="meter thin"><span style="width:${pct(Math.min(r.eprTransferred, r.eprCommitted), r.eprCommitted)}%"></span></div></div>` : '–'],
    ['totalCommitted', 'Saving (₹ L)', (r) => `<b>${inr(r.totalCommitted, 2)}</b><div class="small ${r.realisation === 'Realised' ? 'good-txt' : 'muted'}">${r.totalRealised > 0.005 ? inr(r.totalRealised, 2) + ' realised' : r.cancelled ? 'cancelled' : 'not realised yet'}</div>`, 'n'],
  ];

  /** "2 tankers: 35 MT 12-Dec ✓ · 35 MT 19-Dec" when a PO is split, or has dated tankers. */
  function tankerStrip(r) {
    const t = r.tankers.filter((x) => !x.cancelled && !x.implied);
    if (r.cancelled || !t.length || (t.length === 1 && (t[0].arrived || !t[0].expected))) return '';
    return `<div class="tk-strip">${t.map((x) => { const [k] = tankerKind(x); const d = x.arrived ? x.actual : x.expected; return `<span class="tk k-${k}${x.estimated ? ' est' : ''}" title="${esc(lotName(x))}: ${esc(tankerKind(x)[1])}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 7h11v9H3zM14 10h4l3 3v3h-7"/><circle cx="7" cy="17" r="1.6"/><circle cx="17" cy="17" r="1.6"/></svg>${inr(x.qty, 0)} MT · ${d ? fshort(d) : 'no date'}${x.arrived ? ' ✓' : ''}</span>`; }).join('')}</div>`;
  }
  /** Phone card for one PO: who, progress bar, and the three facts people ask about. */
  function poCard(r) {
    const recv = r.received || 0, transit = r.delivered ? 0 : (r.inTransit || 0), q = r.poQty || 1;
    const rest = Math.max(0, q - recv - transit);
    const arrival = r.cancelled ? '–' : r.delivered ? fshort(r.arrivalDate) : r.expectedDate ? fshort(r.expectedDate) : '–';
    const arrivalNote = r.cancelled ? '' : r.delivered ? 'arrived' : r.overdue ? '<span class="overdue">late</span>' : r.expectedEst ? 'estimate' : 'expected';
    return `<button class="po-card" data-id="${esc(r.id)}" type="button">
      <div class="top"><div><div class="id">${esc(r.id)}${r.flags.length ? ' <span class="flag" aria-label="Data issue">⚑</span>' : ''}</div><div class="who">${esc(r.supplier)} → ${esc(r.plant)}</div></div>${pill(STAGE_KIND[r.stage], r.stage)}</div>
      ${r.cancelled ? '' : `<div class="prog"><div class="bar3" role="img" aria-label="${pct(recv, q)}% received"><div style="flex:${recv};background:var(--series-1)"></div><div style="flex:${transit};background:var(--series-3)"></div><div style="flex:${rest};background:transparent"></div></div>
        <div class="meta"><span><b>${inr(recv, 1)}</b> of ${inr(r.poQty, 1)} MT received</span><span>${stepsHtml(r)}</span></div></div>`}
      ${tankerStrip(r)}
      <div class="facts">
        <div><small>To come</small><b>${r.cancelled ? '–' : inr(r.balance, 1) + ' MT'}</b></div>
        <div><small>Arrival</small><b class="${r.overdue ? 'overdue' : ''}">${arrival}</b><i>${arrivalNote}</i></div>
        <div><small>Saving</small><b>${lakh(r.totalCommitted)}</b><i>${r.totalRealised ? lakh(r.totalRealised) + ' realised' : 'not realised yet'}</i></div>
      </div>
    </button>`;
  }

  function renderSourcing() {
    const m = state.model, ps = state.po, sm = selMonth();
    const base = posInScope();
    const scope = sm ? ps.scope : 'all';
    const scoped = base.filter((r) => scope === 'all' || (scope === 'month' ? r.month === sm : r.month < sm));
    let rows = scoped.slice();
    const counts = {}; rows.forEach((r) => { counts[r.stage] = (counts[r.stage] || 0) + 1; });
    const nOpen = openPOs(rows).length, nOver = rows.filter((r) => r.overdue).length;
    if (ps.stage === 'open') rows = openPOs(rows);
    else if (ps.stage === 'overdue') rows = rows.filter((r) => r.overdue);
    else if (ps.stage) rows = rows.filter((r) => r.stage === ps.stage);
    if (ps.q) { const q = ps.q.toLowerCase(); rows = rows.filter((r) => [r.id, r.po, r.supplier, r.plant, r.remark, r.grade].join(' ').toLowerCase().includes(q)); }
    rows.sort((a, b) => {
      const k = ps.sort;
      let x = a[k], y = b[k];
      if (k === 'stage') { x = STAGE_ORDER.indexOf(x); y = STAGE_ORDER.indexOf(y); }
      if (x instanceof Date) x = +x; if (y instanceof Date) y = +y;
      if (x == null) return 1; if (y == null) return -1;
      return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * ps.dir;
    });
    state.poRows = rows;
    const act = scoped.filter((r) => !r.cancelled);
    const fl = flowOf(scoped);
    const recv = fl.recv, transit = fl.transit, ordered = fl.ordered, notSent = fl.rest;
    const scopeName = scope === 'month' ? 'POs raised in ' + fmonth(sm) : scope === 'before' ? 'POs raised before ' + fmonth(sm) : 'all POs';
    const chip = (val, label, n, key) => `<button class="chip" data-${key}="${esc(val)}" aria-pressed="${(key === 'stage' ? ps.stage : scope) === val}">${esc(label)}${n != null ? `<b>${n}</b>` : ''}</button>`;

    root.innerHTML = `
      ${sm ? `<div class="seg section no-print" role="group" aria-label="Which POs">${chip('month', 'Raised in ' + MONTHS[new Date(sm).getUTCMonth()], base.filter((r) => r.month === sm).length, 'scope')}${chip('before', 'Earlier', base.filter((r) => r.month < sm).length, 'scope')}${chip('all', 'All', base.length, 'scope')}</div>` : ''}
      <div class="card hero section">
        <div>
          <div class="label">RRBO ordered · ${esc(scopeName)}</div>
          <div class="big">${inr(ordered, 0)} <span class="unit">MT</span></div>
          <div class="note">${act.length} active PO${act.length === 1 ? '' : 's'} · ${lakh(sum(act, (r) => r.totalCommitted))} saving committed, ${lakh(sum(act, (r) => r.totalRealised))} realised</div>
        </div>
        <div>
          <div class="splitbar" role="img" aria-label="Delivered ${pct(recv, ordered)}%, in transit ${pct(transit, ordered)}%, pending ${pct(notSent, ordered)}%">
            ${[[recv, 1], [transit, 3], [notSent, 2]].filter(([v]) => v > 0.01).map(([v, c]) => `<div style="flex:${v};background:var(--series-${c})"></div>`).join('')}
          </div>
          <div class="split-legend">
            <div class="item"><i class="swatch" style="background:var(--series-1)"></i><div><div class="v">${mt(recv, 1)} delivered</div><div class="s">${pct(recv, ordered)}% of ordered</div></div></div>
            <div class="item"><i class="swatch" style="background:var(--series-3)"></i><div><div class="v">${mt(transit, 1)} in transit</div><div class="s">${transit > 0.01 ? pct(transit, ordered) + '% · on the road' : 'nothing on the road'}</div></div></div>
            <div class="item"><i class="swatch" style="background:var(--series-2)"></i><div><div class="v">${mt(notSent, 1)} pending</div><div class="s">${pct(notSent, ordered)}% · not dispatched yet${fl.short > 0.5 ? ` · ${inr(fl.short, 1)} MT short-closed` : ''}</div></div></div>
          </div>
        </div>
      </div>
      <div class="toolbar no-print">
        <div class="search"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg><input type="search" id="poSearch" placeholder="Search PO, vendor, remark" value="${esc(ps.q)}" aria-label="Search POs"></div>
        <label class="fpill vend-pill${state.filters.refiner ? ' active' : ''}"><span>Vendor</span><select id="poVendor" aria-label="Filter POs by vendor">${$('#fRefiner').innerHTML}</select></label>
        <div class="chips" role="group" aria-label="Filter by status">
          ${chip('', 'All', scoped.length, 'stage')}
          ${nOpen ? chip('open', 'Still to arrive', nOpen, 'stage') : ''}
          ${nOver ? chip('overdue', 'Past expected date', nOver, 'stage') : ''}
          ${STAGE_ORDER.filter((s) => counts[s]).map((s) => chip(s, s, counts[s], 'stage')).join('')}
        </div>
        <button class="btn desk-csv" id="csvBtn">${FRAMED ? 'Copy as CSV' : 'Download CSV'}</button>
      </div>
      <div class="po-cards">${rows.map(poCard).join('') || '<p class="muted">No POs match the current selection.</p>'}
        ${rows.length ? `<div class="list-foot"><span><b>${rows.length}</b> PO${rows.length === 1 ? '' : 's'}</span><span>Ordered <b>${mt(sum(rows, (r) => r.poQty), 0)}</b></span><span>To come <b>${mt(sum(rows, (r) => r.balance), 0)}</b></span><span>Saving <b>${lakh(sum(rows, (r) => r.totalCommitted))}</b></span></div>` : ''}</div>
      <div class="table-wrap po-table"><table>
        <thead><tr>${PO_COLS.map(([k, l, , c]) => `<th class="sortable ${c || ''}" data-sort="${k}">${esc(l)} <span class="arrow">${ps.sort === k ? (ps.dir > 0 ? '▲' : '▼') : ''}</span></th>`).join('')}</tr></thead>
        <tbody>${rows.map((r) => `<tr class="clickable" data-id="${esc(r.id)}" tabindex="0">${PO_COLS.map(([, , f, c]) => `<td class="${c || ''}">${f(r)}</td>`).join('')}</tr>`).join('') || `<tr><td colspan="${PO_COLS.length}" class="muted">No POs match the current selection.</td></tr>`}</tbody>
        <tfoot><tr><td colspan="3">Total (${rows.length} PO${rows.length === 1 ? '' : 's'})</td><td><b>${inr(sum(rows, (r) => r.received), 1)}</b> of ${inr(sum(rows, (r) => r.poQty), 1)}</td><td></td><td></td>
          <td><b>${inr(sum(rows, (r) => Math.min(r.eprTransferred, r.eprCommitted)), 0)}</b> of ${inr(sum(rows, (r) => r.eprCommitted), 0)}</td><td class="n">${inr(sum(rows, (r) => r.totalCommitted), 2)}<div class="small muted">${inr(sum(rows, (r) => r.totalRealised), 2)} realised</div></td></tr></tfoot>
      </table></div>
      <p class="muted small">Arrival: for delivered POs, the arrival date from the Plant Stock sheet. For open POs, the workbook's <i>Expected Delivery Date</i> column if it has one, otherwise an estimate: PO date plus the re-refiner's average delivery time so far (${m.overallLead != null ? 'all-PO average ' + Math.round(m.overallLead) + ' days' : '30 days if there is no history'}). Progress dots: PO released → dispatched → delivered → EPR transferred. Select a row for details. ⚑ marks a data issue.</p>

      <h2 class="section-title">Re-refiner scorecard <small>${esc(scopeName)}${state.filters.plant ? ' · ' + esc(state.filters.plant) : ''}</small></h2>
      ${scorecard(scoped)}`;

    const pv = root.querySelector('#poVendor');
    if (pv) { pv.value = state.filters.refiner; pv.addEventListener('change', () => { state.filters.refiner = pv.value; buildFilters(); render(); }); }
    const search = root.querySelector('#poSearch');
    if (search) search.addEventListener('input', (e) => { ps.q = e.target.value; const pos = e.target.selectionStart; renderSourcing(); const el = $('#poSearch'); el.focus(); el.setSelectionRange(pos, pos); });
    root.querySelectorAll('.chip[data-stage]').forEach((b) => b.addEventListener('click', () => { ps.stage = b.dataset.stage; renderSourcing(); }));
    root.querySelectorAll('.chip[data-scope]').forEach((b) => b.addEventListener('click', () => { ps.scope = b.dataset.scope; ps.stage = ''; renderSourcing(); }));
    root.querySelectorAll('th.sortable').forEach((th) => th.addEventListener('click', () => {
      ps.dir = ps.sort === th.dataset.sort ? -ps.dir : 1; ps.sort = th.dataset.sort; renderSourcing();
    }));
    const csv = root.querySelector('#csvBtn');
    if (csv) csv.addEventListener('click', exportCsv);
    bindPoRows();
  }
  function bindPoRows() {
    root.querySelectorAll('tr.clickable[data-id], .po-card[data-id], .arr-row[data-id], .po-chip[data-id], .wk-tk[data-id]').forEach((tr) => {
      const open = () => showPO(state.model.procurement.find((r) => r.id === tr.dataset.id));
      tr.addEventListener('click', open);
      if (tr.tagName === 'TR') tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') open(); });
    });
  }

  function scorecard(rows) {
    const by = new Map();
    rows.filter((r) => !r.cancelled).forEach((r) => { const l = by.get(r.supplierKey) || []; l.push(r); by.set(r.supplierKey, l); });
    const list = [...by.values()].map((l) => {
      const del = l.filter((r) => r.delivered);
      const leads = del.filter((r) => r.leadDays != null);
      const priced = l.filter((r) => r.price != null && r.poQty);
      const deltaW = l.filter((r) => r.delta != null && r.poQty);
      return {
        name: l[0].supplier, n: l.length, ordered: sum(l, (r) => r.poQty), received: sum(l, (r) => r.received), open: sum(openPOs(l), (r) => r.balance),
        fill: del.length ? sum(del, (r) => r.received) / sum(del, (r) => r.poQty) : null,
        lead: leads.length ? sum(leads, (r) => r.leadDays) / leads.length : null,
        overdue: l.filter((r) => r.overdue).length,
        price: priced.length ? sum(priced, (r) => r.price * r.poQty) / sum(priced, (r) => r.poQty) : null,
        delta: deltaW.length ? sum(deltaW, (r) => r.delta * r.poQty) / sum(deltaW, (r) => r.poQty) : null,
        eprC: sum(l, (r) => r.eprCommitted), eprT: sum(l, (r) => Math.min(r.eprTransferred, r.eprCommitted)),
      };
    }).sort((a, b) => b.ordered - a.ordered);
    if (!list.length) return '<p class="muted">No POs in this selection.</p>';
    const flow = (o) => `<div class="bar3 thin">${[[o.received, 1], [o.open, 2]].filter(([v]) => v > 0.01).map(([v, c]) => `<div style="flex:${v};background:var(--series-${c})"></div>`).join('')}</div>`;
    return `<div class="table-wrap section score-table"><table><thead><tr><th>Re-refiner</th><th class="n">POs</th><th>Received of ordered (MT)</th><th class="n">To come</th>
      <th class="n" title="Received ÷ PO quantity, delivered POs only">Fill rate</th><th class="n" title="Average days from PO to arrival">Days to arrive</th><th class="n" title="Open POs past their expected date">Late</th><th class="n" title="Average RRBO price, weighted by quantity">Price ₹/kg</th><th class="n" title="Average saving against virgin base oil">Saving ₹/kg</th><th>EPR transferred</th></tr></thead>
      <tbody>${list.map((o) => `<tr><td><b>${esc(o.name)}</b></td><td class="n">${o.n}</td><td><div class="qty-cell"><span><b>${inr(o.received, 1)}</b> of ${inr(o.ordered, 1)}</span>${flow(o)}</div></td><td class="n">${o.open > 0.01 ? inr(o.open, 1) : '–'}</td>
        <td class="n">${o.fill == null ? '–' : `<span class="${o.fill < 0.95 ? 'warn-txt' : ''}">${inr(o.fill * 100, 0)}%</span>`}</td><td class="n">${o.lead == null ? '–' : inr(o.lead, 0)}</td><td class="n">${o.overdue ? `<b class="overdue">${o.overdue}</b>` : '<span class="muted">0</span>'}</td>
        <td class="n">${o.price == null ? '–' : inr(o.price, 2)}</td><td class="n">${o.delta == null ? '–' : inr(o.delta, 2)}</td><td>${o.eprC ? `<div class="qty-cell"><span>${pct(o.eprT, o.eprC)}%</span><div class="meter thin"><span style="width:${pct(o.eprT, o.eprC)}%"></span></div></div>` : '–'}</td></tr>`).join('')}</tbody></table></div>
      <p class="muted small">Delivered vs PO qty covers delivered POs only. Price and saving are weighted by PO quantity.</p>`;
  }

  function exportCsv() {
    const cols = [['Entry ID', 'id'], ['PO Number', 'po'], ['Re-refiner', 'supplier'], ['Plant', 'plant'], ['Grade', 'grade'], ['PO Date', (r) => (r.poDate ? fdate(r.poDate) : r.poDateRaw)],
      ['PO Qty (MT)', 'poQty'], ['Dispatched/Received (MT)', 'dispatched'], ['Received (MT)', 'received'], ['Balance (MT)', 'balance'], ['Delivered?', (r) => (r.delivered ? 'Yes' : 'No')],
      ['Arrival / expected date', (r) => (r.delivered ? fdate(r.arrivalDate) : r.expectedDate ? fdate(r.expectedDate) + (r.expectedEst ? ' (est.)' : '') : '')], ['Past expected date', (r) => (r.overdue ? 'Yes' : '')],
      ['RRBO Price (Rs/kg)', 'price'], ['Base Oil Ref (Rs/kg)', 'refPrice'], ['Delta (Rs/kg)', 'delta'], ['EPR Committed (MT)', 'eprCommitted'], ['EPR Transferred (MT)', 'eprTransferred'],
      ['Committed Saving (Rs lakh)', 'totalCommitted'], ['Realised Saving (Rs lakh)', 'totalRealised'], ['Pending (Rs lakh)', 'pendingSaving'], ['Savings status', 'realisation'], ['Status', 'stage'], ['Remarks', 'remark'], ['Data issues', (r) => r.flags.join('; ')]];
    const q = (v) => { v = v == null ? '' : String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
    const text = [cols.map((c) => q(c[0])).join(',')].concat(state.poRows.map((r) => cols.map(([, k]) => q(typeof k === 'function' ? k(r) : r[k])).join(','))).join('\r\n');
    if (FRAMED) {
      const btn = $('#csvBtn');
      if (navigator.clipboard) navigator.clipboard.writeText(text).then(() => { btn.textContent = 'Copied'; }, () => { btn.textContent = 'Copy blocked here'; });
      return;
    }
    const blob = new Blob(['﻿' + text], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `RRBO_PO_tracker_${fdate(state.model.asOf)}.csv`; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  function showPO(r) {
    if (!r) return;
    const d = $('#detail');
    const kv = (k, v) => `<div><dt>${esc(k)}</dt><dd>${v}</dd></div>`;
    const tl = [
      ['PO released', r.poDate ? fdate(r.poDate) : esc(r.poDateRaw) || '–', true],
      ['Dispatched', r.dispatched ? `${mt(r.dispatched, 2)} of ${mt(r.poQty, 1)}` : 'not yet', !!r.dispatched || r.delivered],
      ['Arrived at ' + esc(r.plant), r.delivered ? `${fdate(r.arrivalDate)}${r.leadDays != null ? ` (${r.leadDays} days after PO)` : ''}` : r.expectedDate ? `expected ${fdate(r.expectedDate)}${r.expectedEst ? ` (estimate: ${esc(r.expectedBasis)})` : ''}${r.overdue ? ' · <b class="overdue">past due</b>' : ''}` : 'not yet', r.delivered],
      ['EPR credits transferred', `${mt(Math.min(r.eprTransferred, r.eprCommitted), 2)} of ${mt(r.eprCommitted, 2)}`, r.eprCommitted > 0 && r.eprPending <= 0.01],
      ['Saving realised', `${lakh(r.totalRealised)} of ${lakh(r.totalCommitted)}`, r.realisation === 'Realised'],
    ];
    d.innerHTML = `<header><h2>${esc(r.id)} · PO ${esc(r.po)}</h2><button aria-label="Close" id="dClose">×</button></header>
      <div class="body">
        <p>${pill(STAGE_KIND[r.stage], r.stage)} ${pill(REAL_KIND[r.realisation], r.realisation)}</p>
        ${r.cancelled ? '' : `<ol class="timeline">${tl.map(([k, v, done]) => `<li class="${done ? 'done' : ''}"><b>${k}</b><span>${v}</span></li>`).join('')}</ol>`}
        ${r.tankers.length && !r.cancelled ? `<h3 class="sub-title">Tankers <small class="muted">${r.tankers.some((t) => t.implied) ? 'not split in the sheet yet' : 'from the PO Deliveries tab'}</small></h3>
          <div class="table-wrap"><table><thead><tr><th>Tanker</th><th class="n">MT</th><th>Expected</th><th>Arrived</th><th>Status</th><th>Plant</th></tr></thead><tbody>
          ${r.tankers.map((t) => `<tr><td>${esc(lotName(t))}${t.vehicle ? `<div class="muted small">${esc(t.vehicle)}</div>` : ''}</td><td class="n">${inr(t.qty, 2)}</td><td>${t.expected ? fdate(t.expected) + (t.estimated ? ' <span class="muted small">est.</span>' : '') : '–'}</td><td>${t.actual ? fdate(t.actual) : t.arrived ? 'yes' : '–'}</td><td>${pill(...tankerKind(t))}</td><td>${esc(t.plant || r.plant)}</td></tr>`).join('')}
          </tbody></table></div>` : ''}
        <dl class="kv">
          ${kv('Re-refiner', esc(r.supplier))}${kv('Destination plant', esc(r.plant))}${kv('RRBO grade', esc(r.grade) || '–')}${kv('Source', esc(r.source))}
          ${kv('PO quantity', mt(r.poQty))}${kv('Balance to come', mt(r.balance, 2))}
          ${kv('RRBO price', r.price == null ? '–' : '₹' + inr(r.price, 2) + '/kg')}${kv('Virgin base-oil reference', r.refPrice == null ? '–' : '₹' + inr(r.refPrice, 2) + '/kg')}
          ${kv('Saving vs virgin', r.delta == null ? '–' : '₹' + inr(r.delta, 2) + '/kg')}${kv('EPR rate', r.eprRate ? '₹' + inr(r.eprRate, 2) + '/kg' : '<span style="color:var(--critical)">not entered</span>')}
          ${kv('Committed saving', `${lakh(r.totalCommitted)} <span class="muted small">(base ${lakh(r.baseCommitted)} + EPR ${lakh(r.eprSavCommitted)})</span>`)}
          ${kv('Realised saving', `${lakh(r.totalRealised)} <span class="muted small">(base ${lakh(r.baseRealised)} + EPR ${lakh(r.eprSavRealised)})</span>`)}
          ${kv('Order value', r.price != null ? money(valueL(r, r.poQty)) : '–')}${kv('Pending realisation', lakh(r.pendingSaving))}${kv('Workbook row', r.parts ? 'RRBO Procurement, rows ' + r.parts.map((p) => esc(p.id)).join(' + ') : 'RRBO Procurement, row ' + r.excelRow)}
        </dl>
        ${r.remark ? `<div class="remark"><b>Status / remarks:</b> ${esc(r.remark)}</div>` : ''}
        ${r.flags.length ? `<div class="remark bad"><b>Data issues to fix in the workbook:</b><ul style="margin:6px 0 0;padding-left:18px">${r.flags.map((f) => `<li>${esc(f)}</li>`).join('')}</ul></div>` : ''}
      </div>`;
    d.showModal();
    $('#dClose').addEventListener('click', () => d.close());
  }
  $('#detail').addEventListener('click', (e) => { if (e.target.id === 'detail') e.target.close(); });

  // ---------- 3. Plant capacity & arrivals ----------
  function renderPlant() {
    const m = state.model, plants = m.stock.plants.filter(inPlant);
    const sections = plants.map((p) => {
      const pr = projection(p), rr = runRate(p.plant);
      const open = pendingTankers(m.procurement).filter((t) => t.plant === p.plant).sort(byDate);
      let running = p.stock;
      const id = 'chProj' + p.plant.replace(/\W/g, '');
      return `
      <h2 class="section-title">${esc(p.plant)} <small>tank capacity ${mt(p.capacity, 0)}</small> ${plantStatus(p)}</h2>
      <div class="grid g-2 section">
        <div class="card plant">
          <dl class="kv">
            <div><dt>Stock in tank now</dt><dd>${mt(p.stock)}${p.sapAnchor ? `<div class="muted small">${p.sapAnchor.arrAfter > 0.01 || p.sapAnchor.useAfter > 0.01 ? `SAP ${fshort(p.sapAnchor.at)} ${inr(p.sapAnchor.closing, 1)}${p.sapAnchor.arrAfter > 0.01 ? ' + ' + inr(p.sapAnchor.arrAfter, 1) + ' arrived' : ''}${p.sapAnchor.useAfter > 0.01 ? ' − ' + inr(p.sapAnchor.useAfter, 1) + ' used' : ''} since` : `SAP closing stock, ${fshort(p.sapAnchor.at)}`}</div>` : ''}</dd></div><div><dt>Free space now</dt><dd>${mt(Math.max(0, p.capacity - p.stock))}</dd></div>
            <div><dt>Received to date</dt><dd>${mt(p.received)}</dd></div><div><dt>Used to date</dt><dd>${mt(p.used)}</dd></div>
            <div><dt>Tankers to arrive</dt><dd>${mt(sum(open, (t) => t.qty), 0)} <span class="muted small">(${open.length} tanker${open.length === 1 ? '' : 's'}, ${new Set(open.map((t) => t.po.id)).size} PO${new Set(open.map((t) => t.po.id)).size === 1 ? '' : 's'})</span></dd></div>
            <div><dt>Usage run-rate</dt><dd>${mt(rr.perMonth, 1)} / month <span class="muted small">(${rr.months.length ? 'avg of ' + rr.months.slice().reverse().map(fmonth).join(', ') : 'no blends logged'})</span></dd></div>
          </dl>${capMeter(p)}
        </div>
        ${chartCard(id, 'Projected stock, next 8 weeks', `Red is stock that will not fit in the ${mt(p.capacity, 0)} tank. Stock at the end of each week if open POs arrive on their expected dates and use continues at ${mt(rr.perMonth, 1)} a month. POs already past their expected date are counted in the first week.`, pr.weeks.map((w) => 'w/c ' + fshort(w.from)), [
          { label: 'Fits in the tank', color: '--series-1', data: pr.weeks.map((w) => Math.max(0, Math.min(w.end, p.capacity))) },
          { label: 'Over tank capacity', color: '--critical', data: pr.weeks.map((w) => Math.max(0, w.end - p.capacity)) },
          { label: 'Tank capacity', color: '--text-primary', data: pr.weeks.map(() => p.capacity), line: true, dash: true },
        ], { stacked: true })}
      </div>
      <h3 class="sub-title">Expected arrivals at ${esc(p.plant)}, tanker by tanker</h3>
      <div class="table-wrap section"><table><thead><tr><th>Expected arrival</th><th>Tanker</th><th>Vendor</th><th>Status</th><th class="n">Quantity (MT)</th><th class="n">Stock after arrival (MT)</th><th>Fits in tank?</th></tr></thead>
        <tbody>${open.map((t) => { running += t.qty; const fits = running <= p.capacity; const r = t.po; return `<tr class="clickable" data-id="${esc(r.id)}" tabindex="0"><td><span class="nowrap${t.overdue ? ' overdue' : ''}">${t.expected ? fdate(t.expected) : '–'}</span><div class="muted small">${t.overdue ? '<b class="overdue">past due</b>' : t.estimated ? 'estimate' : 'from sheet'}</div></td><td><b>${esc(r.id)}</b> · ${esc(lotName(t))}<div class="muted small">PO ${esc(r.po)}${t.vehicle ? ' · ' + esc(t.vehicle) : ''}</div></td><td>${esc(r.supplier)}</td><td>${pill(...tankerKind(t))}</td><td class="n">${inr(t.qty, 1)}</td><td class="n">${inr(running, 1)}</td><td>${fits ? pill('good', 'Yes') : pill('critical', `${inr(running - p.capacity, 0)} MT over`)}</td></tr>`; }).join('') || '<tr><td colspan="7" class="muted">Nothing due at this plant.</td></tr>'}</tbody></table></div>
      <p class="muted small">"Stock after arrival" adds each delivery to today's stock in date order, before any use. That is the worst case if blending slows down.</p>`;
    }).join('');

    const months = [...new Set(m.stock.usage.filter(inPlant).map((u) => u.month).concat(m.procurement.filter((r) => r.received > 0 && r.arrivalDate && inPlant(r)).map((r) => monthOf(r.arrivalDate))))].sort((a, b) => a - b);
    const recvSeries = [
      { label: 'Arrived', color: '--series-1', data: months.map((mo) => sum(m.procurement.filter((r) => r.received > 0 && r.arrivalDate && inPlant(r) && monthOf(r.arrivalDate) === mo), (r) => r.received)) },
      { label: 'Used in blending', color: '--series-3', data: months.map((mo) => sum(m.stock.usage.filter((u) => inPlant(u) && u.month === mo), (u) => u.mt)) },
    ];
    root.innerHTML = `${sapCard(sapCheck())}${sections || '<p class="muted">No plant stock data in the workbook.</p>'}
      <div class="grid g-2 section">${chartCard('chRecv', 'RRBO arrived vs used, by month', 'MT arrived at plants (by arrival date) and MT used in blends', months.map(fmonth), recvSeries, {})}</div>`;
    bindPoRows();
  }

  // ---------- 4. Consumption ----------
  function renderConsumption() {
    const m = state.model, sm = selMonth();
    const usage = m.stock.usage.filter(inPlant);
    const plan = m.plan.filter(inPlant);
    const hasPlan = plan.length > 0;
    const inSel = usage.filter((u) => inMonth(u.month));
    const pm = sm ? addMonths(sm, -1) : null;
    const prevUse = pm ? sum(usage.filter((u) => u.month === pm), (u) => u.mt) : null;
    const plantNames = [...new Set(m.stock.plants.map((p) => p.plant).concat(usage.map((u) => u.plant)))].filter((p) => !state.filters.plant || p === state.filters.plant);
    const rr = runRate(state.filters.plant);
    const lastBlend = usage.filter((u) => u.src !== 'sap').reduce((a, u) => (!a || u.date > a ? u.date : a), null);
    const firstBlend = usage.reduce((a, u) => (!a || u.date < a ? u.date : a), null);
    const months = [...new Set(usage.map((u) => u.month).concat(plan.map((p) => p.month)).concat([monthOf(m.asOf)]))].sort((a, b) => a - b);
    const colors = ['--series-1', '--series-3', '--series-2'];
    const series = plantNames.slice(0, 3).map((p, i) => ({ label: p, color: colors[i], data: months.map((mo) => sum(usage.filter((u) => u.plant === p && u.month === mo), (u) => u.mt)) }));
    if (hasPlan) series.push({ label: 'Plan', color: '--critical', line: true, dash: true, data: months.map((mo) => sum(plan.filter((p) => p.month === mo), (p) => p.mt)) });
    else series.push({ label: 'Run-rate', color: '--text-secondary', line: true, dash: true, data: months.map(() => rr.perMonth) });
    const planSel = sum(plan.filter((p) => inMonth(p.month)), (p) => p.mt);
    const actualSel = sum(inSel, (u) => u.mt);
    const pva = plantNames.map((p) => ({ p, a: sum(inSel.filter((u) => u.plant === p), (u) => u.mt), pl: sum(plan.filter((x) => x.plant === p && inMonth(x.month)), (x) => x.mt), rrp: runRate(p).perMonth }));
    const byProduct = new Map();
    const prodKey = (prod, plant) => prod + '|' + plant;
    inSel.forEach((u) => { const k = prodKey(u.product, u.plant); const o = byProduct.get(k) || { product: u.product, plant: u.plant, mt: 0, n: 0, last: null, plan: 0 }; o.mt += u.mt; o.n++; if (!o.last || u.date > o.last) o.last = u.date; byProduct.set(k, o); });
    plan.filter((x) => inMonth(x.month) && x.product).forEach((x) => { const k = prodKey(x.product, x.plant); const o = byProduct.get(k) || { product: x.product, plant: x.plant, mt: 0, n: 0, last: null, plan: 0 }; o.plan += x.mt; byProduct.set(k, o); });
    const prods = [...byProduct.values()].sort((a, b) => b.mt - a.mt);
    const log = inSel.slice().sort((a, b) => b.date - a.date);
    const pmL = pm ? MONTHS[new Date(pm).getUTCMonth()] : '';

    root.innerHTML = `
      ${hasPlan ? '' : `<div class="card note-card section"><b>No consumption plan in the workbook yet.</b> This view shows actual use from the blend log, with a run-rate (average of the last 3 logged months) in place of a plan. To compare against a plan, add a table with the headings <code>Month | Plant | Product | Planned RRBO (MT)</code> to the workbook, one row per plant and month (Product is optional), and upload it.</div>`}
      <div class="grid g-kpi section">
        ${kpi('RRBO used in ' + monthLabel(), mt(actualSel, 1), `${inSel.length} blend entr${inSel.length === 1 ? 'y' : 'ies'}`, null, null, prevUse != null ? deltaBadge(actualSel, prevUse, pmL, plainMT) : '')}
        ${hasPlan ? kpi('Plan for ' + monthLabel(), mt(planSel, 1), planSel ? `${pct(actualSel, planSel)}% done` : 'no plan rows for this selection', planSel ? pct(actualSel, planSel) : null) : kpi('Run-rate', mt(rr.perMonth, 1) + '<span class="unit"> /month</span>', rr.months.length ? 'average of ' + rr.months.slice().reverse().map(fmonth).join(', ') : 'no blends logged')}
        ${kpi('Last blend logged', lastBlend ? fdate(lastBlend) : '–', lastBlend ? `${daysBetween(lastBlend, m.asOf)} days before the as-of date` : '')}
        ${kpi('Used to date', mt(sum(usage, (u) => u.mt), 1), `${usage.length} entries since ${fdate(firstBlend)}`)}
      </div>
      <div class="grid g-2 section">
        ${chartCard('chCons', 'RRBO consumption by month', `MT used in blending, by plant${hasPlan ? ', against plan' : ', with the current run-rate for reference'}`, months.map(fmonth), series, { stacked: true })}
        <div class="card"><h3>${hasPlan ? 'Plan vs actual' : 'Actual vs run-rate'} by plant</h3><p class="hint">${esc(monthLabel())}</p>
          <div class="table-wrap"><table><thead><tr><th>Plant</th>${hasPlan ? '<th class="n">Plan (MT)</th>' : ''}<th class="n">Actual (MT)</th><th class="n">${hasPlan ? 'Done' : 'Run-rate (MT/month)'}</th></tr></thead>
          <tbody>${pva.map((o) => `<tr><td>${esc(o.p)}</td>${hasPlan ? `<td class="n">${inr(o.pl, 1)}</td>` : ''}<td class="n">${inr(o.a, 1)}</td><td class="n">${hasPlan ? (o.pl ? pct(o.a, o.pl) + '%' : '–') : inr(o.rrp, 1)}</td></tr>`).join('')}</tbody>
          <tfoot><tr><td>Total</td>${hasPlan ? `<td class="n">${inr(planSel, 1)}</td>` : ''}<td class="n">${inr(sum(pva, (o) => o.a), 1)}</td><td class="n">${hasPlan ? (planSel ? pct(actualSel, planSel) + '%' : '–') : inr(sum(pva, (o) => o.rrp), 1)}</td></tr></tfoot></table></div>
        </div>
      </div>
      <h2 class="section-title">By product <small>${esc(monthLabel())}</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Product blended</th><th>Plant</th>${hasPlan ? '<th class="n">Plan (MT)</th>' : ''}<th class="n">Blend entries</th><th class="n">RRBO used (MT)</th><th class="n">Share</th><th>Last blend</th></tr></thead>
        <tbody>${prods.map((o) => `<tr><td>${esc(o.product)}</td><td>${esc(o.plant)}</td>${hasPlan ? `<td class="n">${o.plan ? inr(o.plan, 1) : '–'}</td>` : ''}<td class="n">${o.n}</td><td class="n">${inr(o.mt, 2)}</td><td class="n">${pct(o.mt, actualSel)}%</td><td>${fdate(o.last)}</td></tr>`).join('') || `<tr><td colspan="7" class="muted">No blends logged for ${esc(monthLabel())}.</td></tr>`}</tbody>
        <tfoot><tr><td colspan="${hasPlan ? 3 : 2}">Total</td><td class="n">${inSel.length}</td><td class="n">${inr(actualSel, 2)}</td><td class="n">${actualSel ? '100%' : ''}</td><td></td></tr></tfoot></table></div>
      <h2 class="section-title">Blend log <small>${esc(monthLabel())} · newest first · from the ${esc(m.stock.usageSrc)}</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Usage ID</th><th>Date</th><th>Plant</th><th>Product</th><th>Batch / reference</th><th class="n">RRBO used (MT)</th></tr></thead>
        <tbody>${log.map((u) => `<tr><td>${esc(u.id)}</td><td class="nowrap">${fdate(u.date)}</td><td>${esc(u.plant)}</td><td>${esc(u.product)}</td><td class="small">${esc(u.batch)}</td><td class="n">${inr(u.mt, 3)}</td></tr>`).join('') || `<tr><td colspan="6" class="muted">No blends logged for ${esc(monthLabel())}.</td></tr>`}</tbody></table></div>`;
  }

  // ---------- 5. Collection ----------
  /** "LiuGong India — Telangana | Mixed used oil" → "LiuGong India" */
  const sourceName = (s) => String(s || '').split(/\s[—–-]\s|\|/)[0].replace(/\(.*?\)/g, '').trim() || 'Not recorded';
  function renderCollection() {
    const m = state.model, all = m.collections, c = all.filter((x) => inMonth(x.month)), leads = m.leads;
    const priced = c.filter((x) => x.totalCost && x.litres);
    const litres = sum(priced, (x) => x.litres);
    const avgPerL = litres ? sum(priced, (x) => x.totalCost) / litres : null;
    const barrels = c.filter((x) => x.barrels != null);
    const LEAD_ORDER = ['New Lead', 'Details Received', 'Refiner Mapped', 'Quote Awaited', 'Quote Received', 'Under Negotiation', 'Price Finalised', 'Pickup Scheduled', 'Collected', 'On Hold', 'Lost'];
    const statusCounts = new Map(); leads.forEach((l) => statusCounts.set(l.status, (statusCounts.get(l.status) || 0) + 1));
    const statuses = [...statusCounts.keys()].sort((a, b) => (LEAD_ORDER.indexOf(a) + 1 || 99) - (LEAD_ORDER.indexOf(b) + 1 || 99));
    const maxS = Math.max(1, ...statusCounts.values());
    const open = leads.filter((l) => !/collected|lost/i.test(l.status));
    const bySrc = new Map();
    c.forEach((x) => { const k = sourceName(x.source); const o = bySrc.get(k) || { name: k, mt: 0, n: 0, states: new Set() }; o.mt += x.usedOilMT; o.n++; if (x.state) o.states.add(x.state); bySrc.set(k, o); });
    const srcs = [...bySrc.values()].sort((a, b) => b.mt - a.mt);
    const maxSrc = Math.max(0.001, ...srcs.map((o) => o.mt));
    const months = [...new Set(all.map((x) => x.month).filter(Boolean))].sort((a, b) => a - b);

    root.innerHTML = `
      <div class="grid g-kpi section">
        ${kpi('Used oil collected', mt(sum(c, (x) => x.usedOilMT), 1), `${c.length} pickup${c.length === 1 ? '' : 's'} · ${esc(monthLabel())}`)}
        ${kpi('Barrels', barrels.length ? inr(sum(barrels, (x) => x.barrels), 0) : '–', barrels.length ? `recorded on ${barrels.length} of ${c.length} pickups` : 'not filled in the workbook yet')}
        ${kpi('EPR credits expected', mt(sum(c, (x) => x.eprExpected), 1), `${mt(sum(c, (x) => x.eprTransferred), 1)} transferred so far`)}
        ${kpi('RRBO expected', mt(sum(c, (x) => x.rrboExpected), 1), 'from these collections, not yet on a PO')}
        ${kpi('All-in cost', avgPerL == null ? '–' : '₹' + inr(avgPerL, 1) + '<span class="unit"> /L</span>', priced.length ? `weighted over ${priced.length} priced pickup${priced.length === 1 ? '' : 's'}, excl. GST` : 'no priced pickups in this selection')}
      </div>
      <div class="grid g-2 section">
        <div class="card"><h3>Where it came from</h3><p class="hint">Used oil collected by source (MT), ${esc(monthLabel())}</p>
          ${srcs.length ? `<div class="barlist">${srcs.map((o) => `<div class="row"><span class="name" title="${esc(o.name)}">${esc(o.name)}<span class="muted small"> · ${o.n} pickup${o.n === 1 ? '' : 's'}${o.states.size ? ', ' + esc([...o.states].join(', ')) : ''}</span></span><span class="track"><span class="fill" style="display:block;width:${(o.mt / maxSrc) * 100}%"></span></span><span class="num">${inr(o.mt, 1)}</span></div>`).join('')}</div>` : '<p class="muted">No collections in this selection.</p>'}
        </div>
        ${chartCard('chColl', 'Collections by month', 'Used oil collected (MT), by collection month', months.map(fmonth), [{ label: 'Used oil collected', color: '--series-1', data: months.map((mo) => sum(all.filter((x) => x.month === mo), (x) => x.usedOilMT)) }], {})}
      </div>

      <h2 class="section-title">Pickups <small>${esc(monthLabel())} · where, from whom, how much</small></h2>
      ${(() => {
        const stg = (x) => { const t = x.stage || '–'; const [head, ...rest] = t.split(/\s+[—–-]\s+/); return { head, rest: rest.join(' – '), kind: /pending|production/i.test(t) ? 'warning' : /complete|closed|delivered/i.test(t) ? 'good' : 'neutral' }; };
        const maxQ = Math.max(1, ...c.map((x) => x.usedOilMT || 0));
        const when = (x) => (x.date ? fdate(x.date) : `<span class="muted">${x.month ? fmonth(x.month) : '–'}</span>`);
        const table = `<div class="table-wrap section pk-table"><table><thead><tr><th>Pickup</th><th>From</th><th>Re-refiner</th><th class="n">Barrels</th><th>Used oil (MT)</th><th class="n">EPR exp. (MT)</th><th class="n">All-in ₹/L</th><th>Status</th><th>Next action</th></tr></thead>
      <tbody>${c.map((x) => { const st = stg(x); return `<tr><td class="nowrap"><b>${esc(x.id)}</b><div class="muted small">${when(x)}</div></td><td>${esc(x.source)}${x.state ? `<div class="muted small">${esc(x.state)}</div>` : ''}</td><td>${esc(x.refiner)}</td><td class="n">${x.barrels == null ? '–' : inr(x.barrels, 0)}</td><td><div class="qty-cell"><span><b>${inr(x.usedOilMT, 2)}</b></span><div class="meter thin"><span style="width:${((x.usedOilMT || 0) / maxQ) * 100}%"></span></div></div></td><td class="n">${inr(x.eprExpected, 2)}</td><td class="n">${x.allInPerL ? inr(x.allInPerL, 1) : '–'}</td><td>${pill(st.kind, st.head)}${st.rest ? `<div class="muted small" style="margin-top:3px">${esc(st.rest)}</div>` : ''}</td><td class="small"><div class="clamp2" title="${esc(x.nextAction)}">${esc(x.nextAction) || '–'}</div></td></tr>`; }).join('') || `<tr><td colspan="9" class="muted">No collections in ${esc(monthLabel())}.</td></tr>`}</tbody>
      <tfoot><tr><td colspan="3">Total (${c.length} pickups)</td><td class="n">${inr(sum(c, (x) => x.barrels || 0), 0)}</td><td><b>${inr(sum(c, (x) => x.usedOilMT || 0), 2)}</b></td><td class="n">${inr(sum(c, (x) => x.eprExpected || 0), 2)}</td><td></td><td></td><td></td></tr></tfoot></table></div>`;
        const cards = `<div class="pk-cards section">${c.map((x) => { const st = stg(x); return `<details class="pk-card"><summary><div class="pk-top"><b>${esc(x.id)}</b><span class="muted small">${when(x)}</span>${pill(st.kind, st.head)}</div>
          <div class="pk-mid"><span>${esc(x.source)}</span><b>${inr(x.usedOilMT, 2)} MT</b></div><div class="meter thin"><span style="width:${((x.usedOilMT || 0) / maxQ) * 100}%"></span></div>
          <div class="muted small">→ ${esc(x.refiner)}${x.state ? ' · ' + esc(x.state) : ''}${x.barrels != null ? ' · ' + inr(x.barrels, 0) + ' barrels' : ''}</div></summary>
          <dl class="kv"><div><dt>EPR expected</dt><dd>${inr(x.eprExpected, 2)} MT</dd></div><div><dt>All-in cost</dt><dd>${x.allInPerL ? '₹' + inr(x.allInPerL, 1) + '/L' : '–'}</dd></div>${st.rest ? `<div><dt>Status</dt><dd>${esc(st.rest)}</dd></div>` : ''}${x.nextAction ? `<div><dt>Next action</dt><dd>${esc(x.nextAction)}</dd></div>` : ''}</dl></details>`; }).join('') || `<p class="muted">No collections in ${esc(monthLabel())}.</p>`}</div>`;
        return table + cards;
      })()}
      <p class="muted small">Date is the actual collection date, or the collection month in grey where no date is entered.</p>

      <div class="grid g-2 section">
        <div class="card"><h3>Lead pipeline</h3><p class="hint">All leads by current status</p>
          <div class="barlist">${statuses.map((s) => `<div class="row"><span class="name">${esc(s)}</span><span class="track"><span class="fill" style="display:block;width:${(statusCounts.get(s) / maxS) * 100}%;background:var(${/collected/i.test(s) ? '--series-1' : /lost|hold/i.test(s) ? '--text-secondary' : '--series-2'})"></span></span><span class="num">${statusCounts.get(s)}</span></div>`).join('')}</div>
        </div>
        <div class="card"><h3>Open leads</h3><p class="hint">Not yet collected</p>
          ${open.length ? `<div class="table-wrap"><table><thead><tr><th>Lead</th><th>Customer</th><th>Location</th><th>Quantity</th><th>Re-refiner</th><th>Status</th></tr></thead><tbody>
          ${open.map((l) => `<tr><td class="nowrap">${esc(l.id)}</td><td>${esc(l.customer)}<div class="muted small">${esc(l.segment)}</div></td><td>${esc([l.city, l.state].filter(Boolean).join(', '))}</td><td>${esc(l.quantity)}</td><td>${esc(l.refiner)}<div class="muted small">${esc(l.quote)}</div></td><td>${pill(/negotiation|quote/i.test(l.status) ? 'warning' : 'neutral', l.status)}</td></tr>`).join('')}
          </tbody></table></div>` : '<p class="muted">No open leads.</p>'}
        </div>
      </div>`;
  }

  // ---------- 6. OEM liability ----------
  const oemKey = (s) => String(s || '').toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9 ]+/g, ' ').replace(/\b(india|ltd|limited|pvt|private|motors?|auto|the|and|co)\b/g, ' ').replace(/\s+/g, ' ').trim();
  function matchOem(oem, source) {
    const k = oemKey(oem), s = ' ' + oemKey(source) + ' ';
    if (!k) return false;
    return s.includes(' ' + k + ' ') || k.split(' ').filter((w) => w.length > 3).some((w) => s.includes(' ' + w + ' '));
  }
  /** Liability (Gulf direct + OEM) against certificates (via RRBO + bought), per year and over all years. */
  function certBlock(ys) {
    const has = (k) => ys.some((y) => y[k] != null);
    if (!has('direct') && !has('oem') && !has('viaRrbo') && !has('bought')) {
      return `<div class="card note-card section"><h3>Liability and certificate figures awaited</h3>
        <p class="small">Enter them in the <b>EPR Compliance</b> tab of the live workbook, one row per year: <i>Gulf Direct Liability</i> (own sales, non-OEM), <i>OEM Liability</i>, <i>Certificates via RRBO</i> and <i>Certificates Bought</i> (all MT). This page updates on the next refresh.</p></div>`;
    }
    const n = (v) => (v == null ? '<span class="muted">–</span>' : inr(v, 0));
    const tot = (k) => sum(ys, (y) => y[k]);
    const L = ys.map((y) => (y.liability != null ? y.liability : (y.direct || 0) + (y.oem || 0)));
    const C = ys.map((y) => (y.viaRrbo || 0) + (y.bought || 0));
    const TL = sum(L, (v) => v), TC = sum(C, (v) => v), TR = tot('viaRrbo'), TB = tot('bought');
    const seg = (v, c) => `<div style="flex:${v || 0};background:var(${c})"></div>`;
    const oemKnown = has('oem');
    return `<h2 class="section-title">Liability and certificates <small>all ${ys.length} years, MT</small></h2>
      <div class="grid g-2 section">
        <div class="card">
          <h3>Gulf's total liability ${mt(TL, 0)}</h3><p class="hint">Includes the OEM share · ≈ ${money(TL * 8 / 100, true)} at ₹8/kg</p>
          ${oemKnown ? `<div class="bar3 big">${seg(tot('direct'), '--series-1')}${seg(tot('oem'), '--series-3')}</div>
          <div class="flow-legs two"><div><i style="background:var(--series-1)"></i>Gulf's own (non-OEM)<b>${mt(tot('direct'), 0)}</b><small>${pct(tot('direct'), TL)}% · after OEM transfer</small></div><div><i style="background:var(--series-3)"></i>OEM share<b>${mt(tot('oem'), 0)}</b><small>${pct(tot('oem'), TL)}% · moves to OEMs once they register</small></div></div>`
            : `<div class="bar3 big">${seg(TL, '--series-1')}</div><p class="small muted" style="margin:0">OEM share not entered yet. Add it in the <i>OEM Liability</i> column and the split into Gulf's own and OEM appears here.</p>`}
        </div>
        <div class="card">
          <h3>Certificates ${mt(TC, 0)} <span class="muted small">· ${pct(TC, TL)}% of liability</span></h3><p class="hint">Obtained with RRBO purchases + bought outright${TB ? ` · ${money(sum(ys, (y) => (y.bought && y.rate ? y.bought * y.rate / 100 : 0)))} spent buying` : ''}</p>
          <div class="bar3 big">${seg(TR, '--series-1')}${seg(TB, '--series-2')}${seg(Math.max(0, TL - TC), '--surface-3')}</div>
          <div class="flow-legs"><div><i style="background:var(--series-1)"></i>Via RRBO<b>${mt(TR, 0)}</b></div><div><i style="background:var(--series-2)"></i>Bought<b>${mt(TB, 0)}</b></div><div><i style="background:var(--surface-3)"></i>Still to cover<b>${mt(Math.max(0, TL - TC), 0)}</b></div></div>
        </div>
      </div>
      <div class="table-wrap section"><table><thead><tr><th>Year</th><th>Status</th><th class="n">Total liability</th><th class="n">of which OEM</th><th class="n">Gulf's own</th><th class="n">Via RRBO</th><th class="n">Bought</th><th class="n">Cost of bought</th><th class="n">Certificates</th><th class="n">Gap</th><th class="n">Used oil collected</th></tr></thead>
        <tbody>${ys.map((y, i) => `<tr><td><b>${esc(y.fy)}</b>${y.target ? `<div class="muted small">target ${inr(y.target, 0)}%</div>` : ''}${y.remarks ? `<div class="muted small">${esc(y.remarks)}</div>` : ''}</td><td>${yearPill(y)}</td><td class="n"><b>${n(L[i] || null)}</b></td><td class="n">${n(y.oem)}</td><td class="n">${n(y.direct)}</td><td class="n">${n(y.viaRrbo)}</td><td class="n">${n(y.bought)}</td><td class="n">${y.bought && y.rate ? money(y.bought * y.rate / 100) + `<div class="muted small">@ ₹${inr(y.rate, 2)}/kg</div>` : '–'}</td><td class="n"><b>${n(C[i] || null)}</b>${L[i] ? `<div class="muted small">${pct(C[i], L[i])}%</div>` : ''}</td><td class="n">${L[i] ? (L[i] - C[i] > 0.5 ? `<b class="overdue">${inr(L[i] - C[i], 0)}</b>` : pill('good', 'Covered')) : '–'}</td><td class="n">${inr(y.collected, 1)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td colspan="2">All years</td><td class="n">${inr(TL, 0)}</td><td class="n">${oemKnown ? inr(tot('oem'), 0) : '–'}</td><td class="n">${oemKnown ? inr(tot('direct'), 0) : '–'}</td><td class="n">${inr(TR, 0)}</td><td class="n">${inr(TB, 0)}</td><td class="n">${money(sum(ys, (y) => (y.bought && y.rate ? y.bought * y.rate / 100 : 0)))}</td><td class="n">${inr(TC, 0)}</td><td class="n">${inr(Math.max(0, TL - TC), 0)}</td><td class="n">${inr(tot('collected'), 1)}</td></tr></tfoot></table></div>
      <p class="muted small">Liability for a year is worked out on sales two years earlier (Y-2). Total liability includes the OEM share; Gulf's own = total − OEM, and the OEM part moves off Gulf's books only once those OEMs register and take it over. Filed means the annual return is in; it does not by itself mean certificates were bought. Figures come from the EPR Compliance tab of the live workbook. Used oil collected is from the collection log, by pickup date.</p>`;
  }
  function renderOem() {
    const m = state.model, L = m.oemLiability;
    const ys = eprYears();
    if (!L && !ys.length) {
      root.innerHTML = `<div class="card note-card section"><h3>No EPR liability figures in the workbook yet</h3>
        <p>Add a table with the headings <code>OEM | FY24-25 | FY25-26 | FY26-27 | FY27-28</code> (liability in MT, one row per OEM), and optionally a year table <code>FY | Liability (MT) | Fulfilled (MT) | Status</code>, then upload the workbook.</p></div>`;
      return;
    }
    const N = ys.length;
    let H = state.oem.years || N; if (H > N) H = N;
    const inH = ys.slice(0, H);
    const allLiabKnown = inH.every((y) => y.liability != null);
    const yearTotal = ys.length && ys.every((y) => y.liability != null) ? sum(ys, (y) => y.liability) : null;
    const total = yearTotal != null ? yearTotal : L ? (L.total || sum(L.rows, (r) => r.liability)) : null;
    const hLiab = allLiabKnown ? sum(inH, (y) => y.liability) : H === N && total ? total : null;
    const filedYs = inH.filter((y) => y.kind === 'filed'), openYs = inH.filter((y) => y.kind !== 'filed');
    const filedKnown = filedYs.every((y) => y.fulfilled != null);
    const complied = sum(filedYs, (y) => y.fulfilled), secured = sum(openYs, (y) => y.secured);
    const gap = allLiabKnown && filedKnown ? sum(inH, (y) => Math.max(0, y.liability - (y.kind === 'filed' ? y.fulfilled : y.secured))) : null;
    const cur = ys.find((y) => y.when === 'current');
    const filed = ys.filter((y) => y.kind === 'filed').length;
    const range = N ? `${ys[0].fy} to ${ys[N - 1].fy}` : '';
    const hRange = H === 1 ? ys[0].fy : `${ys[0].fy} to ${ys[H - 1].fy}`;
    const yrWord = (k) => `${k} year${k === 1 ? '' : 's'}`;
    const missingYearSplit = N && !m.eprYears && !ys.some((y) => y.liability != null);
    const lk = ys.filter((y) => y.liability);
    const growth = lk.length >= 2 ? `${mt(lk[0].liability, 0)} in ${lk[0].fy} rising to ${mt(lk[lk.length - 1].liability, 0)} in ${lk[lk.length - 1].fy}, about ${Math.round(lk[lk.length - 1].liability / lk[0].liability)}x` : '';

    // OEM rows, liability over the chosen years where a year split exists
    const rows = (L ? L.rows : []).map((r) => {
      const hasSplit = r.byYear && Object.keys(r.byYear).length;
      const liab = hasSplit ? sum(inH, (y) => r.byYear[y.fy]) : r.liability;
      const coll = r.other ? [] : m.collections.filter((c) => matchOem(r.oem, c.source));
      return { ...r, liab, hasSplit, coll, collected: sum(coll, (c) => c.usedOilMT), eprC: sum(coll, (c) => c.eprCommitted) };
    }).sort((a, b) => (!!a.other - !!b.other) || (b.liab - a.liab));
    const oemTotal = sum(rows, (r) => r.liab);
    const maxL = Math.max(...rows.map((r) => r.liab), 1);
    const split = rows.some((r) => r.hasSplit);
    const matchedIds = new Set(rows.flatMap((r) => r.coll.map((c) => c.id)));
    const unmatched = m.collections.filter((c) => !matchedIds.has(c.id));

    const yearCard = (y) => {
      const out = y.n > H;
      const done = y.kind === 'filed' ? y.fulfilled : y.secured;
      const p = y.liability && done != null ? pct(done, y.liability) : null;
      const doneLabel = y.kind === 'filed' ? (y.assumed ? 'Filed, taken as met' : 'Credits filed') : y.when === 'future' ? 'Secured early' : 'Secured so far';
      return `<div class="card yr-card k-${y.kind}${out ? ' out' : ''}${y.when === 'current' ? ' now' : ''}">
        <div class="yr-top"><span class="yr-n">Year ${y.n}</span>${yearPill(y)}</div>
        <div class="yr-fy">${esc(fyFull(y.fy))}</div>
        <div class="yr-tag">${yearTag(y)}${y.daysLeft != null ? ` · ${y.daysLeft} days left` : ''}${y.filedOn ? ` · filed ${fdate(y.filedOn)}` : ''}</div>
        <dl class="yr-facts"><div><dt>Liability</dt><dd>${y.liability != null ? mt(y.liability, 0) : '<span class="muted">awaited</span>'}</dd></div>
          <div><dt>${doneLabel}</dt><dd>${done != null ? mt(done, 0) : '<span class="muted">not in data</span>'}</dd></div></dl>
        ${y.genuine != null ? `<div class="yr-mix muted small">Genuine ${mt(y.genuine, 0)} · Co-branded ${mt(y.coBranded, 0)}</div>` : ''}
        ${p != null ? `<div class="meter" role="img" aria-label="${p}% of the year's liability"><span style="width:${Math.min(100, p)}%;background:${y.kind === 'filed' ? 'var(--good)' : 'var(--orange)'}"></span></div><div class="yr-pct">${p}% of liability</div>` : ''}
      </div>`;
    };

    root.innerHTML = `
      <div class="pulse section comp-hero">
        <div class="eyebrow">EPR compliance · ${esc(range)}</div>
        <div class="big">${filed}<small>of ${N} years filed</small></div>
        <div class="line">${cur ? `<b>${esc(fyFull(cur.fy))}</b> is open: ${mt(cur.secured, 0)} of EPR credits secured${cur.liability ? ` against a ${mt(cur.liability, 0)} liability (<b>${pct(cur.secured, cur.liability)}%</b>)` : ' so far'}, ${cur.daysLeft} days to the year end.` : 'No EPR year is open right now.'}</div>
        ${(() => { const tl = total || (N && ys.every((y) => y.liability != null) ? sum(ys, (y) => y.liability) : 0);
          const fm = filedKnown ? sum(ys.filter((y) => y.kind === 'filed'), (y) => y.fulfilled || 0) : 0;
          const w = tl && fm ? Math.max(1, (fm / tl) * 100) : N ? (filed / N) * 100 : 0;
          return `<div class="track" role="img" aria-label="${tl && fm ? pct(fm, tl) + '% of the liability covered by certificates filed' : filed + ' of ' + N + ' years filed'}"><i style="width:${w}%"></i></div>`; })()}
        <div class="legs"><div>${L && L.companyTotal ? 'OEM liability' : 'Liability'}, ${yrWord(N)}<b>${total ? mt(total, 0) : N && ys.every((y) => y.liability != null) ? mt(sum(ys, (y) => y.liability), 0) : '–'}</b></div><div>Certificates filed so far<b>${filedKnown && filed ? mt(sum(ys.filter((y) => y.kind === 'filed'), (y) => y.fulfilled), 0) : filed ? yrWord(filed) : '–'}</b></div></div>
      </div>

      <div class="section">
        <div class="slicer-head"><h2 class="sub-title">How many years to look at</h2><span class="muted small">${esc(hRange)}</span></div>
        <div class="seg" role="group" aria-label="Years in view">${ys.map((y) => `<button class="chip" data-years="${y.n}" aria-pressed="${y.n === H}">${y.n} yr${y.n > 1 ? 's' : ''}<small>${esc(y.fy.slice(2))}</small></button>`).join('')}</div>
      </div>

      <div class="grid g-kpi section">
        ${kpi(`Liability, ${yrWord(H)}`, hLiab != null ? mt(hLiab, 0) : '–', hLiab != null ? esc(hRange) : 'Year-wise figures awaited')}
        ${kpi('Filed and complied', filedYs.length ? (filedKnown ? mt(complied, 0) : yrWord(filedYs.length)) : '–', filedYs.length ? (filedKnown && hLiab ? `${pct(complied, hLiab)}% of the liability in view` : filedYs.map((y) => y.fy).join(', ') + (filedKnown ? '' : ' · quantity not in data')) : 'No filed year in view')}
        ${kpi('Secured for open years', mt(secured, 0), openYs.length ? `${openYs.map((y) => y.fy).join(', ')} · by PO and pickup date` : 'No open year in view', hLiab && openYs.every((y) => y.liability != null) ? pct(secured, sum(openYs, (y) => y.liability)) : null)}
        ${kpi('Still to cover', gap != null ? mt(gap, 0) : '–', gap != null ? `${pct(hLiab - gap, hLiab)}% of the liability in view is covered` : 'Needs year-wise liability and filed quantities', gap != null ? pct(hLiab - gap, hLiab) : null)}
      </div>

      ${certBlock(ys)}
      <h2 class="section-title">Year by year${growth ? ` <small>${esc(growth)}</small>` : ''}</h2>
      <div class="yr-grid section">${ys.map(yearCard).join('')}</div>
      ${missingYearSplit ? `<div class="card note-card section small"><b>Year-wise liability not loaded yet.</b> The figures here are the ${yrWord(N)} total. Add the liability for each year (one column per FY, or a <code>FY | Liability (MT) | Fulfilled (MT) | Status</code> table) and every number on this page slices by year.</div>` : ''}

      ${rows.length ? `<h2 class="section-title">OEM share, by OEM <small>${split ? esc(hRange) : `${esc(L.periodLabel || yrWord(N) + ' total')}, not split by year`}</small></h2>
      <div class="card section oem-list">${rows.map((r, i) => `${i === 12 && rows.length > 14 ? `<details class="oem-more"><summary>Show ${rows.length - 12} more OEMs</summary>` : ''}<div class="oem-row${r.other ? ' other' : ''}">
          <div class="oem-name">${esc(r.oem)}${r.coll.length ? `<span class="muted small"> · ${mt(r.collected, 1)} used oil collected</span>` : ''}</div>
          <div class="oem-val">${mt(r.liab, 0)}<span class="muted small"> · ${pct(r.liab, !split && total ? Math.max(total, oemTotal) : oemTotal)}%</span></div>
          <span class="hbar"><span style="width:${(r.liab / maxL) * 100}%"></span></span></div>${i === rows.length - 1 && rows.length > 14 ? '</details>' : ''}`).join('')}
        ${!split && total && total - oemTotal > 1 ? `<div class="oem-row other"><div class="oem-name">Not linked to a named OEM</div><div class="oem-val">${mt(total - oemTotal, 0)}<span class="muted small"> · ${pct(total - oemTotal, total)}% of all</span></div></div>` : ''}
        <div class="oem-row total"><div class="oem-name">Total${L && L.oemCount ? ` <span class="muted small">· ${L.oemCount} OEMs</span>` : ''}</div><div class="oem-val">${mt(!split && total ? Math.max(total, oemTotal) : oemTotal, 0)}</div></div></div>
      ${L && L.companyTotal && split ? `<p class="muted small section">This page covers liability tied to OEM supply, ${mt(total, 0)} over ${yrWord(N)}. ${esc(L.companyTotalSource || 'Company figures')} puts Gulf's full EPR liability at ${mt(L.companyTotal, 0)}.</p>` : ''}` : ''}

      <details class="card section explain"><summary>What is EPR, and what do these numbers mean?</summary>
        <p>Under India's used-oil EPR rules, Gulf as a producer of lubricants must make sure a set quantity of used oil is re-refined every financial year. It proves this with EPR certificates bought from registered re-refiners and reports them in an annual return to CPCB.</p>
        <p><b>Liability</b> is the quantity Gulf must cover in a year: a share of the eligible oil sold two years earlier, rising from 5% to 10% to 20%. <b>Genuine</b> is oil sold under the OEM's brand; <b>co-branded</b> carries both names. <b>Filed</b> means that year's return is in; until filed quantities are added, a filed year is taken as met in full. <b>Secured</b> counts EPR credits committed on RRBO POs and used-oil collections dated in that year; <b>transferred</b> credits are already in Gulf's account. Liability source: ${esc(L ? L.source : 'workbook')}.</p>
      </details>

      ${unmatched.length && rows.length ? `<details class="card section explain"><summary>${unmatched.length} collection${unmatched.length === 1 ? '' : 's'} not matched to an OEM</summary>
        <div class="table-wrap"><table><thead><tr><th>ID</th><th>Source</th><th>Re-refiner</th><th class="n">Used oil (MT)</th><th class="n">EPR committed (MT)</th></tr></thead>
        <tbody>${unmatched.map((c) => `<tr><td>${esc(c.id)}</td><td>${esc(c.source)}</td><td>${esc(c.refiner)}</td><td class="n">${inr(c.usedOilMT, 2)}</td><td class="n">${inr(c.eprCommitted, 2)}</td></tr>`).join('')}</tbody></table></div></details>` : ''}`;

    root.querySelectorAll('[data-years]').forEach((b) => b.addEventListener('click', () => { state.oem.years = Number(b.dataset.years); render(); }));
  }

  // ---------- 7. Data checks ----------
  function renderChecks() {
    const m = state.model;
    const checks = m.checks.slice().sort((a, b) => (a.status === 'PASS') - (b.status === 'PASS'));
    const flagged = m.procurement.filter((r) => r.flags.length);
    const review = checks.filter((c) => c.status !== 'PASS').length;
    const collIssues = [];
    m.collections.forEach((c) => {
      const gaps = [];
      if (!c.date) gaps.push('Actual Collection Date');
      if (c.barrels == null) gaps.push('No. of Barrels');
      if (gaps.length) collIssues.push([c.id, c.source, gaps.join(', ') + ' blank']);
    });
    const lastBlend = m.stock.usage.filter((u) => u.src !== 'sap').reduce((a, u) => (!a || u.date > a ? u.date : a), null);
    const behind = lastBlend ? daysBetween(lastBlend, m.asOf) : 0;
    root.innerHTML = `
      <div class="grid g-kpi section">
        ${kpi('Workbook checks passing', `${checks.length - review} <span class="unit">/ ${checks.length}</span>`, review ? `${review} need review` : 'all clear', pct(checks.length - review, checks.length))}
        ${kpi('PO rows with data issues', String(flagged.length), 'found by this tracker')}
        ${kpi('Collection rows with gaps', String(collIssues.length), 'date or barrels missing')}
        ${kpi('Blend log runs to', lastBlend ? fdate(lastBlend) : '–', behind > 14 ? `<b class="overdue">${behind} days behind the as-of date</b>` : 'up to date')}
      </div>
      ${sapCard(sapCheck())}
      <h2 class="section-title">Workbook model checks <small>from the “Checks” sheet. All should read PASS.</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Status</th><th>Check</th><th class="n">Issues / delta</th><th>Where to fix</th><th>Rule</th></tr></thead>
      <tbody>${checks.map((c) => `<tr><td>${c.status === 'PASS' ? pill('good', 'Pass') : pill('serious', 'Review')}</td><td>${esc(c.check)}</td><td class="n">${c.count == null ? '–' : inr(c.count, c.count % 1 ? 2 : 0)}</td><td class="small">${esc(c.where)}</td><td class="small muted">${esc(c.rule)}</td></tr>`).join('')}</tbody></table></div>
      <h2 class="section-title">PO rows to correct <small>issues that affect the figures in this tracker</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Entry</th><th>PO no.</th><th>Re-refiner</th><th>Workbook row</th><th>Issue</th></tr></thead>
      <tbody>${flagged.map((r) => `<tr class="clickable" data-id="${esc(r.id)}"><td>${esc(r.id)}</td><td>${esc(r.po)}</td><td>${esc(r.supplier)}</td><td>RRBO Procurement, row ${r.excelRow}</td><td>${r.flags.map(esc).join('<br>')}</td></tr>`).join('') || '<tr><td colspan="5" class="muted">No issues found.</td></tr>'}</tbody></table></div>
      ${collIssues.length ? `<h2 class="section-title">Collection rows with gaps <small>Used oil Collection sheet</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Collection ID</th><th>Source</th><th>Gap</th></tr></thead><tbody>${collIssues.map(([id, s, t]) => `<tr><td>${esc(id)}</td><td>${esc(s)}</td><td>${esc(t)}</td></tr>`).join('')}</tbody></table></div>` : ''}`;
    bindPoRows();
  }

  // ---------- render ----------
  const VIEWS = {
    summary: ['Orders', renderHome], sourcing: ['POs', renderSourcing], plant: ['Plants', renderPlant], vendors: ['Vendors', renderVendors], savings: ['Savings', renderSavings],
    consumption: ['Consumption', renderConsumption], collection: ['Collection', renderCollection], oem: ['EPR Compliance', renderOem], checks: ['Data Checks', renderChecks],
  };
  function render() {
    if (!state.model) return;
    destroyCharts(); pendingCharts = []; root = app;
    const t = state.tab;
    $('#refinerFilter').hidden = !(t === 'summary' || t === 'sourcing' || t === 'savings');
    $('#monthFilter').hidden = t === 'plant' || t === 'summary' || t === 'vendors';
    $('#plantFilter').hidden = t === 'collection';
    $('#filters').classList.toggle('hidden', t === 'oem' || t === 'checks');
    $('#filterNote').textContent = t === 'plant' ? `Position as of ${fdate(state.model.asOf)}.` : t === 'collection' ? 'Collections are not tied to a plant.' : '';
    const f = state.filters, cm = '';
    $('#fMonth').closest('.fpill').classList.toggle('active', f.month !== cm);
    $('#fPlant').closest('.fpill').classList.toggle('active', !!f.plant);
    $('#fRefiner').closest('.fpill').classList.toggle('active', !!f.refiner);
    $('#fReset').hidden = f.month === cm && !f.plant && !f.refiner;
    try {
      VIEWS[t][1]();
      stackTables(app);
      drawCharts();
    } catch (err) {
      console.error(err);
      app.innerHTML = `<div class="error"><b>Something went wrong displaying this view.</b> ${esc(err.message)}</div>`;
    }
  }

  /** On phones, wide tables turn into one card per row; each cell is labelled from its column heading. */
  function stackTables(el) {
    el.querySelectorAll('.table-wrap:not(.po-table):not(.pk-table) > table').forEach((t) => {
      const heads = [...t.querySelectorAll('thead th')].map((th) => th.textContent.replace(/[▲▼]/g, '').trim());
      if (heads.length < 5) return;
      t.classList.add('stack'); t.parentElement.classList.add('stackable');
      t.querySelectorAll('tbody tr').forEach((tr) => {
        let i = 0;
        [...tr.children].forEach((td) => { if (td.colSpan === 1 && !td.hasAttribute('data-label')) td.setAttribute('data-label', heads[i] || ''); i += td.colSpan || 1; });
      });
    });
  }

  /** Monthly management pack: every view for the current selection, one after another, then print. */
  function printPack() {
    if (!state.model) return;
    destroyCharts(); pendingCharts = [];
    app.innerHTML = '';
    const saved = state.tab;
    ['summary', 'sourcing', 'plant', 'vendors', 'savings', 'consumption', 'collection', 'oem'].forEach((t, i) => {
      const sec = document.createElement('section');
      sec.className = 'pack-section' + (i ? ' page-break' : '');
      sec.innerHTML = `<h2 class="pack-title">${esc(VIEWS[t][0])} · ${esc(t === 'plant' || t === 'oem' ? 'as of ' + fdate(state.model.asOf) : monthLabel())}${state.filters.plant && t !== 'oem' && t !== 'collection' ? ' · ' + esc(state.filters.plant) : ''}</h2><div></div>`;
      app.appendChild(sec);
      root = sec.lastElementChild; state.tab = t;
      try { VIEWS[t][1](); } catch (err) { root.innerHTML = `<div class="error">${esc(err.message)}</div>`; }
    });
    root = app; state.tab = saved;
    drawCharts();
    charts.forEach((c) => { c.options.animation = false; c.update('none'); });
    setTimeout(() => window.print(), 300);
  }
  window.addEventListener('afterprint', () => { if (app.querySelector('.pack-section')) render(); });

  init();
})();
