/* Gulf RRBO & EPR Tracker: rendering and interaction. Depends on EPRParser, XLSX, Chart. */
(function () {
  'use strict';

  const STORE_KEY = 'gulfEprTracker.workbook.v1';
  const AGE_ALERT_DAYS = 30; // PO awaiting dispatch longer than this is flagged
  const $ = (sel, el) => (el || document).querySelector(sel);
  const app = $('#app');
  const charts = [];
  const state = { model: null, source: 'bundled', tab: 'overview', filters: { plant: '', refiner: '', month: '' }, po: { stage: '', q: '', sort: 'id', dir: 1 } };

  // ---------- formatting ----------
  const inr = (v, d) => (v == null || isNaN(v) ? '–' : Number(v).toLocaleString('en-IN', { minimumFractionDigits: d, maximumFractionDigits: d }));
  const lakh = (v) => (v == null ? '–' : '₹' + inr(v, Math.abs(v) >= 100 ? 1 : 2) + ' L');
  const mt = (v, d) => (v == null ? '–' : inr(v, d != null ? d : (Math.abs(v) < 10 && v % 1 ? 2 : 1)) + ' MT');
  const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const fdate = (d) => (d ? String(d.getUTCDate()).padStart(2, '0') + '-' + MONTHS[d.getUTCMonth()] + '-' + d.getUTCFullYear() : '–');
  const fmonth = (ts) => { const d = new Date(ts); return MONTHS[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); };
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const sum = (arr, f) => arr.reduce((t, r) => t + (f(r) || 0), 0);
  const daysBetween = (a, b) => Math.round((b - a) / 86400000);
  const cssVar = (n) => getComputedStyle(document.documentElement).getPropertyValue(n).trim();

  const ICON = { good: '✓', warning: '!', serious: '!', critical: '!', neutral: '•', info: 'i' };
  const pill = (kind, label) => `<span class="status st-${kind}"><span class="ic" aria-hidden="true">${ICON[kind]}</span>${esc(label)}</span>`;
  const STAGE_KIND = {
    'Completed': 'good', 'Delivered – EPR pending': 'warning', 'Arrived – confirm delivery': 'warning',
    'In transit': 'info', 'Awaiting dispatch': 'neutral', 'Cancelled': 'neutral',
  };
  const STAGE_ORDER = ['Awaiting dispatch', 'In transit', 'Arrived – confirm delivery', 'Delivered – EPR pending', 'Completed', 'Cancelled'];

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
    state.model = model; state.source = source;
    buildFilters();
    $('#dataInfo').textContent = `Data as of ${fdate(model.asOf)} · ${model.fileName}` + (source === 'upload' ? ' (your upload)' : ' (bundled snapshot)');
    $('#resetBtn').hidden = source !== 'upload';
    const review = model.checks.filter((c) => c.status !== 'PASS').length;
    $('#checksBadge').textContent = review ? review : '';
    render();
  }

  function init() {
    try {
      const saved = localStorage.getItem(STORE_KEY);
      if (saved) {
        const s = JSON.parse(saved);
        try { load(b64ToBuf(s.base64), s.name, 'upload'); return; } catch (e) { console.warn('Saved workbook unreadable, using bundled', e); }
      }
    } catch (e) { /* storage blocked */ }
    if (window.DEFAULT_WORKBOOK) load(b64ToBuf(window.DEFAULT_WORKBOOK.base64), window.DEFAULT_WORKBOOK.name, 'bundled');
    else app.innerHTML = '<div class="error">No data bundled. Use “Update data (Excel)” to load the tracking workbook.</div>';
  }

  $('#fileInput').addEventListener('change', async (e) => {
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
  });
  $('#resetBtn').addEventListener('click', () => {
    try { localStorage.removeItem(STORE_KEY); } catch (e) { /* ignore */ }
    load(b64ToBuf(window.DEFAULT_WORKBOOK.base64), window.DEFAULT_WORKBOOK.name, 'bundled');
  });
  const FRAMED = (() => { try { return window.self !== window.top; } catch (e) { return true; } })();
  if (FRAMED) $('#printBtn').hidden = true; // print & downloads are blocked inside embedded previews
  $('#printBtn').addEventListener('click', () => window.print());

  // ---------- tabs & filters ----------
  $('#tabs').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-tab]'); if (!b) return;
    state.tab = b.dataset.tab;
    document.querySelectorAll('#tabs button').forEach((x) => x.setAttribute('aria-selected', String(x === b)));
    render();
  });

  function buildFilters() {
    const p = state.model.procurement;
    const plants = [...new Set(p.map((r) => r.plant).filter(Boolean))].sort();
    const refs = new Map(); p.forEach((r) => { if (!refs.has(r.supplierKey)) refs.set(r.supplierKey, r.supplier); });
    const months = [...new Set(p.map((r) => r.month).filter(Boolean))].sort();
    const opt = (v, l, sel) => `<option value="${esc(v)}"${sel ? ' selected' : ''}>${esc(l)}</option>`;
    const f = state.filters;
    if (!plants.includes(f.plant)) f.plant = '';
    if (!refs.has(f.refiner)) f.refiner = '';
    if (!months.includes(+f.month)) f.month = '';
    $('#fPlant').innerHTML = opt('', 'All plants') + plants.map((x) => opt(x, x, x === f.plant)).join('');
    $('#fRefiner').innerHTML = opt('', 'All re-refiners') + [...refs].sort((a, b) => a[1].localeCompare(b[1])).map(([k, n]) => opt(k, n, k === f.refiner)).join('');
    $('#fMonth').innerHTML = opt('', 'All months') + months.map((m) => opt(m, fmonth(m), String(m) === String(f.month))).join('');
  }
  ['fPlant', 'fRefiner', 'fMonth'].forEach((id) => $('#' + id).addEventListener('change', (e) => {
    state.filters[{ fPlant: 'plant', fRefiner: 'refiner', fMonth: 'month' }[id]] = e.target.value; render();
  }));
  $('#fReset').addEventListener('click', () => { state.filters = { plant: '', refiner: '', month: '' }; buildFilters(); render(); });

  function filtered() {
    const f = state.filters;
    return state.model.procurement.filter((r) =>
      (!f.plant || r.plant === f.plant) && (!f.refiner || r.supplierKey === f.refiner) && (!f.month || String(r.month) === String(f.month)));
  }
  const filtersActive = () => !!(state.filters.plant || state.filters.refiner || state.filters.month);

  // ---------- charts ----------
  function destroyCharts() { while (charts.length) charts.pop().destroy(); }
  function barChart(canvas, labels, series, opts) {
    opts = opts || {};
    const surface = cssVar('--surface-1'), grid = cssVar('--grid'), text2 = cssVar('--text-secondary');
    const horizontal = !!opts.horizontal;
    const datasets = series.map((s, i) => ({
      label: s.label, data: s.data, backgroundColor: cssVar(s.color),
      borderColor: surface, borderWidth: opts.stacked ? (horizontal ? { right: 2, left: 0, top: 0, bottom: 0 } : { top: 2, bottom: 0, left: 0, right: 0 }) : 0,
      borderSkipped: 'start',
      borderRadius: !opts.stacked || i === series.length - 1 ? 4 : 0,
      maxBarThickness: horizontal ? 22 : 40, categoryPercentage: 0.7, barPercentage: opts.stacked ? 0.9 : 0.85,
    }));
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
              label: (ctx) => ` ${ctx.dataset.label}: ${opts.unit === 'L' ? lakh(ctx.parsed[horizontal ? 'x' : 'y']) : mt(ctx.parsed[horizontal ? 'x' : 'y'])}`,
              footer: opts.stacked ? (items) => 'Total: ' + (opts.unit === 'L' ? lakh(sum(items, (i) => i.parsed[horizontal ? 'x' : 'y'])) : mt(sum(items, (i) => i.parsed[horizontal ? 'x' : 'y']))) : undefined,
            },
          },
        },
        scales: horizontal ? { x: valueAxis, y: catAxis } : { x: catAxis, y: valueAxis },
      },
    });
    charts.push(c);
  }
  const legendHtml = (series) => `<div class="legend">${series.map((s) => `<span><i class="swatch" style="background:var(${s.color})"></i>${esc(s.label)}</span>`).join('')}</div>`;
  function chartCard(id, title, hint, labels, series, opts, tall) {
    const unit = opts.unit === 'L' ? '₹ lakh' : 'MT';
    const rows = labels.map((l, i) => `<tr><td>${esc(l)}</td>${series.map((s) => `<td class="n">${inr(s.data[i], 2)}</td>`).join('')}${opts.stacked ? `<td class="n"><b>${inr(sum(series, (s) => s.data[i]), 2)}</b></td>` : ''}</tr>`).join('');
    return `<div class="card" id="card-${id}">
      <div class="card-head"><div><h3>${esc(title)}</h3><p class="hint">${hint}</p></div>
      <button class="btn btn-link toggle-table" data-card="card-${id}">Show as table</button></div>
      ${series.length > 1 ? legendHtml(series) : ''}
      <div class="chart-box${tall ? ' tall' : ''}"><canvas id="${id}" role="img" aria-label="${esc(title)}"></canvas></div>
      <div class="chart-table table-wrap"><table><thead><tr><th></th>${series.map((s) => `<th class="n">${esc(s.label)} (${unit})</th>`).join('')}${opts.stacked ? `<th class="n">Total</th>` : ''}</tr></thead><tbody>${rows}</tbody></table></div>
    </div>`;
  }
  app.addEventListener('click', (e) => {
    const t = e.target.closest('.toggle-table'); if (!t) return;
    const card = document.getElementById(t.dataset.card);
    card.classList.toggle('show-table');
    t.textContent = card.classList.contains('show-table') ? 'Show as chart' : 'Show as table';
  });

  // ---------- shared summaries ----------
  function summarise(rows) {
    const active = rows.filter((r) => !r.cancelled);
    const delivered = active.filter((r) => r.delivered);
    const pipelineRows = active.filter((r) => !r.delivered);
    const qtyW = sum(active.filter((r) => r.delta != null && r.poQty), (r) => r.poQty);
    const knownRates = state.model.procurement.filter((r) => r.eprRate);
    const avgRate = knownRates.length ? sum(knownRates, (r) => r.eprRate) / knownRates.length : 8;
    const missingRate = active.filter((r) => r.eprCommitted > 0 && !r.eprRate);
    return {
      committed: sum(rows, (r) => r.totalCommitted), baseC: sum(rows, (r) => r.baseCommitted), eprC: sum(rows, (r) => r.eprSavCommitted),
      realised: sum(rows, (r) => r.totalRealised), baseR: sum(rows, (r) => r.baseRealised), eprR: sum(rows, (r) => r.eprSavRealised),
      pending: sum(rows, (r) => r.pendingSaving),
      ordered: sum(active, (r) => r.poQty), received: sum(delivered, (r) => r.dispatched || r.poQty),
      pipeline: sum(pipelineRows, (r) => r.poQty),
      eprCommittedMT: sum(active, (r) => r.eprCommitted), eprTransferredMT: sum(active, (r) => Math.min(r.eprTransferred, r.eprCommitted)),
      avgDelta: qtyW ? sum(active.filter((r) => r.delta != null && r.poQty), (r) => r.delta * r.poQty) / qtyW : null,
      poCount: active.length, cancelled: rows.length - active.length,
      missingRate, missingRateMT: sum(missingRate, (r) => r.eprCommitted), avgRate,
    };
  }

  function attentionItems(rows) {
    const m = state.model, items = [];
    const plants = m.stock.plants.filter((p) => !state.filters.plant || p.plant === state.filters.plant);
    plants.forEach((p) => {
      if (p.stock > p.capacity) items.push(['critical', `<b>${esc(p.plant)}</b>: current stock ${mt(p.stock)} is above tank capacity of ${mt(p.capacity)}.`]);
      if (p.projected > p.capacity) items.push(['critical', `<b>${esc(p.plant)}</b>: incoming pipeline of ${mt(p.pipeline, 0)} will exceed storage capacity (${mt(p.capacity, 0)}) by <b>${mt(p.projected - p.capacity, 0)}</b>. Plan delivery sequencing or extra storage.`]);
    });
    const stale = rows.filter((r) => r.stage === 'Awaiting dispatch' && r.poDate && daysBetween(r.poDate, m.asOf) > AGE_ALERT_DAYS);
    if (stale.length) items.push(['serious', `<b>${stale.length} PO${stale.length > 1 ? 's' : ''}</b> not dispatched more than ${AGE_ALERT_DAYS} days after release (${stale.map((r) => esc(r.id)).join(', ')}): ${mt(sum(stale, (r) => r.poQty), 0)}.`]);
    const s = summarise(rows);
    if (s.missingRate.length) {
      const est = s.missingRateMT * s.avgRate / 100;
      items.push(['serious', `<b>${s.missingRate.length} PO${s.missingRate.length > 1 ? 's' : ''}</b> carry ${mt(s.missingRateMT, 0)} of EPR credits but no EPR rate, so their EPR saving shows as ₹0. At ₹${inr(s.avgRate, 0)}/kg, committed savings are understated by about <b>${lakh(est)}</b>.`]);
    }
    const eprPend = rows.filter((r) => r.stage === 'Delivered – EPR pending');
    if (eprPend.length) items.push(['warning', `<b>${eprPend.length} delivered PO${eprPend.length > 1 ? 's' : ''}</b> still await EPR credit transfer: ${mt(sum(eprPend, (r) => r.eprPending))} (${eprPend.map((r) => esc(r.id)).join(', ')}).`]);
    const confirm = rows.filter((r) => r.stage === 'Arrived – confirm delivery');
    if (confirm.length) items.push(['warning', `<b>${confirm.length} PO${confirm.length > 1 ? 's' : ''}</b> have an arrival date but are not marked Delivered (${confirm.map((r) => esc(r.id)).join(', ')}), so the stock is not counted at the plant yet.`]);
    const review = m.checks.filter((c) => c.status !== 'PASS');
    if (review.length) items.push(['info', `<b>${review.length} of ${m.checks.length}</b> workbook model checks need review. See the Data Checks tab.`]);
    if (!items.length) items.push(['good', 'Nothing needs attention for the current selection.']);
    return items;
  }

  // ---------- views ----------
  function renderOverview() {
    const rows = filtered(), s = summarise(rows), m = state.model;
    const realisedPct = pct(s.realised, s.committed);
    const byMonth = new Map();
    rows.forEach((r) => { if (!r.month) return; const o = byMonth.get(r.month) || { r: 0, p: 0 }; o.r += r.totalRealised; o.p += r.pendingSaving; byMonth.set(r.month, o); });
    const months = [...byMonth.keys()].sort();
    const byRef = new Map();
    rows.forEach((r) => { const o = byRef.get(r.supplierKey) || { name: r.supplier, r: 0, p: 0 }; o.r += r.totalRealised; o.p += r.pendingSaving; byRef.set(r.supplierKey, o); });
    const refs = [...byRef.values()].filter((o) => o.r + o.p > 0).sort((a, b) => (b.r + b.p) - (a.r + a.p));
    const savSeries = [{ label: 'Realised', color: '--series-1' }, { label: 'Pending realisation', color: '--series-2' }];

    const stageCounts = STAGE_ORDER.map((st) => ({ st, rows: rows.filter((r) => r.stage === st) })).filter((x) => x.rows.length);
    const maxQty = Math.max(1, ...stageCounts.map((x) => sum(x.rows, (r) => r.poQty)));
    const plants = m.stock.plants.filter((p) => !state.filters.plant || p.plant === state.filters.plant);

    app.innerHTML = `
      <div class="card hero section">
        <div>
          <div class="label">Net savings committed</div>
          <div class="big">₹${inr(s.committed, 1)} <span class="unit">lakh</span></div>
          <div class="note">${s.poCount} active PO${s.poCount === 1 ? '' : 's'}${s.cancelled ? ` · ${s.cancelled} cancelled` : ''} · base-oil saving ${lakh(s.baseC)} + EPR saving ${lakh(s.eprC)}</div>
        </div>
        <div>
          <div class="splitbar" role="img" aria-label="Realised ${realisedPct}% of committed savings">
            <div style="flex:${Math.max(s.realised, 0)};background:var(--series-1)"></div>
            <div style="flex:${Math.max(s.pending, 0)};background:var(--series-2)"></div>
          </div>
          <div class="split-legend">
            <div class="item"><i class="swatch" style="background:var(--series-1)"></i><div><div class="v">${lakh(s.realised)} realised</div><div class="s">${realisedPct}% of committed · base ${lakh(s.baseR)} + EPR ${lakh(s.eprR)}</div></div></div>
            <div class="item"><i class="swatch" style="background:var(--series-2)"></i><div><div class="v">${lakh(s.pending)} pending</div><div class="s">awaiting delivery and/or EPR credit transfer</div></div></div>
          </div>
        </div>
      </div>

      <div class="grid g-kpi section">
        ${kpi('RRBO ordered', mt(s.ordered, 0), `${s.poCount} active POs`)}
        ${kpi('Received at plants', mt(s.received, 1), `${pct(s.received, s.ordered)}% of ordered`, pct(s.received, s.ordered))}
        ${kpi('In pipeline', mt(s.pipeline, 0), 'ordered, not yet delivered')}
        ${kpi('EPR credits transferred', mt(s.eprTransferredMT, 0), `of ${mt(s.eprCommittedMT, 0)} committed (${pct(s.eprTransferredMT, s.eprCommittedMT)}%)`, pct(s.eprTransferredMT, s.eprCommittedMT))}
        ${kpi('Avg. discount vs virgin base oil', s.avgDelta == null ? '–' : '₹' + inr(s.avgDelta, 1) + '<span class="unit"> /kg</span>', 'weighted by PO quantity')}
      </div>

      <div class="grid g-2 section">
        <div class="card"><h3>Needs attention</h3><p class="hint">Generated from the workbook as of ${fdate(m.asOf)}</p>
          <ul class="attention">${attentionItems(rows).map(([k, t]) => `<li>${pill(k, { critical: 'Critical', serious: 'Action', warning: 'Follow up', info: 'Info', good: 'OK' }[k])}<span class="txt">${t}</span></li>`).join('')}</ul>
        </div>
        <div class="card"><h3>PO progress</h3><p class="hint">Number of POs and quantity (MT) at each stage</p>
          <div class="barlist">${stageCounts.map((x) => `<div class="row"><span class="name">${pill(STAGE_KIND[x.st], x.st)}</span>
            <span class="track"><span class="fill" style="display:block;width:${(sum(x.rows, (r) => r.poQty) / maxQty) * 100}%"></span></span>
            <span class="num">${x.rows.length} · ${inr(sum(x.rows, (r) => r.poQty), 0)}</span></div>`).join('')}</div>
          <h3 style="margin-top:18px">Plant storage</h3><p class="hint">Current stock and stock once the pipeline arrives, against tank capacity</p>
          ${plants.map(plantMini).join('') || '<p class="muted">No plant stock data.</p>'}
        </div>
      </div>

      <div class="grid g-2 section">
        ${chartCard('chMonth', 'Savings by entry month', 'Committed net savings (₹ lakh), split into realised and pending', months.map(fmonth), [
          { ...savSeries[0], data: months.map((k) => byMonth.get(k).r) }, { ...savSeries[1], data: months.map((k) => byMonth.get(k).p) }], { stacked: true, unit: 'L' })}
        ${chartCard('chRef', 'Savings by re-refiner', 'Committed net savings (₹ lakh), largest first', refs.map((o) => o.name), [
          { ...savSeries[0], data: refs.map((o) => o.r) }, { ...savSeries[1], data: refs.map((o) => o.p) }], { stacked: true, unit: 'L', horizontal: true })}
      </div>`;

    barChart($('#chMonth'), months.map(fmonth), [{ ...savSeries[0], data: months.map((k) => byMonth.get(k).r) }, { ...savSeries[1], data: months.map((k) => byMonth.get(k).p) }], { stacked: true, unit: 'L' });
    barChart($('#chRef'), refs.map((o) => o.name), [{ ...savSeries[0], data: refs.map((o) => o.r) }, { ...savSeries[1], data: refs.map((o) => o.p) }], { stacked: true, unit: 'L', horizontal: true });
  }

  function kpi(label, value, foot, meterPct) {
    return `<div class="card kpi"><div class="label">${esc(label)}</div><div class="value">${value}</div><div class="kfoot">${foot}</div>
      ${meterPct != null ? `<div class="meter" role="img" aria-label="${meterPct}%"><span style="width:${Math.min(100, meterPct)}%"></span></div>` : ''}</div>`;
  }

  function plantStatus(p) {
    if (p.stock > p.capacity) return pill('critical', 'Over capacity now');
    if (p.projected > p.capacity) return pill('serious', 'Pipeline exceeds capacity');
    if (p.capacity && p.projected / p.capacity > 0.85) return pill('warning', 'Nearly full');
    return pill('good', 'Within capacity');
  }
  function plantMini(p) {
    return `<div style="margin:10px 0 14px"><div class="meter-label"><span><b>${esc(p.plant)}</b> · capacity ${mt(p.capacity, 0)}</span>${plantStatus(p)}</div>
      ${capMeter(p)}</div>`;
  }
  function capMeter(p) {
    const scale = Math.max(p.capacity, p.projected, p.stock, 1);
    const w = (v) => (v / scale) * 100;
    return `<div class="meter-label" style="margin-top:6px"><span>Stock now: <b>${mt(p.stock)}</b> (${pct(p.stock, p.capacity)}% full)</span></div>
      <div class="cap-meter" role="img" aria-label="Stock ${mt(p.stock)} of ${mt(p.capacity)} capacity">
        <div class="fill" style="width:${w(p.stock)}%;background:var(--series-1)"></div>
        <div class="cap-line" style="left:${w(p.capacity)}%" title="Capacity ${mt(p.capacity)}"></div></div>
      <div class="meter-label" style="margin-top:10px"><span>After pipeline arrives: <b>${mt(p.projected, 0)}</b> (${mt(p.pipeline, 0)} incoming)</span>
        <span>${p.projected > p.capacity ? `<b style="color:var(--critical)">${mt(p.projected - p.capacity, 0)} over</b>` : `${mt(p.capacity - p.projected, 0)} free`}</span></div>
      <div class="cap-meter" role="img" aria-label="Projected ${mt(p.projected)} against ${mt(p.capacity)} capacity">
        <div class="fill" style="width:${w(p.stock)}%;background:var(--series-1)"></div>
        <div class="fill" style="left:calc(${w(p.stock)}% + 2px);width:max(0px, calc(${w(p.pipeline)}% - 2px));background:var(--series-2);border-radius:0 6px 6px 0"></div>
        <div class="cap-line" style="left:${w(p.capacity)}%" title="Capacity ${mt(p.capacity)}"></div></div>
      <div class="legend" style="margin-top:6px"><span><i class="swatch" style="background:var(--series-1)"></i>In tank</span><span><i class="swatch" style="background:var(--series-2)"></i>Pipeline</span><span><i class="swatch" style="background:var(--text-primary);width:3px"></i>Capacity</span></div>`;
  }

  // ---------- PO tracker ----------
  function stepsHtml(r) {
    const dispatched = r.delivered || (r.dispatched && r.dispatched > 0);
    const eprDone = r.eprCommitted > 0 && r.eprPending <= 0.01;
    const eprPart = r.eprTransferred > 0 && !eprDone;
    const dot = (done, part, label) => `<span class="dot ${done ? 'done' : part ? 'part' : ''}" title="${label}: ${done ? 'done' : part ? 'partly' : 'not yet'}"></span>`;
    const bar = (done) => `<span class="bar ${done ? 'done' : ''}"></span>`;
    if (r.cancelled) return '<span class="muted small">Cancelled</span>';
    return `<span class="steps" aria-label="PO released, dispatched ${dispatched ? 'yes' : 'no'}, delivered ${r.delivered ? 'yes' : 'no'}, EPR ${eprDone ? 'transferred' : eprPart ? 'partly transferred' : 'pending'}">
      ${dot(true, false, 'PO released')}${bar(dispatched)}${dot(dispatched, false, 'Dispatched')}${bar(r.delivered)}${dot(r.delivered, r.stage === 'Arrived – confirm delivery', 'Delivered')}${bar(eprDone)}${dot(eprDone, eprPart, 'EPR transferred')}</span>`;
  }

  const PO_COLS = [
    ['id', 'Entry / PO no.', (r) => `<b>${esc(r.id)}</b><div class="muted small nowrap">${esc(r.po)}</div>`],
    ['supplier', 'Re-refiner', (r) => esc(r.supplier)],
    ['plant', 'Plant · grade', (r) => `${esc(r.plant)}<div class="muted small">Grade ${esc(r.grade) || '–'}</div>`],
    ['poDate', 'PO date', (r) => `<span class="nowrap">${r.poDate ? fdate(r.poDate) : esc(r.poDateRaw) || '–'}</span>`],
    ['age', 'Age (days)', (r) => (r.age == null ? '–' : r.age), 'n'],
    ['poQty', 'PO qty (MT)', (r) => inr(r.poQty, 1), 'n'],
    ['dispatched', 'Recd. / disp. (MT)', (r) => (r.dispatched == null ? '–' : inr(r.dispatched, 2)), 'n'],
    ['progress', 'Progress', stepsHtml],
    ['delta', 'Saving ₹/kg', (r) => (r.delta == null ? '–' : inr(r.delta, 1)), 'n'],
    ['totalCommitted', 'Committed (₹ L)', (r) => inr(r.totalCommitted, 2), 'n'],
    ['totalRealised', 'Realised (₹ L)', (r) => inr(r.totalRealised, 2), 'n'],
    ['stage', 'Status', (r) => pill(STAGE_KIND[r.stage], r.stage) + (r.flags.length ? ` <span class="flag" title="${esc(r.flags.join('\n'))}" aria-label="Data issue">⚑</span>` : '')],
  ];

  function renderPOs() {
    const m = state.model;
    let rows = filtered().map((r) => Object.assign(r, { age: r.poDate && !r.delivered && !r.cancelled ? daysBetween(r.poDate, m.asOf) : null }));
    const counts = {}; rows.forEach((r) => { counts[r.stage] = (counts[r.stage] || 0) + 1; });
    const ps = state.po;
    if (ps.stage) rows = rows.filter((r) => r.stage === ps.stage);
    if (ps.q) { const q = ps.q.toLowerCase(); rows = rows.filter((r) => [r.id, r.po, r.supplier, r.plant, r.remark, r.grade].join(' ').toLowerCase().includes(q)); }
    rows.sort((a, b) => {
      const k = ps.sort === 'progress' ? 'stage' : ps.sort;
      let x = a[k], y = b[k];
      if (k === 'stage') { x = STAGE_ORDER.indexOf(x); y = STAGE_ORDER.indexOf(y); }
      if (x instanceof Date) x = +x; if (y instanceof Date) y = +y;
      if (x == null) return 1; if (y == null) return -1;
      return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * ps.dir;
    });
    state.poRows = rows;
    const total = (k) => inr(sum(rows, (r) => r[k]), k === 'poQty' ? 1 : 2);
    app.innerHTML = `
      <div class="toolbar">
        <input type="search" id="poSearch" placeholder="Search PO, re-refiner, remark…" value="${esc(ps.q)}" aria-label="Search POs">
        <div class="chips" role="group" aria-label="Filter by status">
          <button class="chip" data-stage="" aria-pressed="${!ps.stage}">All<b>${Object.values(counts).reduce((a, b) => a + b, 0)}</b></button>
          ${STAGE_ORDER.filter((s) => counts[s]).map((s) => `<button class="chip" data-stage="${esc(s)}" aria-pressed="${ps.stage === s}">${esc(s)}<b>${counts[s]}</b></button>`).join('')}
        </div>
        <span style="flex:1"></span>
        <button class="btn" id="csvBtn">${FRAMED ? 'Copy as CSV' : 'Download CSV'}</button>
      </div>
      <div class="table-wrap"><table>
        <thead><tr>${PO_COLS.map(([k, l, , c]) => `<th class="sortable ${c || ''}" data-sort="${k}">${esc(l)} <span class="arrow">${ps.sort === k ? (ps.dir > 0 ? '▲' : '▼') : ''}</span></th>`).join('')}</tr></thead>
        <tbody>${rows.map((r) => `<tr class="clickable" data-id="${esc(r.id)}" tabindex="0">${PO_COLS.map(([, , f, c]) => `<td class="${c || ''}">${f(r)}</td>`).join('')}</tr>`).join('') || `<tr><td colspan="${PO_COLS.length}" class="muted">No POs match the current filters.</td></tr>`}</tbody>
        <tfoot><tr><td colspan="5">Total (${rows.length} rows)</td><td class="n">${total('poQty')}</td><td class="n">${inr(sum(rows, (r) => r.dispatched), 2)}</td><td></td><td></td><td class="n">${total('totalCommitted')}</td><td class="n">${total('totalRealised')}</td><td></td></tr></tfoot>
      </table></div>
      <p class="muted small">Progress dots: PO released → dispatched → delivered at plant → EPR credits transferred (half-filled = partly). Click a row for full details. ⚑ marks a data issue in the workbook row. Age = days since PO release for undelivered POs (as of ${fdate(m.asOf)}).</p>`;

    $('#poSearch').addEventListener('input', (e) => { ps.q = e.target.value; const pos = e.target.selectionStart; renderPOs(); const el = $('#poSearch'); el.focus(); el.setSelectionRange(pos, pos); });
    app.querySelectorAll('.chip').forEach((b) => b.addEventListener('click', () => { ps.stage = b.dataset.stage; renderPOs(); }));
    app.querySelectorAll('th.sortable').forEach((th) => th.addEventListener('click', () => {
      ps.dir = ps.sort === th.dataset.sort ? -ps.dir : 1; ps.sort = th.dataset.sort; renderPOs();
    }));
    $('#csvBtn').addEventListener('click', exportCsv);
    app.querySelectorAll('tr.clickable').forEach((tr) => {
      const open = () => showPO(state.model.procurement.find((r) => r.id === tr.dataset.id));
      tr.addEventListener('click', open);
      tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') open(); });
    });
  }

  function exportCsv() {
    const cols = [['Entry ID', 'id'], ['PO Number', 'po'], ['Re-refiner', 'supplier'], ['Plant', 'plant'], ['Grade', 'grade'], ['PO Date', (r) => (r.poDate ? fdate(r.poDate) : r.poDateRaw)],
      ['PO Qty (MT)', 'poQty'], ['Dispatched/Received (MT)', 'dispatched'], ['Delivered Date', (r) => (r.deliveredDate ? fdate(r.deliveredDate) : '')], ['Delivered?', (r) => (r.delivered ? 'Yes' : 'No')],
      ['RRBO Price (Rs/kg)', 'price'], ['Base Oil Ref (Rs/kg)', 'refPrice'], ['Delta (Rs/kg)', 'delta'], ['EPR Committed (MT)', 'eprCommitted'], ['EPR Transferred (MT)', 'eprTransferred'],
      ['Committed Saving (Rs lakh)', 'totalCommitted'], ['Realised Saving (Rs lakh)', 'totalRealised'], ['Pending (Rs lakh)', 'pendingSaving'], ['Status', 'stage'], ['Remarks', 'remark'], ['Data issues', (r) => r.flags.join('; ')]];
    const q = (v) => { v = v == null ? '' : String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
    const lines = [cols.map((c) => q(c[0])).join(',')].concat(state.poRows.map((r) => cols.map(([, k]) => q(typeof k === 'function' ? k(r) : r[k])).join(',')));
    const blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `RRBO_PO_tracker_${fdate(state.model.asOf)}.csv`; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  function showPO(r) {
    if (!r) return;
    const d = $('#detail');
    const kv = (k, v) => `<div><dt>${esc(k)}</dt><dd>${v}</dd></div>`;
    d.innerHTML = `<header><h2>${esc(r.id)} · PO ${esc(r.po)}</h2><button aria-label="Close" id="dClose">×</button></header>
      <div class="body">
        <p>${pill(STAGE_KIND[r.stage], r.stage)} &nbsp; ${r.cancelled ? '' : stepsHtml(r)}</p>
        <dl class="kv">
          ${kv('Re-refiner', esc(r.supplier))}${kv('Destination plant', esc(r.plant))}${kv('RRBO grade', esc(r.grade) || '–')}${kv('Source', esc(r.source))}
          ${kv('PO released', r.poDate ? fdate(r.poDate) : esc(r.poDateRaw) || '–')}${kv('PO quantity', mt(r.poQty))}
          ${kv('Dispatched / received', r.dispatched == null ? '–' : mt(r.dispatched, 2))}${kv('Delivered date', fdate(r.deliveredDate))}
          ${kv('RRBO price', r.price == null ? '–' : '₹' + inr(r.price, 2) + '/kg')}${kv('Virgin base-oil reference', r.refPrice == null ? '–' : '₹' + inr(r.refPrice, 2) + '/kg')}
          ${kv('Saving vs virgin', r.delta == null ? '–' : '₹' + inr(r.delta, 2) + '/kg')}${kv('EPR rate', r.eprRate ? '₹' + inr(r.eprRate, 2) + '/kg' : '<span style="color:var(--critical)">not entered</span>')}
          ${kv('EPR credits committed', mt(r.eprCommitted, 2))}${kv('EPR credits transferred', mt(r.eprTransferred, 2))}
          ${kv('Committed saving', `${lakh(r.totalCommitted)} <span class="muted small">(base ${lakh(r.baseCommitted)} + EPR ${lakh(r.eprSavCommitted)})</span>`)}
          ${kv('Realised saving', `${lakh(r.totalRealised)} <span class="muted small">(base ${lakh(r.baseRealised)} + EPR ${lakh(r.eprSavRealised)})</span>`)}
          ${kv('Pending realisation', lakh(r.pendingSaving))}${kv('Workbook row', 'RRBO Procurement, row ' + r.excelRow)}
        </dl>
        ${r.remark ? `<div class="remark"><b>Status / remarks:</b> ${esc(r.remark)}</div>` : ''}
        ${r.flags.length ? `<div class="remark" style="border-color:var(--critical);background:#fff4f4"><b>Data issues to fix in the workbook:</b><ul style="margin:6px 0 0;padding-left:18px">${r.flags.map((f) => `<li>${esc(f)}</li>`).join('')}</ul></div>` : ''}
      </div>`;
    d.showModal();
    $('#dClose').addEventListener('click', () => d.close());
  }
  $('#detail').addEventListener('click', (e) => { if (e.target.id === 'detail') e.target.close(); });

  // ---------- plant stock ----------
  function renderStock() {
    const m = state.model, plants = m.stock.plants, usage = m.stock.usage;
    const plantNames = plants.map((p) => p.plant);
    const months = [...new Set(usage.map((u) => u.month).concat(m.procurement.filter((r) => r.delivered && r.deliveredDate).map((r) => Date.UTC(r.deliveredDate.getUTCFullYear(), r.deliveredDate.getUTCMonth(), 1))))].sort();
    const plantColors = ['--series-1', '--series-3', '--series-2'];
    const useSeries = plantNames.slice(0, 3).map((p, i) => ({ label: p, color: plantColors[i], data: months.map((mo) => sum(usage.filter((u) => u.plant === p && u.month === mo), (u) => u.mt)) }));
    const recvSeries = [
      { label: 'Received', color: '--series-1', data: months.map((mo) => sum(m.procurement.filter((r) => r.delivered && r.deliveredDate && Date.UTC(r.deliveredDate.getUTCFullYear(), r.deliveredDate.getUTCMonth(), 1) === mo), (r) => r.dispatched || r.poQty)) },
      { label: 'Used in blending', color: '--series-3', data: months.map((mo) => sum(usage.filter((u) => u.month === mo), (u) => u.mt)) },
    ];
    const byProduct = new Map();
    usage.forEach((u) => { const k = u.product + '|' + u.plant; const o = byProduct.get(k) || { product: u.product, plant: u.plant, mt: 0, n: 0, last: null }; o.mt += u.mt; o.n++; if (!o.last || u.date > o.last) o.last = u.date; byProduct.set(k, o); });
    const prods = [...byProduct.values()].sort((a, b) => b.mt - a.mt);
    const tot = (k) => sum(plants, (p) => p[k]);

    app.innerHTML = `
      <h2 class="section-title">Storage position <small>as of ${fdate(m.asOf)}</small></h2>
      <div class="grid g-2 section">${plants.map((p) => `<div class="card plant">
        <div class="row-head"><h3 style="font-size:16px">${esc(p.plant)}</h3>${plantStatus(p)}</div>
        <dl class="kv">
          <div><dt>Tank capacity</dt><dd>${mt(p.capacity, 0)}</dd></div><div><dt>Received to date</dt><dd>${mt(p.received)}</dd></div>
          <div><dt>Used to date</dt><dd>${mt(p.used)}</dd></div><div><dt>In pipeline</dt><dd>${mt(p.pipeline, 0)}</dd></div>
        </dl>${capMeter(p)}</div>`).join('')}</div>

      <div class="grid g-kpi section">
        ${kpi('Total stock in tanks', mt(tot('stock')), `${pct(tot('stock'), tot('capacity'))}% of ${mt(tot('capacity'), 0)} capacity`, pct(tot('stock'), tot('capacity')))}
        ${kpi('Received to date', mt(tot('received')), 'delivered POs (Delivered = Yes)')}
        ${kpi('Used in blending', mt(tot('used')), `${usage.length} blend entries logged`)}
        ${kpi('Pipeline (all plants)', mt(tot('pipeline'), 0), 'ordered, not delivered')}
      </div>

      <div class="grid g-2 section">
        ${chartCard('chRecv', 'RRBO received vs used, by month', 'MT received at plants (by arrival date) and MT consumed in blends', months.map(fmonth), recvSeries, {})}
        ${chartCard('chUse', 'RRBO consumption by plant, by month', 'MT used in blending', months.map(fmonth), useSeries, { stacked: true })}
      </div>

      <h2 class="section-title">Consumption by product <small>from the blend log</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Product blended</th><th>Plant</th><th class="n">Blend entries</th><th class="n">RRBO used (MT)</th><th class="n">Share</th><th>Last blend</th></tr></thead>
        <tbody>${prods.map((o) => `<tr><td>${esc(o.product)}</td><td>${esc(o.plant)}</td><td class="n">${o.n}</td><td class="n">${inr(o.mt, 2)}</td><td class="n">${pct(o.mt, sum(usage, (u) => u.mt))}%</td><td>${fdate(o.last)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td colspan="2">Total</td><td class="n">${usage.length}</td><td class="n">${inr(sum(usage, (u) => u.mt), 2)}</td><td class="n">100%</td><td></td></tr></tfoot></table></div>`;
    barChart($('#chRecv'), months.map(fmonth), recvSeries, {});
    barChart($('#chUse'), months.map(fmonth), useSeries, { stacked: true });
  }

  // ---------- collections & leads ----------
  function renderCollection() {
    const m = state.model, c = m.collections, leads = m.leads;
    const priced = c.filter((x) => x.totalCost && x.litres);
    const litres = sum(priced, (x) => x.litres);
    const avgPerL = litres ? sum(priced, (x) => x.totalCost) / litres : null;
    const LEAD_ORDER = ['New Lead', 'Details Received', 'Refiner Mapped', 'Quote Awaited', 'Quote Received', 'Under Negotiation', 'Price Finalised', 'Pickup Scheduled', 'Collected', 'On Hold', 'Lost'];
    const statusCounts = new Map(); leads.forEach((l) => statusCounts.set(l.status, (statusCounts.get(l.status) || 0) + 1));
    const statuses = [...statusCounts.keys()].sort((a, b) => (LEAD_ORDER.indexOf(a) + 1 || 99) - (LEAD_ORDER.indexOf(b) + 1 || 99));
    const maxS = Math.max(1, ...statusCounts.values());
    const open = leads.filter((l) => !/collected|lost/i.test(l.status));

    app.innerHTML = `
      <div class="grid g-kpi section">
        ${kpi('Used oil collected', mt(sum(c, (x) => x.usedOilMT), 1), `${c.length} pickups · ${inr(sum(c, (x) => x.barrels), 0)} barrels`)}
        ${kpi('RRBO expected from collections', mt(sum(c, (x) => x.rrboExpected), 1), 'at the assumed recovery rate, not yet on a PO')}
        ${kpi('EPR credits expected', mt(sum(c, (x) => x.eprExpected), 1), `${mt(sum(c, (x) => x.eprTransferred), 1)} transferred so far`)}
        ${kpi('All-in acquisition cost', avgPerL == null ? '–' : '₹' + inr(avgPerL, 1) + '<span class="unit"> /L</span>', `weighted over ${priced.length} priced pickups, excl. GST`)}
        ${kpi('Open leads', String(open.length), `of ${leads.length} leads · ${statusCounts.get('Collected') || 0} collected`)}
      </div>

      <div class="grid g-2 section">
        <div class="card"><h3>Lead pipeline</h3><p class="hint">Leads by current status</p>
          <div class="barlist">${statuses.map((s) => `<div class="row"><span class="name">${esc(s)}</span><span class="track"><span class="fill" style="display:block;width:${(statusCounts.get(s) / maxS) * 100}%;background:var(${/collected/i.test(s) ? '--series-1' : /lost|hold/i.test(s) ? '--text-secondary' : '--series-2'})"></span></span><span class="num">${statusCounts.get(s)}</span></div>`).join('')}</div>
        </div>
        <div class="card"><h3>Open leads</h3><p class="hint">Not yet collected</p>
          ${open.length ? `<div class="table-wrap"><table><thead><tr><th>Lead</th><th>Customer</th><th>Location</th><th>Quantity</th><th>Re-refiner</th><th>Status</th></tr></thead><tbody>
          ${open.map((l) => `<tr><td class="nowrap">${esc(l.id)}</td><td>${esc(l.customer)}<div class="muted small">${esc(l.segment)}</div></td><td>${esc([l.city, l.state].filter(Boolean).join(', '))}</td><td>${esc(l.quantity)}</td><td>${esc(l.refiner)}<div class="muted small">${esc(l.quote)}</div></td><td>${pill(/negotiation|quote/i.test(l.status) ? 'warning' : 'neutral', l.status)}</td></tr>`).join('')}
          </tbody></table></div>` : '<p class="muted">No open leads.</p>'}
        </div>
      </div>

      <h2 class="section-title">Collection journal <small>used oil picked up and the RRBO / EPR expected from it</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>ID</th><th>Month</th><th>Re-refiner</th><th>Source</th><th class="n">Used oil (MT)</th><th class="n">RRBO exp. (MT)</th><th class="n">EPR exp. (MT)</th><th class="n">All-in ₹/L</th><th>Stage</th><th>Next action</th></tr></thead>
      <tbody>${c.map((x) => `<tr><td class="nowrap">${esc(x.id)}</td><td class="nowrap">${x.month ? fmonth(x.month) : '–'}</td><td>${esc(x.refiner)}</td><td>${esc(x.source)}</td><td class="n">${inr(x.usedOilMT, 2)}</td><td class="n">${inr(x.rrboExpected, 2)}</td><td class="n">${inr(x.eprExpected, 2)}</td><td class="n">${x.allInPerL ? inr(x.allInPerL, 1) : '–'}</td><td>${pill(/pending|production/i.test(x.stage) ? 'warning' : /complete|closed|delivered/i.test(x.stage) ? 'good' : 'neutral', x.stage || '–')}</td><td class="wrap-cell small">${esc(x.nextAction)}</td></tr>`).join('')}</tbody>
      <tfoot><tr><td colspan="4">Total</td><td class="n">${inr(sum(c, (x) => x.usedOilMT), 2)}</td><td class="n">${inr(sum(c, (x) => x.rrboExpected), 2)}</td><td class="n">${inr(sum(c, (x) => x.eprExpected), 2)}</td><td class="n">${avgPerL ? inr(avgPerL, 1) : '–'}</td><td colspan="2"></td></tr></tfoot></table></div>`;
  }

  // ---------- data checks ----------
  function renderChecks() {
    const m = state.model;
    const checks = m.checks.slice().sort((a, b) => (a.status === 'PASS') - (b.status === 'PASS'));
    const flagged = m.procurement.filter((r) => r.flags.length);
    const review = checks.filter((c) => c.status !== 'PASS').length;
    app.innerHTML = `
      <div class="grid g-kpi section">
        ${kpi('Workbook checks passing', `${checks.length - review} <span class="unit">/ ${checks.length}</span>`, review ? `${review} need review` : 'all clear', pct(checks.length - review, checks.length))}
        ${kpi('PO rows with data issues', String(flagged.length), 'found by this tracker')}
      </div>
      <h2 class="section-title">Workbook model checks <small>from the “Checks” sheet. All should read PASS.</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Status</th><th>Check</th><th class="n">Issues / delta</th><th>Where to fix</th><th>Rule</th></tr></thead>
      <tbody>${checks.map((c) => `<tr><td>${c.status === 'PASS' ? pill('good', 'Pass') : pill('serious', 'Review')}</td><td>${esc(c.check)}</td><td class="n">${c.count == null ? '–' : inr(c.count, c.count % 1 ? 2 : 0)}</td><td class="small">${esc(c.where)}</td><td class="small muted">${esc(c.rule)}</td></tr>`).join('')}</tbody></table></div>
      <h2 class="section-title">PO rows to correct <small>issues that affect the figures in this tracker</small></h2>
      <div class="table-wrap section"><table><thead><tr><th>Entry</th><th>PO no.</th><th>Re-refiner</th><th>Workbook row</th><th>Issue</th></tr></thead>
      <tbody>${flagged.map((r) => `<tr class="clickable" data-id="${esc(r.id)}"><td>${esc(r.id)}</td><td>${esc(r.po)}</td><td>${esc(r.supplier)}</td><td>RRBO Procurement, row ${r.excelRow}</td><td>${r.flags.map(esc).join('<br>')}</td></tr>`).join('') || '<tr><td colspan="5" class="muted">No issues found.</td></tr>'}</tbody></table></div>`;
    app.querySelectorAll('tr.clickable').forEach((tr) => tr.addEventListener('click', () => showPO(m.procurement.find((r) => r.id === tr.dataset.id))));
  }

  // ---------- render ----------
  function render() {
    if (!state.model) return;
    destroyCharts();
    const usesFilters = state.tab === 'overview' || state.tab === 'pos';
    $('#filters').classList.toggle('hidden', !usesFilters);
    $('#filterNote').textContent = filtersActive() ? 'Filtered view: figures cover the selected POs only.' : '';
    try {
      ({ overview: renderOverview, pos: renderPOs, stock: renderStock, collection: renderCollection, checks: renderChecks }[state.tab])();
    } catch (err) {
      console.error(err);
      app.innerHTML = `<div class="error"><b>Something went wrong displaying this view.</b> ${esc(err.message)}</div>`;
    }
  }

  init();
})();
