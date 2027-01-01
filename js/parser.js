/* Workbook parser: turns the Gulf RRBO & EPR Tracking System workbook into a plain data model.
 * Tables are located by their header labels (not fixed cell addresses), so the parser keeps
 * working when rows are added or sections move, as long as the column headings stay the same.
 * Formula cells are read from the values Excel last calculated and saved.
 */
(function (global) {
  'use strict';

  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();

  function excelDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : v;
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      return new Date(Date.UTC(1899, 11, 30) + Math.round(v * 86400000));
    }
    if (typeof v === 'string') {
      const m = v.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
      if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
    }
    return null;
  }

  function num(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    const n = parseFloat(String(v).replace(/[,₹\s]/g, ''));
    return isFinite(n) ? n : null;
  }
  const n0 = (v) => num(v) || 0;
  const str = (v) => (v == null ? '' : String(v).replace(/\s+/g, ' ').trim());

  function sheetRows(ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  }

  /** Find the first sheet + header row containing all `labels` (contiguous header block). */
  function findTable(wb, labels, opts) {
    opts = opts || {};
    const want = labels.map(norm);
    for (const name of wb.SheetNames) {
      const rows = sheetRows(wb.Sheets[name]);
      for (let r = 0; r < Math.min(rows.length, 80); r++) {
        const row = rows[r] || [];
        const cells = row.map(norm);
        const startCol = cells.indexOf(want[0]);
        if (startCol < 0) continue;
        if (!want.every((w) => cells.includes(w))) continue;
        // header block = contiguous non-empty cells from startCol
        const cols = {};
        for (let c = startCol; c < row.length; c++) {
          if (row[c] == null || row[c] === '') break;
          const k = norm(row[c]);
          if (!(opts.firstWins && k in cols)) cols[k] = c;
        }
        return { sheet: name, rows, headerRow: r, startCol, cols };
      }
    }
    if (opts.optional) return null;
    throw new Error('Could not find a table with the column "' + labels[0] + '" in the workbook.');
  }

  /** Read records below a header until the key column is empty (skipping a few blanks). */
  function readRecords(t, keyLabel, stopWhen) {
    const keyCol = t.cols[norm(keyLabel)];
    const out = [];
    let blanks = 0;
    for (let r = t.headerRow + 1; r < t.rows.length; r++) {
      const row = t.rows[r] || [];
      const key = row[keyCol];
      if (stopWhen && stopWhen(row, key)) break;
      if (key == null || key === '') { if (++blanks > 3) break; continue; }
      blanks = 0;
      const get = (label) => {
        const c = t.cols[norm(label)];
        return c == null ? null : row[c];
      };
      out.push({ get, row: r + 1 });
    }
    return out;
  }

  /** Strip vendor codes like "(102277)" and normalise spacing/case for grouping. */
  function refinerName(s) {
    const clean = str(s).replace(/\(\s*\d+\s*\)/g, '').replace(/\s+/g, ' ').trim();
    return clean;
  }
  function refinerKey(s) {
    return refinerName(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\b(pvt|ltd|private|limited|group|industry|industries)\b/g, '').replace(/\s+/g, ' ').trim();
  }

  function findLabelValue(wb, label) {
    const want = norm(label);
    for (const name of wb.SheetNames) {
      const rows = sheetRows(wb.Sheets[name]);
      for (let r = 0; r < Math.min(rows.length, 60); r++) {
        const row = rows[r] || [];
        for (let c = 0; c < row.length; c++) {
          if (norm(row[c]) === want) {
            for (let k = c + 1; k < row.length; k++) if (row[k] != null && row[k] !== '') return row[k];
          }
        }
      }
    }
    return null;
  }

  function parseProcurement(wb) {
    const t = findTable(wb, ['Entry ID', 'Supplier', 'Destination Plant', 'PO Qty (MT)']);
    return readRecords(t, 'Entry ID').map(({ get, row }) => {
      const poQty = n0(get('PO Qty (MT)'));
      const remark = str(get('Status / original remarks'));
      const deliveredFlag = norm(get('Delivered? Yes / No'));
      const deliveredDate = excelDate(get('Delivered Date'));
      const dispatched = num(get('Dispatched / received quantity (MT)'));
      const eprC = n0(get('EPR Credits Committed (MT)'));
      const eprT = n0(get('EPR Credits Transferred (MT)'));
      const eprRate = num(get('EPR Credit Value (₹/kg)'));
      const cancelled = /cancel/i.test(remark) || (poQty === 0 && /cancel|closed/i.test(remark + ' ' + str(get('PO Status'))));
      // "Yes" only counts when the row shows something actually arrived (a received qty or a date).
      const delivered = deliveredFlag === 'yes' && (poQty === 0 || (dispatched != null && dispatched > 0) || !!deliveredDate);
      let stage;
      if (cancelled) stage = 'Cancelled';
      else if (delivered) stage = eprC - eprT > 0.01 ? 'Delivered – EPR pending' : 'Completed';
      else if (deliveredDate) stage = 'Arrived – confirm delivery';
      else if (dispatched && dispatched > 0) stage = poQty && dispatched < poQty * 0.97 ? 'Partly dispatched' : 'In transit';
      else stage = 'Awaiting dispatch';
      const flags = [];
      if (!cancelled && deliveredDate && !delivered && (dispatched == null || dispatched >= poQty * 0.97)) flags.push('Arrival date entered but "Delivered?" is not Yes');
      if (!cancelled && deliveredFlag === 'yes' && !delivered) flags.push('"Delivered?" is Yes but no received quantity or date');
      if (!cancelled && !deliveredFlag) flags.push('"Delivered?" Yes / No not filled');
      if (eprC > 0 && !eprRate) flags.push('EPR rate blank – EPR saving shows as ₹0');
      if (eprT - eprC > 0.01) flags.push('EPR transferred exceeds committed');
      if (dispatched && dispatched - poQty > 0.01 && poQty > 0) flags.push('Dispatched exceeds PO quantity');
      const date = excelDate(get('Date'));
      return {
        id: str(get('Entry ID')), excelRow: row,
        month: date ? Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), 1) : null,
        supplier: refinerName(get('Supplier')), supplierKey: refinerKey(get('Supplier')),
        plant: str(get('Destination Plant')), grade: str(get('RRBO Grade')),
        po: str(get('PO Number')), poDate: excelDate(get('PO Released Date')), poDateRaw: str(get('PO Released Date')),
        poQty, dispatched, deliveredDate, delivered,
        price: num(get('RRBO Purchase Price (₹/kg)')),
        refPrice: num(get('Base Oil Ref. Price on Date of Negotiation (₹/kg)')),
        delta: num(get('Delta from virgin base oil (₹/kg)')),
        eprCommitted: eprC, eprTransferred: eprT, eprPending: Math.max(0, eprC - eprT), eprRate,
        baseCommitted: n0(get('Base Saving Committed (₹ lakh)')),
        eprSavCommitted: n0(get('EPR Saving Committed (₹ lakh)')),
        totalCommitted: n0(get('Total Net Committed Saving (₹ lakh)')),
        baseRealised: n0(get('Base Saving Realised (₹ lakh)')),
        eprSavRealised: n0(get('EPR Saving Realised (₹ lakh)')),
        totalRealised: n0(get('Total Net Realised Saving (₹ lakh)')),
        pendingSaving: n0(get('Savings Pending Realisation (₹ lakh)')),
        remark, source: str(get('Source Type')) || 'Direct procurement',
        linkedCollection: str(get('Linked Collection ID')),
        expectedDate: excelDate(get('Expected Delivery Date')),
        cancelled, stage, flags,
      };
    });
  }

  function parseCollections(wb) {
    const t = findTable(wb, ['Collection ID', 'Collection Month', 'Re-refiner'], { optional: true });
    if (!t) return [];
    return readRecords(t, 'Collection ID').map(({ get }) => {
      const m = excelDate(get('Collection Month'));
      return {
        id: str(get('Collection ID')),
        month: m ? Date.UTC(m.getUTCFullYear(), m.getUTCMonth(), 1) : null,
        refiner: refinerName(get('Re-refiner')),
        source: str(get('OEM / Collection Source')),
        barrels: num(get('No. of Barrels')),
        usedOilMT: n0(get('Used Oil Collected (MT)')),
        rrboCommitted: n0(get('RRBO Committed from Collection (MT)')),
        eprCommitted: n0(get('EPR Credits Committed (MT)')),
        eprTransferred: n0(get('EPR Credits Transferred (MT)')),
        totalCommitted: n0(get('Total Committed Saving (₹ lakh)')),
        totalRealised: n0(get('Total Realised Saving (₹ lakh)')),
        stage: str(get('Collection / Refining Stage')),
        nextAction: str(get('Next Action / Evidence')),
        rrboExpected: n0(get('RRBO Still Expected (MT)')),
        eprExpected: n0(get('EPR Still Expected (MT)')),
        date: excelDate(get('Actual Collection Date')),
        litres: num(get('Collected Volume (L)')),
        costExGst: num(get('Invoice Cost ex GST (₹)')),
        extraCost: num(get('Extra Cash / Other Cost (₹)')),
        totalCost: num(get('Total Acquisition Cost ex GST + Extras (₹)')),
        allInPerL: num(get('All-in Acquisition Cost per Litre (₹/L)')),
        weightBasis: str(get('Weight Basis')),
        oilType: str(get('Used Oil Type')),
        state: str(get('Pickup State')),
      };
    });
  }

  function parseLeads(wb) {
    const t = findTable(wb, ['Lead ID', 'Customer Account', 'Current Status'], { optional: true });
    if (!t) return [];
    return readRecords(t, 'Lead ID').map(({ get }) => ({
      id: str(get('Lead ID')),
      created: excelDate(get('Lead Creation Date')),
      owner: str(get('Lead Owner')),
      customer: str(get('Customer Account')),
      segment: str(get('Customer Segment')),
      city: str(get('City')), state: str(get('State')),
      oilType: str(get('Used Oil Type')),
      quantity: str(get('Quantity Available')),
      refiner: refinerName(get('Authorized Re-refiner Mapped')),
      quote: str(get('Re-refiner Quote Price')),
      finalPrice: str(get('Final Agreed Price')),
      expectedPickup: excelDate(get('Expected Pickup Date')),
      collected: excelDate(get('Actual Collection Date')),
      status: str(get('Current Status')) || 'New Lead',
      remarks: str(get('Remarks')),
    }));
  }

  function parseStock(wb) {
    const t = findTable(wb, ['Plant', 'Storage Capacity (MT)', 'CURRENT STOCK (MT)'], { optional: true });
    const plants = [];
    if (t) {
      readRecords(t, 'Plant', (row, key) => /^total$/i.test(str(key))).forEach(({ get }) => {
        const name = str(get('Plant'));
        if (!name) return;
        plants.push({
          plant: name,
          capacity: n0(get('Storage Capacity (MT)')),
          opening: n0(get('Opening Stock (MT)')),
          received: n0(get('Received to Date (MT)')),
          used: n0(get('Used to Date (MT)')),
          stock: n0(get('CURRENT STOCK (MT)')),
          free: n0(get('Free Capacity (MT)')),
          pipeline: n0(get('Pipeline (MT)')),
          projected: n0(get('Projected Stock (MT)')),
          status: str(get('Projected Status')),
        });
      });
    }
    const u = findTable(wb, ['Usage ID', 'Usage Date', 'RRBO Used (MT)'], { optional: true });
    const usage = [];
    if (u) {
      readRecords(u, 'Usage ID').forEach(({ get }) => {
        const d = excelDate(get('Usage Date'));
        const mt = num(get('RRBO Used (MT)'));
        if (!d || mt == null) return;
        usage.push({
          id: str(get('Usage ID')), date: d,
          month: Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1),
          plant: str(get('Plant')), product: str(get('Product Blended')),
          batch: str(get('Blend Batch / Reference')), mt,
        });
      });
    }
    return { plants, usage };
  }

  function parseChecks(wb) {
    const t = findTable(wb, ['Check', 'Issue count / delta', 'Status'], { optional: true });
    if (!t) return [];
    return readRecords(t, 'Check').map(({ get }) => ({
      check: str(get('Check')),
      count: num(get('Issue count / delta')),
      status: str(get('Status')).toUpperCase(),
      where: str(get('Where to fix')),
      rule: str(get('Control rule')),
    })).filter((c) => c.status);
  }

  /** Arrival dates per PO entry, from the arrivals table on Plant Stock (Delivered = Yes rows). */
  function parseArrivals(wb) {
    const t = findTable(wb, ['Entry ID', 'Arrival Date', 'Quantity Received (MT)'], { optional: true, firstWins: true });
    const out = new Map();
    if (!t) return out;
    readRecords(t, 'Entry ID').forEach(({ get }) => {
      const id = str(get('Entry ID')), d = excelDate(get('Arrival Date'));
      if (id && d) out.set(id, { date: d, qty: num(get('Quantity Received (MT)')) });
    });
    return out;
  }

  /** Optional monthly consumption plan: Month | Plant | Product | Planned RRBO (MT). */
  function parsePlan(wb) {
    const t = findTable(wb, ['Month', 'Plant', 'Planned RRBO (MT)'], { optional: true, firstWins: true });
    if (!t) return [];
    const out = [];
    readRecords(t, 'Month').forEach(({ get }) => {
      const d = excelDate(get('Month')), q = num(get('Planned RRBO (MT)'));
      if (!d || q == null) return;
      out.push({ month: Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1), plant: str(get('Plant')), product: str(get('Product')), mt: q });
    });
    return out;
  }

  /** "FY24-25", "FY 2024-25", "2024-25", "FY2025" style labels -> canonical "FY24-25" (null if not a year). */
  function fyLabel(v) {
    const t = str(v).replace(/\s+/g, '').toUpperCase();
    let m = t.match(/^(?:FY)?(?:20)?(\d{2})[-\/–](?:20)?(\d{2})$/);
    if (m && (+m[2] === (+m[1] + 1) % 100)) return 'FY' + m[1] + '-' + m[2];
    m = t.match(/^FY(?:20)?(\d{2})$/); // FY25 = FY24-25
    if (m) { const b = +m[1]; return 'FY' + String((b + 99) % 100).padStart(2, '0') + '-' + m[1]; }
    return null;
  }
  const fyStart = (fy) => 2000 + Number(fy.slice(2, 4));

  /** Scan for a header row that has "OEM" and one or more financial-year columns (wide liability table). */
  function findWideOemTable(wb) {
    for (const name of wb.SheetNames) {
      const rows = sheetRows(wb.Sheets[name]);
      for (let r = 0; r < Math.min(rows.length, 80); r++) {
        const row = rows[r] || [];
        const c0 = row.map(norm).indexOf(norm('OEM'));
        if (c0 < 0) continue;
        const fyCols = {};
        for (let c = c0 + 1; c < row.length; c++) { const fy = fyLabel(row[c]); if (fy) fyCols[fy] = c; }
        if (Object.keys(fyCols).length) return { sheet: name, rows, headerRow: r, c0, fyCols };
      }
    }
    return null;
  }

  /**
   * Optional OEM EPR liability, in any of these shapes:
   *   OEM | Liability (MT) [| Period]            one figure per OEM
   *   OEM | FY | Liability (MT)                  one row per OEM per year
   *   OEM | FY24-25 | FY25-26 | FY26-27 | ...    one column per year
   */
  function parseOemLiability(wb) {
    const wide = findWideOemTable(wb);
    if (wide) {
      const rows = [], genuine = {}, coBranded = {};
      let blanks = 0;
      for (let r = wide.headerRow + 1; r < wide.rows.length; r++) {
        const row = wide.rows[r] || [];
        const oem = str(row[wide.c0]);
        if (!oem) { if (++blanks > 3) break; continue; }
        blanks = 0;
        const vals = () => { const o = {}; Object.entries(wide.fyCols).forEach(([fy, c]) => { const v = num(row[c]); if (v != null) o[fy] = v; }); return o; };
        if (/^genuine\b.*total/i.test(oem)) { Object.assign(genuine, vals()); continue; }
        if (/^co-?\s?branded\b.*total/i.test(oem)) { Object.assign(coBranded, vals()); continue; }
        if (/total/i.test(oem)) continue;
        const byYear = {};
        Object.entries(wide.fyCols).forEach(([fy, c]) => { const v = num(row[c]); if (v != null) byYear[fy] = v; });
        rows.push({ oem, byYear, liability: Object.values(byYear).reduce((a, b) => a + b, 0), other: /other/i.test(oem) });
      }
      if (rows.length) return { source: 'Sheet "' + wide.sheet + '"', rows, yearList: Object.keys(wide.fyCols), genuine, coBranded };
    }
    const t = findTable(wb, ['OEM', 'Liability (MT)'], { optional: true, firstWins: true });
    if (!t) return null;
    const recs = readRecords(t, 'OEM').map(({ get }) => ({ oem: str(get('OEM')), liability: n0(get('Liability (MT)')), fy: fyLabel(get('FY')) || fyLabel(get('Year')) || fyLabel(get('Period')), period: str(get('Period')) }))
      .filter((r) => r.oem && !/^total$/i.test(r.oem));
    if (!recs.length) return null;
    const anyFy = recs.some((r) => r.fy);
    if (!anyFy) return { source: 'Workbook, sheet "' + t.sheet + '"', rows: recs.map((r) => ({ oem: r.oem, liability: r.liability, period: r.period, other: /other/i.test(r.oem) })) };
    const byOem = new Map();
    recs.forEach((r) => {
      const o = byOem.get(r.oem) || { oem: r.oem, byYear: {}, liability: 0, other: /other/i.test(r.oem) };
      if (r.fy) o.byYear[r.fy] = (o.byYear[r.fy] || 0) + r.liability;
      o.liability += r.liability; byOem.set(r.oem, o);
    });
    return { source: 'Workbook, sheet "' + t.sheet + '"', rows: [...byOem.values()], yearList: [...new Set(recs.map((r) => r.fy).filter(Boolean))] };
  }

  /** Year summary (EPR Compliance tab): FY | Status | Gulf Direct / OEM / Total Liability | Certificates via RRBO / Bought | Filed On. */
  function parseEprYears(wb) {
    let t = null, key = null;
    for (const k of ['FY', 'Financial Year', 'Year']) { t = findTable(wb, [k, 'Status'], { optional: true, firstWins: true }); if (t) { key = k; break; } }
    if (!t) return null;
    const pick = (get, labels) => { for (const l of labels) { const v = num(get(l)); if (v != null) return v; } return null; };
    const out = readRecords(t, key).map(({ get }) => {
      let direct = pick(get, ['Gulf Direct Liability (MT)', 'Direct Liability (MT)']);
      const oem = pick(get, ['OEM Liability (MT)']);
      const viaRrbo = pick(get, ['Certificates via RRBO (MT)', 'Via RRBO (MT)']);
      const bought = pick(get, ['Certificates Bought (MT)', 'Bought (MT)']);
      const rate = pick(get, ['Bought Rate (₹/kg)', 'Bought Rate (Rs/kg)', 'Purchase Rate (₹/kg)', 'Purchase Rate (Rs/kg)', 'Rate (₹/kg)']);
      let target = pick(get, ['EPR Target (%)', 'EPR Target %', 'Target (%)']);
      if (target != null && target <= 1) target *= 100;
      let liability = pick(get, ['Total Liability (MT)', 'Liability (MT)', 'Target (MT)', 'EPR Target (MT)', 'Obligation (MT)']);
      if (liability == null && (direct != null || oem != null)) liability = (direct || 0) + (oem || 0);
      // Total includes the OEM share: Gulf's own (non-OEM) part is what is left once OEMs register and take theirs.
      let directDerived = false;
      if (direct == null && liability != null && oem != null) { direct = Math.max(0, liability - oem); directDerived = true; }
      let fulfilled = pick(get, ['Total Certificates (MT)', 'Fulfilled (MT)', 'Filed (MT)', 'Complied (MT)', 'Certificates Filed (MT)', 'EPR Certificates Filed (MT)', 'Achieved (MT)']);
      if (fulfilled == null && (viaRrbo != null || bought != null)) fulfilled = (viaRrbo || 0) + (bought || 0);
      return {
        fy: fyLabel(get(key)), direct, directDerived, oem, liability, viaRrbo, bought, fulfilled, rate, target,
        status: str(get('Status')), remarks: str(get('Remarks')),
        filedOn: excelDate(get('Filed On')) || excelDate(get('Filing Date')),
      };
    }).filter((r) => r.fy);
    return out.length ? out : null;
  }

  /** Tanker-wise deliveries (PO Deliveries tab): one row per tanker / lot of a PO. */
  function parseDeliveries(wb) {
    const t = findTable(wb, ['PO Entry ID', 'Quantity (MT)', 'Expected Arrival Date'], { optional: true, firstWins: true });
    if (!t) return [];
    return readRecords(t, 'PO Entry ID').map(({ get, row }) => {
      const status = str(get('Status')) || 'Planned';
      const actual = excelDate(get('Actual Arrival Date'));
      const qty = num(get('Quantity (MT)')) || 0;
      const received = num(get('Received (MT)'));
      return {
        poId: str(get('PO Entry ID')), lot: str(get('Tanker / Lot No.')), qty,
        expDispatch: excelDate(get('Expected Dispatch Date')), expected: excelDate(get('Expected Arrival Date')),
        actual, received: received != null ? received : (actual || /arrived/i.test(status) ? qty : 0),
        status, vehicle: str(get('Vehicle / LR No.')), plant: str(get('Destination Plant')), remarks: str(get('Remarks')), excelRow: row,
        arrived: !!actual || /arrived/i.test(status), cancelled: /cancel/i.test(status),
      };
    }).filter((d) => d.poId);
  }

  const DAY = 86400000;
  /** Received / balance quantities, lead times and expected delivery dates. */
  function enrichProcurement(procurement, arrivals, asOf) {
    procurement.forEach((r) => {
      const a = arrivals.get(r.id);
      // A delivered date well before the PO date is a typo (e.g. 2016 for 2026): flag it and don't use it for timing.
      const badDate = r.deliveredDate && r.poDate && r.deliveredDate < r.poDate - 30 * DAY;
      if (badDate) r.flags.push(`Delivered date ${r.deliveredDate.toISOString().slice(0, 10)} is before the PO date – typo?`);
      r.arrivalDate = (!badDate && r.deliveredDate) || (a && a.date) || null;
      // Arrivals can be entered on either tab: tanker rows marked Arrived (PO Deliveries), or a received
      // quantity with a delivered date on the PO row itself. Count whichever shows more.
      const tk = (r.tankers || []).filter((t) => !t.cancelled);
      const tRecv = tk.filter((t) => t.arrived).reduce((x, t) => x + (t.received || t.qty || 0), 0);
      const jRecv = r.deliveredDate && r.dispatched > 0 ? r.dispatched : 0;
      r.received = r.delivered ? (r.dispatched != null ? r.dispatched : r.poQty) : Math.max(tRecv, jRecv);
      const tTransit = tk.filter((t) => !t.arrived && /transit|dispatch/i.test(t.status)).reduce((x, t) => x + t.qty, 0);
      const jTransit = !r.deliveredDate && r.dispatched > 0 ? Math.max(0, r.dispatched - tRecv) : 0;
      r.inTransit = r.delivered ? 0 : tk.length ? Math.max(tTransit, jTransit) : (r.dispatched || 0);
      // The PO row shows more arrived than the tanker rows: add the difference as an arrived tanker and take it
      // off the pending ones, so tanker lists and totals agree.
      const extra = r.delivered ? 0 : jRecv - tRecv;
      if (extra > 0.01 && r.tankers) {
        let left = extra;
        r.tankers.filter((t) => !t.arrived && !t.cancelled).forEach((t) => { const cut = Math.min(left, t.qty); t.qty = Math.round((t.qty - cut) * 100) / 100; left -= cut; });
        r.tankers = r.tankers.filter((t) => t.arrived || t.cancelled || t.qty > 0.01);
        r.tankers.unshift({ poId: r.id, lot: 'From PO row', qty: Math.round(extra * 100) / 100, received: extra, arrived: true, actual: badDate ? null : r.deliveredDate, status: 'Arrived', plant: r.plant, cancelled: false, po: r, fromJournal: true });
      }
      r.balance = r.cancelled ? 0 : Math.max(0, r.poQty - r.received);
      if (!r.delivered && !r.cancelled) {
        if (r.received > 0.01 && r.balance > 0.5) r.stage = 'Part arrived';
        else if (r.received > 0.01) r.stage = 'Arrived – confirm delivery';
        else if (r.inTransit > 0.01) r.stage = r.inTransit < r.poQty * 0.97 ? 'Partly dispatched' : 'In transit';
      }
      r.leadDays = r.arrivalDate && r.poDate ? Math.round((r.arrivalDate - r.poDate) / DAY) : null;
      r.realisation = r.cancelled ? 'Cancelled' : r.totalCommitted > 0 && r.totalRealised >= r.totalCommitted - 0.01 ? 'Realised'
        : r.totalRealised > 0.005 ? 'Partly realised' : 'Not yet realised';
    });
    const leads = procurement.filter((r) => r.leadDays != null && r.leadDays >= 0);
    const avg = (arr) => (arr.length ? arr.reduce((t, r) => t + r.leadDays, 0) / arr.length : null);
    const overall = avg(leads);
    const bySupplier = new Map();
    leads.forEach((r) => { const l = bySupplier.get(r.supplierKey) || []; l.push(r); bySupplier.set(r.supplierKey, l); });
    procurement.forEach((r) => {
      r.expectedEst = false;
      if (r.delivered || r.cancelled) { r.expectedDate = r.arrivalDate || r.expectedDate || null; return; }
      if (r.expectedDate) return;
      if (!r.poDate) return;
      const own = bySupplier.has(r.supplierKey) ? avg(bySupplier.get(r.supplierKey)) : null;
      const days = Math.round(own != null ? own : overall != null ? overall : 30);
      r.expectedDate = new Date(+r.poDate + days * DAY);
      r.expectedEst = true;
      r.expectedBasis = own != null ? `${days} days, this re-refiner's average so far` : overall != null ? `${days} days, average of all delivered POs` : `${days} days, default`;
    });
    procurement.forEach((r) => { r.overdue = !r.delivered && !r.cancelled && r.expectedDate && r.expectedDate < asOf; });
    return { overallLead: overall };
  }

  /**
   * The journal may split one PO into rows such as P-008 (delivered part) and P-008B (balance).
   * Merge them back into one PO so it is counted once, with its parts kept for the detail view.
   */
  const SUM_FIELDS = ['poQty', 'eprCommitted', 'eprTransferred', 'eprPending', 'baseCommitted', 'eprSavCommitted',
    'totalCommitted', 'baseRealised', 'eprSavRealised', 'totalRealised', 'pendingSaving'];
  function mergeSplitRows(procurement) {
    const ids = new Set(procurement.map((r) => r.id));
    const baseOf = (r) => {
      const m = /^(.*\d)([A-Z])$/i.exec(r.id);
      return m && ids.has(m[1]) ? m[1] : r.id;
    };
    const groups = new Map();
    procurement.forEach((r) => { const k = baseOf(r); const g = groups.get(k) || []; g.push(r); groups.set(k, g); });
    const out = [];
    groups.forEach((g, key) => {
      if (g.length === 1) { out.push(g[0]); return; }
      const main = g.find((r) => r.id === key) || g[0];
      const live = g.filter((r) => !r.cancelled);
      const m = Object.assign({}, main, { id: key });
      SUM_FIELDS.forEach((f) => { m[f] = live.reduce((t, r) => t + (r[f] || 0), 0); });
      const disp = live.filter((r) => r.dispatched != null);
      m.dispatched = disp.length ? disp.reduce((t, r) => t + r.dispatched, 0) : null;
      m.cancelled = !live.length;
      m.delivered = live.length > 0 && live.every((r) => r.delivered);
      const dates = live.filter((r) => r.deliveredDate).map((r) => +r.deliveredDate);
      m.deliveredDate = dates.length ? new Date(Math.max(...dates)) : null;
      m.parts = g.map((r) => ({ id: r.id, qty: r.poQty, received: r.dispatched, date: r.deliveredDate, delivered: r.delivered, remark: r.remark }));
      m.flags = [].concat(...g.map((r) => r.flags.map((f) => (r.id === key ? f : `${r.id}: ${f}`))));
      const anyIn = live.some((r) => r.delivered || r.deliveredDate || (r.dispatched || 0) > 0);
      if (m.cancelled) m.stage = 'Cancelled';
      else if (m.delivered) m.stage = m.eprPending > 0.01 ? 'Delivered – EPR pending' : 'Completed';
      else if (anyIn) m.stage = 'Part arrived';
      else m.stage = 'Awaiting dispatch';
      out.push(m);
    });
    return out;
  }

  /** Give each PO its tanker list; a PO with no rows gets one implied tanker for its balance. */
  function attachTankers(procurement, deliveries) {
    const byPo = new Map();
    deliveries.forEach((d) => { const l = byPo.get(d.poId) || []; l.push(d); byPo.set(d.poId, l); });
    procurement.forEach((r) => {
      r.tankers = (byPo.get(r.id) || []).map((d) => Object.assign({}, d, { plant: d.plant || r.plant }));
      r.tankers.forEach((d, i) => { d.po = r; if (!d.lot) d.lot = 'T' + (i + 1); });
      // An explicit expected arrival on a pending tanker beats an estimate.
      const pend = r.tankers.filter((d) => !d.arrived && !d.cancelled && d.expected).sort((a, b) => a.expected - b.expected);
      if (pend.length && !r.delivered && !r.cancelled) r.expectedDate = pend[0].expected;
    });
  }

  /** Pending tankers without a date inherit the PO's (possibly estimated) expected date. */
  function attachTankerDates(procurement, asOf) {
    procurement.forEach((r) => {
      const pendingQty = r.tankers.filter((t) => !t.arrived && !t.cancelled).reduce((x, t) => x + t.qty, 0);
      const gap = r.balance - pendingQty;
      if (!r.cancelled && !r.delivered && gap > 0.5) {
        r.tankers.push({ poId: r.id, lot: 'Balance', qty: Math.round(gap * 100) / 100, expected: r.expectedDate, implied: true, status: r.inTransit ? 'In transit' : 'Planned', plant: r.plant, received: 0, arrived: false, cancelled: false, po: r });
      }
      r.tankers.forEach((d) => {
        d.estimated = false;
        if (!d.arrived && !d.cancelled && !d.expected) { d.expected = r.expectedDate; d.estimated = !!r.expectedEst || !!d.implied && r.expectedEst; }
        if (d.implied) d.estimated = !!r.expectedEst;
        d.overdue = !d.arrived && !d.cancelled && d.expected && d.expected < asOf;
      });
    });
  }

  function parse(arrayBuffer, fileName) {
    const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
    const procurement = mergeSplitRows(parseProcurement(wb));
    // One spelling per vendor: the most used, ties going to the capitalised one ("Ranjana Group" over "Ranjana group").
    const names = new Map();
    procurement.forEach((r) => { const m = names.get(r.supplierKey) || new Map(); m.set(r.supplier, (m.get(r.supplier) || 0) + 1); names.set(r.supplierKey, m); });
    const caps = (n) => (n.match(/\b[A-Z]/g) || []).length;
    procurement.forEach((r) => { r.supplier = [...names.get(r.supplierKey)].sort((a, b) => b[1] - a[1] || caps(b[0]) - caps(a[0]))[0][0]; });
    if (!procurement.length) throw new Error('The procurement journal has no entries.');
    const asOf = excelDate(findLabelValue(wb, 'AS-OF DATE')) || excelDate(findLabelValue(wb, 'As-of date')) || new Date();
    const deliveries = parseDeliveries(wb);
    attachTankers(procurement, deliveries);
    const lead = enrichProcurement(procurement, parseArrivals(wb), asOf);
    attachTankerDates(procurement, asOf);
    return {
      deliveries,
      overallLead: lead.overallLead,
      plan: parsePlan(wb),
      oemLiability: parseOemLiability(wb),
      eprYears: parseEprYears(wb),
      fileName: fileName || 'workbook.xlsx',
      asOf,
      parsedAt: new Date(),
      procurement,
      collections: parseCollections(wb),
      leads: parseLeads(wb),
      stock: parseStock(wb),
      checks: parseChecks(wb),
    };
  }


  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
  const plantOf = (t) => { const x = String(t || '').toLowerCase(); return /silvas/.test(x) ? 'Silvassa' : /chenn/.test(x) ? 'Chennai' : ''; };
  const readWb = (buf) => XLSX.read(buf, { type: 'array', cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
  const grid = (ws) => XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
  const lnorm = (v) => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

  /**
   * Batch-wise consumption file (SAP export), one sheet per plant:
   * Order | Material | Product Name | Batch No. | Batch Qty (Kg) | Storage Location | Material Description | RRBO Qty (Kg) | Posting Date
   */
  function parseBatchFile(arrayBuffer) {
    const wb = readWb(arrayBuffer), usage = [];
    wb.SheetNames.forEach((name) => {
      const rows = grid(wb.Sheets[name]);
      let plant = plantOf(name), hi = -1;
      rows.some((r, i) => { if (!plant) plant = plantOf(r.join(' ')); if (r.some((v) => /rrbo qty/.test(lnorm(v))) && r.some((v) => /posting date/.test(lnorm(v)))) { hi = i; return true; } return false; });
      if (hi < 0 || !plant) return;
      const h = rows[hi].map(norm), col = (re) => h.findIndex((x) => re.test(x));
      const cQ = col(/rrbo qty/), cD = col(/posting date/), cB = col(/batch no/), cP = col(/product name/), cO = col(/^order$/);
      rows.slice(hi + 1).forEach((r) => {
        const d = excelDate(r[cD]), kg = num(r[cQ]);
        if (!d || kg == null || !kg) return;
        usage.push({ id: str(r[cO]) || str(r[cB]), date: d, month: Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1), plant,
          product: str(r[cP]), batch: str(r[cB]), mt: kg / 1000, src: 'batch file' });
      });
    });
    return usage.sort((a, b) => a.date - b.date);
  }

  /**
   * Monthly SAP summary ("RRBO Status 01 to 31 December"; one sheet per month named like "Dec. 26"):
   * received, consumed and closing stock per plant, and the pending POs with their balances.
   */
  function parseSapSummary(arrayBuffer) {
    const wb = readWb(arrayBuffer), months = [];
    wb.SheetNames.forEach((name) => {
      const rows = grid(wb.Sheets[name]);
      const flat = rows.map((r) => r.map((v) => (v == null ? '' : String(v))).join(' '));
      const title = flat.find((t) => /rrbo status/i.test(t)) || '';
      const mm = (title.match(/(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*/i) || name.match(/(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i) || [])[1];
      const yy = (name.match(/(\d{2,4})\s*$/) || title.match(/(20\d\d)/) || [])[1];
      if (mm == null || !yy) return;
      const mo = Date.UTC(yy.length === 2 ? 2000 + +yy : +yy, MON[mm.toLowerCase().slice(0, 3)], 1);
      const plants = [], pending = [];
      let mode = '', curPlant = '';
      rows.forEach((r) => {
        const cells = r.map(norm), line = cells.join(' ');
        if (/plants? rrbo received/.test(line)) { mode = 'stock'; return; }
        if (/pending purchase orders/.test(line)) { mode = 'pend0'; return; }
        if (mode === 'pend0' && /po qty/.test(line)) { mode = 'pend'; return; }
        const i = r.findIndex((v) => v != null && String(v).trim() !== '');
        if (i < 0) return;
        if (mode === 'stock') {
          const pl = plantOf(r[i]);
          const nums = r.slice(i + 1).map(num).filter((v) => v != null);
          if (pl && nums.length >= 3) plants.push({ plant: pl, received: nums[0], consumed: nums[1], closing: nums[2] });
        } else if (mode === 'pend') {
          if (/grand total/.test(line)) { mode = ''; return; }
          if (plantOf(r[i])) curPlant = plantOf(r[i]);
          const nums = r.map(num), poI = nums.findIndex((v) => v != null && v > 1e8);
          if (poI < 0) return;
          const sup = r.slice(0, poI).map((v) => str(v)).filter((v) => v && !plantOf(v)).pop() || '';
          pending.push({ plant: curPlant, supplier: sup.trim(), po: String(nums[poI]), qty: nums[poI + 1] || 0, received: nums[poI + 2] || 0, balance: nums[poI + 3] || 0 });
        }
      });
      if (plants.length) months.push({ sheet: name, month: mo, periodEnd: Date.UTC(new Date(mo).getUTCFullYear(), new Date(mo).getUTCMonth() + 1, 1), plants, pending });
    });
    return months.sort((a, b) => a.month - b.month);
  }

  /** A workbook that holds only the OEM liability table (the separate OEM sheet). */
  function parseOem(arrayBuffer) {
    const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
    return parseOemLiability(wb);
  }

  global.EPRParser = { parse, parseOem, parseBatchFile, parseSapSummary, excelDate, refinerName, refinerKey, fyLabel, fyStart };
})(window);
