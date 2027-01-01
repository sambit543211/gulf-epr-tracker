// Fetches the live workbook as .xlsx and hands it to the browser.
// Sources (set in the Vercel project's environment variables):
//   SHEET_ID     – Google Sheet id, shared as "Anyone with the link can view"
//   SP_URL       – a OneDrive / SharePoint "Anyone with the link" share link to an .xlsx
//   SOURCE       – "sharepoint" to read SP_URL by default; otherwise the Google Sheet is read
//   OEM_SHEET_ID – separate OEM liability Google Sheet (?part=oem)
//   CONS_URL     – OneDrive "Anyone" link to the batch-wise RRBO consumption file (?part=cons)
//   SAP_URL      – OneDrive "Anyone" link to the monthly SAP RRBO summary file (?part=sap)
// ?src=sp or ?src=google picks a source for one request; ?b64=1 returns the file as base64 text (for checks).
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function sourceUrl(req) {
  const q = req.query || {};
  if (q.part === 'oem') {
    const id = process.env.OEM_SHEET_ID;
    return id ? { kind: 'google', url: `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx` } : { missing: 'OEM_SHEET_ID', status: 404 };
  }
  const PARTS = { cons: 'CONS_URL', sap: 'SAP_URL' };
  if (PARTS[q.part]) {
    const u = process.env[PARTS[q.part]];
    if (!u) return { missing: PARTS[q.part], status: 404 };
    return { kind: 'sharepoint', url: u + (u.includes('?') ? '&' : '?') + 'download=1', alt: u, part: q.part };
  }
  const wantSp = q.src ? q.src === 'sp' : /^sharepoint$/i.test(process.env.SOURCE || '');
  if (wantSp) {
    const u = process.env.SP_URL;
    if (!u) return { missing: 'SP_URL', status: 500 };
    return { kind: 'sharepoint', url: u + (u.includes('?') ? '&' : '?') + 'download=1', alt: u };
  }
  const id = process.env.SHEET_ID;
  return id ? { kind: 'google', url: `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx` } : { missing: 'SHEET_ID', status: 500 };
}

// OneDrive "Anyone" links redirect several times and set a cookie on the way; fetch keeps no cookies,
// so follow redirects by hand and carry the cookies along.
async function fetchWithCookies(url, maxHops = 10) {
  const jar = new Map();
  let r;
  for (let i = 0; i < maxHops; i++) {
    const cookie = [...jar].map(([k, v]) => k + '=' + v).join('; ');
    r = await fetch(url, { redirect: 'manual', headers: Object.assign({ 'User-Agent': 'Mozilla/5.0 (tracker)' }, cookie ? { Cookie: cookie } : {}) });
    const set = typeof r.headers.getSetCookie === 'function' ? r.headers.getSetCookie() : [];
    set.forEach((c) => { const kv = c.split(';')[0]; const k = kv.indexOf('='); if (k > 0) jar.set(kv.slice(0, k).trim(), kv.slice(k + 1)); });
    const loc = r.headers.get('location');
    if (r.status >= 300 && r.status < 400 && loc) { url = new URL(loc, url).toString(); continue; }
    break;
  }
  return { r, url, buf: Buffer.from(await r.arrayBuffer()) };
}

module.exports = async (req, res) => {
  const src = sourceUrl(req);
  if (src.missing) { res.status(src.status).json({ error: src.missing + ' is not set' }); return; }
  try {
    // An .xlsx is a zip: it starts with "PK". A sign-in page or error is HTML.
    const zip = (b) => b.length > 4 && b[0] === 0x50 && b[1] === 0x4b;
    let r, buf, finalUrl;
    if (src.kind === 'sharepoint') {
      ({ r, buf, url: finalUrl } = await fetchWithCookies(src.url));
      if (!zip(buf) && src.alt) ({ r, buf, url: finalUrl } = await fetchWithCookies(src.alt));
    } else {
      r = await fetch(src.url, { redirect: 'follow' }); buf = Buffer.from(await r.arrayBuffer()); finalUrl = r.url;
    }
    const type = r.headers.get('content-type') || '';
    const isZip = zip(buf);
    if ((!r.ok || !isZip) && src.kind === 'sharepoint' && !src.part && !(req.query && req.query.src) && process.env.SHEET_ID) {
      // OneDrive failed: serve the Google Sheet rather than nothing, and say so.
      const g = await fetch(`https://docs.google.com/spreadsheets/d/${encodeURIComponent(process.env.SHEET_ID)}/export?format=xlsx`, { redirect: 'follow' });
      const gb = Buffer.from(await g.arrayBuffer());
      if (g.ok && zip(gb)) {
        res.setHeader('Cache-Control', 'public, s-maxage=60, stale-while-revalidate=300');
        res.setHeader('X-Source', 'google'); res.setHeader('X-Source-Note', 'OneDrive was not reachable (HTTP ' + r.status + '), so this is the Google Sheet copy.');
        res.setHeader('Content-Type', XLSX_TYPE); res.status(200).send(gb); return;
      }
    }
    if (!r.ok || !isZip) {
      res.status(502).json({
        error: src.kind === 'sharepoint'
          ? 'OneDrive file not reachable. It must be shared as "Anyone with the link can view" (not only people in Gulf).'
          : 'Google Sheet not reachable. Is it shared as "anyone with the link can view"?',
        status: r.status, contentType: type, finalHost: (() => { try { return new URL(finalUrl).host; } catch (e) { return ''; } })(), finalPath: (() => { try { return new URL(finalUrl).pathname.split('/').slice(0, 4).join('/'); } catch (e) { return ''; } })(),
      });
      return;
    }
    res.setHeader('Cache-Control', 'public, s-maxage=60, stale-while-revalidate=300');
    res.setHeader('X-Fetched-At', new Date().toISOString());
    res.setHeader('X-Source', src.kind);
    res.setHeader('Access-Control-Expose-Headers', 'X-Source, X-Source-Note, X-Fetched-At');
    if (req.query && req.query.b64) { res.setHeader('Content-Type', 'text/plain'); res.status(200).send(buf.toString('base64')); return; }
    res.setHeader('Content-Type', XLSX_TYPE);
    res.status(200).send(buf);
  } catch (e) {
    res.status(502).json({ error: 'Fetch failed: ' + e.message });
  }
};
