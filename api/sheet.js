// Fetches the live workbook as .xlsx and hands it to the browser.
// Sources (set in the Vercel project's environment variables):
//   SHEET_ID     – Google Sheet id, shared as "Anyone with the link can view"
//   SP_URL       – a OneDrive / SharePoint "Anyone with the link" share link to an .xlsx
//   SOURCE       – "sharepoint" to read SP_URL by default; otherwise the Google Sheet is read
//   OEM_SHEET_ID – separate OEM liability Google Sheet (?part=oem)
// ?src=sp or ?src=google picks a source for one request; ?b64=1 returns the file as base64 text (for checks).
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function sourceUrl(req) {
  const q = req.query || {};
  if (q.part === 'oem') {
    const id = process.env.OEM_SHEET_ID;
    return id ? { kind: 'google', url: `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx` } : { missing: 'OEM_SHEET_ID', status: 404 };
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

module.exports = async (req, res) => {
  const src = sourceUrl(req);
  if (src.missing) { res.status(src.status).json({ error: src.missing + ' is not set' }); return; }
  try {
    // An .xlsx is a zip: it starts with "PK". A sign-in page or error is HTML.
    const zip = (b) => b.length > 4 && b[0] === 0x50 && b[1] === 0x4b;
    let r = await fetch(src.url, { redirect: 'follow' });
    let buf = Buffer.from(await r.arrayBuffer());
    if (!zip(buf) && src.alt) { r = await fetch(src.alt, { redirect: 'follow' }); buf = Buffer.from(await r.arrayBuffer()); }
    const type = r.headers.get('content-type') || '';
    const isZip = zip(buf);
    if (!r.ok || !isZip) {
      res.status(502).json({
        error: src.kind === 'sharepoint'
          ? 'OneDrive file not reachable. It must be shared as "Anyone with the link can view" (not only people in Gulf).'
          : 'Google Sheet not reachable. Is it shared as "anyone with the link can view"?',
        status: r.status, contentType: type, finalHost: (() => { try { return new URL(r.url).host; } catch (e) { return ''; } })(),
      });
      return;
    }
    res.setHeader('Cache-Control', 'public, s-maxage=60, stale-while-revalidate=300');
    res.setHeader('X-Fetched-At', new Date().toISOString());
    res.setHeader('X-Source', src.kind);
    if (req.query && req.query.b64) { res.setHeader('Content-Type', 'text/plain'); res.status(200).send(buf.toString('base64')); return; }
    res.setHeader('Content-Type', XLSX_TYPE);
    res.status(200).send(buf);
  } catch (e) {
    res.status(502).json({ error: 'Fetch failed: ' + e.message });
  }
};
