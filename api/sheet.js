// Fetches the live Google Sheet as .xlsx and hands it to the browser.
// The sheet must be shared as "Anyone with the link can view".
// SHEET_ID is set in the Vercel project's environment variables.
module.exports = async (req, res) => {
  const id = process.env.SHEET_ID;
  if (!id) { res.status(500).json({ error: 'SHEET_ID is not set' }); return; }
  try {
    const r = await fetch(`https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx`, { redirect: 'follow' });
    const type = r.headers.get('content-type') || '';
    if (!r.ok || type.includes('text/html')) {
      res.status(502).json({ error: 'Google Sheet not reachable. Is it shared as "anyone with the link can view"?', status: r.status });
      return;
    }
    const buf = Buffer.from(await r.arrayBuffer());
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Cache-Control', 'public, s-maxage=60, stale-while-revalidate=300');
    res.setHeader('X-Fetched-At', new Date().toISOString());
    res.status(200).send(buf);
  } catch (e) {
    res.status(502).json({ error: 'Fetch failed: ' + e.message });
  }
};
