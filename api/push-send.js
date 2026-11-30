const webpush = require('web-push');
module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(204).end();
  if (req.method !== 'POST') return res.status(405).json({ ok: false });
  let b = {};
  try { b = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {}); } catch (e) {}
  let ok = !!process.env.ADMIN_KEY && b.key === process.env.ADMIN_KEY;
  if (!ok && b.pw) {
    try {
      const r = await fetch(process.env.STORE_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ action: 'chk', key: process.env.STORE_KEY, pw: String(b.pw) }), redirect: 'follow' });
      ok = !!(await r.json()).ok;
    } catch (e) {}
  }
  if (!ok) return res.status(401).json({ ok: false, error: 'auth' });
  const title = String(b.title || 'منصة النجم').slice(0, 80);
  const body = String(b.body || '').slice(0, 300);
  if (!b.test && !body.trim()) return res.status(400).json({ ok: false, error: 'empty' });
  webpush.setVapidDetails('mailto:ezzat.alnajm@gmail.com', process.env.VAPID_PUBLIC, process.env.VAPID_PRIVATE);
  const storeUrl = process.env.STORE_URL + '?action=list&key=' + encodeURIComponent(process.env.STORE_KEY);
  const subs = (await (await fetch(storeUrl, { redirect: 'follow' })).json()).subs || [];
  const payload = JSON.stringify({ title, body, url: '/' });
  let sent = 0; const gone = [];
  await Promise.all(subs.map(async s => {
    if (b.test && !s.test) return;
    try { await webpush.sendNotification(JSON.parse(s.sub), payload, { TTL: 86400, urgency: 'high' }); sent++; }
    catch (e) { if (e.statusCode === 404 || e.statusCode === 410) gone.push(s.id); }
  }));
  if (gone.length) await fetch(process.env.STORE_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ action: 'del', key: process.env.STORE_KEY, ids: gone }) });
  if (!b.test && sent > 0) { try { await fetch(process.env.STORE_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ action: 'log', key: process.env.STORE_KEY, ts: Date.now(), title, body }), redirect: 'follow' }); } catch (e) {} }
  res.status(200).json({ ok: true, total: subs.length, sent, removed: gone.length });
};
