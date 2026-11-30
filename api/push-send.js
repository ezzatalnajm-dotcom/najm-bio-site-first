const webpush = require('web-push');
module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(204).end();
  if (req.method !== 'POST') return res.status(405).json({ ok: false });
  const b = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
  if (!process.env.ADMIN_KEY || b.key !== process.env.ADMIN_KEY) return res.status(401).json({ ok: false, error: 'auth' });
  webpush.setVapidDetails('mailto:ezzat.alnajm@gmail.com', process.env.VAPID_PUBLIC, process.env.VAPID_PRIVATE);
  const store = process.env.STORE_URL + '?action=list&key=' + encodeURIComponent(process.env.STORE_KEY);
  const subs = (await (await fetch(store, { redirect: 'follow' })).json()).subs || [];
  const payload = JSON.stringify({ title: b.title || 'منصة النجم', body: b.body || '', url: b.url || '/' });
  const test = !!b.test;
  let sent = 0, gone = [];
  for (const s of subs) {
    if (test && !s.test) continue;
    try { await webpush.sendNotification(JSON.parse(s.sub), payload); sent++; }
    catch (e) { if (e.statusCode === 404 || e.statusCode === 410) gone.push(s.id); }
  }
  if (gone.length) await fetch(process.env.STORE_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ action: 'del', key: process.env.STORE_KEY, ids: gone }) });
  res.status(200).json({ ok: true, total: subs.length, sent, removed: gone.length });
};
