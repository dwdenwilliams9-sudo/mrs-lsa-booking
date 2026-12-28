/* Where the bookings are kept. The GitHub app talks to the Google Sheet server; the Claude copy keeps its own private database. */
const Back = (() => {
  const inClaude = !!(window.claude && window.claude.use), url = (window.LSA_CONFIG || {}).apiUrl || '';
  let dev = ''; try { dev = localStorage.getItem('lsa-dev') || ''; if (!dev) { dev = crypto.randomUUID(); localStorage.setItem('lsa-dev', dev); } } catch (e) { dev = 'x' + Math.random(); }
  const err = (m, c) => { const e = new Error(m); e.code = c; return e; };
  async function sheet(code, fn, args) {
    if (!url) throw err('This app is not connected to the MRS booking database yet. Please contact admin@minesrescue.co.za.', 'SETUP');
    let r; const ac = new AbortController(), t = setTimeout(() => ac.abort(), 90000);
    try { r = await fetch(url, { method: 'POST', body: JSON.stringify({ code, fn, args, dev }), signal: ac.signal, redirect: 'follow' }); r = await r.json(); } catch (e) { throw err('The booking database could not be reached. Check your internet connection and try again. Nothing was confirmed on this screen.', 'NET'); } finally { clearTimeout(t); }
    if (!r.ok) throw err(r.error, r.code); return r.data;
  }
  /* Claude copy */
  let db, S, busy = Promise.resolve(); const N = 32, shard = id => { let h = 0; for (const c of id) h = (h * 31 + c.charCodeAt(0)) % 9973; return 's' + String(h % N).padStart(2, '0'); };
  async function open() { if (db) return; const p = window.claude.use('db'); db = await Promise.race([p, new Promise(ok => setTimeout(() => ok(null), 60000))]); if (!db) throw err('The database of this Claude copy could not be opened. Reload the page and sign in to Claude.', 'NET'); }
  async function loadS() {
    await open(); const [m, g, b] = await Promise.all([db.doc('meta/main').get(), db.collection('teams').limit(100).get(), db.collection('blocks').limit(100).get()]);
    if (!m.exists) throw err('The booking database is empty.', 'SETUP');
    S = { meta: JSON.parse(m.data().j), groups: [], blocks: {} }; g.docs.forEach(d => S.groups.push(...JSON.parse(d.data().j))); b.docs.forEach(d => { S.blocks[d.id] = JSON.parse(d.data().j); });
    const o = {}; S.meta.events.forEach((e, i) => { o[e.id] = i; }); S.groups.sort((a, b) => (a.o || 1e9) - (b.o || 1e9) || (o[a.ev] - o[b.ev]));
  }
  const now = () => { const d = new Date(); return LSA.today() + ' ' + String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') + ':' + String(d.getSeconds()).padStart(2, '0'); };
  const rnd = () => crypto.getRandomValues(new Uint32Array(1))[0] / 4294967296;
  async function own(code, fn, args) {
    await loadS(); const n = now(), res = LSA.handle(S, { code, fn: fn === 'audit' ? 'refresh' : fn, args }, { now: n, today: LSA.today(), rnd }), ch = res.ch, sh = new Set([...Object.keys(ch.g), ...ch.gone].map(shard));
    for (const k of sh) await db.doc('teams/' + k).set({ j: JSON.stringify(S.groups.filter(g => shard(g.id) === k)) });
    for (const e of Object.keys(ch.blocks)) await db.doc('blocks/' + e).set({ j: JSON.stringify(S.blocks[e] || {}) });
    if (ch.meta) await db.doc('meta/main').set({ j: JSON.stringify(S.meta) });
    if (res.mail) ch.audit.push({ at: n, who: res.mail.who, role: res.mail.role, act: 'Confirmation email not sent', team: LSA.groupName(res.mail.g), ev: LSA.evOf(S, res.mail.g.ev).name, ref: res.mail.g.ref, det: 'The Claude copy cannot send email' });
    if (ch.audit.length) await db.doc('audit/' + n.replace(/\D/g, '') + '-' + Math.floor(rnd() * 1e6)).set({ at: n, j: JSON.stringify(ch.audit) });
    if (fn === 'audit') { if (res.view.role !== 'admin') throw err('Unknown request.'); const q = await db.collection('audit').orderBy('at', 'desc').limit(1000).get(); res.out = q.docs.flatMap(d => JSON.parse(d.data().j).reverse()); }
    return JSON.parse(JSON.stringify({ view: res.view, out: res.out, mail: res.mail ? { to: '', sent: false } : null }));
  }
  const call = (code, fn, args) => { if (!inClaude) return sheet(code, fn, args || {}); const p = busy.then(() => own(code, fn, args || {})); busy = p.catch(() => {}); return p; };
  return { call, inClaude, ready: inClaude || !!url, shard };
})();
