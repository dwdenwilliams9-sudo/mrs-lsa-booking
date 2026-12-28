/* Where the bookings are kept. The GitHub app talks to the Google Sheet server; the Claude copy shows the same Sheet, for viewing only. */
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
  /* The Claude copy shows the same Google Sheet, read with the viewer's own Google Sheets connection. It never writes: bookings are made in one place only. */
  const cf = window.LSA_CONFIG || {}; let mcp;
  async function tab(range) { let r; try { r = await mcp.callTool('Google Sheets', 'get_values', { spreadsheetId: cf.sheetId, range }); } catch (e) { throw err('The live database could not be read: ' + (e.message || e.code || e) + '. Check that Google Sheets is connected in Claude, then try again.', 'NET'); } let p = r.payload; if (typeof p === 'string') p = JSON.parse(p); if (!p && r.content) p = JSON.parse(r.content.find(c => c.type === 'text').text); return (p && p.values) || []; }
  const pad = (r, n) => Array.from({ length: n }, (_, i) => r[i] == null ? '' : r[i]);
  async function own(code, fn) {
    if (!mcp) { mcp = await Promise.race([window.claude.use('mcp'), new Promise(ok => setTimeout(() => ok(null), 60000))]); if (!mcp) throw err('This page could not reach your Google Sheets connection. Connect Google Sheets in Claude and reload the page.', 'NET'); }
    if (fn === 'audit') { const a = await tab("'Audit Trail'!A2:H"); return { view: view(), out: a.slice(-4000).reverse().map(r => { const v = pad(r, 8); return { at: v[0], who: v[1], role: v[2], act: v[3], team: v[4], ev: v[5], ref: v[6], det: v[7] }; }) }; }
    if (fn !== 'refresh') { if (fn === 'note' || fn === 'logout') return { view: view(), out: null }; throw err('Bookings and changes are made in the live app: ' + cf.live, 'VIEW'); }
    const [set, gs, bl, ad] = await Promise.all([tab("'Settings'!A2:B"), tab("'Teams and Codes'!A2:P"), tab("'Reserved Seats'!A2:D"), tab("'Administrators'!A2:E")]), G = {}, T = { meta: null, groups: [], blocks: {} };
    const m = set.find(r => r[0] === 'meta'); if (!m) throw err('The live database is not set up yet.', 'SETUP'); T.meta = JSON.parse(m[1]); const j = set.filter(r => String(r[0]).startsWith('lists')).map(r => String(r[1]).slice(1)).join(''); T.meta.lists = j ? JSON.parse(j) : { stations: [], regions: [], teams: [], occ: LSA.OCC };
    T.meta.admins = ad.filter(r => r[0]).map(r => { const v = pad(r, 5); return { name: v[0], email: v[1], code: '', active: !/^(no|false)$/i.test(v[3]), view: /view/i.test(v[4]) }; });
    gs.forEach(r => { if (!r[0]) return; const v = pad(r, 16).map(String), g = { id: v[0], code: '', type: v[2], n: Number(v[3]) || 1, team: v[4], st: v[5], rg: v[6], ev: v[7], limit: Number(v[8]) || 0, status: v[9] || 'open', ref: v[10], at: v[11], by: v[12], lead: v[13], o: Number(v[14]) || 0, shut: v[15] === 'Blocked', people: [] }; G[g.id] = g; T.groups.push(g); });
    for (let n = 4, k = 500; ; n += k) { const rows = await tab("'Actual Data RSVP'!A" + n + ':BR' + (n + k - 1)); rows.forEach(r => { const x = LSA.fromRow(pad(r, LSA.COLS.length)); if (x.gid && G[x.gid] && x.p.id) G[x.gid].people.push(x.p); }); if (rows.length < k) break; }
    bl.forEach(r => { if (r[0]) { const e = T.blocks[r[0]] = T.blocks[r[0]] || {}; (e[r[1]] = e[r[1]] || {})[r[2]] = String(r[3] || 'Reserved'); } });
    S = T; read = new Date().toLocaleTimeString('en-ZA', { hour: '2-digit', minute: '2-digit' }); return { view: view(), out: null };
  }
  let S = null, read = ''; const view = () => ({ role: 'admin', me: 'MRS live view', viewer: true, read, state: S });
  let busy = Promise.resolve(); const call = (code, fn, args) => { if (!inClaude) return sheet(code, fn, args || {}); const p = busy.then(() => own(code, fn)); busy = p.catch(() => {}); return p; };
  return { call, inClaude, ready: inClaude || !!url, live: cf.live || '' };
})();
