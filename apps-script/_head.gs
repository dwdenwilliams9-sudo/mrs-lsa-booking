/**
 * LSA Bookings – server (Google Apps Script, attached to the private Google Sheet).
 * The app on GitHub Pages sends requests here. Nothing is returned without a valid access code.
 * Tabs: Actual Data RSVP (all people and bookings), Teams and Codes, Reserved Seats, Audit Trail, Administrators, Settings.
 * This file is built from core.js (the booking rules) and _head.gs (the sheet storage).
 */
const TZ = 'Africa/Johannesburg', T_P = 'Actual Data RSVP', T_G = 'Teams and Codes', T_B = 'Reserved Seats', T_A = 'Audit Trail', T_M = 'Administrators', T_S = 'Settings';
const H_G = ['Team ID', 'Access Code', 'Type (R, S or G)', 'Captain Number', 'Team / Mine', 'Station', 'Region', 'Event ID', 'Attendee Limit', 'Status', 'Booking Reference', 'Booked At', 'Booked By', 'Contact Person ID', 'Order', 'Unbooked Seats'];
const H_B = ['Event ID', 'Table', 'Seat', 'Reserved For'], H_A = ['Date and Time', 'Person', 'Role', 'Action', 'Team / Mine', 'Event', 'Reference', 'Details'], H_M = ['Name', 'Email', 'Access Code', 'Active', 'Rights'], H_S = ['Key', 'Value'];
const FIRST = 4;   // first data row on the RSVP tab: rows 1 to 3 are the headings, as in the original workbook

function onOpen() { SpreadsheetApp.getUi().createMenu('LSA Bookings').addItem('Set up / repair the tabs', 'setup').addToUi(); }
/** Run once from the Apps Script editor. Safe to run again: it never clears data. */
function setup() {
  // A script opened from the Sheet finds it by itself. A stand-alone script needs a first line: const MY_SHEET_ID = 'the ID from the address of the Sheet';
  const b = typeof MY_SHEET_ID === 'string' ? SpreadsheetApp.openById(MY_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); PropertiesService.getScriptProperties().setProperty('SHEET_ID', b.getId()); b.setSpreadsheetTimeZone(TZ);
  const mk = function (n, h, row) { let s = b.getSheetByName(n); if (!s) s = b.insertSheet(n); if (s.getMaxColumns() < h.length) s.insertColumnsAfter(s.getMaxColumns(), h.length - s.getMaxColumns()); s.getRange(row, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#c8102e').setFontColor('#ffffff').setWrap(true); s.setFrozenRows(row); return s; };
  const p = mk(T_P, LSA.COLS, 3); p.getRange(1, 1).setValue('Long Service Awards Data Sheet - kept by the LSA Bookings app').setFontWeight('bold').setFontSize(14); textCols(p);
  mk(T_G, H_G, 1).getRange('A:P').setNumberFormat('@'); mk(T_B, H_B, 1); mk(T_A, H_A, 1).getRange('A:H').setNumberFormat('@'); mk(T_S, H_S, 1).getRange('A:B').setNumberFormat('@');
  const m = mk(T_M, H_M, 1); m.getRange('A:E').setNumberFormat('@');
  const env = envNow(), S = LSA.newState();
  const now = readAdmins(b), used = {}; now.concat(rowsOf(b.getSheetByName(T_G), 2, 2).map(function (r) { return { code: r[1] }; })).forEach(function (a) { used[a.code] = 1; });
  S.meta.admins.forEach(function (a) { if (!now.some(function (x) { return LSA.key(x.name) === LSA.key(a.name); })) { a.code = LSA.newCode(S, 'M', env, used); now.push(a); } });   // adds anyone missing, changes nobody
  saveAdmins(m, { admins: now }); CacheService.getScriptCache().remove('st_n');
  if (b.getSheetByName(T_S).getLastRow() < 2) saveMeta(b, S.meta, true);
  const d = b.getSheetByName('Sheet1'); if (d && d.getLastRow() === 0 && b.getSheets().length > 1) b.deleteSheet(d);
  return 'Set-up complete. The administrators and their access codes are on the Administrators tab.';
}
function textCols(p) { [[1, 9], [40, 2], [53, LSA.COLS.length - 52]].forEach(function (c) { p.getRange(FIRST, c[0], p.getMaxRows() - FIRST + 1, c[1]).setNumberFormat('@'); }); }

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out({ ok: true, app: 'LSA Bookings' }); }
/** The page behind the QR code. No access code: it gives a name, team, event and table only, for confirmed bookings, and slows down anyone who asks too much. */
function findTable(req, cache) {
  const d = 'q' + String(req.dev || 'none').replace(/[^\w-]/g, '').slice(0, 50), m = 'qa' + Math.floor(Date.now() / 60000), a = Number(cache.get(d)) || 0, all = Number(cache.get(m)) || 0;
  if (a >= 80 || all >= 500) return out({ ok: false, code: 'WAIT', error: 'Many people are searching at this moment. Please wait a minute and try again, or ask the MRS staff.' });
  cache.put(d, String(a + 1), 600); cache.put(m, String(all + 1), 120);
  try { return out({ ok: true, data: LSA.find(loadState(SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')), false), String(req.q || '').slice(0, 80), envNow().today, String(req.ev || '').slice(0, 12)) }); } catch (x) { return out({ ok: false, code: '', error: 'The search did not work. Please try again.' }); }
}
function envNow() { const d = new Date(); return { now: Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss'), today: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), rnd: rnd, ms: d.getTime() }; }
let pool = []; function rnd() { if (!pool.length) { const h = Utilities.getUuid().replace(/-/g, ''); pool = [parseInt(h.slice(0, 8), 16), parseInt(h.slice(24, 32), 16)]; } return pool.pop() / 4294967296; }

function doPost(e) {
  const cache = CacheService.getScriptCache(); let req = {};
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'Unknown request.' }); }
  if (req.fn === 'find') return findTable(req, cache);
  const dev = 'f' + String(req.dev || 'none').replace(/[^\w-]/g, '').slice(0, 50), bad = Number(cache.get(dev)) || 0, all = Number(cache.get('fails')) || 0;
  if (bad >= 8) return out({ ok: false, code: 'LOCK', error: 'Too many wrong access codes from this device. Please wait 15 minutes, or contact admin@minesrescue.co.za or phone +27 82 555 5911.' });
  if (all > 60) Utilities.sleep(3000);   // slows down anyone trying many codes
  const reads = { login: 1, refresh: 1, audit: 1, note: 1 }, write = !reads[req.fn]; let lock = null;
  try {
    if (write) { lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return out({ ok: false, code: 'BUSY', error: 'Many people are booking at this moment. Nothing was changed. Please try again.' }); }
    const b = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')), S = loadState(b, write && req.fn !== 'hold' && req.fn !== 'logout'), env = envNow(); S.holds = JSON.parse(cache.get('holds') || '{}');
    const res = LSA.handle(S, { code: req.code, fn: req.fn === 'audit' ? 'refresh' : req.fn, args: req.args }, env); let mail = null;
    commit(b, S, res.ch); if (res.ch.holds) cache.put('holds', JSON.stringify(S.holds), 1200); if (lock) { SpreadsheetApp.flush(); lock.releaseLock(); lock = null; }
    if (res.mail) mail = sendMail(b, S, res.mail, env);
    if (req.fn === 'audit') { if (res.view.role !== 'admin') throw new Error('Unknown request.'); res.out = readAudit(b); }
    return out({ ok: true, data: { view: res.view, out: res.out, mail: mail } });
  } catch (x) {
    if (x.code === 'AUTH') { cache.put(dev, String(bad + 1), 900); cache.put('fails', String(all + 1), 900); }
    return out({ ok: false, code: x.code || '', error: String(x && x.message || x).replace(/^(Exception|Error):\s*/, '') });
  } finally { if (lock) lock.releaseLock(); }
}

function rowsOf(s, first, n) { const l = s.getLastRow(); return l < first ? [] : s.getRange(first, 1, l - first + 1, n).getValues(); }
/** Reading is served from a short-lived copy, so that logging in stays quick; every change reads the sheet itself. */
function loadState(b, fresh) {
  const c = CacheService.getScriptCache(), gen = c.get('gen');
  if (!fresh) { const n = Number(c.get('st_n')); if (n) { const k = []; for (let i = 0; i < n; i++) k.push('st_' + c.get('st_v') + '_' + i); const p = c.getAll(k); if (k.every(function (x) { return p[x]; })) return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(k.map(function (x) { return p[x]; }).join('')), 'application/x-gzip')).getDataAsString()); } }
  const S = { meta: null, groups: [], blocks: {} }; rowsOf(b.getSheetByName(T_S), 2, 2).forEach(function (r) { if (r[0] === 'meta') S.meta = JSON.parse(String(r[1])); }); if (!S.meta) throw new Error('The database is not set up yet.');
  if (S.meta.listsApart) { S.meta.lists = { stations: [], regions: [], teams: [], occ: LSA.OCC }; const j = rowsOf(b.getSheetByName(T_S), 2, 2).filter(function (r) { return String(r[0]).indexOf('lists') === 0; }).map(function (r) { return String(r[1]).slice(1); }).join(''); if (j) S.meta.lists = JSON.parse(j); }
  S.meta.admins = readAdmins(b);
  const G = {}; rowsOf(b.getSheetByName(T_G), 2, H_G.length).forEach(function (r, i) { if (!r[0]) return; const v = r.map(function (x) { return String(x); }), g = { id: v[0], code: v[1], type: v[2], n: Number(v[3]) || 1, team: v[4], st: v[5], rg: v[6], ev: v[7], limit: Number(v[8]) || 0, status: v[9] || 'open', ref: v[10], at: v[11], by: v[12], lead: v[13], o: Number(v[14]) || 0, shut: v[15] === 'Blocked', people: [] }; G[g.id] = g; S.groups.push(g); });
  rowsOf(b.getSheetByName(T_P), FIRST, LSA.COLS.length).forEach(function (r, i) { const x = LSA.fromRow(r); if (x.gid && G[x.gid] && x.p.id) G[x.gid].people.push(x.p); });
  rowsOf(b.getSheetByName(T_B), 2, 4).forEach(function (r) { if (r[0]) { const e = S.blocks[r[0]] = S.blocks[r[0]] || {}; (e[r[1]] = e[r[1]] || {})[r[2]] = String(r[3]); } });
  if (!fresh && c.get('gen') === gen) stash(S); return S;   // not when somebody saved while this was being read
}
function stash(S) { try { const c = CacheService.getScriptCache(), z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(S), 'text/plain')).getBytes()), v = Utilities.getUuid().slice(0, 8), o = {}; let n = 0; for (let i = 0; i < z.length; i += 95000) o['st_' + v + '_' + n++] = z.slice(i, i + 95000); c.putAll(o, 300); c.put('st_v', v, 300); c.put('st_n', String(n), 300); } catch (e) { CacheService.getScriptCache().remove('st_n'); } }
const plain = function (v) { return typeof v === 'string' && /^[=+@-]/.test(v) ? "'" + v : v; };
function put(s, row, vals) { if (!vals.length) return; const need = row + vals.length - 1; if (s.getMaxRows() < need) { s.insertRowsAfter(s.getMaxRows(), need - s.getMaxRows() + 50); if (s.getName() === T_P) textCols(s); else s.getRange(1, 1, s.getMaxRows(), vals[0].length).setNumberFormat('@'); } s.getRange(row, 1, vals.length, vals[0].length).setValues(vals.map(function (r) { return r.map(plain); })); }
const gRow = function (g) { return [g.id, g.code, g.type, g.n || 1, g.team, g.st, g.rg, g.ev, g.limit || '', g.status, g.ref, g.at, g.by, g.lead, g.o || '', g.shut ? 'Blocked' : '']; };
function readAdmins(b) { return rowsOf(b.getSheetByName(T_M), 2, 5).filter(function (r) { return r[0]; }).map(function (r) { return { name: String(r[0]), email: String(r[1]), code: String(r[2]).toUpperCase(), active: !/^(no|false)$/i.test(String(r[3])), view: /view/i.test(String(r[4])) }; }); }
function saveAdmins(s, meta) { const v = meta.admins.map(function (a) { return [a.name, a.email, a.code, a.active ? 'Yes' : 'No', a.view ? 'Viewing only' : 'Full access']; }); s.getRange(1, 5).setValue('Rights'); if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 5).clearContent(); put(s, 2, v); }
function saveMeta(b, meta, first) {
  const s = b.getSheetByName(T_S), m = JSON.parse(JSON.stringify(meta)), L = JSON.stringify(m.lists); delete m.admins; delete m.lists; m.listsApart = true; const v = [['meta', JSON.stringify(m)]]; for (let i = 0; i * 40000 < L.length; i++) v.push(['lists' + i, '~' + L.slice(i * 40000, (i + 1) * 40000)]);
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).clearContent(); put(s, 2, v); if (!first) saveAdmins(b.getSheetByName(T_M), meta);
}
function commit(b, S, ch) {
  const ids = Object.keys(ch.g); let touched = false;
  if (ch.meta) { saveMeta(b, S.meta); touched = true; }
  if (ids.length || ch.gone.length) {
    touched = true; const sg = b.getSheetByName(T_G), sp = b.getSheetByName(T_P), gl = {}, pl = {}; rowsOf(sg, 2, 1).forEach(function (r, i) { gl[r[0]] = i + 2; });
    const l = sp.getLastRow(), n = LSA.COLS.length, pid = LSA.COLS.indexOf('Person ID'); if (l >= FIRST) sp.getRange(FIRST, pid + 1, l - FIRST + 1, 1).getValues().forEach(function (r, i) { if (r[0]) pl[r[0]] = FIRST + i; });
    const by = {}; S.groups.forEach(function (g) { by[g.id] = g; }); let live = 0; S.groups.forEach(function (g) { live += g.people.length; });
    const upd = [], add = []; ids.forEach(function (id) { const g = by[id]; if (g) g.people.forEach(function (p) { (pl[p.id] ? upd : add).push([pl[p.id], LSA.toRow(S, g, p)]); }); });
    if (upd.length > 80 || ch.gone.length || Object.keys(pl).length + add.length !== live) {   // many changes, or someone was removed: write both tabs again in one go
      const all = [], gs = []; S.groups.forEach(function (g) { gs.push(gRow(g)); g.people.forEach(function (p) { all.push(LSA.toRow(S, g, p)); }); }); put(sp, FIRST, all); const ex = l - FIRST + 1 - all.length; if (ex > 0) sp.getRange(FIRST + all.length, 1, ex, n).clearContent(); const gl0 = sg.getLastRow() - 1 - gs.length; put(sg, 2, gs); if (gl0 > 0) sg.getRange(2 + gs.length, 1, gl0, H_G.length).clearContent();
    } else {
      upd.sort(function (x, y) { return x[0] - y[0]; }); for (let i = 0; i < upd.length;) { let j = i + 1; while (j < upd.length && upd[j][0] === upd[j - 1][0] + 1) j++; put(sp, upd[i][0], upd.slice(i, j).map(function (x) { return x[1]; })); i = j; }
      if (add.length) put(sp, Math.max(FIRST, l + 1), add.map(function (x) { return x[1]; })); const ga = []; ids.forEach(function (id) { const g = by[id]; if (!g) return; if (gl[id]) put(sg, gl[id], [gRow(g)]); else ga.push(gRow(g)); }); if (ga.length) put(sg, sg.getLastRow() + 1, ga);
    }
  }
  if (Object.keys(ch.blocks).length) { touched = true; const s = b.getSheetByName(T_B), v = []; Object.keys(S.blocks).forEach(function (e) { Object.keys(S.blocks[e]).forEach(function (t) { Object.keys(S.blocks[e][t]).forEach(function (q) { v.push([e, Number(t), Number(q), S.blocks[e][t][q]]); }); }); }); if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 4).clearContent(); put(s, 2, v); }
  if (touched) { const c = CacheService.getScriptCache(); c.put('gen', Utilities.getUuid(), 21600); c.remove('st_n'); }
  addAudit(b, ch.audit);
}
/** appendRow is safe when several people write at the same moment */
function addAudit(b, a) { const s = b.getSheetByName(T_A); a.forEach(function (x) { s.appendRow([x.at, x.who, x.role, x.act, x.team, x.ev, x.ref, x.det].map(function (v) { return plain(v); })); }); }
function readAudit(b) { const s = b.getSheetByName(T_A), l = s.getLastRow(), n = Math.min(4000, l - 1); return n < 1 ? [] : s.getRange(l - n + 1, 1, n, 8).getValues().reverse().map(function (r) { const at = r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm:ss') : String(r[0]); return { at: at, who: String(r[1]), role: String(r[2]), act: String(r[3]), team: String(r[4]), ev: String(r[5]), ref: String(r[6]), det: String(r[7]) }; }); }
function sendMail(b, S, m, env) {
  let sent = false, det = 'No email address on the booking'; if (m.to) { try { MailApp.sendEmail({ to: m.to, subject: m.subject, body: m.body, htmlBody: '<div style="font:15px/1.5 Arial,sans-serif;color:#1a1a1a">' + m.body.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>') + '<br><br><a href="' + LSA.findUrl(m.g.ev) + '"><img src="' + LSA.qrUrl(m.g.ev) + '" width="220" alt="QR code: find my table"></a><br><b>' + 'Only for ' + LSA.longDay(LSA.evOf(S, m.g.ev).date) + ' (' + LSA.evOf(S, m.g.ev).name + ')</b></div>', name: 'Mines Rescue Services', replyTo: S.meta.contact }); sent = true; det = 'To ' + m.to; } catch (x) { det = 'Could not be sent to ' + m.to + ': ' + String(x.message || x).slice(0, 200); } }
  addAudit(b, [{ at: env.now, who: m.who, role: m.role, act: sent ? 'Confirmation email sent' : 'Confirmation email not sent', team: LSA.groupName(m.g), ev: LSA.evOf(S, m.g.ev).name, ref: m.g.ref, det: det }]); return { to: m.to, sent: sent };
}
/** Run once from the editor (choose testMail) to give permission for confirmation emails and to test them. */
function testMail() { MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: 'LSA Bookings: test', body: 'Confirmation emails work.' }); }

/* ===================== booking rules (core.js) ===================== */
