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
/* LSA Bookings – booking engine. The same rules run in the browser (Claude copy) and on the
   Google Sheet server (apps-script/Code.gs is this file plus the sheet storage). No personal data in here. */
var LSA = (function () {
  'use strict';
  const OCC = ['RTM Captain', 'RTM Vice', 'RTM Member', 'SFR Captain', 'SFR Vice', 'SFR Member', 'Proto Manager', 'SFR Manager', 'Liaision', 'GM', 'MNGMNT', 'MRS Staff', 'Old Boys', 'CEO', 'COO', 'CFO', 'MRS Board Members'];
  const DIET = ['None/Normal', 'Vegetarian', 'Vegan', 'Kosher', 'Halal'], dietOk = v => DIET.indexOf(v) >= 0 ? v : DIET[0];   // validation list; the first is the default
  const dietTxt = p => dietOk(p.diet) + (p.partner === 'Yes' ? '; partner: ' + dietOk(p.diet2) : '');
  const AW = ['Proto 5 Yr', 'Proto 10 Yr', 'Proto 15 Yr', 'Proto 20 Yr', 'Proto 25 Yr', 'SFR 5 Yr', 'SFR 10 Yr', 'SFR 15 Yr', 'SFR 20 Yr', 'SFR 25 Yr'];
  const TYPES = { R: 'Proto (RTM)', S: 'SFR', G: 'Management and guests' };
  const TABLES = 100, SEATS = 10;
  /* the one official wording about changes, used on every screen, in the email and on the confirmation */
  const LIMITS = 'Limits apply to your bookings. They can only be amended by your MRS Rescue Station Manager, so please contact him or her.';
  /* POPIA: consent is voluntary, for one stated purpose, informed, and may be withdrawn. The confirmation records it in the audit trail. */
  const POPI = m => ({
    login: 'MRS uses the personal information in this app only to arrange the Long Service Awards 2027: bookings, seating, meals and awards. By continuing, you voluntarily consent to this. You may withdraw your consent at any time: ' + m + '.',
    own: 'I voluntarily consent to MRS using my personal information only to arrange the Long Service Awards 2027. The other people listed, and their partners, were informed and also consent, including to the use of their dietary requirements. Consent may be withdrawn at any time: ' + m + '.',
    admin: 'The people listed, and their partners, were informed and voluntarily consent to MRS using their personal information, including their dietary requirements, only to arrange the Long Service Awards 2027. Consent may be withdrawn at any time: ' + m + '.'
  });
  const RULE = m => 'Only ' + m + ' can then evaluate and effect changes, upon special request and in good time. Bookings cannot be cancelled within 30 days of the event date.';
  const MAIL = 'admin@minesrescue.co.za', TEL = '+27 82 555 5911';
  const ABC = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';   // no I, O, 0 or 1, so a code cannot be misread
  const EVENTS = [
    { id: 'E1', name: 'Event 1 Friday', date: '2027-10-15', host: 'Tumela Valterra Platinum', open: true },
    { id: 'E2', name: 'Event 2 Saturday', date: '2027-10-16', host: 'Modikwa ARM/Valterra', open: true },
    { id: 'E3', name: 'Event 3 Friday', date: '2027-10-29', host: 'Moab Khotsong Harmony', open: true },
    { id: 'E4', name: 'Event 4 Saturday', date: '2027-10-30', host: 'New Denmark Colliery Seriti', open: true }];

  /* ---------- small helpers ---------- */
  const clean = (s, n) => String(s == null ? '' : s).replace(/[\u0000-\u001f<>]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[=@]+/, '').slice(0, n || 80);
  const key = s => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const pkey = (team, n, s) => key(team) + '|' + key(n) + '|' + key(s);
  const fullName = p => (p.name + ' ' + p.sur).trim();
  const yn = v => /^y/i.test(v) ? 'Yes' : /^n/i.test(v) ? 'No' : '';
  const cell = v => { let c = String(v == null ? '' : v).replace(/[\s()\-.]/g, ''); if (!c) return ''; c = c.replace(/^(\+|00)?270(\d{9})$/, '+27$2'); if (/^0\d{9}$/.test(c)) c = '+27' + c.slice(1); else if (/^00\d{9,}$/.test(c)) c = '+' + c.slice(2); else if (/^27\d{9}$/.test(c)) c = '+' + c; else if (/^[6-8]\d{8}$/.test(c)) c = '+27' + c; return c.slice(0, 20); };
  const cellOk = c => /^\+27[1-9]\d{8}$/.test(c) || (/^\+[1-9]\d{8,13}$/.test(c) && !/^\+27/.test(c));
  const local = c => String(c || '').replace(/^\+27(\d{9})$/, '0$1');   // as most people write it: 0716067492
  const phoneMsg = (c, w) => /^[1-9]\d{9}$/.test(c) ? 'A ' + w + ' number of 10 digits must start with a zero, for example 0716067492.' : 'Check the ' + w + ' number. Use 10 digits that start with a zero, for example 0716067492. The format +27716067492 is also accepted.';
  const mailOk = m => /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(m);
  const occFix = o => { const k = key(o); if (!k) return ''; if (k === 'liaison') return 'Liaision'; return OCC.find(x => key(x) === k) || clean(o, 40); };
  const need = p => p.att === 'Yes' ? (p.partner === 'Yes' ? 2 : 1) : 0;
  const gkey = (S, g) => [key(g.team), key(evOf(S, g.ev).name), key(g.rg), g.type, g.n || 1].join('|');
  const evOf = (S, id) => S.meta.events.find(e => e.id === id) || { id, name: id, date: '', host: '' };
  const addDays = (d, n) => { const x = new Date(d + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
  const closeOf = e => e.close || (e.date ? addDays(e.date, -30) : '');
  const isLate = (e, today) => !!e.date && today > addDays(e.date, -30);
  /* a team's own limit (g.limit) counts attendees: members and partners together. The general limits in Settings count members, each with a partner. */
  const limitOf = (S, g) => g.limit || (g.type === 'G' ? 0 : S.groups ? fits(S)[g.ev][g.type] : S.meta.lim[g.type]);
  /* ---------- management of a mine: booked by the captains of that mine ----------
     In the workbook management is listed apart ("Kopanang Management", "Dishaba"). It belongs to every captain of the same mine at the
     same event: the names agree when the team letter or number and words such as Proto, SFR and Management are left out. A person whom a
     captain books moves to the team of that captain (p.from remembers the list), so nobody is booked twice and the team limit counts everyone.
     MRS staff, board members and old boys stay with the administrators. */
  const stem = t => String(t || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\b(accom|proto|rtm|sfr|management|mngmnt|managers?|old boys?|team|captain)\b/g, ' ').replace(/\b([a-f]|\d)\b/g, ' ').replace(/\s+/g, ' ').trim();
  const RSV = 'MRS reserves the right to amend any booking if required.', isMrs = o => /^(MRS Staff|MRS Board Members?)$/i.test(o || ''), MRSBK = 'MRS staff and MRS Board Members are booked by the MRS administrators only.';   // never by captains
  const isMg = p => !/^(MRS Staff|Old Boys|MRS Board Members)$/i.test(p.occ);
  const mineMemo = new WeakMap(), mines = S => { let m = mineMemo.get(S); if (!m || m.n !== S.groups.length) { m = { n: S.groups.length, c: {}, g: {} }; S.groups.forEach(g => { const k = stem(g.team); if (k) { const o = g.type === 'G' ? m.g : m.c; (o[k] = o[k] || []).push(g); } }); mineMemo.set(S, m); } return m; };
  const capsOf = (S, g) => S.groups && g.type === 'G' ? (mines(S).c[stem(g.team)] || []).filter(x => x.ev === g.ev) : [];   // the captains of this management
  const mgOf = (S, g) => S.groups && g.type !== 'G' ? (mines(S).g[stem(g.team)] || []).filter(x => x.ev === g.ev) : [];   // the management of this captain
  const byCaps = (S, g, p) => isMg(p) && capsOf(S, g).length > 0;
  const mgFree = (S, g) => { const o = []; mgOf(S, g).forEach(x => x.people.forEach(p => { if (isMg(p) && !(p.seats || []).length) o.push({ g: x, p }); })); return o; };
  const gFree = (S, g) => { const o = []; S.groups.forEach(x => { if (x.type === 'G' && x !== g && x.ev === g.ev) x.people.forEach(p => { if (!(p.seats || []).length && !p.from) o.push({ g: x, p }); }); }); return o; };   // everybody on the lists of the administrators without a seat
  const mgTaken = (S, g) => { const o = []; if (g.type === 'G') return o; (mines(S).c[stem(g.team)] || []).forEach(x => { if (x.ev === g.ev && x.id !== g.id) x.people.forEach(p => { if (p.from) o.push({ id: p.id, w: fullName(p), occ: p.occ, by: groupName(x), t: tabs(p) }); }); }); mgOf(S, g).forEach(x => x.people.forEach(p => { if (isMg(p) && !p.from && (p.seats || []).length) o.push({ id: p.id, w: fullName(p), occ: p.occ, by: 'an MRS administrator', t: tabs(p) }); })); const hm = {}; mgOf(S, g).forEach(x => { hm[x.id] = 1; }); S.groups.forEach(x => { if (x.type === 'G' && x.ev === g.ev) x.people.forEach(p => { if (p.from && hm[p.from] && isMg(p)) o.push({ id: p.id, w: fullName(p), occ: p.occ, by: 'an MRS administrator', t: tabs(p) }); }); }); return o; };
  const guestExp = (S, g) => g.people.reduce((a, p) => a + (byCaps(S, g, p) ? 0 : p.exp || 0), 0);   // seats expected for the people that administrators book
  /* ---------- the team limits may never add up to more than the venue ----------
     For each event: seats available (1000 less the seats MRS reserved) against what everybody together may book. If the limits in
     Settings are too high for an event, the app uses lower ones there: always one member off the larger of the two, until it fits.
     Teams with a limit of their own, blocked teams, guests and confirmed bookings count as they are. */
  /* An event with a hall of its own (own: true) has no seating layout here yet: nothing can be seated, reserved or opened for it. */
  const NOPLAN = 'The seating and venue layout of this event is not in the app yet, so no seats can be booked or reserved for it. Its lists can already be kept up to date.';
  const ownHall = e => !!(e && e.own), needPlan = (R, ev) => { if (ownHall(evOf(R.S, ev))) throw new Error(NOPLAN); };
  function fitOf(S, ev, set) {
    set = set || S.meta.lim; const o = { cap: TABLES * SEATS, res: 0, guests: 0, nR: 0, nS: 0, set: { R: set.R, S: set.S } }, b = S.blocks[ev] || {}, tm = []; let fix = 0;
    Object.keys(b).forEach(t => Object.keys(b[t]).forEach(s => { if (String(b[t][s]).indexOf(UNB) !== 0) o.res++; })); o.cap -= o.res;
    S.groups.forEach(g => { if (g.ev !== ev) return; const n = seatsOf(g); if (g.type === 'G') { const x = Math.max(n, guestExp(S, g)); o.guests += x; fix += x; return; } o['n' + g.type]++; if (g.shut) fix += n; else if (g.limit) fix += Math.max(n, g.limit); else tm.push([g.type, n]); });
    const sum = l => tm.reduce((a, x) => a + Math.max(x[1], l[x[0]] * 2), fix), use = { R: set.R, S: set.S }; o.want = o.sum = sum(use);
    o.own = ownHall(S.meta.events.find(e => e.id === ev)); while (!o.own && o.sum > o.cap && (use.R > 1 || use.S > 1)) { if (use.R >= use.S) use.R--; else use.S--; o.sum = sum(use); }
    o.R = use.R; o.S = use.S; o.room = o.cap - o.sum; o.ok = o.own || o.room >= 0; o.cut = !o.own && o.want > o.cap; return o;
  }
  const memo = new WeakMap(), fits = S => { let f = memo.get(S); if (!f) { f = {}; S.meta.events.forEach(e => { f[e.id] = fitOf(S, e.id); }); memo.set(S, f); } return f; }, refit = S => { memo.delete(S); return fits(S); };
  /* seats booked by a team; seats it may book (every member plus a partner; guests: as on the RSVP sheet); and what is left of that */
  const seatsOf = g => g.status === 'booked' ? g.people.reduce((a, p) => a + (p.seats || []).length, 0) : 0;
  const seatLim = (S, g) => g.limit || limitOf(S, g) * 2;
  const allowed = (S, g) => Math.max(seatsOf(g), seatLim(S, g) || guestExp(S, g));
  const restOf = (S, g) => allowed(S, g) - seatsOf(g);
  const byAdmin = g => g.people.length > 0 && g.people.every(p => p.src === 'administrator');
  const UNB = 'Unbooked seats, blocked';
  const MORE = 'You can log in again with the same code to book seats for more people of your team, as long as your limit allows it.';
  const captain = g => g.people.find(p => p.id === g.lead) || g.people.find(p => /captain/i.test(p.occ)) || g.people[0];
  const groupName = g => g.team + (g.type === 'G' ? /^mrs (board|staff)|^old boys/i.test(g.team) ? '' : ' (management and guests)' : (g.n || 1) > 1 ? ' (captain ' + g.n + ')' : '');
  const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const holder = p => /await|tbc|tba|unknown|to be |\?|^x+$|vacant/i.test(p.name + ' ' + p.sur);

  function newState() {
    return { meta: { events: EVENTS.map(e => Object.assign({ close: '' }, e)), lim: { R: 9, S: 7 }, contact: MAIL, seq: 1,
      admins: ['Den', 'Bertus', 'Benita', 'Mannas'].map(n => ({ name: n, email: '', code: '', active: true, view: n === 'Mannas' })), lists: { stations: [], regions: [], teams: [], occ: OCC.slice() } }, groups: [], blocks: {} };
  }
  function allCodes(S) { const u = {}; S.groups.forEach(g => { if (g.code) u[g.code] = 1; }); S.meta.admins.forEach(a => { if (a.code) u[a.code] = 1; }); return u; }
  function newCode(S, t, env, used) {
    used = used || allCodes(S);
    for (;;) { let c = t; for (let i = 0; i < 5; i++) c += ABC[Math.floor(env.rnd() * ABC.length)]; if (!used[c] && /\d/.test(c)) { used[c] = 1; return c; } }
  }
  const nextId = (S, p) => p + (S.meta.seq++).toString(36);

  /* ---------- venue plan: 100 round tables of 10, all in front of the stage ----------
     In metres, traced from the venue drawing (its 16 m line gives the scale). The stage is at the bottom with the
     16 m x 4 m dance floor in front of it and a clear passage to the back. Row 1 is on both sides of the dance floor (5 + 5 tables),
     rows 2 to 7 have 15 tables each. The strip behind row 7 (back) stays open: sound equipment in the middle, straight across from the stage, with the buffet on both sides and a passage in front.
     Doors: [x, y, direction it opens, double, kind]; kind 'in' = entrance, 'x' = marked red on the drawing (emergency exit). */
  const VENUE = { box: [-2, -1.6, 85, 66.8], stage: [34.5, 49.1, 11.55, 4.6], floor: [32.3, 45.1, 16, 4], pass: [38.7, 21.1, 3.2, 24], back: [[8.2, 17.5, 27, 2.2], [45.3, 17.5, 24.2, 2.2]], sound: [37.25, 17.4, 6.1, 2.5],
    screens: [[14.5, 51.7, 5.2, 0.9], [24.9, 51.7, 5.2, 0.9], [50.9, 51.7, 5.2, 0.9], [61.3, 51.7, 5.2, 0.9], [35.4, 53.9, 9.7, 0.7]], stairs: [[73.1, 24.6, 3.4, 3.6], [73.1, 43.9, 3.4, 3.7]],
    wall: [[6.15, 13.44], [18.05, 13.54], [18.05, 15.18], [23.49, 15.18], [23.49, 12.82], [24.72, 13.54], [42.97, 13.33], [48.21, 7.9], [50.56, 7.9], [50.56, 0.1], [51.9, 0.1], [51.9, 5.74], [53.13, 4.51], [54.56, 6.05], [68.31, 6.05], [73.44, 11.18], [73.44, 18.36], [76.62, 18.36], [76.62, 56.3], [76.5, 53.85], [75.9, 53.85], [68, 61.23], [53.13, 61.23], [50.67, 63.59], [48.21, 63.59], [43.18, 58.67], [9.85, 58.87], [4.92, 53.85], [4, 54.77], [0, 50.77], [0, 21.23], [6.15, 15.18]],
    hall: [[3.59, 20.72], [7.28, 17.13], [54.67, 17.13], [58.46, 13.33], [65.85, 13.33], [74.87, 22.36], [76.62, 24.1], [76.62, 47.9], [65.95, 58.87], [58.46, 58.87], [54.87, 55.18], [7.28, 55.18], [3.59, 51.38]],
    doors: [[19.18, 15.18, 0, 1, ''], [37.85, 13.44, 180, 1, ''], [26.77, 58.77, 180, 1, ''], [52.31, 62.77, 135, 1, ''], [56.92, 61.23, 180, 1, ''], [59.69, 6.05, 0, 1, ''], [62.87, 6.05, 0, 1, ''], [75.69, 21.74, 135, 1, ''], [33.44, 13.44, 180, 1, ''], [0, 29.85, -90, 1, ''], [0, 32.31, -90, 1, ''], [0, 34.77, -90, 1, ''], [0, 37.33, -90, 1, ''], [0, 39.79, -90, 1, ''], [0, 42.26, -90, 1, ''], [5.95, 14.05, -45, 0, ''], [75.08, 29.33, 90, 0, ''], [75.08, 42.67, 90, 0, ''], [51.18, 0.1, 0, 0, ''], [50.56, 2.26, 90, 0, ''], [50.56, 4.1, 90, 0, ''], [50.56, 5.13, -90, 0, ''], [50.56, 7.18, -90, 0, ''], [24.1, 13.13, 180, 0, 'x'], [34.56, 13.44, 180, 0, 'x'], [0.51, 21.95, 90, 0, 'x'], [0.51, 50.15, 90, 0, 'x'], [23.38, 58.87, 0, 0, 'x'], [39.18, 58.67, 0, 0, 'x'], [44.31, 59.79, 45, 0, 'x'], [52.51, 5.13, 135, 0, 'x'], [76.62, 19.59, 90, 1, 'in'], [76.62, 50.05, 90, 1, 'in'], [76.62, 52.51, 90, 1, 'in'], [76.62, 55.08, 90, 1, 'in']] };
  /* bars, rest rooms and kitchen, as marked on the drawing of 29 December 2026: text, middle x, middle y, box width, box height, colour, on its side, second line */
  VENUE.notes = [['BAR 1', 66.8, 8.6, 5.6, 2, '#ffe94d'], ['BAR 2', -.55, 17.2, 5.6, 2, '#ffe94d', 1], ['BAR 3', -.55, 57.3, 5.6, 2, '#ffe94d', 1], ['BAR 4', 26.6, 62.6, 7.6, 3.4, '#ffe94d', 0, '(Smokers)'], ['BAR 5', 66.9, 1.8, 7.2, 3.4, '#ffe94d', 0, '(Waiters)'], ['REST ROOMS', 43.6, 4.4, 10.4, 2, '#8fe3a0'], ['REST ROOMS', 60.6, 63.6, 10.4, 2, '#8fe3a0'], ['KITCHEN', 58.6, 1.8, 7.6, 2, '#d2d2d2']];
  const notesSvg = k => VENUE.notes.filter(n => !k || !/KITCHEN|BAR 5/.test(n[0])).map(([t, x, y, w, q, c, side, two]) => '<g transform="translate(' + x + ' ' + y + ')' + (side ? ' rotate(-90)' : '') + (k ? ' scale(' + k + ')' : '') + '"><rect x="' + -w / 2 + '" y="' + -q / 2 + '" width="' + w + '" height="' + q + '" rx=".3" fill="' + c + '"/><text text-anchor="middle" font-size="1.45" font-weight="700" fill="#1a1a1a"><tspan x="0" y="' + (two ? -.2 : .5) + '">' + t + '</tspan>' + (two ? '<tspan x="0" y="1.2" font-size="1.2">' + two + '</tspan>' : '') + '</text></g>').join('');
  const ROW1 = 46.8, PITCH = 3.95;
  const PLAN = (function () {
    const out = []; let n = 0;
    for (let r = 0; r < 7; r++) { const y = ROW1 - PITCH * r, xs = []; for (let k = r ? 0 : 2; k < 7; k++) { const d = 3.7 + 4.1 * k; xs.push(40.3 - d, 40.3 + d); } if (r) xs.push(40.3 - 3.7 - 4.1 * 7);
      xs.sort((a, b) => a - b).forEach(x => out.push({ n: ++n, x: Math.round(x * 100) / 100, y: Math.round(y * 100) / 100 })); }
    return out;
  })();

  /* ---------- find my table: walking route from an entrance ----------
     People walk in the side aisle (x 72), in the centre passage and between the rows. Alley g is between row g and row g + 1. */
  const FIND = 'https://dwdenwilliams9-sudo.github.io/mrs-lsa-booking/find.html', ENTER = [{ n: 'the entrance next to the stage', x: 76.6, y: 52.5 }, { n: 'the entrance at the back of the hall', x: 76.6, y: 19.6 }];
  function route(t, en) {
    const T = PLAN[t - 1], E = ENTER[en], row = Math.round((ROW1 - T.y) / PITCH), R = 72, P = 40.3, gy = g => ROW1 - PITCH * g + PITCH / 2, left = T.x < P, gs = [row, row + 1].filter(g => g <= 6 && (g || !left)), wt = g => g ? 1.3 : 1; let best = null;
    const tr = (pts, cost, h, g) => { if (!best || cost < best.cost) best = { pts, cost, h, g }; };
    gs.forEach(g => { if (!left) tr([[E.x, E.y], [R, E.y], [R, gy(g)], [T.x, gy(g)]], Math.abs(E.y - gy(g)) + (R - T.x) * wt(g), g, g); else for (let h = 1; h <= 6; h++) tr([[E.x, E.y], [R, E.y], [R, gy(h)], [P, gy(h)], [P, gy(g)], [T.x, gy(g)]], Math.abs(E.y - gy(h)) + (R - P) * wt(h) + Math.abs(gy(h) - gy(g)) + (P - T.x) * wt(g), h, g); });
    const p = []; best.pts.concat([[T.x, T.y + (gy(best.g) > T.y ? 1.2 : -1.2)]]).forEach(q => { const a = p[p.length - 1], b = p[p.length - 2]; if (a && Math.abs(a[0] - q[0]) + Math.abs(a[1] - q[1]) < .05) return; if (b && ((a[0] === b[0] && a[0] === q[0]) || (a[1] === b[1] && a[1] === q[1]))) p[p.length - 1] = q; else p.push(q); });
    const side = PLAN.filter(o => o.y === T.y && (o.x < P) === left).sort((a, b) => Math.abs(a.x - P) - Math.abs(b.x - P)), nth = side.findIndex(o => o.n === t) + 1, th = n => n + (n === 1 ? 'st' : n === 2 ? 'nd' : n === 3 ? 'rd' : 'th'), away = (a, b) => b < a ? 'away from the stage' : 'towards the stage', r1 = 'row ' + (row + 1), st = ['Go in at ' + E.n + '.'], alley = g => g ? 'between row ' + g + ' and row ' + (g + 1) : 'in front of row 1';
    if (left) { if (Math.abs(E.y - gy(best.h)) > 5) st.push('Walk along the side of the hall, ' + away(E.y, gy(best.h)) + ', to row ' + (gy(best.h) > E.y ? best.h + 1 : best.h || 1) + '.'); st.push('Walk ' + alley(best.h) + ', to the centre passage.'); if (best.h !== best.g) st.push('Go down the passage, ' + away(gy(best.h), gy(best.g)) + ', to ' + r1 + '.'); const up = gy(best.g) < gy(best.h); st.push((best.h === best.g ? 'Go straight on across the passage.' : 'Turn ' + (up ? 'left' : 'right') + '.') + ' Table ' + t + ' is the ' + th(nth) + ' table from the ' + (row ? 'passage' : 'dance floor') + '.'); }
    else { if (Math.abs(E.y - gy(best.g)) > 1) st.push('Walk along the side of the hall, ' + away(E.y, gy(best.g)) + ', to ' + r1 + '.'); st.push('Turn ' + (gy(best.g) < E.y ? 'left' : 'right') + '. Table ' + t + ' is the ' + th(side.length - nth + 1) + ' table from the side.'); }
    return { pts: p, cost: best.cost, steps: st, row: row + 1, where: 'Row ' + (row + 1) + ' from the stage, on the ' + (left ? 'right' : 'left') + ' when you face the stage' };
  }
  /** public search: only confirmed bookings, and only name, team, event and table. Never phone numbers, email addresses or codes. */
  const plain = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
  /* every event has its own link and QR code. A table number is only shown for the event of that link, so that nobody walks to the table of another evening */
  const longDay = d => { if (!/^\d{4}-\d\d-\d\d$/.test(d || '')) return d || ''; const x = new Date(d + 'T12:00:00Z'); return ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][x.getUTCDay()] + ', ' + x.getUTCDate() + ' ' + ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'][x.getUTCMonth()] + ' ' + x.getUTCFullYear(); };
  const findUrl = ev => FIND + '?e=' + encodeURIComponent(ev), qrUrl = ev => FIND.replace('find.html', 'assets/qr/' + ev + '.png');
  function find(S, q, today, ev) {
    const y = new Date(today + 'T12:00:00Z'); y.setUTCDate(y.getUTCDate() - 1); const from = y.toISOString().slice(0, 10), pub = e => ({ id: e.id, name: e.name, date: e.date, host: e.host });   // the event of yesterday stays open for the hours after midnight
    const evs = S.meta.events.filter(e => e.date >= from).sort((a, b) => a.date < b.date ? -1 : 1).map(pub), me = S.meta.events.find(e => e.id === ev), base = { evs, today, ev: me ? pub(me) : null };
    if (S.meta.find === false) return Object.assign(base, { closed: true, list: [] }); if (!me) return Object.assign(base, { pick: true, list: [] }); if (me.date < from) return Object.assign(base, { over: true, list: [] });
    const w = plain(q).slice(0, 5); if (w.join('').length < 3) return Object.assign(base, { short: true, list: [] });
    const all = []; S.groups.forEach(g => { if (g.status !== 'booked') return; const e = evOf(S, g.ev); if (e.date < from) return; g.people.forEach(p => { if (!(p.seats || []).length) return; const n = plain(p.name + ' ' + p.sur); if (w.every(x => n.some(y => y.startsWith(x)))) all.push({ i: g.ev, n: fullName(p), t: g.team, e: e.name, d: e.date, h: e.host, b: p.seats[0][0], s: p.seats.length, p: p.partner === 'Yes' }); }); });
    all.sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.n.localeCompare(b.n)); const out = all.filter(x => x.i === ev), other = all.filter(x => x.i !== ev).map(x => ({ n: x.n, t: x.t, e: x.e, d: x.d }));   // for another event: only that there is a booking, never the table
    return Object.assign(base, { more: out.length > 12, list: out.slice(0, 12), other: other.slice(0, 6) });
  }

  /* ---------- seats ---------- */
  /** status of every seat of an event: map[table][seat] = {g,p} (booked) or {r:reason} (reserved by an administrator) */
  function seatMap(S, ev, skip) {
    const m = {}; for (let t = 1; t <= TABLES; t++) m[t] = {};
    const b = S.blocks[ev] || {}; Object.keys(b).forEach(t => Object.keys(b[t]).forEach(s => { if (m[t]) m[t][s] = { r: b[t][s] || 'Reserved' }; }));
    S.groups.forEach(g => { if (g.ev !== ev || g.id === skip) return; g.people.forEach(p => (p.seats || []).forEach(x => { if (m[x[0]]) m[x[0]][x[1]] = { g: g.id, p: p.id }; })); });
    return m;
  }
  const freeSeats = (m, t, ad) => { const o = []; for (let s = 1; s <= SEATS; s++) if (!m[t][s] || ad && m[t][s].r) o.push(s); return o; };   // ad: administrators may also book on seats that are reserved
  /* While a team chooses, its tables are kept for that team only, so two teams can never book the same table at the same moment. S.holds = {event: {table: {g: team, x: until}}} */
  const HOLD = 10 * 60000;
  function heldBy(S, ev, skip, ms) { const h = (S.holds || {})[ev] || {}, o = {}; Object.keys(h).forEach(t => { if (h[t].x > ms && h[t].g !== skip) o[t] = h[t].g; }); return o; }
  function freeHolds(R, g) { const h = R.S.holds || {}; Object.keys(h).forEach(e => { Object.keys(h[e]).forEach(t => { if (h[e][t].g === g.id || h[e][t].x <= R.ms) { delete h[e][t]; R.ch.holds = true; } }); }); }
  function hold(R, g, list, keep, ad) {   // keep: the seats this team has already are fixed
    freeHolds(R, g); const S = R.S, o = heldBy(S, g.ev, g.id, R.ms), m = seatMap(S, g.ev, keep ? '' : g.id), out = { held: [], lost: [] }; S.holds = S.holds || {}; const h = S.holds[g.ev] = S.holds[g.ev] || {};
    [...new Set((list || []).map(Number))].filter(t => t >= 1 && t <= TABLES).slice(0, 10).forEach(t => { if (o[t] || !freeSeats(m, t, ad).length) out.lost.push(t); else { h[t] = { g: g.id, x: R.ms + HOLD }; out.held.push(t); R.ch.holds = true; } }); return out;
  }
  function mapView(S, g, ms, ad) {   // what a captain may see: free, taken, own, or being chosen by another team (h) – never names
    const m = seatMap(S, g.ev), o = {}, w = heldBy(S, g.ev, g.id, ms || Date.now());
    for (let t = 1; t <= TABLES; t++) { let s = ''; for (let i = 1; i <= SEATS; i++) { const x = m[t][i]; s += !x ? (w[t] ? 'h' : '.') : ad && x.r ? (w[t] ? 'h' : 'r') : x.g === g.id ? 'm' : 'x'; } o[t] = s; }
    return o;
  }
  /** give each person at a table seat numbers; a couple always sits side by side when the table allows it */
  function giveSeats(m, people, ad, old) {   // for an administrator: first the seats the team has already, then reserved seats, then open seats
    const by = {}, bad = [];
    people.forEach(p => (p.keep || []).forEach(s => { m[s[0]][s[1]] = { g: 1 }; }));   // seats booked earlier stay exactly where they are
    people.forEach(p => {
      if (!p.keep) { p.seats = []; if (need(p)) (by[p.t] = by[p.t] || []).push(p); return; }
      p.seats = p.keep.slice(); if (need(p) <= p.seats.length) return; const t = p.seats[0][0], f = freeSeats(m, t).sort((a, b) => Math.abs(a - p.seats[0][1]) - Math.abs(b - p.seats[0][1]));
      if (!f.length) { bad.push({ t, free: 0, want: 1 }); return; } p.seats.push([t, f[0]]); m[t][f[0]] = { g: 1 };
    });
    Object.keys(by).forEach(t => {
      let f = m[t] ? freeSeats(m, t, ad) : []; const want = by[t].reduce((a, p) => a + need(p), 0);
      if (ad && want <= f.length && f.some(s => m[t][s])) { const rk = s => (old || {})[t + ':' + s] ? 0 : m[t][s] ? 1 : 2; f = f.slice().sort((a, b) => rk(a) - rk(b) || a - b).slice(0, want).sort((a, b) => a - b); }
      if (want > f.length) { bad.push({ t: Number(t), free: f.length, want }); return; }
      by[t].slice().sort((a, b) => need(b) - need(a)).forEach(p => {
        let pick; if (need(p) === 2) { const i = f.findIndex((s, j) => f[j + 1] === s + 1); pick = i >= 0 ? [f[i], f[i + 1]] : f.slice(0, 2); } else pick = [f[0]];
        f = f.filter(s => pick.indexOf(s) < 0); p.seats = pick.map(s => [Number(t), s]);
      });
    });
    return bad;
  }
  /** seat people at the chosen tables without splitting couples. free = {table: free seats}. Returns those not placed. */
  function autoPlace(people, tables, free) {
    const left = {}; tables.forEach(t => { left[t] = free[t] || 0; });
    people.forEach(p => { if (!need(p) || !(p.t in left)) p.t = 0; });
    people.forEach(p => { if (p.t) { if (left[p.t] >= need(p)) left[p.t] -= need(p); else p.t = 0; } });
    people.filter(p => need(p) && !p.t).sort((a, b) => need(b) - need(a)).forEach(p => { const t = tables.find(x => left[x] >= need(p)); if (t) { p.t = t; left[t] -= need(p); } });
    return people.filter(p => need(p) && !p.t);
  }
  /** the best tables for a group: together at one table if possible, otherwise neighbours */
  function suggest(people, free) {
    const parties = people.filter(p => need(p)).map(p => ({ att: p.att, partner: p.partner, t: 0 })), n = parties.reduce((a, p) => a + need(p), 0);
    if (!n) return [];
    let best = null;
    PLAN.filter(a => free[a.n] >= 2 || (n === 1 && free[a.n])).forEach(a => {
      const near = PLAN.filter(b => free[b.n] > 0).map(b => ({ n: b.n, d: Math.hypot(a.x - b.x, a.y - b.y) })).sort((x, y) => x.d - y.d);
      const pick = []; let sum = 0, dist = 0;
      for (const b of near) { if (b.d && free[b.n] < 2) continue; pick.push(b.n); sum += free[b.n]; dist += b.d; if (sum >= n && !autoPlace(parties.map(p => Object.assign({}, p)), pick, free).length) { const sc = pick.length * 100 + dist * 3 + (sum - n) * 2 + a.n / 50; if (!best || sc < best.sc) best = { sc, pick }; break; } if (pick.length > 12) break; }
    });
    return best ? best.pick : [];
  }

  /* ---------- people ---------- */
  /** management that the captain said Yes to moves to the captain's team; a No is noted on the list of the mine */
  function adopt(R, g, list, admin) {   // an administrator may also bring people from other lists of guests, MRS staff and board members into one booking
    const S = R.S; list = Array.isArray(list) ? list : []; if (g.type === 'G' && !admin) return list; const own = {}, av = {}; g.people.forEach(p => { own[p.id] = 1; }); (g.type === 'G' ? gFree(S, g) : mgFree(S, g)).forEach(x => { av[x.p.id] = x; });
    return list.filter(q => {
      if (!q.mg || own[q.id]) return true; const x = av[q.id], a = yn(q.att);
      if (!x) { if (a !== 'Yes') return false; const t = mgTaken(S, g).find(y => y.id === q.id); throw new Error((clean(q.name, 60) + ' ' + clean(q.sur, 60)).trim() + ' was ' + (t ? 'booked by ' + t.by : 'taken off the list') + ' in the meantime. Choose No for this person, and carry on.'); }
      if (a === 'Yes') { x.g.people = x.g.people.filter(p => p !== x.p); if (x.g.lead === x.p.id) x.g.lead = (x.g.people[0] || {}).id || ''; x.p.from = x.g.id; x.p.seats = []; g.people.push(x.p); R.ch.g[x.g.id] = 1; return true; }
      if (a === 'No' && x.p.att !== 'No') { x.p.att = 'No'; x.p.partner = ''; R.ch.g[x.g.id] = 1; log(R, x.p.occ && isMg(x.p) ? 'Management marked as not attending' : 'Marked as not attending', g, fullName(x.p)); } return false;
    });
  }
  /** management without a seat goes back to the list of the mine, so that another captain can book */
  function release(R, g, all) { g.people = g.people.filter(p => { if (!p.from || (p.seats || []).length || !all && p.att === 'Yes') return true; const h = R.S.groups.find(x => x.id === p.from); if (!h) return true; delete p.from; delete p.t; if (all) { p.att = ''; p.partner = ''; } h.people.push(p); if (!h.lead) h.lead = p.id; R.ch.g[h.id] = 1; return false; }); }
  function takePeople(g, list, S, admin) {   // only the fields a person may change; station, region, team and event never come from the screen
    const old = {}; g.people.forEach(p => { old[p.id] = p; }); const seen = {};
    const out = (Array.isArray(list) ? list : []).slice(0, 400).map(q => {
      const o = old[q.id] && !seen[q.id] ? old[q.id] : null; if (o) seen[o.id] = 1;
      const p = o ? JSON.parse(JSON.stringify(o)) : { id: nextId(S, 'p'), exp: 0, aw0: '', src: admin ? 'administrator' : 'captain', seats: [] };
      p.name = clean(q.name, 60); p.sur = clean(q.sur, 60); if (o) { const k = listed(o); if (k[0] === key(p.name) && k[1] === key(p.sur)) delete p.o; else if (!o.o && k[0] === key(o.name) && k[1] === key(o.sur)) p.o = { name: o.name, sur: o.sur }; } p.occ = occFix(q.occ); p.cell = cell(q.cell); p.alt = cell(q.alt); p.email = clean(q.email, 100);
      p.att = yn(q.att); p.partner = yn(q.partner); p.diet = dietOk(q.diet); p.diet2 = p.partner === 'Yes' ? dietOk(q.diet2) : ''; p.aw = AW.indexOf(q.aw) >= 0 ? q.aw : ''; p.t = Math.floor(Number(q.t)) || 0; return p;
    });
    g.people.forEach(p => { if (!seen[p.id]) { if (p.src === 'file') { const k = JSON.parse(JSON.stringify(p)); k.att = 'No'; k.partner = ''; k.t = 0; out.push(k); } } });
    return out;
  }
  /** a captain who books more seats later: everybody with a seat stays as confirmed; only a partner may still be added */
  function keepBooked(g, people) {
    const o = {}, seen = {}; g.people.forEach(p => { if ((p.seats || []).length) o[p.id] = p; });
    const fix = (q, p) => { seen[q.id] = 1; const k = JSON.parse(JSON.stringify(q)); k.keep = q.seats.slice(); k.t = q.seats[0][0]; if (q.partner !== 'Yes' && p && p.partner === 'Yes') { k.partner = 'Yes'; k.diet2 = dietOk(p.diet2); } return k; };
    const out = people.map(p => o[p.id] ? fix(o[p.id], p) : p); Object.keys(o).forEach(id => { if (!seen[id]) out.push(fix(o[id])); }); return out;
  }
  /* ---------- duplicated bookings ----------
     Every name is checked against the whole database: all teams, all events, booked or only on a list.
     Same name and surname, same date and already confirmed: refused if it is the same team / mine, or if the cellular number is the same
     (then it is the same person, whatever the team or occupation). Anywhere else in the database: flagged only. */
  const phones = p => [cell(p.cell), cell(p.alt)].filter(Boolean), samePhone = (p, q) => { const a = phones(p); return phones(q).some(c => a.includes(c)); };
  /* The name as MRS listed it, if somebody typed another one over it: { name, sur, same } (same = only the spelling), else null.
     The record key keeps the listed name; p.o keeps it as it was written, from the first change on. */
  const lev = (a, b) => { let r = Array.from({ length: b.length + 1 }, (_, i) => i); for (let i = 1; i <= a.length; i++) { const q = [i]; for (let j = 1; j <= b.length; j++) q[j] = Math.min(q[j - 1] + 1, r[j] + 1, r[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); r = q; } return r[b.length]; };
  const listed = p => String(p.k || '').split('#')[0].split('|').slice(1, 3);
  function wasName(p) {
    const k = listed(p), n = key(p.name), s = key(p.sur); if (!k[0] || !k[1] || k[0] === n && k[1] === s) return null;
    const cap = x => x.charAt(0).toUpperCase() + x.slice(1), o = p.o || { name: cap(k[0]), sur: cap(k[1]) }; if (holder(o)) return null;
    const near = (a, b) => a === b || lev(a, b) <= (x => x > 6 ? 2 : x > 4 ? 1 : 0)(Math.min(a.length, b.length)), part = (a, b) => near(a, b) || a.length > 1 && b.length > 1 && (a.startsWith(b) || b.startsWith(a));
    return { name: o.name, sur: o.sur, same: part(k[0], n) && near(k[1], s) || k[0] === s && k[1] === n };
  }
  const nkey = p => { const f = x => String(x == null ? '' : x).normalize('NFD').toLowerCase().replace(/[^a-z0-9]/g, ''); return f(p.name) && f(p.sur) ? f(p.name) + '|' + f(p.sur) : ''; };
  function twins(S, g, people) {
    const date = evOf(S, g.ev).date, had = {}, out = [], want = {}; g.people.forEach(p => { if (g.status === 'booked' && (p.seats || []).length) had[p.id] = nkey(p); });
    people.forEach((p, i) => { const k = nkey(p); if (k && p.att !== 'No' && had[p.id] !== k) (want[k] = want[k] || []).push({ i, p }); });
    S.groups.forEach(x => { if (x.id === g.id) return; const e = evOf(S, x.ev); x.people.forEach(q => { const w = want[nkey(q)]; if (!w) return; const b = x.status === 'booked' && (q.seats || []).length; if (!b && q.att === 'No') return; w.forEach(z => { if (z.p.id === q.id) return; const day = b && e.date === date, c = day && samePhone(z.p, q), t = day && key(x.team) === key(g.team); out.push({ id: z.p.id, i: z.i, w: fullName(z.p), kind: !b ? 'listed' : c || t ? 'same' : 'other', c: c ? 1 : 0, team: x.team, ev: e.name, t: b ? tabs(q) : '' }); }); }); });
    return out;
  }
  const twinMsg = x => x.w + ' is already booked for ' + x.team + ' at ' + x.ev + ', table ' + x.t + (x.c ? ', with the same cellular number. This is the same person, and a duplicated booking is not allowed, also not with another team or occupation. If it really is another person, fill in that person\'s own cellular number.' : '. Duplicated bookings of the same person are not allowed. If this is another person with the same name, add a second name or an initial.');
  /* the limit of a team in figures. An own limit counts seats (members and partners); the general limit counts people, each with a partner. */
  const pl = (n, w) => n + ' ' + (w === 'person' ? (n === 1 ? 'person' : 'people') : w + (n === 1 ? '' : 's'));
  function limInfo(S, g, people) {
    const lim = limitOf(S, g); if (!lim) return null; const own = !!g.limit, go = people.filter(p => p.att === 'Yes'), sz = p => p.partner === 'Yes' ? 2 : 1, seats = go.reduce((n, p) => n + sz(p), 0);
    const over = Math.max(0, (own ? seats : go.length) - lim), f = go.filter(p => !(p.seats || []).length).map(sz).sort((a, b) => a - b), sum = a => a.reduce((x, y) => x + y, 0), lo = own ? over : sum(f.slice(0, over)), hi = own ? over : sum(f.slice(-over || f.length));
    const is = own ? pl(lim, 'seat') + ', partners included' : pl(lim, 'person') + ', each with a partner (' + lim * 2 + ' seats)', listed = people.filter(p => p.att !== 'No').length;
    return { lim, own, over, seats, n: go.length, is, listed, cut: own ? pl(over, 'seat') : pl(over, 'person') + ' (' + (lo === hi || !lo ? pl(hi || over, 'seat') : lo + ' to ' + hi + ' seats, depending on their partners') + ')', short: over ? pl(over, own ? 'seat' : 'person') + ' over the limit of ' + lim : '' };
  }
  const overMsg = (x, admin) => (admin ? 'This team is over its limit. The limit is ' : 'Your team is over its limit. Your limit is ') + x.is + '. ' + (admin ? 'Chosen now: ' : 'You have chosen ') + (x.own ? '' : pl(x.n, 'person') + ', ') + pl(x.seats, 'seat') + '. Reduce the booking by ' + x.cut + ' to stay within the limit: choose No for ' + (x.own ? 'people or partners' : pl(x.over, 'person')) + '. ' + (admin ? 'Or open the team on Bookings to change its limit.' : 'Only your MRS Rescue Station Manager can amend the limit.');
  function checkPeople(S, g, people, admin) {
    const er = [], go = people.filter(p => p.att === 'Yes');
    const nm = {};
    people.forEach((p, i) => {
      const w = fullName(p) || 'Person ' + (i + 1), add = (f, m) => er.push({ id: p.id, i, f, m, w });
      if (!p.att && p.id === g.lead) add('att', 'Say whether ' + w + ' is attending: Yes or No.');   // anyone else may stay open and be booked later
      if (p.att !== 'Yes') return;
      if (!p.name) add('name', 'Fill in a name.'); if (!p.sur) add('sur', 'Fill in a surname.');
      if (!p.partner) add('partner', 'Say whether the partner or spouse of ' + w + ' is attending: Yes or No.');
      if (!p.cell && !(admin && g.type === 'G') && !p.mg && !p.from) add('cell', 'Fill in a cellular number, for example 0716067492.');
      else if (p.cell && !cellOk(p.cell)) add('cell', phoneMsg(p.cell, 'cellular'));
      if (p.alt && !cellOk(p.alt)) add('alt', phoneMsg(p.alt, 'other'));
      if (p.email && !mailOk(p.email)) add('email', 'Check the email address.');
      if (OCC.indexOf(p.occ) < 0) add('occ', 'Choose the occupation from the list.');
      if (!admin && !(p.seats || []).length && isMrs(p.occ)) add('occ', w + ' cannot be booked by a captain. ' + MRSBK);
      else if (!admin && S.groups && p.src !== 'file' && !(p.seats || []).length && p.name && p.sur && S.groups.some(x => x.type === 'G' && x.ev === g.ev && x.people.some(q => isMrs(q.occ) && key(q.name) === key(p.name) && key(q.sur) === key(p.sur)))) add('name', w + ' is on the MRS list for this event. ' + MRSBK + ' Is it another person with the same name? Please contact MRS.');
      const k = key(p.name) + '|' + key(p.sur); if (p.name && nm[k]) add('name', w + ' is duplicated on this booking.'); nm[k] = 1;
    });
    if (S.groups) twins(S, g, go).filter(x => x.kind === 'same').forEach(x => er.push({ id: x.id, i: people.findIndex(p => p.id === x.id), f: 'name', w: x.w, m: twinMsg(x) }));
    if (!go.length) er.push({ f: 'team', m: 'Nobody is marked as attending.' });
    const li = limInfo(S, g, people); if (li && li.over) er.push({ f: 'team', lim: 1, m: overMsg(li, admin) });
    return er;
  }

  /* ---------- exceptions for the administrators to check ---------- */
  const EXK = {   // heading, what to do, group
    sure: ['Same person booked more than once at one event', 'The name, surname and cellular number are the same, so this is one person with duplicated seats. Open one of the teams and change or cancel the extra booking. The app refuses new bookings like this.', 0],
    same: ['Duplicated name in one team / mine', 'The same name and surname is duplicated on the lists of this team / mine for the same event. The app refuses a duplicated confirmed booking. Take the extra entry off the list.', 0],
    other: ['Duplicated name, different teams at one event', 'The same name and surname has a seat with different teams at the same event. It can be two people. Check it with the captains.', 0],
    multi: ['Booked at more than one event', 'The same name and surname has seats at different events. This is in order for MRS staff who attend several evenings.', 0],
    list: ['Duplicated name in the database, not all booked', 'The same name and surname is on the lists of different teams or events, and is not booked everywhere yet. Check it before the captains book.', 0],
    cell: ['One cellular number, different names', 'People with different names in different teams were booked at the same event with the same cellular number. It can be one person whose name was spelled in two ways.', 0],
    aw: ['Award recipients not booked yet', 'These people are expected to receive a long service award this year and have no seat yet.', 1],
    awdup: ['Award recipients duplicated', 'The same name and surname is an award recipient more than once, so the award would be counted and ordered more than once. Take the extra award off, unless it is two different people.', 1],
    awno: ['Award recipients not attending', 'These award recipients are marked as not attending. Arrange how they receive their award.', 1],
    awch: ['Award differs from the MRS database', 'The award was changed after the workbook was loaded. Check which one is right before the awards are ordered.', 1],
    name: ['Names changed after MRS listed them', 'Another name was typed over the name in the MRS database. The award stays on that line. If it is another person, open the team and correct the award, and add the right person.', 1],
    team: ['Captains and teams not booked yet', 'No confirmed booking yet. Remind the captain before the booking closes.', 2],
    part: ['Teams with seats left to book', 'The booking is confirmed, but the team limit allows more seats.', 2],
    mgmt: ['Management not booked yet by their captains', 'The captains of the same mine see these people in their own booking. Remind the captains.', 2],
    guest: ['MRS staff and guests not booked yet', 'Administrators make these bookings.', 2],
    res: ['Reserved seats without names', 'These seats are reserved, but nobody is booked on them. Every seat needs the name of an attendee. Book the people on the Bookings tab and choose the reserved table. Partners need no name: they stay linked to the member.', 2],
    hold: ['Booked seats without a real name', 'A seat is booked for somebody whose name is still outstanding, for example "await name". Open the team and fill in the name.', 2],
    over: ['More people than the limit', 'The team lists more people than its limit, so not everybody can be booked.', 3],
    info: ['Captain or contact details missing', 'Without these details the team cannot book or cannot be reached.', 3],
    cap: ['Team limits lowered for the venue', 'The limits allow more seats than the venue has, so the app uses lower limits here.', 3]
  };
  function exceptions(S, hide) {   // hide: the viewer does not see the access codes
    const out = [], ok = S.meta.okx || {}, add = (k, gs, who, det, o) => out.push(Object.assign({ k, gs, who, det, ev: gs.length ? [...new Set(gs.map(g => evOf(S, g.ev).name))].join(' and ') : '' }, o)), nm = {}, ph = {}, tn = gs => [...new Set(gs.map(groupName))].join(' and ');
    S.groups.forEach(g => g.people.forEach(p => { const k = nkey(p), n = g.status === 'booked' ? (p.seats || []).length : 0; if (k && p.att !== 'No') (nm[k] = nm[k] || []).push({ g, p, n }); if (n && p.cell) (ph[g.ev + p.cell] = ph[g.ev + p.cell] || []).push({ g, p, n }); }));
    const dup = (k, id, L, det) => { const y = k + ':' + id; add(k, [...new Set(L.map(x => x.g))], [...new Set(L.map(x => fullName(x.p)))].join(' / '), det, { key: y, ok: ok[y] || '', p: L[0].p }); }, seat = x => groupName(x.g) + (x.n ? ', table ' + tabs(x.p) : ', not booked');
    Object.keys(nm).sort().forEach(k => {
      const L = nm[k]; if (L.length < 2) return; const by = {}, ev = {};
      L.forEach(x => { const t = x.g.ev + ':' + key(x.g.team); (by[t] = by[t] || []).push(x); if (x.n) (ev[x.g.ev] = ev[x.g.ev] || []).push(x); });
      const one = {}; Object.keys(ev).forEach(e => { one[e] = ev[e].some((x, i) => ev[e].some((y, j) => j > i && samePhone(x.p, y.p))); if (one[e]) dup('sure', e + ':' + k, ev[e], ev[e].map(x => seat(x) + ' (' + x.p.occ + ')').join('; ')); });
      Object.keys(by).forEach(t => { if (by[t].length > 1 && !one[by[t][0].g.ev]) dup('same', t + ':' + k, by[t], by[t].map(seat).join('; ')); });
      Object.keys(ev).forEach(e => { if (!one[e] && new Set(ev[e].map(x => key(x.g.team))).size > 1) dup('other', e + ':' + k, ev[e], ev[e].map(seat).join('; ')); });
      const W = L.filter(x => x.p.aw); if (W.length > 1) dup('awdup', k, W, W.map(x => awType(x.p.aw) + ': ' + evOf(S, x.g.ev).name + ', ' + seat(x)).join('; '));
      if (Object.keys(by).length > 1 && L.some(x => !x.n)) dup('list', k, L, L.map(x => evOf(S, x.g.ev).name + ': ' + seat(x)).join('; '));
      if (Object.keys(ev).length > 1) dup('multi', Object.keys(ev).sort().join('+') + ':' + k, L.filter(x => x.n), L.filter(x => x.n).map(x => evOf(S, x.g.ev).name + ': ' + seat(x)).join('; '));
    });
    Object.keys(ph).sort().forEach(k => { const L = ph[k]; if (new Set(L.map(x => nkey(x.p))).size > 1 && new Set(L.map(x => key(x.g.team))).size > 1) dup('cell', k, L, L[0].p.cell.replace(/^\+27/, '0') + ': ' + L.map(x => fullName(x.p) + ' (' + x.g.team + ')').join('; ')); });
    const f = fits(S); S.groups.forEach(g => {
      const c = captain(g) || { name: '', sur: '', cell: '' }, e = evOf(S, g.ev), b = g.status === 'booked', al = allowed(S, g), rest = restOf(S, g), lim = limitOf(S, g), n = g.people.filter(p => p.att !== 'No').length;
      g.people.forEach(p => { const w = wasName(p); if (w) { const y = 'name:' + p.id + ':' + key(p.name) + '|' + key(p.sur); add('name', [g], fullName(p) || 'No name', (w.same ? 'Looks like a correction of the name' : 'Can be another person: please check') + '. Listed as: ' + fullName(w) + '. ' + (p.aw ? 'Award on this line: ' + awType(p.aw) : 'No award on this line'), { p, was: w, key: y, ok: ok[y] || '' }); } if (p.src === 'file' && (p.aw || '') !== (p.aw0 || '')) add('awch', [g], fullName(p), 'Now: ' + (awType(p.aw) || 'no award') + '. MRS database: ' + (awType(p.aw0) || 'no award'), { p }); if (p.aw && !(b && (p.seats || []).length)) add(p.att === 'No' ? 'awno' : 'aw', [g], fullName(p), awType(p.aw), { p }); });
      if (g.type === 'G') { const cv = g.people.filter(p => byCaps(S, g, p) && !(p.seats || []).length && p.att !== 'No'); if (cv.length) add('mgmt', [g], cv.length === 1 ? fullName(cv[0]) : cv.length + ' people', cv.slice(0, 12).map(p => fullName(p) + ' (' + p.occ + ')').join(', ') + (cv.length > 12 ? ' and ' + (cv.length - 12) + ' more' : '') + '. Captains: ' + capsOf(S, g).map(groupName).join(', '), { p: cv[0] }); }
      const rst = g.type === 'G' ? g.people.filter(p => !byCaps(S, g, p)) : g.people;
      if (!b && !rst.length) ; else if (!b) add(g.type === 'G' ? 'guest' : 'team', [g], fullName(c) || 'No contact', g.shut ? 'Blocked: ' + rest + ' seats' : (g.status === 'draft' ? 'Started, not confirmed' : 'Not started') + ', ' + (g.type === 'G' ? rst.length + ' people' : 'may book ' + al + ' seats') + (g.type === 'G' ? '' : '. Booking closes ' + closeOf(e)), { p: c }); else if (rest && g.type !== 'G' && !g.shut) add('part', [g], fullName(c), seatsOf(g) + ' of ' + al + ' seats booked, ' + rest + ' left', { p: c });
      if (lim && n > lim) add('over', [g], fullName(c), n + ' people on the list, limit ' + lim + (g.limit ? ' attendees, partners included' : ' members'), { p: c });
      const m = []; if (g.type !== 'G') { if (!g.people.some(p => /captain/i.test(p.occ))) m.push('no captain on the list'); if (!g.code && !hide) m.push('no access code'); if (!c.cell) m.push('no cellular number for the contact'); } if (m.length) add('info', [g], fullName(c) || 'No contact', m.join(', '), { p: c });
    });
    S.groups.forEach(g => { if (g.status === 'booked') g.people.filter(p => (p.seats || []).length && (holder(p) || !p.name || !p.sur)).forEach(p => add('hold', [g], fullName(p) || 'No name', 'Table ' + tabs(p) + ', ' + p.seats.length + (p.seats.length > 1 ? ' seats' : ' seat'), { p })); });
    S.meta.events.forEach(e => { const b = S.blocks[e.id] || {}, w = {}; Object.keys(b).forEach(t => Object.keys(b[t]).forEach(s => { const y = b[t][s] || 'Reserved'; if (y.indexOf(UNB) === 0) return; (w[y] = w[y] || {})[t] = (w[y][t] || 0) + 1; })); Object.keys(w).sort().forEach(y => { const T = Object.keys(w[y]).map(Number).sort((i, j) => i - j), n = T.reduce((a, t) => a + w[y][t], 0); out.push({ k: 'res', gs: [], evId: e.id, ev: e.name, who: y, det: n + (n > 1 ? ' seats' : ' seat') + ' without a name at table ' + T.map(t => t + (w[y][t] < SEATS ? ' (' + w[y][t] + ')' : '')).join(', ') }); }); });
    S.meta.events.forEach(e => { const x = f[e.id]; if (x && (x.cut || !x.ok)) out.push({ k: 'cap', gs: [], evId: e.id, ev: e.name, who: '', det: 'The settings allow ' + x.want + ' seats and ' + x.cap + ' are available. In use: Proto ' + x.R + ' and SFR ' + x.S + ' members per team' }); });
    const w = x => (x.p.aw ? 0 : 2) + (x.was.same ? 1 : 0), nl = out.filter(x => x.k === 'name').sort((x, y) => w(x) - w(y)); return out.filter(x => x.k !== 'name').concat(nl);
  }

  /* ---------- audit ---------- */
  const FN = { name: 'Name', sur: 'Surname', occ: 'Occupation', cell: 'Cell', alt: 'Alternative no.', email: 'Email', att: 'Attending', partner: 'Partner', aw: 'Award', diet: 'Dietary requirements', diet2: 'Partner dietary requirements' };
  function log(R, act, g, det) { R.ch.audit.push({ at: R.now, who: R.who, role: R.role, act, team: g ? groupName(g) : '', ev: g ? evOf(R.S, g.ev).name : '', ref: g && g.ref || '', det: String(det || '').slice(0, 1500) }); }
  const tabs = p => { const o = []; (p.seats || []).forEach(s => { if (o.indexOf(s[0]) < 0) o.push(s[0]); }); return o.join(', '); };
  function diffPeople(a, b) {
    const o = {}, d = []; a.forEach(p => { o[p.id] = p; });
    b.forEach(p => { const q = o[p.id]; if (!q) { d.push('Added ' + fullName(p)); return; } const c = Object.keys(FN).filter(k => (q[k] || '') !== (p[k] || '') && !(/^diet/.test(k) && dietOk(q[k]) === dietOk(p[k]))).map(k => FN[k] + ': ' + (q[k] || 'blank') + ' to ' + (p[k] || 'blank')); if (tabs(q) !== tabs(p)) c.push('Table: ' + (tabs(q) || 'none') + ' to ' + (tabs(p) || 'none')); if (c.length) d.push(fullName(p) + ' (' + c.join('; ') + ')'); });
    const n = {}; b.forEach(p => { n[p.id] = 1; }); a.forEach(p => { if (!n[p.id]) d.push('Removed ' + fullName(p)); }); return d;
  }

  /* ---------- upload of the Actual Data RSVP sheet ---------- */
  const occType = o => /^rtm /i.test(o) ? 'R' : /^sfr (captain|vice|member)/i.test(o) ? 'S' : 'G';
  /** split the rows into booking teams: one per captain. Management, liaison, staff and guests are booked by the administrators. */
  function squads(rows) {
    const T = {}, order = [], notes = [];
    rows.forEach(r => { const k = key(r.team) + '|' + r.evName + '|' + key(r.rg); if (!T[k]) { T[k] = { team: r.team, rg: r.rg, ev: r.evName, R: [], S: [], G: [] }; order.push(k); } T[k][occType(r.occ)].push(r); });
    const out = [];
    order.forEach(k => {
      const t = T[k], cap = x => x.filter(r => /captain/i.test(r.occ)).length, one = /sfr|\b[a-f]\b|team ?\d|\b\d$/i.test(t.team.replace(/"/g, ''));
      if (t.R.length && t.S.length && one) { const to = /sfr/i.test(t.team) ? 'S' : cap(t.S) && !cap(t.R) ? 'S' : 'R', fr = to === 'S' ? 'R' : 'S'; notes.push({ k: 'mix', team: t.team, m: 'Proto and SFR occupations are mixed in one team. All were kept together as ' + (to === 'S' ? 'an SFR' : 'a Proto') + ' team.' }); const all = rows.filter(r => t[to].indexOf(r) >= 0 || t[fr].indexOf(r) >= 0); t[to] = all; t[fr] = []; }
      ['R', 'S', 'G'].forEach(ty => {
        const x = t[ty]; if (!x.length) return; const nc = ty === 'G' ? 0 : cap(x), lim = ty === 'R' ? 10 : 9;
        if (nc < 2) { out.push({ type: ty, team: t.team, rg: t.rg, evName: t.ev, n: 1, rows: x }); if (!nc && ty !== 'G') notes.push({ k: 'nocap', team: t.team, m: 'No ' + (ty === 'R' ? 'RTM' : 'SFR') + ' Captain in the sheet, so no access code was made. ' + x.length + ' member(s) can be booked by an administrator, or make a code on the Access codes tab.' }); return; }
        let sp = []; x.forEach(r => { if (/captain/i.test(r.occ) && (!sp.length || sp[sp.length - 1].some(q => /captain/i.test(q.occ)))) sp.push([]); if (!sp.length) sp.push([]); sp[sp.length - 1].push(r); });
        if (sp.some(s => s.length > lim || s.length < 2) && x.length >= nc * 2) { const caps = x.filter(r => /captain/i.test(r.occ)), rest = x.filter(r => caps.indexOf(r) < 0); sp = caps.map(c => [c]); const per = Math.ceil(rest.length / nc); rest.forEach((r, i) => sp[Math.floor(i / per)].push(r)); }
        notes.push({ k: 'multi', team: t.team, m: nc + ' captains share this team name. The members were divided between them in the order of the sheet; check the split on the Access codes tab.' });
        sp.forEach((s, i) => out.push({ type: ty, team: t.team, rg: t.rg, evName: t.ev, n: i + 1, rows: s }));
      });
    });
    return { out, notes };
  }
  const CMP = [['occ', 'Occupation'], ['aw', 'Award'], ['cell', 'Cell'], ['alt', 'Alternative no.'], ['email', 'Email']];
  /** compare a sheet with the app. Nothing is changed here; the result is shown to the administrator first. */
  /* Events that were renamed or removed: the RSVP workbook may still have the old name (meta.evas: old name to new name; meta.evx: removed) */
  const evNow = (S, n) => S.meta.events.some(e => key(e.name) === key(n)) ? n : (S.meta.evas || {})[key(n)] || n, evGone = (S, n) => (S.meta.evx || []).indexOf(key(n)) >= 0 && !S.meta.events.some(e => key(e.name) === key(n));
  function fixLists(S, L) {
    if (!L) return L; const o = Object.assign({}, L); o.regions = (L.regions || []).filter(x => !evGone(S, x.e)).map(x => Object.assign({}, x, { e: evNow(S, x.e) }));
    if (Array.isArray(L.raw) && L.raw.length) { const head = L.raw[0].map(key), c = head.indexOf('event'), a = head.indexOf('region'), z = Math.max(c, head.indexOf('hostmine')); o.raw = L.raw.map(r => r.slice()); if (c > 0 && a >= 0 && a < c) { const B = o.raw.slice(1).map(r => r.slice(a, z + 1)).filter(b => !evGone(S, b[c - a])); o.raw.slice(1).forEach((r, i) => { for (let j = a; j <= z; j++) { const v = B[i] ? B[i][j - a] : ''; r[j] = v === undefined ? '' : j === c && v ? evNow(S, v) : v; } }); } }
    return o;
  }
  function renameEv(R, e, name) {
    const S = R.S, o = key(e.name), n = key(name); e.name = name; if (o === n) return; const A = S.meta.evas = S.meta.evas || {}; Object.keys(A).forEach(k => { if (key(A[k]) === o) A[k] = name; }); A[o] = name; delete A[n]; S.meta.evx = (S.meta.evx || []).filter(x => x !== n);
    S.groups.forEach(g => g.people.forEach(p => { const k = String(p.k || '').split('|' + o + '|').join('|' + n + '|'); if (p.k && k !== p.k) { p.k = k; R.ch.g[g.id] = 1; } })); S.meta.lists = fixLists(S, S.meta.lists); R.ch.meta = true;
  }
  function plan(S, rows, lists) {
    lists = fixLists(S, lists); const P = { add: [], same: 0, diff: [], prot: [], gone: [], notes: [], evs: [], total: rows.length };
    rows = rows.map(r => Object.assign({}, r, { team: clean(r.team, 60), name: clean(r.name, 60), sur: clean(r.sur, 60), occ: occFix(r.occ), evName: clean(r.evName, 40), cell: cell(r.cell), alt: cell(r.alt), email: clean(r.email, 100), st: clean(r.st, 30), rg: clean(r.rg, 40) }));
    rows.forEach(r => { r.evName = evNow(S, r.evName); }); { const x = rows.filter(r => evGone(S, r.evName)); if (x.length) { [...new Set(x.map(r => r.evName))].forEach(n => P.notes.push({ k: 'evx', team: n, m: x.filter(r => r.evName === n).length + ' row(s) are left out, because this event was removed from the app.' })); rows = rows.filter(r => !evGone(S, r.evName)); P.total = rows.length; } }
    const shown = {}; rows.forEach(r => { const k = key(r.team); if (shown[k]) r.team = shown[k]; else shown[k] = r.team; });
    const nEv = {}; rows.forEach(r => { if (!nEv[r.evName]) nEv[r.evName] = r; });
    Object.keys(nEv).forEach(n => { const r = nEv[n], e = S.meta.events.find(x => key(x.name) === key(n)); if (!e) P.evs.push({ isNew: true, name: n, date: r.date, host: r.host }); else if (r.date && e.date !== r.date || r.host && key(e.host) !== key(r.host)) { const d = []; if (r.date && e.date !== r.date) d.push('Date: ' + e.date + ' to ' + r.date); if (r.host && key(e.host) !== key(r.host)) d.push('Host mine: ' + e.host + ' to ' + r.host); P.evs.push({ k: 'ev|' + e.id, lock: S.groups.some(g => g.ev === e.id && g.status !== 'open'), id: e.id, name: n, date: r.date, host: r.host, d }); } });
    const regs = {}; ((lists && lists.regions) || []).forEach(x => { if (!regs[key(x.r)]) regs[key(x.r)] = x; });
    const bad = {}; rows.forEach(r => { const x = regs[key(r.rg)]; if (x && key(x.e) !== key(r.evName)) bad[r.rg + '|' + r.evName] = [r.rg, r.evName, x.e, (bad[r.rg + '|' + r.evName] || [0, 0, 0, 0])[3] + 1]; });
    Object.keys(bad).forEach(k => P.notes.push({ k: 'region', team: bad[k][0], m: bad[k][3] + ' row(s) are on ' + bad[k][1] + ', but the Validation Lists put this region on ' + bad[k][2] + '.' }));
    rows.forEach(r => { if (r.occ && OCC.indexOf(r.occ) < 0) P.notes.push({ k: 'occ', team: r.team, m: fullName(r) + ': occupation "' + r.occ + '" is not on the validation list.' }); if (!r.occ) P.notes.push({ k: 'occ', team: r.team, m: fullName(r) + ' has no occupation.' }); if (r.awBad) P.notes.push({ k: 'award', team: r.team, m: fullName(r) + ': ' + r.awBad }); if (r.cell && !cellOk(r.cell)) P.notes.push({ k: 'cell', team: r.team, m: fullName(r) + ': cellular number ' + r.cell + ' is not in the +27716067492 format.' }); });
    const base = {}, inF = {}, cnt = {}, ev1 = {}; rows.forEach(r => { r.k = pkey(r.team, r.name, r.sur); base[r.k] = (base[r.k] || 0) + 1; });
    rows.forEach(r => { let k = r.k; if (base[k] > 1) k += '|' + key(r.evName) + '|' + key(r.rg); cnt[k] = (cnt[k] || 0) + 1; if (cnt[k] > 1) k += '#' + cnt[k]; r.k = k; inF[k] = r; if (holder(r)) { ev1['?' + r.team] = (ev1['?' + r.team] || 0) + 1; return; } const q = key(r.name) + '|' + key(r.sur) + '|' + r.evName; if (r.sur) (ev1[q] = ev1[q] || []).push(r); });
    Object.keys(ev1).forEach(q => { const v = ev1[q]; if (q[0] === '?') P.notes.push({ k: 'name', team: q.slice(1), m: v + ' name(s) still outstanding, for example "await names".' }); else if (v.length > 1) P.notes.push({ k: 'dup', team: v.map(r => r.team).filter((t, i, a) => a.indexOf(t) === i).join(' and '), m: fullName(v[0]) + ' is on ' + v[0].evName + ' ' + v.length + ' times.' }); });
    const sq = squads(rows); P.notes = P.notes.concat(sq.notes);
    const have = {}, hc = {}, G = {}; S.groups.forEach(g => { G[gkey(S, g)] = g; g.people.forEach(p => { let k = p.k || pkey(g.team, p.name, p.sur); hc[k] = (hc[k] || 0) + 1; if (hc[k] > 1) k += '~' + hc[k]; have[k] = { g, p }; }); });
    // management booked by a captain: a workbook from the app shows them with the team of that captain, the RSVP workbook with their own list
    const al = {}; Object.keys(have).forEach(k => { const h = have[k]; if (h.p.from) al[pkey(h.g.team, h.p.name, h.p.sur) + '|' + key(evOf(S, h.g.ev).name)] = k; });
    // a name that was on two events has the event in its key; with one of the two gone from the workbook the key is shorter
    Object.keys(have).forEach(k => { const b = k.split('|'), x = b.slice(0, 3).join('|') + '|' + b[3]; if (b.length > 4 && k.indexOf('#') < 0 && !al[x]) al[x] = k; });
    rows.forEach(r => { if (have[r.k]) return; const k = al[pkey(r.team, r.name, r.sur) + '|' + key(r.evName)]; if (k && !inF[k]) { r.k = k; inF[k] = r; } });
    sq.out.forEach(q => q.rows.forEach(r => {
      const h = have[r.k], gk = [key(q.team), key(q.evName), key(q.rg), q.type, q.n].join('|'); r.q = { type: q.type, n: q.n, team: q.team, evName: q.evName, gk };
      if (!h) { const g = G[gk]; const it = { k: r.k, r }; if (g && g.status === 'booked') P.prot.push({ k: r.k, r, w: fullName(r), team: q.team, ref: g.ref, isNew: true, d: ['New name in the sheet for a team that has already booked'] }); else P.add.push(it); return; }
      const lg = h.p.from && S.groups.find(x => x.id === h.p.from) || h.g;   // management in the team of a captain: compare with its own list
      const d = []; if (key(evOf(S, h.g.ev).name) !== key(r.evName)) d.push('Event: ' + evOf(S, h.g.ev).name + ' to ' + r.evName);
      if (key(lg.rg) !== key(r.rg) && !(lg !== h.g && key(h.g.rg) === key(r.rg))) d.push('Region: ' + lg.rg + ' to ' + r.rg); if (r.st && key(lg.st) !== key(r.st) && !(lg !== h.g && key(h.g.st) === key(r.st))) d.push('Station: ' + lg.st + ' to ' + r.st);
      CMP.forEach(c => { if (r[c[0]] && (h.p[c[0]] || '') !== r[c[0]]) d.push(c[1] + ': ' + (h.p[c[0]] || 'blank') + ' to ' + r[c[0]]); });
      if (!r.aw && h.p.aw && h.p.aw0) d.push('Award: ' + h.p.aw + ' to none');
      if (!d.length) { P.same++; return; }
      (h.g.status !== 'open' ? P.prot : P.diff).push({ k: r.k, r, w: fullName(h.p), team: h.g.team, ref: h.g.ref, d });
    }));
    Object.keys(have).forEach(k => { if (!inF[k] && have[k].p.src === 'file') P.gone.push({ w: fullName(have[k].p), team: have[k].g.team, ref: have[k].g.ref, st: have[k].g.status }); });
    return P;
  }
  function person(S, r) { return { id: nextId(S, 'p'), k: r.k, name: r.name, sur: r.sur, occ: r.occ, cell: r.cell, alt: r.alt, email: r.email, att: '', partner: '', aw: r.aw || '', diet: dietOk(r.diet), diet2: '', aw0: r.aw || '', exp: Number(r.exp) || 0, pt: r.pt || '', src: 'file', seats: [] }; }
  function apply(R, a) {
    const S = R.S, P = plan(S, a.rows, a.lists), pick = {}; (a.force || []).forEach(k => { pick[k] = 1; });
    if (pick && (a.force || []).length && a.confirm !== 'OVERWRITE') throw new Error('The overwrite was not confirmed a second time, so nothing was changed.');
    const used = allCodes(S), all = {}; let nAdd = 0, nF = 0, nG = 0; const lost = [];
    P.evs.forEach(e => { if (e.isNew) { let i = 1; while (S.meta.events.some(x => x.id === 'E' + i)) i++; S.meta.events.push({ id: 'E' + i, name: e.name, date: e.date, host: e.host, open: false, close: '' }); } else if (pick[e.k] && !e.lock) { const x = evOf(S, e.id); x.date = e.date || x.date; x.host = e.host || x.host; log(R, 'Upload: event overwritten', null, e.name + ': ' + e.d.join('; ')); nF++; } });
    S.meta.events.sort((x, y) => x.date < y.date ? -1 : 1); R.ch.meta = true;
    const evId = n => S.meta.events.find(e => key(e.name) === key(n)).id;
    S.groups.forEach(g => { all[gkey(S, g)] = g; });
    const grp = r => { let g = all[r.q.gk]; if (!g) { g = { id: nextId(S, 'g'), type: r.q.type, n: r.q.n, team: r.q.team, st: r.st, rg: r.rg, ev: evId(r.q.evName), code: '', limit: 0, status: 'open', ref: '', at: '', by: '', lead: '', people: [] }; S.groups.push(g); all[r.q.gk] = g; nG++; } R.ch.g[g.id] = 1; return g; };
    const put = r => { const g = grp(r), p = person(S, r); g.people.push(p); if (!g.lead && /captain/i.test(p.occ)) g.lead = p.id; };
    P.add.forEach(x => { put(x.r); nAdd++; });
    // bookings made in the app (P.prot) are never touched here, whatever was asked
    if ((a.force || []).length) P.diff.forEach(x => {
      if (!pick[x.k]) return; nF++;
      let g, p; S.groups.forEach(q => q.people.forEach(y => { if ((y.k || '') === x.k) { g = q; p = y; } })); if (!g) return; R.ch.g[g.id] = 1;
      const moved = key(evOf(S, g.ev).name) !== key(x.r.evName); CMP.forEach(c => { if (x.r[c[0]]) p[c[0]] = x.r[c[0]]; }); p.aw = p.aw0 = x.r.aw || '';
      if (moved) { const had = (p.seats || []).length; g.people = g.people.filter(y => y !== p); if (g.lead === p.id) g.lead = ''; const n = grp(x.r); delete p.from; p.seats = []; p.t = 0; p.att = ''; p.partner = ''; n.people.push(p); if (!n.lead && /captain/i.test(p.occ)) n.lead = p.id; if (had) lost.push(x.w); }
      else { const l = p.from && S.groups.find(q => q.id === p.from) || g; if (key(l.rg) !== key(x.r.rg)) l.rg = x.r.rg; if (x.r.st) l.st = x.r.st; R.ch.g[l.id] = 1; }
      log(R, 'Upload: details overwritten', g, x.w + ' (' + x.d.join('; ') + ')');
    });
    const home = {}; S.groups.forEach(g => g.people.forEach(p => { if (p.from) home[p.from] = 1; })); S.groups = S.groups.filter(g => { if (g.people.length || home[g.id]) return true; R.ch.gone.push(g.id); return false; });
    let nC = 0; S.groups.forEach(g => { const c = g.people.find(p => p.id === g.lead); if (g.type !== 'G' && c && !g.code) { g.code = newCode(S, g.type, R.env, used); nC++; R.ch.g[g.id] = 1; } });
    if (a.lists) { const L = fixLists(S, a.lists); S.meta.lists = { stations: (L.stations || []).map(x => clean(x, 40)), regions: (L.regions || []).map(x => ({ r: clean(x.r, 40), e: clean(x.e, 40), d: clean(x.d, 10), h: clean(x.h, 60) })), teams: (L.teams || []).map(x => ({ t: clean(x.t, 60), r: clean(x.r, 40) })), raw: Array.isArray(L.raw) ? L.raw.slice(0, 400).map(r => (r || []).slice(0, 15).map(v => typeof v === 'number' ? v : clean(v, 80))) : undefined, occ: OCC.slice() }; }
    const left = P.diff.concat(P.prot).length - (nF - P.evs.filter(e => pick[e.k] && !e.lock).length);
    log(R, 'Upload of the RSVP sheet', null, clean(a.file, 80) + ': ' + nAdd + ' people added, ' + nF + ' overwritten, ' + left + ' differences left unchanged (' + P.prot.length + ' of them protected bookings), ' + nC + ' access codes made');
    return { add: nAdd, force: nF, left, kept: P.prot.length, groups: nG, codes: nC, lost };
  }

  /* ---------- the database row: same columns as "Actual Data RSVP", extra fields to the right ---------- */
  const COLS = ['Station', 'Region', 'Team / Mine', 'Name', 'Surname', 'Occupation', 'Event', 'Event Date', 'Host Mine', 'Member', 'Member Spouse', 'Proto/ SFR  Manager', 'Proto/ SFR Manager Spouse', 'Liaison', 'Liaison Spouse', 'GM', 'GM spouse', 'MNGMNT', 'MNGMNT Spouse', 'MRS Staff', 'MRS Spouse', '', '', 'Total Attendees', 'P', 'Proto 5 Yr', 'Proto 10 Yr', 'Proto 15 Yr', 'Proto 20 Yr', 'Proto 25 Yr', 'Proto Total Awards', 'S', 'SFR 5 Yr', 'SFR 10 Yr', 'SFR 15 Yr', 'SFR 20 Yr', 'SFR 25 Yr', 'SFR Total Awards', 'Total Awards', 'AWARD TYPE', 'TABLE NUMBER ALLOCATED', 'RSVP Attendance Confirmed Yes/No', 'RSVP Attendance Qty Confirmed', 'Qty Not Confirmed', 'Cost Description', 'Cost Sub-Category', 'Cost Main Category', 'QTY', 'Rate/Unit', 'UOM', 'Cost (Rand)', 'Potential Duplicates',
    'Cellular Phone Number', 'Alternative Contact Number', 'Email Address', 'Attending Yes/No', 'Partner/Spouse Attending Yes/No', 'Seats Booked', 'Booking Status', 'Booking Reference', 'Booked By', 'Booked At', 'Expected Seats', 'Award per MRS Database', 'Table per Upload', 'Seat Numbers', 'Person ID', 'Booking Team ID', 'Record Key', 'Record Source', 'Dietary Requirements', 'Partner Dietary Requirements'];
  const QCOL = o => /^(rtm|sfr) (captain|vice|member)/i.test(o) ? 9 : /manager$/i.test(o) && /^(proto|sfr)/i.test(o) ? 11 : /^liai/i.test(o) ? 13 : o === 'GM' ? 15 : o === 'MRS Staff' ? 19 : 17;
  const awType = a => a ? a.replace(/^(Proto|SFR) (\d+) Yr$/, '$2 Years $1') : '';
  function toRow(S, g, p) {
    const e = evOf(S, g.ev), r = COLS.map(() => ''), b = g.status === 'booked', n = b ? (p.seats || []).length : 0, c = QCOL(p.occ);
    r[0] = g.st; r[1] = g.rg; r[2] = g.team; r[3] = p.name; r[4] = p.sur; r[5] = p.occ; r[6] = e.name; r[7] = e.date; r[8] = e.host;
    if (n) { r[c] = 1; if (n > 1) r[c + 1] = 1; } r[23] = n;
    const i = AW.indexOf(p.aw); if (i >= 0) r[i < 5 ? 25 + i : 32 + i - 5] = 1; r[30] = i >= 0 && i < 5 ? 1 : 0; r[37] = i >= 5 ? 1 : 0; r[38] = i >= 0 ? 1 : 0; r[39] = awType(p.aw);
    r[40] = tabs(p); r[41] = b ? p.att : ''; r[42] = b ? n : ''; r[43] = Math.max(0, (p.exp || 0) - n);
    [p.cell, p.alt, p.email, p.att, p.partner, n, g.status === 'booked' ? 'Confirmed' : g.status === 'draft' ? 'Started, not confirmed' : 'Not booked', g.ref, g.by, g.at, p.exp || 0, p.aw0, p.pt || '', (p.seats || []).map(s => s[0] + ':' + s[1]).join(' '), p.id, g.id, p.k || '', p.src + (p.from || p.o ? '|' + (p.from || '') : '') + (p.o ? '|' + [p.o.name, p.o.sur].map(x => String(x).replace(/[|~]/g, ' ')).join('~') : ''), dietOk(p.diet), p.partner === 'Yes' ? dietOk(p.diet2) : ''].forEach((v, j) => { r[52 + j] = v == null ? '' : v; });
    return r;
  }
  function fromRow(r) {
    const s = i => String(r[i] == null ? '' : r[i]).trim(); let aw = ''; for (let i = 0; i < 10; i++) if (Number(r[i < 5 ? 25 + i : 32 + i - 5])) aw = AW[i];
    return { gid: s(67), p: { id: s(66), k: s(68), name: s(3), sur: s(4), occ: s(5), cell: s(52), alt: s(53), email: s(54), att: s(55), partner: s(56), aw, aw0: s(63), exp: Number(r[62]) || 0, pt: s(64), src: s(69).split('|')[0], from: s(69).split('|')[1] || undefined, o: (x => x ? { name: x.split('~')[0], sur: x.split('~')[1] || '' } : undefined)(s(69).split('|')[2]), diet: dietOk(s(70)), diet2: s(71) ? dietOk(s(71)) : '', seats: s(65) ? s(65).split(' ').map(x => x.split(':').map(Number)) : [] } };
  }

  /* ---------- requests ---------- */
  function capView(R, g) { const e = evOf(R.S, g.ev); return { role: 'captain', type: g.type, group: strip(g), event: Object.assign({}, e, { closes: closeOf(e) }), closed: R.today > closeOf(e), limit: limitOf(R.S, g), mg: mgFree(R.S, g).map(x => strip(x.p)), mgt: mgTaken(R.S, g), more: canMore(R, g), lims: R.S.meta.lim, contact: R.S.meta.contact, map: mapView(R.S, g, R.ms) }; }
  const canMore = (R, g) => { const e = evOf(R.S, g.ev); return g.status === 'booked' && !g.shut && !!e.open && R.today <= closeOf(e) && restOf(R.S, g) > 0; };
  const strip = g => { const o = JSON.parse(JSON.stringify(g)); delete o.code; return o; };
  /** what a viewing-only administrator receives: everything except the access codes, because a code gives the right to book */
  function noCodes(S) { const o = JSON.parse(JSON.stringify(S)); o.groups.forEach(g => { g.code = ''; }); o.meta.admins.forEach(a => { a.code = ''; }); return o; }
  function doBook(R, g, list, admin, why) {
    list = adopt(R, g, list, admin);
    const S = R.S, was = g.status === 'booked', more = was && !admin, had = seatsOf(g), people = more ? keepBooked(g, takePeople(g, list, S, admin)) : takePeople(g, list, S, admin), er = checkPeople(S, g, people, admin); if (er.length) throw new Error(er[0].m);
    if (more && people.reduce((a, p) => a + need(p), 0) <= had) throw new Error('Nobody new is marked as attending. Your confirmed booking stays as it is.');
    const seatless = people.find(p => need(p) && !p.t); if (seatless) throw new Error('Choose a table for ' + fullName(seatless) + '.');
    const w = heldBy(S, g.ev, g.id, R.ms), clash = people.find(p => need(p) > (p.keep || []).length && w[p.t]); if (clash) { const x = new Error('Another team is busy booking table ' + clash.t + ' at this moment. Please choose another table.'); x.code = 'SEATS'; throw x; }
    const mp = seatMap(S, g.ev, g.id), old = {}; g.people.forEach(p => (p.seats || []).forEach(s => { old[s[0] + ':' + s[1]] = 1; })); const bad = giveSeats(mp, people, admin, old);
    if (bad.length) { const b = bad[0]; const x = new Error('Table ' + b.t + ' now has only ' + b.free + ' open seat' + (b.free === 1 ? '' : 's') + ', and you need ' + b.want + '. Someone may have just booked there. Please choose again.'); x.code = 'SEATS'; throw x; }
    const rv = {}, bl = S.blocks[g.ev] || {}; if (admin) people.forEach(p => (p.seats || []).forEach(s => { const b = bl[s[0]]; if (b && b[s[1]] !== undefined) { const y = b[s[1]] || 'Reserved'; rv[y] = (rv[y] || 0) + 1; delete b[s[1]]; if (!Object.keys(b).length) delete bl[s[0]]; R.ch.blocks[g.ev] = 1; } }));
    const flag = twins(S, g, people.filter(p => p.att === 'Yes')).filter(x => x.kind === 'other');
    const d = diffPeople(g.people, people); people.forEach(p => { delete p.t; delete p.keep; }); g.people = people; release(R, g); g.status = 'booked'; freeHolds(R, g); R.ch.g[g.id] = 1; if (!g.lead || !people.some(p => p.id === g.lead)) g.lead = (people.find(p => /captain/i.test(p.occ)) || people[0]).id;
    if (!g.ref) { const u = {}; S.groups.forEach(x => { if (x.ref) u[x.ref] = 1; }); let c; do { c = 'LSA-' + g.type + Array.from({ length: 5 }, () => ABC[Math.floor(R.env.rnd() * ABC.length)]).join(''); } while (u[c]); g.ref = c; }
    g.at = R.now; g.by = !admin && captain(g) ? fullName(captain(g)) : R.who; const n = people.reduce((a, p) => a + p.seats.length, 0), tb = []; people.forEach(p => p.seats.forEach(s => { if (tb.indexOf(s[0]) < 0) tb.push(s[0]); })); tb.sort((a, b) => a - b);
    log(R, more ? 'More seats booked' : was ? 'Confirmed booking changed' : 'Booking confirmed', g, (more ? (n - had) + ' more seats, now ' : '') + n + ' seats, table ' + tb.join(', ') + (Object.keys(rv).length ? '. On reserved seats: ' + Object.keys(rv).map(y => rv[y] + ' (' + y + ')').join(', ') : '') + (why ? '. Reason: ' + why : '') + (R.popi ? '. POPIA consent confirmed' : '') + (d.length ? '. ' + d.join('; ') : ''));
    flag.forEach(x => log(R, 'Possible duplicated booking: please check', g, x.w + ' is also booked for ' + x.team + ' at ' + x.ev + ', table ' + x.t + '. See the Exceptions tab'));
    R.mail = { g, was }; return n;
  }
  const A = {   // administrators only
    refresh: () => null,
    twins: (R, a) => twins(R.S, gOf(R, a.id), (a.people || []).slice(0, 200)),
    /* an administrator has looked at a possible duplicate and it is in order (or takes that back) */
    exok: (R, a) => { const x = exceptions(R.S).find(e => e.key && e.key === a.key), m = R.S.meta; if (!x) throw new Error('This exception is no longer there. Refresh and look again.'); if (x.k === 'sure') throw new Error('This is one person with duplicated seats. Change or cancel one of the bookings.'); const live = {}; exceptions(R.S).forEach(e => { if (e.key && (m.okx || {})[e.key]) live[e.key] = m.okx[e.key]; }); if (a.on) live[x.key] = R.who + ', ' + R.now.slice(0, 10); else delete live[x.key]; m.okx = live; R.ch.meta = true; log(R, a.on ? 'Exception checked, in order' : 'Exception opened again', null, EXK[x.k][0] + ': ' + x.who + '. ' + x.det); },
    hold: (R, a) => { const g = gOf(R, a.id); needPlan(R, g.ev); return hold(R, g, a.t, false, true); },
    book: (R, a) => { R.popi = a.popi === true; const g = gOf(R, a.id), np = needPlan(R, g.ev), e = evOf(R.S, g.ev), why = clean(a.why, 300); if (g.status === 'booked' && !why) throw new Error('Give a reason for changing a confirmed booking.'); doBook(R, g, a.people, true, (isLate(e, R.today) ? 'Within 30 days of the event. ' : '') + why); },
    draft: (R, a) => { const g = gOf(R, a.id); if (g.status === 'booked') throw new Error('This booking is confirmed. Confirm the change instead of saving it as unfinished.'); freeHolds(R, g); saveDraft(R, g, a.people, true); },
    cancel: (R, a) => { const g = gOf(R, a.id), why = clean(a.why, 300); if (!why) throw new Error('Give a reason for cancelling the booking.'); const n = g.people.reduce((x, p) => x + (p.seats || []).length, 0); g.people.forEach(p => { p.seats = []; }); release(R, g, true); log(R, 'Booking cancelled', g, n + ' seats released. Reason: ' + why); g.status = 'draft'; g.ref = ''; g.at = ''; g.by = ''; R.ch.g[g.id] = 1; },
    block: (R, a) => {
      if (a.on) needPlan(R, a.ev); const ev = evOf(R.S, a.ev).id, m = seatMap(R.S, ev), w = heldBy(R.S, ev, '', R.ms), b = R.S.blocks[ev] = R.S.blocks[ev] || {}, why = clean(a.why, 80) || 'Reserved'; let n = 0, k = 0; const ts = {};
      (a.seats || []).forEach(x => { const t = Number(x[0]), s = Number(x[1]); if (!(t >= 1 && t <= TABLES && s >= 1 && s <= SEATS)) return; const o = m[t][s]; if (a.on) { if ((o && o.g) || w[t]) { k++; return; } (b[t] = b[t] || {})[s] = why; } else if (b[t]) { delete b[t][s]; if (!Object.keys(b[t]).length) delete b[t]; } n++; ts[t] = 1; });
      R.ch.blocks[ev] = 1; log(R, a.on ? 'Seats reserved' : 'Seats released', null, evOf(R.S, ev).name + ', table ' + Object.keys(ts).join(', ') + ': ' + n + ' seats' + (a.on ? ' (' + why + ')' : '') + (k ? '. ' + k + ' seats that are booked, or being booked now, were left alone' : '')); return { n, skipped: k };
    },
    code: (R, a) => { const g = gOf(R, a.id); if (g.type === 'G') throw new Error('Management and guest bookings are made by the administrators, so they have no access code.'); const had = !!g.code; g.code = newCode(R.S, g.type, R.env); if (!g.lead && g.people.length) g.lead = (g.people.find(p => /vice/i.test(p.occ)) || g.people[0]).id; R.ch.g[g.id] = 1; log(R, had ? 'Access code replaced' : 'Access code made', g, 'For ' + fullName(captain(g))); },
    /* the one event for which this team, and so its access code, may book */
    event: (R, a) => { const g = gOf(R, a.id), e = R.S.meta.events.find(x => x.id === a.ev); if (!e) throw new Error('Choose the event.'); if (g.status === 'booked') throw new Error('This booking is confirmed. Cancel it first, then change the event.'); if (g.ev === e.id) return; const o = evOf(R.S, g.ev).name; freeHolds(R, g); g.people.forEach(p => { p.seats = []; }); release(R, g, true); g.ev = e.id; R.ch.g[g.id] = 1; log(R, 'Event of the team changed', g, o + ' to ' + e.name); },
    /* the seats a team may still book but has not booked: block them, or give them back */
    shut: (R, a) => { const g = gOf(R, a.id); if (g.type === 'G') throw new Error('Management and guests are booked by the administrators.'); if (!!g.shut === !!a.on) return; g.shut = !!a.on; if (g.shut) freeHolds(R, g); R.ch.g[g.id] = 1; log(R, g.shut ? 'Unbooked seats of the team blocked' : 'Unbooked seats of the team given back', g, restOf(R.S, g) + ' seats' + (clean(a.why, 80) ? '. Reason: ' + clean(a.why, 80) : '')); },
    /* teams that have confirmed: close them for more seats, or open them again. Only the teams the administrator ticked. */
    closeb: (R, a) => {
      const S = R.S, on = a.on === true, why = clean(a.why, 80), want = new Set((Array.isArray(a.ids) ? a.ids : []).slice(0, 1000).map(String)), L = S.groups.filter(g => want.has(g.id) && g.type !== 'G' && g.status === 'booked' && !!g.shut !== on && (!on || restOf(S, g) > 0));
      if (!L.length) throw new Error(on ? 'None of these teams has seats left to close. Refresh and look again.' : 'None of these teams is closed. Refresh and look again.');
      let n = 0; const T = L.map(g => { const r = restOf(S, g); g.shut = on; if (on) freeHolds(R, g); R.ch.g[g.id] = 1; n += r; return groupName(g) + ' (' + evOf(S, g.ev).name + ', ' + r + ')'; });
      for (let i = 0; i < T.length; i += 30) log(R, on ? 'Booked teams closed for more seats' : 'Booked teams opened again', null, (why && !i ? 'Reason: ' + why + '. ' : '') + T.slice(i, i + 30).join('; '));
      return { t: L.length, n };
    },
    /* the same for a whole event: the teams' unbooked seats and, if asked, every open seat at the venue */
    rest: (R, a) => {
      const S = R.S, e = S.meta.events.find(x => x.id === a.ev); if (!e) throw new Error('Choose the event.'); const why = clean(a.why, 80), w = heldBy(S, e.id, '', R.ms); let n = 0, t = 0, k = 0; if (a.seats) needPlan(R, e.id);
      if (a.teams) S.groups.forEach(g => { if (g.ev !== e.id || g.type === 'G' || !!g.shut === !!a.on || a.on && !restOf(S, g)) return; g.shut = !!a.on; R.ch.g[g.id] = 1; t++; });
      if (a.seats) { const m = seatMap(S, e.id), b = S.blocks[e.id] = S.blocks[e.id] || {}; for (let i = 1; i <= TABLES; i++) { if (a.on) freeSeats(m, i).forEach(s => { if (w[i]) { k++; return; } (b[i] = b[i] || {})[s] = UNB + (why ? ': ' + why : ''); n++; }); else if (b[i]) { Object.keys(b[i]).forEach(s => { if (b[i][s].indexOf(UNB) === 0) { delete b[i][s]; n++; } }); if (!Object.keys(b[i]).length) delete b[i]; } } R.ch.blocks[e.id] = 1; }
      log(R, a.on ? 'Unbooked seats blocked' : 'Unbooked seats released', null, e.name + ': ' + t + ' teams, ' + n + ' seats at the venue' + (why ? '. Reason: ' + why : '') + (k ? '. ' + k + ' seats that are being booked now were left alone' : '')); return { n, t, k };
    },
    limit: (R, a) => { const g = gOf(R, a.id), n = Math.max(0, Math.min(400, Math.floor(Number(a.n)) || 0)); log(R, 'Seat limit changed', g, (seatLim(R.S, g) || 'none') + ' to ' + (n || R.S.meta.lim[g.type] * 2 || 'none') + ' attendees (members and partners)'); g.limit = n; R.ch.g[g.id] = 1; },
    lead: (R, a) => { const g = gOf(R, a.id), p = g.people.find(x => x.id === a.pid); if (!p) throw new Error('That person is not in this team.'); g.lead = p.id; R.ch.g[g.id] = 1; log(R, 'Team contact changed', g, fullName(p)); },
    /* only what an administrator added can be deleted; people and teams from the RSVP workbook stay, their booking can be cancelled */
    delteam: (R, a) => { const g = gOf(R, a.id), why = clean(a.why, 300); if (!byAdmin(g)) throw new Error('This team comes from the RSVP workbook, so it cannot be deleted. You can cancel its booking.'); if (!why) throw new Error('Give a reason for deleting.'); freeHolds(R, g); release(R, g, true); log(R, 'Team deleted', g, seatsOf(g) + ' seats released, people: ' + g.people.map(fullName).join(', ') + '. Reason: ' + why); R.S.groups = R.S.groups.filter(x => x !== g); R.ch.gone.push(g.id); },
    /* remove an event that will not take place: its lists go with it. Refused as soon as anything is booked. */
    delevent: (R, a) => {
      const S = R.S, e = S.meta.events.find(x => x.id === a.id), why = clean(a.why, 300); if (!e) throw new Error('Choose the event.'); if (!why) throw new Error('Give a reason for removing the event.'); if (S.meta.events.length < 2) throw new Error('This is the only event.');
      const G = S.groups.filter(g => g.ev === e.id); if (G.some(g => g.status !== 'open' || g.people.some(p => (p.seats || []).length || p.att)) || S.groups.some(g => g.people.some(p => p.from && G.some(x => x.id === p.from)))) throw new Error('There are bookings for ' + e.name + '. Cancel them or move the teams first.');
      const n = G.reduce((x, g) => x + g.people.length, 0); log(R, 'Event removed', null, e.name + ', ' + e.date + ', ' + e.host + ': ' + G.length + ' groups, ' + n + ' people on its lists: ' + G.map(g => g.people.map(fullName).join(', ')).join('; ') + '. Reason: ' + why);
      G.forEach(g => R.ch.gone.push(g.id)); S.groups = S.groups.filter(g => g.ev !== e.id); S.meta.events = S.meta.events.filter(x => x !== e); delete S.blocks[e.id]; R.ch.blocks[e.id] = 1; const k = key(e.name); S.meta.evx = (S.meta.evx || []).filter(x => x !== k).concat([k]); S.meta.lists = fixLists(S, S.meta.lists); R.ch.meta = true; return { g: G.length, n };
    },
    /* give an event another number and name; its teams, codes and people stay */
    renumber: (R, a) => {
      const S = R.S, e = S.meta.events.find(x => x.id === a.id), to = String(a.to || ''), name = clean(a.name, 40); if (!e || !/^E\d{1,2}$/.test(to) || !name) throw new Error('Choose the event and its new number.'); if (to !== e.id && S.meta.events.some(x => x.id === to)) throw new Error('That number is in use.');
      const o = e.name, id = e.id; if (to !== id) { S.groups.forEach(g => { if (g.ev === id) { g.ev = to; R.ch.g[g.id] = 1; } }); if (S.blocks[id]) { S.blocks[to] = S.blocks[id]; delete S.blocks[id]; R.ch.blocks[to] = 1; } e.id = to; } renameEv(R, e, name);
      if (typeof a.own === 'boolean') { e.own = a.own || undefined; if (a.own) e.open = false; } R.ch.meta = true; log(R, 'Event number changed', null, o + ' is now ' + name + (e.own ? '. It has a hall of its own: the seating layout follows' : ''));
    },
    delperson: (R, a) => { const g = gOf(R, a.id), why = clean(a.why, 300), p = g.people.find(x => x.id === a.pid); if (!p) throw new Error('That person is not in this team.'); if (p.src === 'file') throw new Error('This person comes from the RSVP workbook, so he or she cannot be deleted. Change the booking and choose No instead.'); if (!why) throw new Error('Give a reason for deleting.'); if (g.people.length < 2) throw new Error('This is the only person. Delete the whole team instead.'); const n = (p.seats || []).length; if (n && n === seatsOf(g)) throw new Error('This is the only person with a seat. Cancel the booking first.'); g.people = g.people.filter(x => x !== p); if (g.lead === p.id) g.lead = g.people[0].id; R.ch.g[g.id] = 1; log(R, 'Person deleted', g, fullName(p) + (n ? ', ' + n + ' seats released' : '') + '. Reason: ' + why); },
    move: (R, a) => { const g = gOf(R, a.id), h = gOf(R, a.to), p = g.people.find(x => x.id === a.pid); if (!p) throw new Error('That person is not in this team.'); if (g.status === 'booked' || h.status === 'booked') throw new Error('One of these teams has a confirmed booking. Cancel or change the booking first.'); if (p.id === g.lead) throw new Error('The team contact cannot be moved.'); g.people = g.people.filter(x => x !== p); h.people.push(p); R.ch.g[g.id] = R.ch.g[h.id] = 1; log(R, 'Person moved to another team', h, fullName(p)); },
    /* one booking for board members, MRS staff or guests: the group of that name at the event, made when it is not there yet */
    guests: (R, a) => {
      const team = clean(a.team, 60); if (!team) throw new Error('Fill in a name for this group.'); if (!R.S.meta.events.some(e => e.id === a.ev)) throw new Error('Choose the event.');
      let g = R.S.groups.find(x => x.type === 'G' && x.ev === a.ev && key(x.team) === key(team)); if (g) return { id: g.id };
      g = { id: nextId(R.S, 'g'), type: 'G', n: 1, team, st: '', rg: '', ev: a.ev, code: '', limit: 0, status: 'open', ref: '', at: '', by: '', lead: '', people: [] }; R.S.groups.push(g); R.ch.g[g.id] = 1; log(R, 'Group for a booking added', g, ''); return { id: g.id };
    },
    team: (R, a) => {
      const t = 'RSG'.indexOf(a.type) >= 0 && a.type ? a.type : 'R', team = clean(a.team, 60), nm = clean(a.name, 60), sn = clean(a.sur, 60); if (!team || !nm || !sn) throw new Error('Fill in the team or mine, and the name and surname of the contact person.'); if (!R.S.meta.events.some(e => e.id === a.ev)) throw new Error('Choose the event.');
      let n = 1; R.S.groups.forEach(g => { if (key(g.team) === key(team) && g.ev === a.ev && g.type === t) n = Math.max(n, (g.n || 1) + 1); });
      const occ = t === 'R' ? 'RTM Captain' : t === 'S' ? 'SFR Captain' : 'MNGMNT', p = { id: nextId(R.S, 'p'), k: pkey(team, nm, sn), name: nm, sur: sn, occ, cell: cell(a.cell), alt: '', email: '', att: '', partner: '', aw: '', aw0: '', exp: 0, pt: '', src: 'administrator', seats: [] };
      const g = { id: nextId(R.S, 'g'), type: t, n, team, st: clean(a.st, 30), rg: clean(a.rg, 40), ev: a.ev, code: '', limit: 0, status: 'open', ref: '', at: '', by: '', lead: p.id, people: [p] }; if (t !== 'G') g.code = newCode(R.S, t, R.env); R.S.groups.push(g); R.ch.g[g.id] = 1; log(R, 'Team added', g, 'Contact: ' + fullName(p)); return { id: g.id };
    },
    events: (R, a) => { if (typeof a.find === 'boolean' && a.find !== (R.S.meta.find !== false)) { R.S.meta.find = a.find; log(R, 'Find my table ' + (a.find ? 'opened' : 'closed'), null, 'The page behind the QR code'); } (a.events || []).forEach(x => { const e = R.S.meta.events.find(y => y.id === x.id); if (!e) return; const o = JSON.stringify(e); if (/^\d{4}-\d\d-\d\d$/.test(x.date)) e.date = x.date; e.host = clean(x.host, 80); { const n = clean(x.name, 40); if (n && n !== e.name) renameEv(R, e, n); } if (x.open && !e.open) needPlan(R, e.id); e.open = !!x.open; e.close = /^\d{4}-\d\d-\d\d$/.test(x.close) ? x.close : ''; if (JSON.stringify(e) !== o) log(R, 'Event settings changed', null, e.name + ': ' + e.date + ', ' + e.host + ', ' + (e.open ? 'open' : 'closed') + ' for booking, closes ' + closeOf(e)); }); if (a.lim) { ['R', 'S'].forEach(k => { const n = Math.floor(Number(a.lim[k])); if (n > 0 && n <= 100 && n !== R.S.meta.lim[k]) { log(R, 'Team limit changed', null, TYPES[k] + ': ' + R.S.meta.lim[k] + ' to ' + n); R.S.meta.lim[k] = n; } }); } R.ch.meta = true; },
    admin: (R, a) => {
      const L = R.S.meta.admins; R.ch.meta = true; const x = L.find(y => key(y.name) === key(a.name));
      if (a.do === 'add') { const n = clean(a.name, 40); if (!n) throw new Error('Fill in a name.'); if (x) throw new Error(n + ' is already an administrator.'); L.push({ name: n, email: clean(a.email, 100), code: newCode(R.S, 'M', R.env), active: true, view: !!a.view }); log(R, 'Administrator added', null, n + (a.view ? ', viewing only' : ', full access')); return; }
      if (!x) throw new Error('Administrator not found.'); if (a.do === 'code') { x.code = newCode(R.S, 'M', R.env); log(R, 'Administrator access code replaced', null, x.name); return x.name === R.who ? { code: x.code } : null; }
      if (a.do === 'rights') { if (x.name === R.who) throw new Error('You cannot change your own rights.'); x.view = !x.view; log(R, 'Administrator rights changed', null, x.name + ': ' + (x.view ? 'viewing only' : 'full access')); }
      if (a.do === 'active') { if (x.name === R.who) throw new Error('You cannot switch off your own access.'); x.active = !x.active; log(R, x.active ? 'Administrator switched on' : 'Administrator switched off', null, x.name); }
    },
    upload: (R, a) => apply(R, a),
    note: (R, a) => { const g = a.id ? gOf(R, a.id) : null; log(R, clean(a.act, 60), g, clean(a.det, 300)); }
  };
  const gOf = (R, id) => { const g = R.S.groups.find(x => x.id === id); if (!g) throw new Error('That team was not found. Refresh and try again.'); return g; };
  function saveDraft(R, g, list, admin) { list = adopt(R, g, list, admin); const p = takePeople(g, list, R.S, admin); const d = diffPeople(g.people, p); p.forEach(x => { delete x.t; x.seats = []; }); g.people = p; release(R, g); if (d.length || g.status === 'open') { g.status = 'draft'; R.ch.g[g.id] = 1; log(R, 'Details saved, not yet confirmed', g, d.join('; ')); } }
  const C = {   // captains only, and only for their own team
    refresh: () => null,
    twins: (R, a, g) => twins(R.S, g, (a.people || []).slice(0, 200)),
    hold: (R, a, g) => { openFor(R, g); return hold(R, g, a.t, g.status === 'booked'); },
    draft: (R, a, g) => { openFor(R, g); if (g.status === 'booked') throw new Error('Your booking is already confirmed. Confirm the extra seats instead of saving them.'); freeHolds(R, g); saveDraft(R, g, a.people, false); },
    book: (R, a, g) => { R.popi = a.popi === true; openFor(R, g); if (a.sure !== true) throw new Error('Please confirm that the details are correct.'); doBook(R, g, a.people, false, ''); },
    note: (R, a, g) => { log(R, a.act === 'wa' ? 'WhatsApp message opened' : 'Booking confirmation downloaded', g, ''); }
  };
  function openFor(R, g) { needPlan(R, g.ev); const e = evOf(R.S, g.ev), c = R.S.meta.contact; if (g.shut) throw new Error('Seats that your team did not book are no longer available. Please contact ' + c + ' or your MRS Rescue Station Manager.'); if (!e.open) throw new Error('Seat booking is not open for ' + e.name + '. Please contact ' + c + '.'); if (R.today > closeOf(e)) throw new Error('Bookings for ' + e.name + ' closed on ' + closeOf(e) + '. Please contact ' + c + '.'); }

  /** One request. S is changed in place; the result lists what must be saved. env: {now: ISO text, today, rnd()} */
  /** an administrator's change may not push the limits of an event over the venue. Loading a workbook, the general limits and bookings go through: there the app lowers the limits itself. */
  function guard(R, fn, f0) {
    const f = refit(R.S), free = /^(upload|events|book|cancel)$/.test(fn), sp = (o, k) => 'Proto ' + o[k].R + ' and SFR ' + o[k].S;
    R.S.meta.events.forEach(e => {
      const b = f[e.id], a = f0[e.id] || { R: b.set.R, S: b.set.S, set: b.set, sum: 0, room: b.cap, ok: true }, less = (b.R < b.set.R || b.S < b.set.S) && (b.R < a.R || b.S < a.S) || !b.ok && b.room < a.room;
      if (less && !free) throw new Error('This cannot be done: the limits for ' + e.name + ' would then allow more seats than the venue has. ' + (a.room > 0 ? 'There is room for ' + a.room + ' more seat' + (a.room === 1 ? '' : 's') + '.' : 'There is no room left.') + ' First lower the limit of another team, or block unbooked seats.');
      if (a.R !== b.R || a.S !== b.S) { if (b.cut) log(R, 'Team limits lowered by the app', null, e.name + ': the limits allow ' + b.want + ' seats and ' + b.cap + ' are available. In use now: Proto ' + b.R + ' and SFR ' + b.S + ' members per team, ' + b.sum + ' seats'); else if (f0[e.id] && f0[e.id].cut) log(R, 'Team limits back to the settings', null, e.name + ': ' + sp(b, 'set') + ' members per team, ' + b.sum + ' seats'); }
    });
  }
  function handle(S, req, env) {
    const code = String(req.code || '').toUpperCase().replace(/[^A-Z0-9]/g, ''), R = { S, env, now: env.now, today: env.today, ms: env.ms || Date.now(), ch: { g: {}, gone: [], blocks: {}, meta: false, audit: [], holds: false }, mail: null };
    const ad = /^M[A-Z0-9]{5}$/.test(code) ? S.meta.admins.find(a => a.active && a.code === code) : null, g = !ad && /^[RS][A-Z0-9]{5}$/.test(code) ? S.groups.find(x => x.code === code) : null;
    if (!ad && !g) { const x = new Error('That access code was not recognised. If you have forgotten your code, please contact ' + S.meta.contact + '.'); x.code = 'AUTH'; throw x; }
    const seq = S.meta.seq; let out = null, view; const f0 = refit(S);
    if (ad) { R.who = ad.name; R.role = ad.view ? 'Administrator (viewing only)' : 'Administrator'; if (req.fn === 'login') log(R, 'Logged in', null, ''); else if (req.fn === 'logout') log(R, 'Logged out', null, ''); else { if (!Object.prototype.hasOwnProperty.call(A, req.fn)) throw new Error('Unknown request.'); if (ad.view && req.fn !== 'refresh' && req.fn !== 'note') { const x = new Error('Your access is for viewing only.'); x.code = 'VIEW'; throw x; } out = A[req.fn](R, req.args || {}); guard(R, req.fn, f0); }
      view = { role: 'admin', me: ad.name, viewer: !!ad.view, state: ad.view ? noCodes(S) : S }; }
    else { const cp = captain(g); R.who = fullName(cp); R.role = g.type === 'R' ? 'RTM Captain' : 'SFR Captain'; if (req.fn === 'login') log(R, 'Logged in', g, ''); else if (req.fn === 'logout') { freeHolds(R, g); log(R, 'Logged out', g, ''); } else { if (!Object.prototype.hasOwnProperty.call(C, req.fn)) throw new Error('Unknown request.'); out = C[req.fn](R, req.args || {}, g); }
      refit(S); view = capView(R, g); }
    if (S.meta.seq !== seq) R.ch.meta = true;
    let mail = null; if (R.mail) { const c = captain(R.mail.g), m = message(S, R.mail.g, R.mail.was); mail = { to: mailOk(c.email) ? c.email : '', subject: m.subject, body: m.body, g: R.mail.g, who: R.who, role: R.role }; }
    return { view, out, ch: R.ch, mail };
  }
  /* who made the booking, for the bottom of every confirmation. The captain may book for the team without attending. */
  function booker(g) {
    const k = key(g.by), is = p => key(fullName(p)) === k || (w => w && key(fullName(w)) === k)(wasName(p)), c = captain(g), p = k && (c && is(c) ? c : g.people.find(is));
    if (p) return { name: fullName(p), role: p.occ, cell: p.cell, away: !(p.seats || []).length, at: g.at }; return { name: g.by, role: g.by && !/\s/.test(g.by.trim()) ? 'MRS administrator' : '', cell: '', away: false, at: g.at };
  }
  const bookedBy = (g, cellToo) => { const b = booker(g); return [b.name, b.role].filter(Boolean).join(', ') + (cellToo && b.cell ? ', ' + b.cell : '') + ', on ' + b.at + (b.away ? '. ' + AWAY : ''); }, AWAY = 'This person made the booking for the team, but does not attend the event.';
  function message(S, g, changed) {
    const e = evOf(S, g.ev), n = g.people.reduce((a, p) => a + (p.seats || []).length, 0);
    const L = g.people.filter(p => (p.seats || []).length).map(p => fullName(p) + (p.partner === 'Yes' ? ' + partner' : '') + ': table ' + tabs(p) + (dietOk(p.diet) !== DIET[0] || p.partner === 'Yes' && dietOk(p.diet2) !== DIET[0] ? '. Dietary requirements: ' + dietTxt(p) : ''));
    return { subject: 'MRS Long Service Awards: booking ' + (changed ? 'changed' : 'confirmed') + ' ' + g.ref + ' for ' + longDay(e.date), body: 'Good day ' + captain(g).name + ',\n\nYour booking for the MRS Long Service Awards is ' + (changed ? 'updated' : 'confirmed') + '.\n\nReference: ' + g.ref + '\nTeam / Mine: ' + g.team + '\nEvent: ' + e.name + '\nEvent date: ' + longDay(e.date) + '\nHost mine: ' + e.host + '\nSeats booked: ' + n + '\n\n' + L.join('\n') + '\n\nYour booking is confirmed, so you cannot change it. ' + RULE(S.meta.contact) + (g.type !== 'G' && !g.shut && restOf(S, g) ? '\n\n' + MORE : '') + '\n\nFind your table on the evening: scan the QR code, or open ' + findUrl(g.ev) + ' and type your name. No access code is needed. This link and QR code are only for ' + longDay(e.date) + ' (' + e.name + '). Every event has its own.\n\nQuestions? Email ' + S.meta.contact + ' or phone ' + TEL + '.\n\nBooking made by: ' + bookedBy(g) + '\n\n' + RSV + '\n\nMines Rescue Services South Africa' };
  }
  return { booker, bookedBy, NOPLAN, ownHall, wasName, POPI, limInfo, overMsg, TEL, RSV, isMrs, MRSBK, EXK, exceptions, twins, twinMsg, nkey, DIET, dietOk, dietTxt, fits, refit, fitOf, QCOL, byAdmin, MORE, UNB, seatsOf, allowed, restOf, RULE, LIMITS, FIND, findUrl, qrUrl, longDay, ENTER, route, find, handle, plan, newState, noCodes, today, holder, newCode, allCodes, OCC, AW, TYPES, TABLES, SEATS, PLAN, VENUE, notesSvg, COLS, toRow, fromRow, awType, seatMap, mapView, freeSeats, autoPlace, suggest, checkPeople, cell, cellOk, mailOk, local, phoneMsg, need, evOf, closeOf, isLate, limitOf, seatLim, isMg, stem, capsOf, mgOf, mgFree, mgTaken, byCaps, guestExp, gFree, captain, fullName, groupName, tabs, key, clean, message, addDays };
})();
if (typeof module !== 'undefined') module.exports = LSA;
