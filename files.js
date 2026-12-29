/* Excel reading and writing, and PDF pages. Libraries are loaded from vendor/ only when needed. */
const Files = (() => {
  const lib = {}, load = (src, test) => lib[src] = lib[src] || (test() ? Promise.resolve() : new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => { delete lib[src]; no(new Error('A part of the app did not load. Check the internet connection and try again.')); }; document.head.append(s); }));
  const xl = () => load('vendor/exceljs.min.js', () => window.ExcelJS), zip = () => load('vendor/fflate.js', () => window.fflate);
  const pdfLib = async () => { await load('vendor/jspdf.umd.min.js', () => window.jspdf); await load('vendor/jspdf.plugin.autotable.min.js', () => window.jspdf && window.jspdf.jsPDF.API.autoTable); };
  const qrD = {}, b64 = async u => { const x = await fetch(u); if (!x.ok) throw new Error('The QR code of this event could not be loaded.'); const b = await x.blob(); return new Promise(ok => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(b); }); }, qrPic = async ev => qrD[ev] = qrD[ev] || await b64('assets/qr/' + ev + '.png');
  const pics = {}, pic = async sfr => { const f = sfr ? 'assets/sfr-badge.jpg' : 'assets/mrs-badge.png'; if (!pics[f]) { const b = await (await fetch(f)).blob(); pics[f] = await new Promise(ok => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(b); }); } return pics[f]; };

  /* ---- read the RSVP workbook: only the sheets that are needed, so large workbooks open quickly ---- */
  const un = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(d)).replace(/&amp;/g, '&');
  const colNo = r => { let n = 0; for (const c of r) { const k = c.charCodeAt(0); if (k < 65) break; n = n * 26 + k - 64; } return n - 1; };
  function parseBook(bytes, ff) {
    let meta; const dec = f => ff.strFromU8(f);
    try { meta = ff.unzipSync(bytes, { filter: f => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml)$/.test(f.name) }); } catch (e) { throw new Error('This file could not be read. Save it as an Excel workbook (.xlsx) without a password and try again.'); }
    if (!meta['xl/workbook.xml']) throw new Error('This is not an Excel workbook (.xlsx).');
    const rel = {}; for (const m of dec(meta['xl/_rels/workbook.xml.rels']).matchAll(/<Relationship\b[^>]*>/g)) rel[m[0].match(/\bId="([^"]+)"/)[1]] = m[0].match(/\bTarget="([^"]+)"/)[1];
    const sheets = {}; for (const m of dec(meta['xl/workbook.xml']).matchAll(/<sheet\b[^>]*>/g)) { const t = rel[m[0].match(/r:id="([^"]+)"/)[1]]; sheets[un(m[0].match(/\bname="([^"]*)"/)[1]).trim().toLowerCase()] = t.startsWith('/') ? t.slice(1) : 'xl/' + t; }
    const ss = []; if (meta['xl/sharedStrings.xml']) for (const m of dec(meta['xl/sharedStrings.xml']).matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) { let s = ''; for (const t of (m[1] || '').replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) s += t[1]; ss.push(un(s)); }
    return name => {
      const path = sheets[name.toLowerCase()]; if (!path) return null; const f = ff.unzipSync(bytes, { filter: x => x.name === path })[path]; if (!f) return null;
      const out = []; const x = dec(f);
      for (const r of x.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)) { const row = []; for (const c of r[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) { if (!c[2]) continue; const i = colNo(c[1].match(/\br="([A-Z]+)/)[1]), t = (c[1].match(/\bt="(\w+)"/) || [])[1], v = (c[2].match(/<v[^>]*>([\s\S]*?)<\/v>/) || [])[1]; row[i] = t === 's' ? ss[Number(v)] : t === 'inlineStr' ? un([...c[2].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(q => q[1]).join('')) : t === 'str' ? un(v || '') : t === 'e' || v == null ? '' : t === 'b' ? v : Number(v); } const n = Number((r[1].match(/\br="(\d+)"/) || [])[1]) || out.length + 1; out[n - 1] = row; }
      for (let i = 0; i < out.length; i++) out[i] = out[i] || []; return out;
    };
  }
  const iso = v => typeof v === 'number' ? new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10) : /^\d{4}-\d\d-\d\d/.test(v || '') ? v.slice(0, 10) : (m => m ? m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : '')(String(v || '').match(/^(\d{1,2})[\/. -](\d{1,2})[\/. -](\d{4})/));
  function readRsvp(bytes, ff) {
    const get = parseBook(bytes, ff), sh = get('Actual Data RSVP'); if (!sh) throw new Error('The workbook has no sheet called "Actual Data RSVP".');
    const norm = s => String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();
    const hi = sh.slice(0, 15).findIndex(r => { const n = r.map(norm); return n.includes('team / mine') && n.includes('surname'); }); if (hi < 0) throw new Error('The heading row with "Team / Mine" and "Surname" was not found on the sheet "Actual Data RSVP".');
    const H = {}; for (let i = 0; i < sh[hi].length; i++) { const k = norm(sh[hi][i]); if (k && !(k in H)) H[k] = i; }
    const miss = ['region', 'name', 'occupation', 'event'].filter(k => !(k in H)); if (miss.length) throw new Error('These columns are missing from the sheet: ' + miss.join(', ') + '.');
    const rows = []; let blank = 0;
    for (const r of sh.slice(hi + 1)) {
      const g = k => { const v = r[H[k]]; return v == null ? '' : v; }, s = k => String(g(k)).trim();
      if (!s('name') && !s('surname')) { if (r.some(x => x !== '' && x != null)) blank++; continue; }
      let aw = '', n = 0; for (const a of LSA.AW) if (Number(g(a.toLowerCase()))) { aw = a; n++; }
      const m = s('award type').match(/(\d+)\s*years?\s*(proto|sfr)/i), aw2 = m ? (/sfr/i.test(m[2]) ? 'SFR ' : 'Proto ') + m[1] + ' Yr' : '';
      const awBad = n > 1 ? 'more than one award is marked; the last one was used.' : aw && aw2 && aw !== aw2 ? 'the award columns say ' + aw + ' but the award type says ' + aw2 + '; the columns were used.' : '';
      rows.push({ st: s('station'), rg: s('region'), team: s('team / mine') || 'No team', name: s('name'), sur: s('surname'), occ: s('occupation'), evName: s('event'), date: iso(g('event date')), host: s('host mine'), aw: aw || aw2, awBad, exp: Number('expected seats' in H ? g('expected seats') : g('total attendees')) || 0, pt: String('table per upload' in H ? g('table per upload') : g('table number allocated')).trim(), cell: s('cellular phone number'), alt: s('alternative contact number'), email: s('email address'), diet: s('dietary requirements') });
    }
    const V = get('Validation Lists'), lists = { stations: [], regions: [], teams: [] };
    if (V) { const h = (V[0] || []).map(norm), at = k => h.indexOf(k); for (const r of V.slice(1)) { const c = k => String(r[at(k)] == null ? '' : r[at(k)]).trim(); if (c('station')) lists.stations.push(c('station')); if (c('region') && c('event') && !/xxxx|total/i.test(c('region'))) lists.regions.push({ r: c('region'), e: c('event'), d: iso(r[at('event date')]), h: c('host mine') }); if (c('teams')) lists.teams.push({ t: c('teams'), r: c('assigned region') }); } }
    if (V) { const di = (V[0] || []).map(norm).indexOf('event date'); let n = V.length; while (n && !V[n - 1].slice(0, 15).some(x => x != null && x !== '')) n--; lists.raw = V.slice(0, Math.min(n, 400)).map((r, i) => Array.from({ length: 15 }, (_, j) => r[j] == null ? '' : i && j === di && typeof r[j] === 'number' ? iso(r[j]) : r[j])); }
    return { rows, blank, lists: V ? lists : null };
  }
  const read = async file => { await zip(); return readRsvp(new Uint8Array(await file.arrayBuffer()), window.fflate); };

  /* ---- Excel out ---- */
  const RED = 'FFC8102E', stamp = () => new Date().toLocaleString('en-ZA', { dateStyle: 'medium', timeStyle: 'short' });
  const brand = [{ text: 'MINES RESCUE SERVICES ', font: { name: 'Arial Black', size: 14, bold: true } }, { text: 'South Africa', font: { name: 'Great Vibes', size: 18 } }];
  const safeV = v => typeof v === 'string' && /^[=@]/.test(v) ? "'" + v : v;
  const line = { style: 'thin', color: { argb: 'FFBFBFBF' } }, box = { top: line, left: line, bottom: line, right: line };
  const dlName = s => s.replace(/[^\w .-]+/g, ' ').replace(/\s+/g, ' ').trim();
  /* a number in the total line becomes a formula that adds the column (and follows the Excel filter), but only when it really is that sum */
  function autoSum(b, ri, i) {
    if (!b.foot || ri !== b.rows.length || !ri || typeof b.foot[i] !== 'number' || !b.rows.every(r => r[i] == null || r[i] === '' || typeof r[i] === 'number')) return ''; const C = i < 26 ? String.fromCharCode(65 + i) : String.fromCharCode(64 + Math.floor(i / 26), 65 + i % 26);
    return b.rows.reduce((a, r) => a + (Number(r[i]) || 0), 0) === b.foot[i] ? 'SUBTOTAL(109,' + C + '7:' + C + (6 + b.rows.length) + ')' : '';
  }
  async function xlsx(spec) {
    await xl(); const wb = new ExcelJS.Workbook(); wb.creator = 'LSA Bookings'; const im = wb.addImage({ base64: await pic(spec.sfr), extension: spec.sfr ? 'jpeg' : 'png' });
    plain(wb, im, spec); if (spec.db) await dbSheets(wb, spec.db);
    return save(dlName(spec.file || spec.title) + '.xlsx', new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  }
  function plain(wb, im, spec) {
    const blocks = spec.blocks.filter(b => b.cols); const used = {};
    blocks.forEach((b0, bi) => { const b = b0.x ? Object.assign({}, b0, b0.x) : b0;
      let nm = (b.sheet || b.h || spec.title).replace(/[\\/?*[\]:]/g, ' ').slice(0, 28).trim(); if (used[nm]) nm += ' ' + (bi + 1); used[nm] = 1;
      const ws = wb.addWorksheet(nm, { views: [{ state: 'frozen', ySplit: 6 }], pageSetup: { ...PG, orientation: b.orient || spec.orient || (b.cols.length > 7 ? 'landscape' : 'portrait'), printTitlesRow: '6:6' }, properties: b.yel ? { tabColor: { argb: YEL } } : {}, headerFooter: { oddFooter: '&L&8' + (b.title || spec.title).replace(/&/g, '&&') + '&C&8Page &P of &N&R&8Printed &D' } });
      ws.addImage(im, { tl: { col: 0.1, row: 0.1 }, ext: { width: 78, height: 93 } }); ws.getRow(1).height = 26; ws.getRow(2).height = 21; ws.getRow(3).height = 16; ws.getRow(4).height = 16;
      const c0 = Math.min(2, b.cols.length); ws.getCell(1, c0).value = { richText: brand }; ws.getCell(2, c0).value = b.title || spec.title + (b.h && b.h !== spec.title ? ': ' + b.h : ''); ws.getCell(2, c0).font = { name: 'Arial', size: 13, bold: true }; ws.getCell(3, c0).value = b.sub != null ? b.sub : spec.sub || ''; ws.getCell(4, c0).value = 'Printed ' + stamp(); [3, 4].forEach(r => { ws.getCell(r, c0).font = { name: 'Arial', size: 9 }; });
      if (b.yel) { const q = ws.getCell(5, 1); for (let i = 1; i <= b.cols.length; i++) ws.getCell(5, i).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: YEL } }; q.value = YTX; q.font = { name: 'Arial', size: 9, bold: true }; }
      const hr = ws.getRow(6); b.cols.forEach((c, i) => { const q = hr.getCell(i + 1); q.value = c.t; q.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED } }; q.alignment = { wrapText: true, vertical: 'middle', horizontal: c.num ? 'center' : 'left' }; q.border = box; ws.getColumn(i + 1).width = Math.max(i ? 0 : 13, c.w || Math.min(38, Math.max(c.t.length * .7 + 3, ...b.rows.slice(0, 400).map(r => String(r[i] == null ? '' : r[i]).length + 2)))); });
      hr.height = tall(b.cols.map((c, i) => [c.t, ws.getColumn(i + 1).width]));
      b.rows.concat(b.foot ? [b.foot] : []).forEach((r, ri) => { const row = ws.addRow(r.map((v, i) => { const f = b.fx ? b.fx(ri, i) : autoSum(b, ri, i); return f ? { formula: f, result: v } : safeV(v); })); const last = b.foot && ri === b.rows.length; b.cols.forEach((c, i) => { const q = row.getCell(i + 1); q.font = { name: 'Arial', size: 9, bold: last }; q.border = box; q.alignment = { vertical: 'top', horizontal: c.num ? 'center' : 'left', wrapText: !!c.wrap }; if (b.bold && b.bold.includes(ri)) { q.font = { name: 'Arial', size: 9, bold: true, color: { argb: b.sec.includes(ri) ? 'FFFFFFFF' : 'FF000000' } }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: b.sec.includes(ri) ? 'FF2B1015' : 'FFFFF2A8' } }; } if (last) q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2A8' } }; }); });
      if (b.rows.length && !b.fx) ws.autoFilter = { from: { row: 6, column: 1 }, to: { row: 6 + b.rows.length, column: b.cols.length } };
    });
  }
  /** the Excel pack: the data sheet, the validation lists, the pivot tables that read from the data sheet, and the yellow sheets (blocks) that come straight from the app */
  async function pack(S, extra, file) {
    await xl(); await zip(); const P = Pivots, wb = new ExcelJS.Workbook(); wb.creator = 'LSA Bookings'; const im = wb.addImage({ base64: await pic(), extension: 'png' }), n0 = LSA.COLS.length, A = 'Arial';
    const top = (ws, title, sub, c0) => { ws.addImage(im, { tl: { col: 0.1, row: 0.1 }, ext: { width: 78, height: 93 } }); [26, 21, 16, 16].forEach((h, i) => { ws.getRow(i + 1).height = h; }); ws.getCell(1, c0).value = { richText: brand }; ws.getCell(2, c0).value = title; ws.getCell(2, c0).font = { name: A, size: 13, bold: true }; ws.getCell(3, c0).value = sub; ws.getCell(4, c0).value = 'Data of ' + stamp(); [3, 4].forEach(r => { ws.getCell(r, c0).font = { name: A, size: 9 }; }); };
    const page = (t, land, rep) => ({ pageSetup: { ...PG, orientation: land ? 'landscape' : 'portrait', printTitlesRow: rep }, headerFooter: foot(t) });
    const data = async (w, cols, rows, FX) => {
      const ws = w.addWorksheet('Actual Data RSVP', { views: [{ state: 'frozen', xSplit: 5, ySplit: 3, zoomScale: 90 }], properties: { tabColor: { argb: RED } }, ...page('Actual Data RSVP', 1, '2:3') });
      ws.addTable({ name: 'RSVP', ref: 'A3', headerRow: true, style: { theme: 'TableStyleLight1', showRowStripes: true }, columns: cols.map(name => ({ name, filterButton: true })), rows: rows.map(r => r.map((v, i) => FX[cols[i]] ? { formula: FX[cols[i]], result: v == null ? '' : v } : v === '' || v == null ? null : safeV(v))) });
      dataHead(ws, cols, [[53, n0, 'ADDED BY THE LSA BOOKINGS APP', 'FFC8102E'], [n0 + 1, cols.length, 'CALCULATED FOR THE PIVOT TABLES', 'FF1A1A1A']]);
      for (let i = 0; i < rows.length; i++) { const r = ws.getRow(4 + i); r.font = { name: A, size: 9 }; r.getCell(8).numFmt = 'yyyy/mm/dd'; r.getCell(8).alignment = { horizontal: 'center' }; for (let c = 10; c <= 43; c++) if (c !== 40) r.getCell(c).alignment = { horizontal: 'center' }; }
      const end = 3 + rows.length; ws.getCell(1, 9).value = 'TOTAL (follows the filter)'; ws.getCell(1, 9).font = { name: A, size: 10, bold: true };
      cols.forEach((t, i) => { if (!(i > 8 && i < 39 && t !== 'P' && t !== 'S' || i >= n0 && !/Yes\/No|Team Type/.test(t))) return; const q = ws.getCell(1, i + 1), C = P.col(i); q.value = { formula: 'SUBTOTAL(109,' + C + '4:' + C + (end + SPARE) + ')', result: rows.reduce((a, r) => a + (Number(r[i]) || 0), 0) }; q.font = { name: A, size: 10, bold: true }; q.alignment = { horizontal: 'center' }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2A8' } }; });
      [45, 46, 47, 48, 49, 50, 51, 67, 68, 69].forEach(c => { ws.getColumn(c).hidden = true; }); ws.getColumn(52).width = 34;
      cols.forEach((t, i) => { const c = ws.getColumn(i + 1), txt = i < 9 || i > 51; if (txt) c.width = Math.max(c.width || 9, Math.min(42, rows.reduce((a, r) => Math.max(a, r[i] instanceof Date ? 10 : String(r[i] == null ? '' : r[i]).length), 0) + 2)); }); ws.getRow(3).height = Math.max(62, tall(cols.map((t, i) => [t, (ws.getColumn(i + 1).width || 9) - 2])));
      const v = listSheet(w, S), pick = (t, x, n) => { const c = P.col(cols.indexOf(t)); ws.dataValidations.add(c + '4:' + c + (end + SPARE), { type: 'list', allowBlank: true, showErrorMessage: false, formulae: ["'Validation Lists'!$" + x + '$2:$' + x + '$' + n] }); };
      [['Station', 'B', v.st], ['Region', 'C', v.rg], ['Team / Mine', 'I', v.tm], ['Occupation', 'T', LSA.OCC.length + 1], ['Event', 'Q', v.ev], ['RSVP Attendance Confirmed Yes/No', 'G', v.yn], ['Attending Yes/No', 'G', v.yn], ['Partner/Spouse Attending Yes/No', 'G', v.yn], ['Dietary Requirements', 'U', LSA.DIET.length + 1], ['Partner Dietary Requirements', 'U', LSA.DIET.length + 1]].forEach(x => pick(...x)); await guardData(ws, cols, end, t => !!FX[t]);
      ws.pageSetup.paperSize = 8; ws.pageSetup.printArea = 'A1:AO' + end; return { table: 'RSVP' };
    };
    const sheet = (w, d, b) => {
      const nr = b.rf.length, nv = b.vf.length, np = b.pf.length, head = 7 + np, ws = w.addWorksheet(d.n, { views: [{ state: 'frozen', xSplit: nr + nv > 9 ? Math.min(nr, 2) : 0, ySplit: head }], ...page(d.n, nr + nv > 7, head + ':' + head) }); ws.pivotTop = head;
      top(ws, d.n, d.note, 2); const lastC = Math.max(nr + nv, 4);
      b.pf.forEach((p, i) => { const l = ws.getCell(6 + i, 1), v = ws.getCell(6 + i, 2); l.value = P.COLS[p.f]; v.value = p.v == null ? '(All)' : p.v; l.font = { name: A, size: 10, bold: true }; v.font = { name: A, size: 10 }; });
      const H = ws.getRow(head);  b.rf.concat(b.vf).forEach((f, i) => { const q = H.getCell(i + 1); q.value = i < nr ? P.COLS[f] : ' ' + P.COLS[f]; q.font = { name: A, size: 9, bold: true, color: { argb: 'FFFFFFFF' } }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: RED } }; q.alignment = { wrapText: true, vertical: 'middle', horizontal: i < nr ? 'left' : 'center' }; });
      const w0 = b.rf.map((f, i) => Math.max(i ? 11 : 20, Math.min(20, P.COLS[f].length + 5))); if (nr < 2) w0[1] = 14; w0[0] = Math.max(w0[0], ...b.pf.map(p => P.COLS[p.f].length * 1.15 + 3));
      b.L.forEach((x, k) => { const r = ws.getRow(head + 1 + k); x.c.forEach((v, i) => { const q = r.getCell(i + 1); q.value = v === '' ? '(blank)' : safeV(v); q.alignment = { horizontal: 'left', vertical: 'top', wrapText: true }; if (b.rf[i] === 7 && v instanceof Date) q.numFmt = 'yyyy/mm/dd'; if (!x.sub && !x.tot) w0[i] = Math.max(w0[i], Math.min(42, (v instanceof Date ? 10 : String(v).length) * 1.08 + 5)); }); x.s.forEach((v, i) => { const q = r.getCell(nr + i + 1); q.value = v; q.alignment = { horizontal: 'center', vertical: 'top' }; q.numFmt = '0;-0;;@'; });
        for (let i = 1; i <= nr + nv; i++) { const q = r.getCell(i); q.font = { name: A, size: 9, bold: !!(x.sub || x.tot) }; if (x.tot) q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2A8' } }; } });
      for (let i = 0; i < Math.max(nr, 2); i++) ws.getColumn(i + 1).width = w0[i]; for (let i = Math.max(nr, 2); i < nr + nv; i++) ws.getColumn(i + 1).width = nv > 15 ? 10 : nv > 6 ? 12 : 16; if (nr < 2) ws.getColumn(2).width = 16;
      H.height = tall(b.rf.concat(b.vf).map((f, i) => [P.COLS[f], ws.getColumn(i + 1).width - (i < nr ? 4 : 1)]));
      let wd = 0; for (let i = 2; i <= lastC; i++) wd += ws.getColumn(i).width || 9; [1, 2, 3, 4].forEach(r => ws.mergeCells(r, 2, r, lastC)); ws.getCell(3, 2).alignment = { wrapText: true, vertical: 'top' }; ws.getRow(3).height = Math.max(16, Math.ceil(d.note.length * 1.05 / wd) * 12.6 + 3); return ws;
    };
    const more = w => plain(w, im, extra);
    const out = await P.pack({ S, hide: extra.hide, wb, data, sheet, more, fflate: window.fflate });
    return save(dlName(file) + '.xlsx', new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  }
  /** the whole database in the layout of the "Actual Data RSVP" sheet, extra fields to the right, plus the validation lists */
  async function database(S) {
    await xl(); const wb = new ExcelJS.Workbook(); await dbSheets(wb, S);
    return save('LSA Bookings Actual Data RSVP ' + LSA.today() + '.xlsx', new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  }
  function dataHead(ws, cols, tail) {
    const W = [13.6, 16.7, 26.6, 22, 20.8, 18.3, 16, 14, 27.9, 10.9, 9.8, 10.4, 10, 8, 8, 6, 8.3, 10.3, 11.3, 7, 7.3, 7.3, 7.3, 13, 3, 7.3, 7.3, 7.3, 7.3, 7.3, 11, 3, 7.7, 7.7, 7.7, 7.7, 7.7, 11, 11, 16, 14]; cols.forEach((c, i) => { ws.getColumn(i + 1).width = W[i] || 16; });
    const band = [[1, 9, 'ATTENDEE DETAILS RSVP RECEIVED', 'FFC8102E'], [10, 24, 'QUANTITY ATTENDEES RSVP RECEIVED', 'FF1A1A1A'], [26, 31, 'QUANTITY PROTO AWARDS', 'FFC8102E'], [33, 38, 'QUANTITY SFR AWARDS', 'FF8A5A00'], [39, 39, 'QTY TOTAL', 'FF1A1A1A'], [40, 40, 'AWARD TYPE', 'FF1A1A1A'], [41, 41, 'TABLE NUMBER ALLOCATED', 'FFC8102E'], [42, 44, 'CONFIRMATIONS FROM ATTENDEES', 'FF1A1A1A'], [45, 52, 'COST ANALYSIS', 'FF6B6B6B']].concat(tail);
    ws.getCell(1, 1).value = 'Long Service Awards Data Sheet'; ws.getCell(1, 1).font = { name: 'Arial', size: 14, bold: true };
    band.forEach(([a, b, t, c]) => { if (b > a) ws.mergeCells(2, a, 2, b); const q = ws.getCell(2, a); q.value = t; q.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: c } }; q.alignment = { horizontal: 'center', wrapText: true, vertical: 'middle' }; });
    ws.getRow(2).height = 44; const h = ws.getRow(3); h.height = 62; cols.forEach((t, i) => { const q = h.getCell(i + 1); q.value = t; q.font = { name: 'Arial', size: 9, bold: true }; q.alignment = { wrapText: true, vertical: 'bottom', horizontal: 'center' }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2A8' } }; q.border = box; });
  }
  /* the height that a wrapped heading needs: [text, column width] */
  const tall = L => { const n = ([t, w]) => { w = Math.max(w, 7); let k = 1, x = 0; String(t).trim().split(/\s+/).forEach(q => { const l = q.length * 1.18; if (x && x + 1 + l > w - 1) { k++; x = 0; } if (l > w - 1) k += Math.ceil(l / (w - 1)) - 1; x += (x ? 1 : 0) + l; }); return k; }; return Math.min(8, Math.max(...L.map(n))) * 12.6 + 7; };
  const PG = { paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: { left: .315, right: .315, top: .354, bottom: .55, header: .315, footer: .315 } }, foot = t => ({ oddFooter: '&L&8' + t.replace(/&/g, '&&') + '&C&8Page &P of &N&R&8Printed &D' });
  const YEL = 'FFFFFF00', YTX = 'Yellow sheet: read directly from the LSA Bookings app, not from the sheet Actual Data RSVP.';
  const VH = ['Current Year', 'Station', 'Region', 'Event', 'Event Date', 'Host Mine', 'RSVP Qty Confirmed', 'QTY', 'Teams', 'Assigned Region', 'Occupation', 'Cost Sub Category', 'Cost Main Category', 'UOM', 'Number Attending'], VX = ['Events in the app', 'Date of the event', 'Host of the event', 'Occupations in the app', 'Dietary requirements', 'Award categories'];
  /* the sheet Validation Lists: the same columns as in the MRS workbook that was loaded, and to the right the short lists that the app itself uses */
  function listSheet(wb, S) {
    const vs = wb.addWorksheet('Validation Lists', { views: [{ state: 'frozen', ySplit: 1, zoomScale: 80 }], properties: { tabColor: { argb: YEL } }, pageSetup: { ...PG, orientation: 'landscape', printTitlesRow: '1:1' }, headerFooter: foot('Validation Lists') }), L = S.meta.lists, E = S.meta.events, day = d => /^\d{4}-\d\d-\d\d$/.test(d || '') ? new Date(d + 'T00:00:00Z') : d == null ? '' : d;
    let raw = L.raw && L.raw.length > 1 ? L.raw.slice(1) : null; if (!raw) { const n = Math.max(L.stations.length, L.regions.length, L.teams.length, LSA.OCC.length); raw = Array.from({ length: n }, (_, i) => { const r = L.regions[i] || {}, t = L.teams[i] || {}; return ['', L.stations[i], r.r, r.e, r.d, r.h, ['Yes', 'No'][i], i + 1, t.t, t.r, LSA.OCC[i], '', '', '', i + 1]; }); }
    const n = Math.max(raw.length, LSA.OCC.length, E.length); vs.addRow([...VH, '', ...VX]);
    for (let i = 0; i < n; i++) { const r = raw[i] || [], e = E[i] || {}; const q = vs.addRow([...Array.from({ length: 15 }, (_, j) => j === 4 ? day(r[j]) : r[j]), '', e.name, day(e.date), e.host, LSA.OCC[i], LSA.DIET[i], LSA.AW[i]].map(v => v == null || v === '' ? null : safeV(v))); q.font = { name: 'Arial', size: 9 }; q.alignment = { vertical: 'top', wrapText: true }; [5, 18].forEach(c => { q.getCell(c).numFmt = 'yyyy/mm/dd'; q.getCell(c).alignment = { horizontal: 'left', vertical: 'top' }; }); [8, 15].forEach(c => { q.getCell(c).alignment = { horizontal: 'center', vertical: 'top' }; }); for (let c = 1; c <= 22; c++) if (c !== 16) q.getCell(c).border = box; }
    [...VH, '', ...VX].forEach((t, i) => { const q = vs.getCell(1, i + 1); vs.getColumn(i + 1).width = [10, 9, 22, 18, 12, 32, 12, 7, 28, 19, 19, 28, 30, 11, 11, 3, 18, 12, 32, 20, 16, 14][i]; if (!t) return; q.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FFFFFFFF' } }; q.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' }; q.border = box; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: i > 15 ? 'FF1A1A1A' : RED } }; }); vs.getRow(1).height = 34;
    const q = vs.getCell(1, 24); q.value = YTX; q.font = { name: 'Arial', size: 9, bold: true }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: YEL } }; vs.getColumn(24).width = 84; vs.pageSetup.printArea = 'A1:V' + (n + 1);
    const last = c => { let k = 1; for (let i = 0; i < raw.length; i++) if (raw[i][c] != null && raw[i][c] !== '') k = i + 2; return Math.max(k, 2); }; return { st: last(1), rg: last(2), yn: 3, tm: last(8), ev: E.length + 1 };
  }
  /* Actual Data RSVP: only the cells under a yellow heading can be changed. The password is for MRS, against overwriting by accident. */
  const PW = 'MRS', FIXED = ['P', 'S', 'Potential Duplicates', 'Booking Status', 'Booking Reference', 'Booked By', 'Booked At', 'Award per MRS Database', 'Table per Upload', 'Seat Numbers', 'Person ID', 'Booking Team ID', 'Record Key', 'Record Source'], SPARE = 200;
  async function guardData(ws, cols, end, calc) {
    const n0 = LSA.COLS.length, open = cols.map((t, i) => i < n0 && t && !(i > 43 && i < 52) && !calc(t) && !FIXED.includes(t)); cols.forEach((t, i) => { ws.getCell(3, i + 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: open[i] ? 'FFFFF2A8' : 'FFD9D9D9' } }; });
    const C = t => Pivots.col(cols.indexOf(t)), SP = { 'Event Date': r => 'IFERROR(VLOOKUP(' + C('Event') + r + ",'Validation Lists'!$Q$2:$S$60,2,FALSE),\"\")", 'Host Mine': r => 'IFERROR(VLOOKUP(' + C('Event') + r + ",'Validation Lists'!$Q$2:$S$60,3,FALSE),\"\")", 'Total Attendees': r => 'IF(D' + r + '="","",SUM(' + C('Member') + r + ':W' + r + '))', 'Proto Total Awards': r => 'IF(D' + r + '="","",SUM(' + C('Proto 5 Yr') + r + ':' + C('Proto 25 Yr') + r + '))', 'SFR Total Awards': r => 'IF(D' + r + '="","",SUM(' + C('SFR 5 Yr') + r + ':' + C('SFR 25 Yr') + r + '))', 'Total Awards': r => 'IF(D' + r + '="","",' + C('Proto Total Awards') + r + '+' + C('SFR Total Awards') + r + ')' };
    for (let r = 4; r <= end + SPARE; r++) { const row = ws.getRow(r), sp = r > end; cols.forEach((t, i) => { if (!open[i] && !(sp && SP[t])) return; const q = row.getCell(i + 1); if (open[i]) q.protection = { locked: false }; if (sp) { if (SP[t]) q.value = { formula: SP[t](r), result: '' }; q.font = { name: 'Arial', size: 9 }; if (i < n0) { q.border = box; if (open[i]) q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFDF0' } }; } if (t === 'Event Date') q.numFmt = 'yyyy/mm/dd'; if (i > 8 && i < 43) q.alignment = { horizontal: 'center' }; } }); }
    ws.getCell(1, 4).value = 'Yellow headings: you may change these. Grey headings: locked. New people: use the empty lines below the list. Attendance, partners and table numbers: the app ignores changes made here. Change bookings in the app only.'; ws.getCell(1, 4).font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FFC8102E' } }; ws.mergeCells(1, 4, 1, 8); ws.getCell(1, 4).alignment = { wrapText: true, vertical: 'top' }; ws.getRow(1).height = 50;
    await ws.protect(PW, { selectLockedCells: true, selectUnlockedCells: true, formatColumns: true, formatRows: true, autoFilter: true, spinCount: 10000 });
  }
  async function dbSheets(wb, S) {
    const ws = wb.addWorksheet('Actual Data RSVP', { views: [{ state: 'frozen', xSplit: 9, ySplit: 3, zoomScale: 90 }], pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:3' }, headerFooter: { oddFooter: 'Page &P of &N' } });
    dataHead(ws, LSA.COLS, [[53, LSA.COLS.length, 'ADDED BY THE LSA BOOKINGS APP', 'FFC8102E']]);
    S.groups.forEach(g => g.people.forEach(p => { const r = LSA.toRow(S, g, p).map(safeV); r[7] = r[7] ? new Date(r[7] + 'T00:00:00Z') : ''; const row = ws.addRow(r); row.getCell(8).numFmt = 'yyyy/mm/dd'; }));
    ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: Math.max(4, ws.rowCount), column: LSA.COLS.length } };
    const end = Math.max(4, ws.rowCount), D = []; S.groups.forEach(g => g.people.forEach(p => D.push(LSA.toRow(S, g, p)))); ws.getCell(1, 9).value = 'TOTAL (follows the filter)'; ws.getCell(1, 9).font = { name: 'Arial', size: 10, bold: true };
    LSA.COLS.forEach((t, i) => { if (i < 9 || i > 38 || !t || t === 'P' || t === 'S') return; const q = ws.getCell(1, i + 1), C = ws.getColumn(i + 1).letter; q.value = { formula: 'SUBTOTAL(109,' + C + '4:' + C + end + ')', result: D.reduce((a, r) => a + (Number(r[i]) || 0), 0) }; q.font = { name: 'Arial', size: 10, bold: true }; q.alignment = { horizontal: 'center' }; q.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2A8' } }; });
    ws.pageSetup.paperSize = 8; ws.pageSetup.printArea = 'A1:AO' + ws.rowCount;
    listSheet(wb, S); await guardData(ws, LSA.COLS, end, t => /^(Total Attendees|Proto Total Awards|SFR Total Awards|Total Awards|AWARD TYPE|Event Date|Host Mine|RSVP Attendance Qty Confirmed|Qty Not Confirmed|Seats Booked)$/.test(t));
  }

  /* ---- PDF ---- */
  const C = { open: [224, 52, 47], bkd: [21, 128, 61], amber: [214, 137, 16], yel: [255, 221, 0], red: [200, 16, 46] };
  function pdfMap(d, m, x, y, w) {
    const V = LSA.VENUE, B = V.box, k = w / B[2], X = v => x + (v - B[0]) * k, Y = v => y + (v - B[1]) * k, poly = (p, fill, lw) => { d.setLineWidth(lw).setDrawColor(40).setFillColor(...fill); d.lines(p.slice(1).map((q, i) => [(q[0] - p[i][0]) * k, (q[1] - p[i][1]) * k]), X(p[0][0]), Y(p[0][1]), [1, 1], 'FD', true); };
    poly(V.wall, [243, 239, 235], .35); poly(V.hall, [255, 255, 255], .2);
    const txt = (t, tx, ty, fs, c, al) => d.setFont('helvetica', 'bold').setTextColor(...c).setFontSize(fs * k * 2.83).text(t, X(tx), Y(ty), { align: al || 'center' }), bx = (r, c) => d.setFillColor(...c).rect(X(r[0]), Y(r[1]), r[2] * k, r[3] * k, 'F'), VI = [91, 45, 142], BL = [11, 92, 173];
    V.stairs.forEach(r => { d.setLineWidth(.12).setDrawColor(90).rect(X(r[0]), Y(r[1]), r[2] * k, r[3] * k); for (let i = 1; i < 7; i++) d.line(X(r[0] + r[2] * i / 7), Y(r[1]), X(r[0] + r[2] * i / 7), Y(r[1] + r[3])); });
    V.doors.forEach(p => { const a = p[2] * Math.PI / 180, T = (u, v) => [X(p[0] + u * Math.cos(a) - v * Math.sin(a)), Y(p[1] + u * Math.sin(a) + v * Math.cos(a))], c = p[4] === 'in' ? BL : p[4] === 'x' ? [26, 26, 26] : [80, 80, 80], h = p[3] ? 1.1 : .55; d.setDrawColor(255).setLineWidth(.5 * k).line(...T(-h, 0), ...T(h, 0)); d.setDrawColor(...c).setLineWidth(p[4] ? .3 * k : .16 * k);
      const leaf = s => { let q = [s * h, 0]; const pts = [[s * h, -1.1]]; for (let i = 1; i <= 6; i++) { const t = i / 6 * Math.PI / 2; pts.push([s * h - s * 1.1 * Math.sin(t), -1.1 * Math.cos(t)]); } pts.forEach(n => { d.line(...T(...q), ...T(...n)); q = n; }); }; leaf(-1); if (p[3]) leaf(1);
      if (p[4] === 'x') { const q = T(0, .7); d.setFillColor(...c).circle(q[0], q[1], .5 * k, 'F'); } });
    [19.6, 52.6].forEach(v => { d.setDrawColor(...BL).setLineWidth(.45 * k).line(X(82.4), Y(v), X(78.6), Y(v)).line(X(79.8), Y(v - .9), X(78.6), Y(v)).line(X(79.8), Y(v + .9), X(78.6), Y(v)); });
    bx(V.floor, [240, 226, 200]); bx(V.stage, [26, 26, 26]); V.screens.forEach(r => bx(r, VI)); V.back.forEach(b => { bx(b, [251, 244, 226]); txt('Dinner buffet', b[0] + b[2] / 2, b[1] + 1.6, 1.4, [107, 83, 16]); }); bx(V.sound, [43, 74, 94]); txt('Sound', 40.3, 18.5, .98, [255, 255, 255]); txt('equipment', 40.3, 19.5, .98, [255, 255, 255]); txt('Dance floor', 40.3, 47.6, 1.4, [70, 60, 50]); txt('Stage', 40.3, 52, 1.9, [255, 255, 255]); [17.1, 27.5, 53.5, 63.9].forEach(x => txt('Video screen', x, 53.9, 1.25, VI)); txt('Video screen', 40.3, 56.6, 1.25, VI); txt('Entrance', 82.8, 17.7, 1.4, BL, 'right'); txt('Entrance', 82.8, 58.3, 1.4, BL, 'right');
    V.notes.forEach(([t, nx, ny, nw, nh, c, side, two]) => { const w = side ? nh : nw, q = side ? nw : nh; d.setFillColor(c).roundedRect(X(nx - w / 2), Y(ny - q / 2), w * k, q * k, .3 * k, .3 * k, 'F'); if (side) { d.setFont('helvetica', 'bold').setTextColor(26, 26, 26).setFontSize(1.4 * k * 2.83); d.text(t, X(nx + .5), Y(ny) + d.getTextWidth(t) / 2, { angle: 90 }); } else { txt(t, nx, ny + (two ? -.2 : .5), 1.4, [26, 26, 26]); if (two) txt(two, nx, ny + 1.2, 1.15, [26, 26, 26]); } }); d.setFont('helvetica', 'normal');
    LSA.PLAN.forEach(t => { const s = m.seats[t.n], sel = m.sel && m.sel.includes(t.n), f = s.includes('.'); for (let i = 0; i < 10; i++) { const a = (i / 10) * Math.PI * 2 - Math.PI / 2, c = s[i]; d.setFillColor(...(c === '.' ? C.open : c === 'r' ? C.amber : c === 'm' ? C.yel : C.bkd)).circle(X(t.x + 1.56 * Math.cos(a)), Y(t.y + 1.56 * Math.sin(a)), .34 * k, 'F'); }
      d.setFillColor(...(sel ? C.yel : f ? C.open : /x/.test(s) || !/r/.test(s) ? C.bkd : C.amber)).circle(X(t.x), Y(t.y), 1.08 * k, 'F'); d.setTextColor(...(sel ? [0, 0, 0] : [255, 255, 255])).setFont('helvetica', 'bold').setFontSize(1.05 * k * 2.83).text(String(t.n), X(t.x), Y(t.y) + .38 * k, { align: 'center' }).setFont('helvetica', 'normal'); });
    return B[3] * k;
  }
  async function pdf(spec, o) {
    await pdfLib(); o = o || {}; const or = o.orient || spec.orient || 'portrait', d = new jspdf.jsPDF({ orientation: or, unit: 'mm', format: o.paper || 'a4', compress: true }), fs = (o.size || 8.5) * (o.paper === 'a3' ? 1.15 : 1), im = await pic(spec.sfr), W = d.internal.pageSize.getWidth(), H = d.internal.pageSize.getHeight(), M = 11, TOP = 33;
    const head = () => { d.addImage(im, spec.sfr ? 'JPEG' : 'PNG', M, 6, 18, spec.sfr ? 20.3 : 21.6, spec.sfr ? 'sfr' : 'mrs', 'FAST'); d.setTextColor(20).setFont('helvetica', 'bold').setFontSize(14).text(spec.title, M + 22, 14); d.setFont('helvetica', 'normal').setFontSize(9).setTextColor(70); d.text(d.splitTextToSize(spec.sub || '', W - M * 2 - 24).slice(0, 2), M + 22, 19.5); d.setDrawColor(...C.red).setLineWidth(.9).line(M, 29.5, W - M, 29.5); };
    head(); let y = TOP + 2; const room = n => { if (y + n > H - 14) { d.addPage(); head(); y = TOP + 2; } };
    for (const b of spec.blocks) {
      if (b.h) { room(24); d.setFont('helvetica', 'bold').setFontSize(11).setTextColor(20).text(b.h, M, y + 3); y += 6; }
      if (b.kv) { d.autoTable({ startY: y, margin: { left: M, right: M, top: TOP, bottom: 14 }, body: b.kv.map(r => r.map(String)), theme: 'plain', styles: { fontSize: 9.5, cellPadding: 1.1 }, columnStyles: { 0: { fontStyle: 'bold', cellWidth: 50 } }, willDrawPage: x => { if (x.pageNumber > 1) head(); } }); y = d.lastAutoTable.finalY + 5; }
      if (b.text) { d.setFont('helvetica', 'normal').setFontSize(9.5).setTextColor(40); const t = d.splitTextToSize(b.text, W - 2 * M); room(t.length * 4.4 + 3); d.text(t, M, y + 3); y += t.length * 4.4 + 4; }
      if (b.qr) { room(44); d.setFillColor(250, 246, 236).setDrawColor(224, 184, 76).setLineWidth(.5).roundedRect(M, y, W - 2 * M, 40, 1.5, 1.5, 'FD'); d.addImage(await qrPic(b.ev), 'PNG', M + 2, y + 2, 36, 36, 'qr' + b.ev, 'FAST'); d.setFont('helvetica', 'bold').setFontSize(13).setTextColor(20).text(b.qr, M + 42, y + 10); d.setFont('helvetica', 'normal').setFontSize(9.5).setTextColor(50).text(d.splitTextToSize(b.t, W - 2 * M - 48), M + 42, y + 16); y += 45; }
      if (b.map) { let w = W - 2 * M; const mh = H - TOP - 28; if (w * LSA.VENUE.box[3] / LSA.VENUE.box[2] > mh) w = mh * LSA.VENUE.box[2] / LSA.VENUE.box[3]; room(w * LSA.VENUE.box[3] / LSA.VENUE.box[2] + 8); y += pdfMap(d, b.map, (W - w) / 2, y, w) + 4; d.setFont('helvetica', 'normal').setFontSize(8); let lx = M; (b.map.admin ? [['Booked', C.bkd], ['Not booked', C.open], ['Reserved', C.amber], ['Entrance', [11, 92, 173]], ['Emergency exit', [26, 26, 26]]] : [['Open', C.open], ['Not available', C.bkd], ['Your table', C.yel], ['Entrance', [11, 92, 173]], ['Emergency exit', [26, 26, 26]]]).forEach(l => { d.setFillColor(...l[1]).circle(lx + 1.5, y + 1, 1.5, 'F'); d.setTextColor(40).text(l[0], lx + 4.5, y + 2); lx += 30; }); y += 7; }
      if (b.cols) { const p0 = d.getNumberOfPages(); d.autoTable({ startY: y, margin: { left: M, right: M, top: TOP, bottom: 14 }, head: [b.cols.map(c => c.t)], body: b.rows.map(r => r.map(v => v == null ? '' : String(v))), foot: b.foot ? [b.foot.map(v => v == null ? '' : String(v))] : undefined, showFoot: 'lastPage', styles: { fontSize: b.cols.length > 12 ? fs - 1.5 : fs, cellPadding: 1.2, lineColor: [205, 205, 205], lineWidth: .1, textColor: 25, overflow: 'linebreak' }, headStyles: { fillColor: C.red, textColor: 255 }, footStyles: { fillColor: [255, 242, 168], textColor: 20 }, alternateRowStyles: { fillColor: [248, 246, 243] }, columnStyles: Object.fromEntries(b.cols.map((c, i) => [i, { halign: c.num ? 'center' : 'left', cellWidth: c.mm || 'auto' }])), rowPageBreak: 'avoid', didParseCell: x => { if (b.bold && x.section === 'body' && b.bold.includes(x.row.index)) { const z = b.sec.includes(x.row.index); x.cell.styles.fontStyle = 'bold'; x.cell.styles.fillColor = z ? [43, 16, 21] : [255, 242, 168]; if (z) x.cell.styles.textColor = 255; } }, willDrawPage: x => { if (x.pageNumber > 1) head(); } }); y = d.lastAutoTable.finalY + 7; if (!b.rows.length) { d.setFontSize(9).setTextColor(90).text('Nothing to show for this selection.', M, y); y += 6; } }
    }
    const n = d.getNumberOfPages(), st = stamp(); for (let i = 1; i <= n; i++) { d.setPage(i); d.setDrawColor(190).setLineWidth(.2).line(M, H - 10.5, W - M, H - 10.5); d.setFont('helvetica', 'normal').setFontSize(8).setTextColor(90); d.text('LSA Bookings', M, H - 6.5); d.text('Page ' + i + ' of ' + n, W / 2, H - 6.5, { align: 'center' }); d.text('Printed ' + st, W - M, H - 6.5, { align: 'right' }); }
    const name = dlName(spec.file || spec.title) + '.pdf';
    if (o.print) { d.autoPrint(); const u = URL.createObjectURL(d.output('blob')); if (o.win) { o.win.location = u; return true; } }
    return save(name, d.output('blob'));
  }
  async function save(name, blob) {
    if (window.claude && window.claude.use) { const dl = await window.claude.use('downloads'); if (!dl) throw new Error('Downloads are not available in this view.'); await dl.save({ filename: name, data: blob }); return true; }
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); return true;
  }
  /* the poster of one event: the drawn background, the QR code of that event, and its name and date as they are in Settings */
  async function poster(e, day) {
    await pdfLib(); const d = new jspdf.jsPDF({ unit: 'mm', format: 'a4', compress: true }); d.addImage(await b64('assets/poster-back.jpg'), 'JPEG', 0, 0, 210, 297, 'back', 'FAST'); d.addImage(await qrPic(e.id), 'PNG', 57, 125, 96, 96, 'qr', 'FAST');
    d.setFont('helvetica', 'bold').setTextColor(18, 7, 10).setFontSize(25).text(d.splitTextToSize(e.name, 165)[0], 105, 104, { align: 'center' }); d.setFontSize(16).text(day, 105, 113, { align: 'center' });
    return save('LSA poster ' + dlName(e.name) + '.pdf', d.output('blob'));
  }
  async function qrFile(e, day) {
    const im = new Image(); im.src = await qrPic(e.id); await im.decode(); const c = document.createElement('canvas'), x = c.getContext('2d'); c.width = 800; c.height = 930; x.fillStyle = '#fff'; x.fillRect(0, 0, 800, 930); x.drawImage(im, 0, 0, 800, 800); x.fillStyle = '#12070a'; x.textAlign = 'center'; x.font = '800 48px Archivo,Arial,sans-serif'; x.fillText(e.name, 400, 836, 760); x.font = '600 34px Archivo,Arial,sans-serif'; x.fillText(day, 400, 886, 760);
    return save('LSA QR code ' + dlName(e.name) + '.png', await new Promise(ok => c.toBlob(ok, 'image/png')));
  }
  return { read, readRsvp, xlsx, database, pack, pdf, save, poster, qrFile };
})();
if (typeof module !== 'undefined') module.exports = Files;
