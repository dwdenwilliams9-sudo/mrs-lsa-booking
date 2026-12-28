/* The Excel pack: one data sheet in the layout of the MRS "Actual Data RSVP" sheet, and real Excel pivot tables that read from it.
   The pivots are written with their figures filled in, so they show in any program; Excel refreshes them when the file opens. */
const Pivots = (() => {
  'use strict';
  const X = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const col = n => { let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/', CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const MEAL = LSA.DIET.map(d => (d === 'None/Normal' ? 'Normal' : d) + ' Meals');
  /* extra columns to the right of the data sheet: they make the filters and the meal and seat counts possible */
  const EXTRA = ['Team Type', 'Seat Booked Yes/No', 'Award Recipient Yes/No', 'Special Meal Yes/No', ...MEAL, 'Total Meals', 'Seats Allowed for Team', 'Seats Not Booked Yet'];
  const COLS = LSA.COLS.map((c, i) => i === 21 ? 'Old Boys' : i === 22 ? 'Old Boy Spouse' : i === 24 ? 'P' : c).concat(EXTRA), at = n => { const i = COLS.indexOf(n); if (i < 0) throw new Error('No column ' + n); return i; };
  function rowsOf(S) {
    const out = []; S.groups.forEach(g => { const cap = LSA.captain(g) || g.people[0]; g.people.forEach(p => {
      const r = LSA.toRow(S, g, p), n = Number(r[23]) || 0, m = MEAL.map(() => 0); if (n) m[LSA.DIET.indexOf(LSA.dietOk(p.diet))]++; if (n > 1) m[LSA.DIET.indexOf(LSA.dietOk(p.diet2))]++;
      const t = String(r[40]).trim(); r[40] = /^\d+$/.test(t) ? Number(t) : t; r[24] = r[31] = '';
      out.push(r.concat([({ R: 'Proto', S: 'SFR' })[g.type] || 'Management and guests', n ? 'Yes' : 'No', p.aw ? 'Yes' : 'No', m.slice(1).some(Boolean) ? 'Yes' : 'No', ...m, n, p === cap ? LSA.allowed(S, g) : 0, p === cap ? LSA.restOf(S, g) : 0]));
    }); });
    return out;
  }
  const Q = ['Member', 'Member Spouse', 'Proto/ SFR  Manager', 'Proto/ SFR Manager Spouse', 'Liaison', 'Liaison Spouse', 'GM', 'GM spouse', 'MNGMNT', 'MNGMNT Spouse', 'MRS Staff', 'MRS Spouse', 'Total Attendees'];
  const AP = ['Proto 5 Yr', 'Proto 10 Yr', 'Proto 15 Yr', 'Proto 20 Yr', 'Proto 25 Yr', 'Proto Total Awards'], AS = ['SFR 5 Yr', 'SFR 10 Yr', 'SFR 15 Yr', 'SFR 20 Yr', 'SFR 25 Yr', 'SFR Total Awards'], AW = [...AP, ...AS, 'Total Awards'], T = 'Team / Mine', F = { st: 'Station', rg: 'Region', ev: 'Event', oc: 'Occupation', bs: 'Booking Status', ty: 'Team Type' };
  const TBL = 'TABLE NUMBER ALLOCATED', NOTE = 'Attendees are confirmed bookings, partners included. Awards are everyone in the database: choose Yes at Seat Booked for those attending.';
  const DEF = [
    { n: 'Event Summary', flat: 1, rows: [F.ev, 'Event Date', 'Host Mine'], vals: [...Q, ...AW], page: ['Seat Booked Yes/No', F.st, F.rg, F.ty, F.oc], note: NOTE },
    { n: 'Region Summary', rows: [F.ev, F.rg], vals: [...Q, ...AW], page: ['Seat Booked Yes/No', F.st, F.ty, T, F.oc], note: NOTE },
    { n: 'Station Summary', rows: [F.st, F.ev], vals: [...Q, ...AW], page: ['Seat Booked Yes/No', F.rg, F.ty, T, F.oc], note: NOTE },
    { n: 'Team Summary', rows: [F.ev, F.st, T], vals: ['Seats Allowed for Team', 'Total Attendees', 'Seats Not Booked Yet', 'Total Awards'], page: [F.bs, F.rg, F.ty], note: 'Seats allowed are the most the team limit allows, partners included. Allowed less attendees is not booked yet.' },
    { n: 'Occupation Summary', rows: [F.oc], cols: 0, vals: ['Total Attendees', ...AW], page: [F.ev, 'Seat Booked Yes/No', F.st, F.rg, F.ty], note: NOTE },
    { n: 'Attendees List', rows: [F.ev, T, 'Surname', 'Name', F.oc, TBL], vals: ['Total Attendees', 'Total Awards'], page: [['Seat Booked Yes/No', 'Yes'], F.st, F.rg, F.ty], note: 'Everybody with a booked seat. A partner is counted with the team member. Choose (All) at Seat Booked to see everyone in the database.' },
    { n: 'Seating by Table', rows: [F.ev, TBL, T, 'Surname', 'Name'], sub: 1, vals: ['Total Attendees'], page: [['Seat Booked Yes/No', 'Yes'], F.st, F.rg], note: 'Who sits at which table. The total of each table is at most 10 seats.' },
    { n: 'Award Recipients List', rows: [F.ev, 'AWARD TYPE', F.st, T, 'Surname', 'Name'], vals: AW, page: [['Award Recipient Yes/No', 'Yes'], 'Seat Booked Yes/No', F.rg, F.ty], note: 'Everyone in the database with an award this year. Choose Yes at Seat Booked for those attending.' },
    { n: 'Award Recipients Summary', rows: [F.ev, F.st], vals: AW, page: ['Seat Booked Yes/No', F.rg, F.ty, T], note: 'Everyone in the database with an award this year. Choose Yes at Seat Booked for those attending.' },
    { n: 'Meals', rows: [F.ev], vals: [...MEAL, 'Total Meals', 'Total Attendees'], page: [F.st, F.rg, F.ty, T], note: 'Meals for confirmed bookings, partners included. Total meals and total attendees must be the same.' },
    { n: 'Special Meals', rows: [F.ev, TBL, T, 'Surname', 'Name'], vals: MEAL.slice(1), page: [['Special Meal Yes/No', 'Yes'], F.st, F.rg], note: 'Meals other than None/Normal, partners included.' }
  ];
  const cmp = (a, b) => { const A = a === '' ? 2 : typeof a === 'number' ? 0 : 1, B = b === '' ? 2 : typeof b === 'number' ? 0 : 1; return A - B || (A === 0 ? a - b : String(a).toLowerCase() < String(b).toLowerCase() ? -1 : String(a).toLowerCase() > String(b).toLowerCase() ? 1 : 0); };

  /* one pivot: its lines, exactly as Excel lays them out */
  function build(d, rows, items, ix) {
    const rf = d.rows.map(at), vf = d.vals.map(at), pf = d.page.map(p => Array.isArray(p) ? { f: at(p[0]), v: p[1] } : { f: at(p) }), subs = d.flat || d.rows.length < 2 ? 0 : 1 + (d.sub || 0);
    const use = rows.filter(r => pf.every(p => p.v == null || r[p.f] === p.v)), tree = { k: new Map(), s: vf.map(() => 0) }, add = (s, r) => vf.forEach((f, i) => { s[i] += Number(r[f]) || 0; });
    use.forEach(r => { let t = tree; add(t.s, r); rf.forEach(f => { const v = ix[f].get(key(r[f])); if (!t.k.has(v)) t.k.set(v, { k: new Map(), s: vf.map(() => 0) }); t = t.k.get(v); add(t.s, r); }); });
    const L = [], xml = []; let prev = [];
    const walk = (t, path) => { const lv = path.length; if (lv === rf.length) { let r = 0; while (r < lv - 1 && prev[r] === path[r]) r++; xml.push('<i' + (r ? ' r="' + r + '"' : '') + '>' + path.slice(r).map(v => v ? '<x v="' + v + '"/>' : '<x/>').join('') + '</i>'); L.push({ c: path.map((v, i) => items[rf[i]][v]), s: t.s }); prev = path; return; }
      [...t.k.keys()].sort((a, b) => a - b).forEach(v => { walk(t.k.get(v), path.concat(v)); if (lv < subs) { xml.push('<i t="default"' + (lv ? ' r="' + lv + '"' : '') + '>' + (v ? '<x v="' + v + '"/>' : '<x/>') + '</i>'); const lab = items[rf[lv]][v]; L.push({ sub: lv + 1, c: path.map((q, i) => items[rf[i]][q]).concat((lab === '' ? '(blank)' : lab instanceof Date ? lab.toISOString().slice(0, 10) : lab) + ' Total'), s: t.k.get(v).s }); prev = []; } }); };
    walk(tree, []); xml.push('<i t="grand"><x/></i>'); L.push({ tot: 1, c: ['Grand Total'], s: tree.s });
    return { rf, vf, pf, subs, L, xml };
  }
  const key = v => v instanceof Date ? 'd' + v.getTime() : typeof v === 'number' ? 'n' + v : 's' + String(v == null ? '' : v).toLowerCase();

  async function pack(o) {   // o: S, wb (ExcelJS workbook, empty), badge(ws), dress(ws), more(wb), fflate
    const rows = rowsOf(o.S); rows.forEach(r => { r[7] = r[7] ? new Date(r[7] + 'T00:00:00Z') : ''; r.forEach((v, i) => { if (typeof v === 'string') r[i] = v.trim(); }); });
    if (!rows.length) throw new Error('There is no data yet.');
    /* the different values of every field that a pivot uses, sorted */
    const used = new Set(); DEF.forEach(d => { d.rows.forEach(n => used.add(at(n))); d.page.forEach(p => used.add(at(Array.isArray(p) ? p[0] : p))); }); const nums = new Set(); DEF.forEach(d => d.vals.forEach(n => nums.add(at(n))));
    const items = {}, ix = {}; used.forEach(f => { const m = new Map(); rows.forEach(r => { const k = key(r[f]); if (!m.has(k)) m.set(k, r[f]); }); ['Yes', 'No'].forEach(v => { if (/Yes\/No$/.test(COLS[f]) && f >= LSA.COLS.length && !m.has(key(v))) m.set(key(v), v); }); items[f] = [...m.values()].sort(cmp); ix[f] = new Map(items[f].map((v, i) => [key(v), i])); });
    const data = o.data(o.wb, COLS, rows), made = DEF.map(d => { const b = build(d, rows, items, ix), ws = o.sheet(o.wb, d, b); return Object.assign(b, { d, ws }); }); o.more(o.wb);

    const z = o.fflate.unzipSync(new Uint8Array(await o.wb.xlsx.writeBuffer())), dec = f => o.fflate.strFromU8(z[f]), put = (f, s) => { z[f] = o.fflate.strToU8(s); };
    /* cache: the fields and a copy of the data */
    const iso = v => v.toISOString().slice(0, 19), it = v => v === '' || v == null ? '<m/>' : v instanceof Date ? '<d v="' + iso(v) + '"/>' : typeof v === 'number' ? '<n v="' + v + '"/>' : '<s v="' + X(v) + '"/>';
    const attr = vs => { const b = vs.some(v => v === '' || v == null), n = vs.filter(v => typeof v === 'number'), d = vs.filter(v => v instanceof Date), s = vs.some(v => typeof v === 'string' && v !== ''); let a = '';
      if (d.length) { const t = d.map(v => v.getTime()); a += (b || s ? '' : ' containsSemiMixedTypes="0"') + ' containsNonDate="0" containsDate="1"' + (s ? '' : ' containsString="0"') + (b ? ' containsBlank="1"' : '') + ' minDate="' + iso(new Date(Math.min(...t))) + '" maxDate="' + iso(new Date(Math.max(...t) + 864e5)) + '"'; return a; }
      if (n.length) { if (!b && !s) a += ' containsSemiMixedTypes="0"'; if (!s) a += ' containsString="0"'; if (b) a += ' containsBlank="1"'; if (s) a += ' containsMixedTypes="1"'; a += ' containsNumber="1"' + (n.every(Number.isInteger) ? ' containsInteger="1"' : '') + ' minValue="' + n.reduce((x, y) => Math.min(x, y)) + '" maxValue="' + n.reduce((x, y) => Math.max(x, y)) + '"'; return a; }
      if (b) a += (s ? '' : ' containsNonDate="0" containsString="0"') + ' containsBlank="1"'; return a; };
    const long = f => rows.some(r => String(r[f]).length > 255) ? ' longText="1"' : '';
    put('xl/pivotCache/pivotCacheDefinition1.xml', HEAD + '<pivotCacheDefinition ' + NS + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="1" refreshedBy="LSA Bookings" refreshedDate="' + (Date.now() / 864e5 + 25569).toFixed(5) + '" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="' + rows.length + '"><cacheSource type="worksheet"><worksheetSource name="' + data.table + '"/></cacheSource><cacheFields count="' + COLS.length + '">' +
      COLS.map((c, f) => '<cacheField name="' + X(c) + '" numFmtId="' + (f === 7 ? 14 : 0) + '"><sharedItems' + attr(used.has(f) ? items[f] : rows.map(r => r[f])) + long(f) + (used.has(f) ? ' count="' + items[f].length + '">' + items[f].map(it).join('') + '</sharedItems>' : '/>') + '</cacheField>').join('') + '</cacheFields></pivotCacheDefinition>');
    put('xl/pivotCache/pivotCacheRecords1.xml', HEAD + '<pivotCacheRecords ' + NS + ' count="' + rows.length + '">' + rows.map(r => '<r>' + COLS.map((c, f) => used.has(f) ? '<x v="' + ix[f].get(key(r[f])) + '"/>' : it(r[f])).join('') + '</r>').join('') + '</pivotCacheRecords>');
    put('xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + RT + 'pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>');
    let types = '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="' + CT + 'pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="' + CT + 'pivotCacheRecords+xml"/>';
    const wbx = dec('xl/workbook.xml').replace(/\$A1:\$AO(\d+)</, '$A$$1:$$AO$$$1<'), wr = dec('xl/_rels/workbook.xml.rels'), file = nm => { const id = wbx.match(new RegExp('<sheet [^>]*name="' + X(nm).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*>'))[0].match(/r:id="([^"]+)"/)[1], t = [...wr.matchAll(/<Relationship\b[^>]*>/g)].map(m => m[0]).find(m => m.includes('Id="' + id + '"')).match(/Target="([^"]+)"/)[1]; return t.replace(/^\/?(xl\/)?/, 'xl/'); };
    const zf = (dec('xl/styles.xml').match(/<numFmt [^>]*formatCode="0;-0;;@"[^>]*>/) || [''])[0].replace(/.*numFmtId="(\d+)".*/, '$1');   // a zero shows as an empty cell
    const ext = '<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotTableDefinition hideValuesRow="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext></extLst>';
    const fill = '<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotField fillDownLabels="1"/></ext></extLst>';
    made.forEach((m, k) => {
      const nr = m.rf.length, nv = m.vf.length, top = m.ws.pivotTop, i = k + 1;
      const pfs = COLS.map((c, f) => { const r = m.rf.indexOf(f), p = m.pf.some(q => q.f === f), v = m.vf.includes(f), nf = f === 7 ? ' numFmtId="14"' : ''; if (r < 0 && !p) return '<pivotField' + (v ? ' dataField="1"' : '') + nf + ' compact="0" outline="0" subtotalTop="0" showAll="0"/>'; const s = r >= 0 && r < m.subs;
        return '<pivotField axis="' + (p ? 'axisPage' : 'axisRow') + '"' + nf + ' compact="0" outline="0" subtotalTop="0" showAll="0"' + (r >= 0 ? ' sortType="ascending"' : '') + (s || p ? '' : ' defaultSubtotal="0"') + '><items count="' + (items[f].length + (s || p ? 1 : 0)) + '">' + items[f].map((q, j) => '<item x="' + j + '"/>').join('') + (s || p ? '<item t="default"/>' : '') + '</items>' + (r >= 0 ? fill : '') + '</pivotField>'; }).join('');
      put('xl/pivotTables/pivotTable' + i + '.xml', HEAD + '<pivotTableDefinition ' + NS + ' name="' + X(m.d.n) + '" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" itemPrintTitles="1" createdVersion="6" indent="0" compact="0" compactData="0" multipleFieldFilters="0"><location ref="A' + top + ':' + col(nr + nv - 1) + (top + m.L.length) + '" firstHeaderRow="' + (nv > 1 ? 0 : 1) + '" firstDataRow="1" firstDataCol="' + nr + '" rowPageCount="' + m.pf.length + '" colPageCount="1"/><pivotFields count="' + COLS.length + '">' + pfs + '</pivotFields>' +
        '<rowFields count="' + nr + '">' + m.rf.map(f => '<field x="' + f + '"/>').join('') + '</rowFields><rowItems count="' + m.xml.length + '">' + m.xml.join('') + '</rowItems>' + (nv > 1 ? '<colFields count="1"><field x="-2"/></colFields>' : '') + '<colItems count="' + nv + '">' + m.vf.map((f, j) => j ? '<i i="' + j + '"><x v="' + j + '"/></i>' : nv > 1 ? '<i><x/></i>' : '<i/>').join('') + '</colItems>' +
        '<pageFields count="' + m.pf.length + '">' + m.pf.map(p => '<pageField fld="' + p.f + '"' + (p.v == null ? '' : ' item="' + ix[p.f].get(key(p.v)) + '"') + ' hier="-1"/>').join('') + '</pageFields><dataFields count="' + nv + '">' + m.vf.map(f => '<dataField name=" ' + X(COLS[f]) + '" fld="' + f + '" baseField="0" baseItem="0"' + (zf ? ' numFmtId="' + zf + '"' : '') + '/>').join('') + '</dataFields><pivotTableStyleInfo name="PivotStyleMedium3" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' + ext + '</pivotTableDefinition>');
      put('xl/pivotTables/_rels/pivotTable' + i + '.xml.rels', HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + RT + 'pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>');
      types += '<Override PartName="/xl/pivotTables/pivotTable' + i + '.xml" ContentType="' + CT + 'pivotTable+xml"/>';
      const f = file(m.d.n), rf = f.replace('worksheets/', 'worksheets/_rels/') + '.rels', R = '<Relationship Id="rIdPv" Type="' + RT + 'pivotTable" Target="../pivotTables/pivotTable' + i + '.xml"/>';
      put(rf, z[rf] ? dec(rf).replace('</Relationships>', R + '</Relationships>') : HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + R + '</Relationships>');
    });
    put('[Content_Types].xml', dec('[Content_Types].xml').replace('</Types>', types + '</Types>'));
    put('xl/_rels/workbook.xml.rels', wr.replace('</Relationships>', '<Relationship Id="rIdPc" Type="' + RT + 'pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>'));
    const pc = '<pivotCaches><pivotCache cacheId="1" r:id="rIdPc"/></pivotCaches>'; put('xl/workbook.xml', /<extLst/.test(wbx) ? wbx.replace(/<extLst/, pc + '<extLst') : wbx.replace('</workbook>', pc + '</workbook>'));
    return o.fflate.zipSync(z, { level: 6 });
  }
  return { pack, COLS, DEF, MEAL, rowsOf, col };
})();
if (typeof module !== 'undefined') module.exports = Pivots;
