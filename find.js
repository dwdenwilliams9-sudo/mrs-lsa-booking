/* Find my table – the page behind the QR code. No access code. Shows a name, team, event and table only. */
(() => {
  'use strict';
  const $ = s => document.querySelector(s), h = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]), L = LSA, V = L.VENUE;
  const url = (window.LSA_CONFIG || {}).apiUrl;
  let dev = 'x' + Math.random().toString(36).slice(2); try { dev = localStorage.getItem('lsa-dev') || dev; localStorage.setItem('lsa-dev', dev); } catch (e) {}
  const P0 = new URLSearchParams(location.search).get('e') || ''; let ev = P0, E0 = null, evs = [], today = '';   // every event has its own link and QR code
  let list = [], tm, run = 0, last = '', pick = null, en = null; const memo = {};
  const head = '<header class="fh"><img src="assets/mrs-gala.png" alt="Mines Rescue Services South Africa"><div><i>Long Service Awards 2027</i><h1>Find my table</h1></div>' + LSAZoom.btn() + '</header>', foot = '<footer>Can’t find your name? Please ask the MRS staff at the entrance, or phone <a href="tel:' + L.TEL.replace(/ /g, '') + '">' + L.TEL + '</a>.<br><a href="./">LSA Bookings</a></footer>';

  const day = d => L.longDay(d), evTag = e => '<section class="evh" aria-label="Your event"><small>This page is only for</small><b>' + h(e.name) + '</b><strong>' + h(day(e.date)) + '</strong><span>Host mine: ' + h(e.host) + '</span></section>' + (today && e.date !== today && !after(e.date) ? '<p class="evn">Today is ' + h(day(today)) + '. The tables on this page are for ' + h(day(e.date)) + '.</p>' : '');
  const after = d => { const x = new Date(d + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + 1); return x.toISOString().slice(0, 10) === today; };   // the hours after midnight
  /* without the link of an event: choose the event first, so that nobody sees the table of another evening by mistake */
  function choose() {
    pick = null; ev = ''; $('#fm').innerHTML = head + '<section class="fc"><h2>Which event do you attend?</h2><p class="hint">Choose your event by its date. It is on your booking confirmation.</p><ul class="fl fe">' + evs.map(e => '<li><button data-ev="' + h(e.id) + '"' + (e.date === today ? ' class="now"' : '') + '><b>' + h(day(e.date)) + (e.date === today ? ' (today)' : '') + '</b><span>' + h(e.name) + ', host mine: ' + h(e.host) + '</span></button></li>').join('') + '</ul></section>' + foot; scrollTo(0, 0);
  }
  async function boot() {
    $('#fm').innerHTML = head + '<section class="fc"><p class="hint">One moment…</p></section>' + foot;
    try { const d = await ask(''); if (d.pick) return choose(); E0 = d.ev; if (d.over) { $('#fm').innerHTML = head + '<section class="fc"><p class="note"><b>The event of ' + h(day(E0.date)) + ' (' + h(E0.name) + ') is over.</b> Thank you for being there.</p>' + (evs.length ? '<button class="btn" data-c="1">Find my table at another event</button>' : '') + '</section>' + foot; return; } start(); }
    catch (e) { $('#fm').innerHTML = head + '<section class="fc"><p class="note bad">' + h(e.message) + '</p><button class="btn" data-r="1">Try again</button></section>' + foot; }
  }
  function start() {
    pick = null; $('#fm').innerHTML = head + evTag(E0) + '<section class="fc"><label for="nm">Type your name <b class="rq" aria-hidden="true">*</b></label><input id="nm" type="search" autocomplete="off" spellcheck="false" enterkeyhint="search" aria-describedby="hn"><p class="hint" id="hn">Name or surname, at least 3 letters. Then choose your name from the list. Partners: type the name of the team member you came with.</p><div id="res" role="status" aria-live="polite"></div></section>' + (P0 ? '' : '<button class="btn" data-c="1">Choose another event</button>') + foot;
    const i = $('#nm'); i.value = last; i.addEventListener('input', () => { clearTimeout(tm); tm = setTimeout(look, 450); }); i.addEventListener('keydown', e => { if (e.key === 'Enter') { clearTimeout(tm); look(); i.blur(); } }); i.focus(); if (last) look();
  }
  async function ask(q) {
    const k = ev + '|' + q.toLowerCase(); if (memo[k] && Date.now() - memo[k].at < 60000) return memo[k].d; if (!url) throw new Error('Please open the live app to find a table.');
    let r; try { r = await (await fetch(url, { method: 'POST', body: JSON.stringify({ fn: 'find', q, ev, dev }) })).json(); } catch (e) { throw new Error('You must be online to find your table. Check your internet connection and try again.'); }
    if (!r.ok) throw new Error(r.error); memo[k] = { at: Date.now(), d: r.data }; evs = r.data.evs || evs; today = r.data.today || today; return r.data;
  }
  async function look() {
    const i = $('#nm'); if (!i) return; const q = last = i.value.trim(), n = ++run, box = m => { const b = $('#res'); if (b) b.innerHTML = m; }; if (q.replace(/[^\p{L}\p{N}]/gu, '').length < 3) return box('');
    box('<p class="hint">Searching…</p>'); try {
      const d = await ask(q); if (n !== run) return; list = d.list; const oth = d.other || [], os = oth.length ? '<div class="note evo"><b>Booked for another event</b><br>' + oth.map(o => h(o.n) + ' (' + h(o.t) + '): <b>' + h(day(o.d)) + '</b>, ' + h(o.e)).join('<br>') + '.<br>Please use the QR code of that event. It is on the confirmation.</div>' : '';
      box((d.closed ? '<p class="note">Find my table is not open yet. Your table number is on your booking confirmation.</p>' : !list.length ? '<p class="note"><b>No confirmed booking for this name on ' + h(day(E0.date)) + ' (' + h(E0.name) + ').</b>' + (oth.length ? '' : ' Check the spelling, or try only your surname.') + '</p>' : '<ul class="fl">' + list.map((p, j) => '<li><button data-i="' + j + '"><b>' + h(p.n) + (p.p ? ' + partner' : '') + '</b><span>' + h(p.t) + '. ' + h(day(p.d)) + '</span></button></li>').join('') + '</ul>' + (d.more ? '<p class="hint" style="margin-top:8px">There are more names. Type more letters.</p>' : '')) + os);
    } catch (e) { if (n === run) box('<p class="note bad">' + h(e.message) + '</p>'); }
  }

  /* ---------- the plan with the arrows ---------- */
  const pts = a => a.map(p => p.join(',')).join(' ');
  function plan(t, r, near) {
    const T = L.PLAN[t - 1], E = L.ENTER[en], P = r.pts, d = 'M' + P.map(p => p.join(' ')).join('L'), txt = (x, y, s, f, c, a) => '<text x="' + x + '" y="' + y + '" font-size="' + f + '" font-weight="800" text-anchor="' + (a || 'middle') + '" fill="' + c + '" font-family="Archivo,Arial,sans-serif">' + s + '</text>';
    const box = near ? [Math.max(2, Math.min(62, T.x - 11)), Math.max(13, Math.min(42, T.y - 7)), 22, 15] : [-2, 2.4, 87.5, 62.9]; let ar = '';
    const step = near ? 3.2 : 6; for (let i = 1; i < P.length; i++) { const a = P[i - 1], b = P[i], l = Math.hypot(b[0] - a[0], b[1] - a[1]), g = Math.atan2(b[1] - a[1], b[0] - a[0]) * 180 / Math.PI, k = Math.floor(l / step); for (let j = 0; j < Math.max(1, k); j++) { if (l < 2.4) continue; const u = k ? (j + .5) / k : .5; ar += '<path transform="translate(' + (a[0] + (b[0] - a[0]) * u) + ' ' + (a[1] + (b[1] - a[1]) * u) + ') rotate(' + g + ') scale(' + (near ? .62 : 1) + ')" d="M-1.5 -1.75L2 0L-1.5 1.75L-.7 0Z" fill="#fff" stroke="#8f0a20" stroke-width=".3" stroke-linejoin="round"/>'; } }
    const tables = L.PLAN.map(o => { const me = o.n === t; let c = ''; for (let i = 0; i < 10; i++) { const a = i / 5 * Math.PI; c += '<circle cx="' + (o.x + 1.56 * Math.cos(a)).toFixed(2) + '" cy="' + (o.y + 1.56 * Math.sin(a)).toFixed(2) + '" r=".33"/>'; } return me ? '' : '<g fill="#c9bfae">' + c + '<circle cx="' + o.x + '" cy="' + o.y + '" r="1.08"/></g>' + (near ? txt(o.x, o.y + .42, o.n, 1.15, '#4a4038') : ''); }).join('');
    const up = T.y > 24, bx = Math.max(7.5, Math.min(77, T.x)), by = up ? T.y - 7.6 : T.y + 7.6;
    return '<svg viewBox="' + box.join(' ') + '" role="img" aria-label="' + (near ? 'The tables next to table ' + t : 'Venue plan with arrows from ' + E.n + ' to table ' + t) + '"><polygon points="' + pts(V.wall) + '" fill="#e9e1d1"/><polygon points="' + pts(V.hall) + '" fill="#fffdf9" stroke="#8a7f6c" stroke-width=".25"/>' + (near ? '' : L.notesSvg(1.55)) + V.back.map(b => '<rect x="' + b[0] + '" y="' + b[1] + '" width="' + b[2] + '" height="' + b[3] + '" rx=".3" fill="#f7edd3" stroke="#b9923a" stroke-width=".15" stroke-dasharray=".7 .5"/>' + txt(b[0] + b[2] / 2, b[1] + 1.75, 'Dinner buffet', 1.8, '#6b5310')).join('') + '<rect x="' + V.sound[0] + '" y="' + V.sound[1] + '" width="' + V.sound[2] + '" height="' + V.sound[3] + '" rx=".3" fill="#2b4a5e"/>' + txt(40.3, 19.2, 'Sound', 1.6, '#fff') +
      '<rect x="' + V.floor[0] + '" y="' + V.floor[1] + '" width="16" height="4" rx=".3" fill="#f0e2c8"/>' + txt(40.3, 47.9, 'Dance floor', 1.7, '#4a4038') + '<rect x="' + V.stage[0] + '" y="' + V.stage[1] + '" width="' + V.stage[2] + '" height="' + V.stage[3] + '" rx=".3" fill="#12070a"/>' + txt(40.3, 52.4, 'STAGE', 2.4, '#f3d583') + V.screens.map(s => '<rect x="' + s[0] + '" y="' + s[1] + '" width="' + s[2] + '" height="' + s[3] + '" fill="#5b2d8e"/>').join('') + tables +
      '<path d="' + d + '" fill="none" stroke="#fff" stroke-width="' + (near ? 1.9 : 2.9) + '" stroke-linejoin="round" stroke-linecap="round"/><path d="' + d + '" fill="none" stroke="#c8102e" stroke-width="' + (near ? 1.2 : 2) + '" stroke-linejoin="round" stroke-linecap="round"/><path class="go" d="' + d + '" fill="none" stroke="#ffdd00" stroke-width=".42" stroke-dasharray="1.6 1.6"/>' + ar +
      (near ? '' : L.ENTER.map((e, i) => i === en ? '<circle class="pulse" cx="' + e.x + '" cy="' + e.y + '" r="3.4" fill="#0b5cad" opacity=".5"/><circle cx="' + e.x + '" cy="' + e.y + '" r="1.7" fill="#0b5cad" stroke="#fff" stroke-width=".5"/>' + txt(84.6, e.y + (i ? -3.6 : 5.6), 'START', 2.5, '#0b5cad', 'end') : '').join('')) +
      '<circle class="pulse" cx="' + T.x + '" cy="' + T.y + '" r="3.3" fill="#ffdd00"/><circle cx="' + T.x + '" cy="' + T.y + '" r="2" fill="#ffdd00" stroke="#12070a" stroke-width=".35"/>' + txt(T.x, T.y + (near ? .62 : .78), t, near ? 1.75 : t > 99 ? 1.7 : 2.1, '#12070a') +
      (near ? '' : '<path d="M' + (T.x - 1) + ' ' + (up ? by + 2.6 : by - 2.6) + 'L' + T.x + ' ' + (up ? T.y - 2.4 : T.y + 2.4) + 'L' + (T.x + 1) + ' ' + (up ? by + 2.6 : by - 2.6) + 'Z" fill="#12070a"/><rect x="' + (bx - 6.8) + '" y="' + (by - 2.8) + '" width="13.6" height="5.6" rx="1" fill="#12070a" stroke="#e0b84c" stroke-width=".35"/>' + txt(bx, by + 1.05, 'Table ' + t, 3, '#ffe9a8')) + '</svg>';
  }
  function show() {
    const p = pick, a = [L.route(p.b, 0), L.route(p.b, 1)]; if (en === null) en = a[1].cost < a[0].cost ? 1 : 0; const r = a[en], y = scrollY;
    $('#fm').innerHTML = head + '<section class="ticket" tabindex="-1" id="tk"><span class="ted"><b>' + h(day(p.d)) + '</b>' + h(p.e) + '</span><span class="who">' + h(p.n) + (p.p ? ' and partner' : '') + '</span><span class="tl">TABLE</span><span class="tn">' + p.b + '</span><span class="wh">' + r.where + '</span><small>' + h(p.t) + '. This table is for ' + h(day(p.d)) + ' only.</small></section>' +
      '<section class="fc"><h2>How to get there</h2><p class="hint">Where do you come in?</p><div class="ent">' + [['Next to the stage', 0], ['At the back of the hall', 1]].map(b => '<button data-e="' + b[1] + '" aria-pressed="' + (en === b[1]) + '">' + b[0] + '</button>').join('') + '</div><div class="fmap">' + plan(p.b, r) + '</div><ol class="fst">' + r.steps.map(s => '<li>' + h(s) + '</li>').join('') + '</ol><h2>Close to your table</h2><div class="fmap">' + plan(p.b, r, true) + '</div></section><button class="btn" data-b="1">Find another name</button>' + foot;
    scrollTo(0, y);
  }
  document.addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.ev) { ev = b.dataset.ev; last = ''; boot(); scrollTo(0, 0); } else if (b.dataset.c) { last = ''; ev = ''; choose(); } else if (b.dataset.r) boot(); else if (b.dataset.i) { pick = list[b.dataset.i]; en = null; show(); scrollTo(0, 0); $('#tk').focus({ preventScroll: true }); } else if (b.dataset.e) { en = Number(b.dataset.e); show(); } else if (b.dataset.b) { last = ''; start(); scrollTo(0, 0); } });
  const net = () => { $('#off').textContent = navigator.onLine ? '' : 'You are offline. You must be online to find your table.'; }; addEventListener('online', net); addEventListener('offline', net); net();
  boot(); GALA.play($('#gala'), (w, hh) => ({ cx: .5, hy: .62, f: w > 820 ? .62 : .7, es: 1.6 }));
})();
