/* Zoom. 1) The size of the whole app: smaller and larger next to the i, remembered on this device.
   2) The seating plan: buttons, two fingers, or Ctrl and the mouse wheel; it can also fill the screen. */
window.LSAZoom = (() => {
  'use strict';
  const ST = [.5, .6, .7, .8, .9, 1, 1.1, 1.25, 1.5, 1.75, 2], $ = s => document.querySelector(s), vp = $('meta[name=viewport]'), vp0 = vp ? vp.content : '';
  // on a phone or tablet the page is laid out for a narrower screen, so nothing falls off at the side; elsewhere the page itself is enlarged
  const phone = () => vp && self === top && matchMedia('(pointer:coarse)').matches && Math.min(screen.width, screen.height) < 1100 && !matchMedia('(hover:hover)').matches;
  const most = () => phone() ? Math.max(...ST.filter(k => k === 1 || Math.min(screen.width, screen.height) / k >= 285)) : 2;
  let size = 1; try { size = Number(localStorage.getItem('lsa-size')) || 1; } catch (e) {} if (!ST.includes(size)) size = 1;
  // the page uses its layout for narrower screens as soon as the zoom leaves less room
  let rules = null; function media(k) {
    if (!rules) { rules = []; for (const c of document.styleSheets) { try { for (const r of c.cssRules) if (r.media && /max-width/.test(r.media.mediaText)) rules.push([r, r.media.mediaText]); } catch (e) {} } }
    rules.forEach(([r, t]) => { r.media.mediaText = t.replace(/max-width:\s*([\d.]+)px/g, (m, n) => 'max-width: ' + n * k + 'px'); });
  }
  function apply() {
    size = Math.min(size, most()); const p = phone(), port = matchMedia('(orientation:portrait)').matches, w = Math[port ? 'min' : 'max'](screen.width, screen.height);
    if (vp) vp.content = p && size !== 1 ? 'width=' + Math.round(w / size) : vp0;
    document.body.style.zoom = p || size === 1 ? '' : size; document.documentElement.style.setProperty('--zz', p ? 1 : size);
media(p ? 1 : size);
    document.querySelectorAll('.zz-p').forEach(e => { e.textContent = Math.round(size * 100) + '%'; });
    document.querySelectorAll('[data-zz="-1"]').forEach(e => { e.disabled = size <= ST[0]; }); document.querySelectorAll('[data-zz="1"]').forEach(e => { e.disabled = size >= most(); });
  }
  const set = v => { size = v; try { localStorage.setItem('lsa-size', v); } catch (e) {} apply(); dispatchEvent(new Event('resize')); };
  const btn = t => '<button type="button" class="zbtn" data-zz="open" aria-label="Zoom" title="Zoom: make everything larger or smaller"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="10.5" cy="10.5" r="6.5"/><path d="M15.5 15.5 21 21M7.5 10.5h6M10.5 7.5v6"/></svg>' + (t ? '<span>Zoom</span>' : '') + '</button>';
  const pill = () => '<span class="zpill" role="group" aria-label="Zoom" title="Zoom: make everything larger or smaller"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="10.5" cy="10.5" r="6.5"/><path d="M15.5 15.5 21 21"/></svg><button type="button" data-zz="-1" aria-label="Smaller">−</button><button type="button" class="zz-p" data-zz="0" aria-label="Zoom, back to 100%" title="Back to 100%">' + Math.round(size * 100) + '%</button><button type="button" data-zz="1" aria-label="Larger">+</button></span>';
  const shut = () => { const e = $('#zz'); if (e) e.remove(); };
  function open() {
    if ($('#zz')) return shut(); const d = document.createElement('div'); d.id = 'zz'; d.setAttribute('role', 'group'); d.setAttribute('aria-label', 'Zoom');
    d.innerHTML = '<b>Zoom</b><div><button type="button" data-zz="-1" aria-label="Smaller">−</button><output class="zz-p" aria-live="polite"></output><button type="button" data-zz="1" aria-label="Larger">+</button></div><button type="button" class="zr" data-zz="0">Back to 100%</button><p>Makes everything in the app larger or smaller. This device remembers it.</p>';
    document.body.appendChild(d); apply(); d.querySelector('[data-zz="1"]').focus({ preventScroll: true });
  }
  document.addEventListener('click', e => {
    const b = e.target.closest('[data-zz]'); if (!b) { if (!e.target.closest('#zz')) shut(); return; }
    const z = b.dataset.zz; if (z === 'open') return open(); set(z === '0' ? 1 : ST[Math.max(0, Math.min(ST.length - 1, ST.indexOf(size) + Number(z)))]);
  });

  /* ---------- seating plan ---------- */
  const MAX = 6, MIN = .25, MS = [.25, .35, .5, .6, .7, .8, .9, 1, 1.25, 1.5, 2, 2.5, 3, 4, 5, 6]; let zf = null, z = innerWidth < 700 ? 2.4 : 1;
  const box = () => $('#map'), fit = () => { const b = box(), s = b && b.querySelector('svg'); if (!s) return 1; const v = s.viewBox.baseVal; const h = document.body.classList.contains('mapfull') ? b.clientHeight - 66 : parseFloat(getComputedStyle(b).maxHeight) - 3; return Math.max(MIN, Math.min(1, h > 0 ? h / (b.clientWidth * v.height / v.width) : 1)); };   // the largest size that shows every table
  const show = () => document.querySelectorAll('.mz-p').forEach(e => { e.textContent = Math.round(z * 100) + '%'; });
  function to(n, x, y) {   // x, y: the point of the plan that stays where it is
    const b = box(), s = b && b.querySelector('svg'); if (!s) return; if (x == null) { x = b.clientWidth / 2; y = b.clientHeight / 2; }
    const sx = s.offsetLeft || 0, w0 = s.getBoundingClientRect().width, r = [(b.scrollLeft + x), (b.scrollTop + y)]; const old = z; z = Math.max(MIN, Math.min(MAX, n));
    s.style.width = z * 100 + '%'; const k = z / old; b.scrollLeft = r[0] * k - x; b.scrollTop = r[1] * k - y; show();
  }
  function full(on) { document.body.classList.toggle('mapfull', on); document.querySelectorAll('[data-mz=full]').forEach(e => { e.textContent = on ? 'Close full screen' : 'Full screen'; }); if (on) zf = z; const back = zf || 1; if (!on) zf = null; to(on ? (innerWidth < 700 ? z : fit()) : back); }
  const bar = '<div class="row zb" role="group" aria-label="Zoom the seating plan"><button class="btn sm" data-a="zoom" data-z="-1" aria-label="Zoom out">−</button><span class="mz-p" aria-live="polite">100%</span><button class="btn sm" data-a="zoom" data-z="1" aria-label="Zoom in">+</button><button class="btn sm" data-a="zoom" data-z="0">Whole venue</button><button class="btn sm" data-mz="full">Full screen</button></div>';
  document.addEventListener('click', e => { if (e.target.closest('[data-mz=full]')) full(!document.body.classList.contains('mapfull')); });
  document.addEventListener('keydown', e => { if (e.key !== 'Escape') return; shut(); if (document.body.classList.contains('mapfull') && $('#dlg').hidden) full(false); });
  const at = (b, cx, cy) => { const r = b.getBoundingClientRect(), f = r.width / b.offsetWidth || 1; return [(cx - r.left) / f, (cy - r.top) / f]; };
  document.addEventListener('wheel', e => { const b = e.target.closest && e.target.closest('#map'); if (!b || !(e.ctrlKey || e.metaKey)) return; e.preventDefault(); to(z * Math.exp(-Math.max(-60, Math.min(60, e.deltaY)) * .005), ...at(b, e.clientX, e.clientY)); }, { passive: false });
  let p0 = null, moved = 0; const gap = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY), mid = t => [(t[0].clientX + t[1].clientX) / 2, (t[0].clientY + t[1].clientY) / 2];
  document.addEventListener('touchstart', e => { const b = e.target.closest && e.target.closest('#map'); if (b && e.touches.length === 2) { e.preventDefault(); p0 = { d: gap(e.touches), z, m: mid(e.touches) }; } }, { passive: false });
  document.addEventListener('touchmove', e => { const b = box(); if (!p0 || !b || e.touches.length !== 2) return; e.preventDefault(); const m = mid(e.touches); b.scrollLeft -= m[0] - p0.m[0]; b.scrollTop -= m[1] - p0.m[1]; p0.m = m; to(p0.z * gap(e.touches) / p0.d, ...at(b, m[0], m[1])); }, { passive: false });
  document.addEventListener('touchend', e => { if (p0 && e.touches.length < 2) { p0 = null; moved = Date.now(); } });
  document.addEventListener('click', e => { if (Date.now() - moved < 350 && e.target.closest('#map')) { e.stopPropagation(); e.preventDefault(); } }, true);   // two fingers never choose a table
  addEventListener('orientationchange', () => setTimeout(apply, 250)); apply();
  return { btn, pill, bar, get map() { return z; }, step: n => to(!n ? fit() : n > 0 ? MS.find(m => m > z + .005) || MAX : MS.filter(m => m < z - .005).pop() || MIN), after: () => { if (!box()) document.body.classList.remove('mapfull'); shut(); show(); if (document.body.classList.contains('mapfull')) document.querySelectorAll('[data-mz=full]').forEach(e => { e.textContent = 'Close full screen'; }); apply(); } };
})();
