/* The evening itself: the hall seen from the back, tables from the real plan, stage, five screens, light beams and gold embers.
   GALA.frame(ctx, w, h, t, o) draws second t; everything repeats after GALA.LOOP seconds, so the videos can use the same scene. */
(function () {
  'use strict';
  const LOOP = 16, T2 = Math.PI * 2; let bg = null, key = '', spr = {};
  const rnd = i => { const x = Math.sin(i * 127.1 + 11.7) * 43758.5453; return x - Math.floor(x); };
  const glow = c => spr[c] || (spr[c] = (() => { const k = document.createElement('canvas'); k.width = k.height = 64; const x = k.getContext('2d'), g = x.createRadialGradient(32, 32, 0, 32, 32, 32); g.addColorStop(0, 'rgba(' + c + ',1)'); g.addColorStop(.25, 'rgba(' + c + ',.42)'); g.addColorStop(1, 'rgba(' + c + ',0)'); x.fillStyle = g; x.fillRect(0, 0, 64, 64); return k; })());
  function cam(w, h, o) { const f = Math.max(w * (o.f || .8), h * .5), cx = w * (o.cx == null ? .5 : o.cx), hy = h * (o.hy || .5); return (x, y, z) => { const d = y - 6; return [cx - f * (x - 40.3) / d, hy - f * (z - 5.2) / d, f / d]; }; }
  const SCR = [[40.3, 10.5, 2.1, 8], [26, 9.4, 2.4, 7.4], [54.6, 9.4, 2.4, 7.4], [15.4, 9.4, 2.4, 7.4], [65.2, 9.4, 2.4, 7.4]];
  function still(w, h, o) {
    const k = document.createElement('canvas'); k.width = w; k.height = h; const c = k.getContext('2d'), P = cam(w, h, o); let g = c.createLinearGradient(0, 0, 0, h); g.addColorStop(0, '#070405'); g.addColorStop(.42, '#1d070b'); g.addColorStop(.52, '#2a0a0e'); g.addColorStop(1, '#0c0506'); c.fillStyle = g; c.fillRect(0, 0, w, h);
    /* roof trusses */
    c.strokeStyle = 'rgba(224,184,76,.13)'; c.lineWidth = Math.max(1, w / 1400); [54, 42, 33].forEach(y => { const a = P(6, y, 13), b = P(75, y, 13), a2 = P(6, y, 14), n = 34; c.beginPath(); c.moveTo(a[0], a[1]); c.lineTo(b[0], b[1]); c.moveTo(a[0], a2[1]); c.lineTo(b[0], a2[1]); for (let i = 0; i <= n; i++) c.lineTo(b[0] + (a[0] - b[0]) * i / n, i % 2 ? a[1] : a2[1]); c.stroke(); });
    /* stage */
    const s = (x0, x1, y, z0, z1) => { const a = P(x0, y, z1), b = P(x1, y, z0); return [b[0], a[1], a[0] - b[0], b[1] - a[1]]; };
    c.globalCompositeOperation = 'lighter'; let q = P(40.3, 50, 4); c.globalAlpha = .55; c.drawImage(glow('200,16,46'), q[0] - q[2] * 34, q[1] - q[2] * 15, q[2] * 68, q[2] * 30); c.globalAlpha = 1; c.globalCompositeOperation = 'source-over';
    let r = s(31, 49.6, 50, 0, 1.1); c.fillStyle = '#120608'; c.fillRect(...r); c.fillStyle = '#e0b84c'; c.fillRect(r[0], r[1], r[2], Math.max(1.5, q[2] * .1));
    SCR.forEach(v => { const b = s(v[0] - v[1] / 2, v[0] + v[1] / 2, 53, v[2], v[3]), m = c.createRadialGradient(b[0] + b[2] / 2, b[1] + b[3] * 1.05, 0, b[0] + b[2] / 2, b[1] + b[3], b[2] * .72); m.addColorStop(0, '#ff9b2e'); m.addColorStop(.28, '#e2331f'); m.addColorStop(.62, '#8f0a20'); m.addColorStop(1, '#2a060c'); c.fillStyle = m; c.fillRect(...b); c.strokeStyle = '#e0b84c'; c.lineWidth = Math.max(1, b[2] / 130); c.strokeRect(...b);
      c.textAlign = 'center'; c.fillStyle = '#fff'; c.font = b[2] * .112 + 'px "Great Vibes",cursive'; c.fillText('Long Service Awards', b[0] + b[2] / 2, b[1] + b[3] * .5); c.fillStyle = '#ffe9a8'; c.font = '700 ' + b[2] * .085 + 'px Archivo,Arial,sans-serif'; c.fillText('2 0 2 7', b[0] + b[2] / 2, b[1] + b[3] * .72); });
    /* tables, far to near */
    LSA.PLAN.slice().sort((a, b) => b.y - a.y).forEach(t => { const p = P(t.x, t.y, .76), u = P(t.x, t.y, 0), R = 1.05 * p[2]; if (p[0] < -R * 2 || p[0] > w + R * 2 || p[1] > h + R) return;
const ry = R * 4.44 / (t.y - 6), chairs = front => { for (let i = 0; i < 10; i++) { const a = i / 10 * T2 + .31, sy = Math.sin(a); if ((sy < 0) !== front) continue; const e = P(t.x + 1.5 * Math.cos(a), t.y + 1.5 * sy, .98), f = P(t.x + 1.5 * Math.cos(a), t.y + 1.5 * sy, 0), W = e[2] * .4 * (.45 + .55 * Math.abs(sy)), H = f[1] - e[1]; c.fillStyle = front ? '#1c0a0d' : '#2b1013'; c.beginPath(); c.roundRect(e[0] - W / 2, e[1], W, H * .62, W * .32); c.fill(); c.strokeStyle = 'rgba(224,184,76,' + (front ? .5 : .28) + ')'; c.lineWidth = Math.max(.5, e[2] * .022); c.stroke(); } };
      chairs(false); const cl = c.createLinearGradient(p[0] - R, 0, p[0] + R, 0); for (let i = 0; i <= 10; i++) cl.addColorStop(i / 10, i % 2 ? '#5d0f20' : '#310810'); c.fillStyle = cl; c.beginPath(); c.moveTo(p[0] - R, p[1]); c.lineTo(u[0] - R * 1.03, u[1]); c.ellipse(u[0], u[1], R * 1.03, ry * 1.03, 0, Math.PI, 0, true); c.lineTo(p[0] + R, p[1]); c.fill();
      const tp = c.createRadialGradient(p[0], p[1], 0, p[0], p[1], R); tp.addColorStop(0, '#d98a55'); tp.addColorStop(.4, '#8f2433'); tp.addColorStop(1, '#641226'); c.fillStyle = tp; c.beginPath(); c.ellipse(p[0], p[1], R, ry, 0, 0, T2); c.fill(); c.strokeStyle = 'rgba(255,214,130,.4)'; c.lineWidth = Math.max(.5, R * .018); c.stroke();
      for (let i = 0; i < 10; i++) { const a = i / 10 * T2 + .31; c.fillStyle = 'rgba(255,236,200,.5)'; c.beginPath(); c.ellipse(p[0] + R * .74 * Math.cos(a), p[1] + ry * .74 * Math.sin(a), R * .12, ry * .12, 0, 0, T2); c.fill(); }
      const v = P(t.x, t.y, 1.35); c.strokeStyle = '#e0b84c'; c.lineWidth = Math.max(.7, R * .05); c.beginPath(); c.moveTo(p[0], p[1]); c.lineTo(v[0], v[1]); c.stroke(); chairs(true); });
    return k;
  }
  function beam(c, x, y, a, len, wd, col, al) { const dx = Math.sin(a), dy = Math.cos(a), g = c.createLinearGradient(x, y, x + dx * len, y + dy * len); g.addColorStop(0, 'rgba(' + col + ',' + al + ')'); g.addColorStop(.35, 'rgba(' + col + ',' + al * .3 + ')'); g.addColorStop(1, 'rgba(' + col + ',0)'); c.fillStyle = g; for (const k of [1, .7, .4]) { c.beginPath(); c.moveTo(x - dy * wd * .05, y + dx * wd * .05); c.lineTo(x + dx * len - dy * wd * k, y + dy * len + dx * wd * k); c.lineTo(x + dx * len + dy * wd * k, y + dy * len - dx * wd * k); c.lineTo(x + dy * wd * .05, y - dx * wd * .05); c.fill(); } }
  function frame(c, w, h, t, o) {
    o = o || {}; const k = [w, h, o.f, o.cx, o.hy].join(); if (k !== key) { bg = still(w, h, o); key = k; } const P = cam(w, h, o), ph = t / LOOP * T2; c.globalCompositeOperation = 'source-over'; c.globalAlpha = 1; c.drawImage(bg, 0, 0); c.globalCompositeOperation = 'lighter';
    SCR.forEach((v, i) => { const p = P(v[0], 53, v[2] + 1.2); c.globalAlpha = .3 + .14 * Math.sin(ph * 5 + i * 2) + .08 * Math.sin(ph * 9 + i); c.drawImage(glow('255,150,50'), p[0] - v[1] * .8 * p[2], p[1] - 3.4 * p[2], v[1] * 1.6 * p[2], 6.8 * p[2]); }); c.globalAlpha = 1;
    /* beams from the floor beside the stage and from the roof */
    [[21, 1, .55, 1], [31, 1.2, .2, 2], [49.6, 1.2, -.2, 2], [59.6, 1, -.55, 1]].forEach((b, i) => { const p = P(b[0], 50, b[1]); beam(c, p[0], p[1], Math.PI + b[2] * .9 + .26 * Math.sin(ph * b[3] + i * 1.7), h * .8, h * .075, i % 3 ? '255,236,190' : '255,120,110', .5); c.drawImage(glow('255,244,215'), p[0] - p[2] * 1.4, p[1] - p[2] * 1.4, p[2] * 2.8, p[2] * 2.8); });
    [[18, -.45], [34, -.12], [46.6, .12], [62.6, .45]].forEach((b, i) => { const p = P(b[0], 42, 13); beam(c, p[0], p[1], b[1] + .3 * Math.sin(ph + i * 2.1), h * .95, h * .1, i % 2 ? '255,205,110' : '230,40,60', .26); });
    /* candles */
    LSA.PLAN.forEach((q, i) => { const p = P(q.x, q.y, 1.4), r = p[2] * (.58 + .06 * Math.sin(ph * (4 + i % 5) + i)); if (p[1] > h + r) return; c.globalAlpha = .8; c.drawImage(glow('255,214,140'), p[0] - r, p[1] - r, r * 2, r * 2); });
    /* gold embers */
    const n = o.embers || Math.round(Math.min(90, w * h / 11000)); for (let i = 0; i < n; i++) { const sp = 1 + (i % 2), u = (rnd(i) + t / LOOP * sp) % 1, x = (rnd(i + 500) + .025 * Math.sin(ph * 2 + i)) * w, y = h * (1.04 - u * 1.08), s = (h / 1080) * (3 + 11 * rnd(i + 900) ** 3) * (o.es || 1); c.globalAlpha = Math.sin(u * Math.PI) * (.45 + .4 * Math.sin(ph * (3 + i % 4) + i)) ; if (c.globalAlpha > .02) c.drawImage(glow(i % 4 ? '255,214,120' : '255,110,60'), x - s, y - s, s * 2, s * 2); }
    c.globalAlpha = 1; c.globalCompositeOperation = 'source-over';
  }
  /* runs only while the canvas is on screen; one still picture for people who switched movement off */
  function play(cv, opt) {
    const slow = matchMedia('(prefers-reduced-motion:reduce)').matches; let last = 0; key = '';
    const draw = now => { if (!cv.isConnected) return; if (now - last > 32 || !last) { last = now; const b = cv.getBoundingClientRect(), d = Math.min(devicePixelRatio || 1, 1.5), w = Math.round(b.width * d), h = Math.round(b.height * d); if (w && h) { if (cv.width !== w || cv.height !== h) { cv.width = w; cv.height = h; } frame(cv.getContext('2d'), w, h, now / 1000 % LOOP, opt(b.width, b.height)); } } if (!slow && !window.GALA_HOLD) requestAnimationFrame(draw); };
    const go = () => { key = ''; last = 0; requestAnimationFrame(draw); }; go(); if (document.fonts) Promise.all([document.fonts.load('40px "Great Vibes"'), document.fonts.load('700 20px Archivo')]).then(() => { key = ''; if (slow) go(); }, () => {}); if (slow) addEventListener('resize', go);
  }
  window.GALA = { LOOP, frame, play };
})();
