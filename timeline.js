/*!
 * RosterTimeline — month duty timeline with Early start / Night duty / Late finish highlights.
 * Standalone, no dependencies, works offline (time zones via the browser's Intl API).
 * Shared with FltSumm (ROST 0B timeline). Classes only, no inline styles, so it runs under
 * this site's strict Content-Security-Policy. Colours come from timeline rules in style.css.
 *
 * Usage:
 *   <link rel="stylesheet" href="roster-timeline.css">
 *   <script src="roster-timeline.js"></script>
 *   RosterTimeline.render(document.getElementById('tl'), {
 *     from: '2026-12-01', to: '2026-12-31',
 *     baseZone: 'Asia/Kuala_Lumpur',
 *     duties: [ { reportMs, endMs, reportZone: 'Asia/Kolkata', label: 'MH198', kind: 'flight',
 *                 done: false, blocks: [[depMs, arrMs]], note: '6:20' } ],
 *     dayCodes: { '2026-12-01': 'AD', '2026-12-20': 'D' }
 *   });
 */
(function (global) {
  'use strict';

  const MIN = 60000;
  const DAY = 86400000;

  /** Default disruptive windows, minutes after local midnight (OM-A style; change to suit your FTL scheme). */
  const DEFAULT_WINDOWS = {
    early: { from: 300, to: 420, label: 'EARLY', title: 'Early start (report 0500–0659 LT)' }, // report time in window
    night: { from: 120, to: 300, label: 'NIGHT', title: 'Night duty (any part 0200–0459 LT)' }, // any part of duty in window
    late: { from: 60, to: 120, label: 'LATE', title: 'Late finish (ends 0100–0159 LT)' } // end time in window
  };

  /* ---------- time zones ---------- */
  const fmtCache = new Map();
  /** Offset (minutes, local − UTC) of an IANA zone at a UTC instant. A number is taken as a fixed offset. */
  function offsetMins(zone, utcMs) {
    if (typeof zone === 'number') return zone;
    if (!zone) return 0;
    let f = fmtCache.get(zone);
    if (!f) {
      f = new Intl.DateTimeFormat('en-US', { timeZone: zone, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' });
      fmtCache.set(zone, f);
    }
    const p = {};
    f.formatToParts(new Date(utcMs)).forEach((x) => (p[x.type] = x.value));
    const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour % 24, +p.minute);
    return Math.round((asUtc - Math.floor(utcMs / MIN) * MIN) / MIN);
  }
  /** UTC instant -> { date: 'YYYY-MM-DD', mins: minutes after local midnight } in a zone. */
  function localParts(utcMs, zone) {
    const t = new Date(utcMs + offsetMins(zone, utcMs) * MIN);
    return { date: t.toISOString().slice(0, 10), mins: t.getUTCHours() * 60 + t.getUTCMinutes() };
  }
  /** Local wall clock in a zone -> UTC ms (handy when your roster prints local times). */
  function localToUtc(dateIso, hhmm, zone) {
    const [y, m, d] = dateIso.split('-').map(Number);
    const [hh, mm] = hhmm.split(':').map(Number);
    const wall = Date.UTC(y, m - 1, d, hh, mm);
    const o1 = offsetMins(zone, wall);
    let utc = wall - o1 * MIN;
    const o2 = offsetMins(zone, utc);
    if (o2 !== o1) utc = wall - o2 * MIN;
    return utc;
  }

  /**
   * Flags for one duty, on the REPORT STATION's local clock (how FTL schemes define them).
   * duty: { reportMs, endMs, reportZone }  (reportZone: IANA name or fixed offset minutes; defaults to baseZone)
   */
  function computeFlags(duty, baseZone, windows) {
    const W = Object.assign({}, DEFAULT_WINDOWS, windows || {});
    const flags = [];
    if (!Number.isFinite(duty.reportMs) || !Number.isFinite(duty.endMs) || duty.endMs <= duty.reportMs) return flags;
    const zone = duty.reportZone !== undefined ? duty.reportZone : baseZone;
    const rep = localParts(duty.reportMs, zone).mins;
    const dur = Math.round((duty.endMs - duty.reportMs) / MIN);
    const inW = (c, w) => c >= w.from && c < w.to;
    if (W.early && inW(rep, W.early)) flags.push('early');
    if (W.night) {
      for (let t = 0; t <= dur; t += 5) {
        if (inW((rep + t) % 1440, W.night)) {
          flags.push('night');
          break;
        }
      }
    }
    if (W.late && inW((rep + dur) % 1440, W.late)) flags.push('late');
    return flags;
  }

  const esc = (s) => String(s === undefined || s === null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
  const pad = (n) => String(n).padStart(2, '0');
  const addDays = (iso, n) => {
    const [y, m, d] = iso.split('-').map(Number);
    return new Date(Date.UTC(y, m - 1, d + n)).toISOString().slice(0, 10);
  };
  const WD = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const dayLabel = (iso) => `${WD[new Date(iso + 'T00:00:00Z').getUTCDay()]} ${iso.slice(8)}`;

  /**
   * Lay the timeline out as plain shapes, so the SVG (screen) and a PDF can draw the same picture.
   * opts: { from, to, baseZone, duties, dayCodes, windows, showLegend, clockLabel, bands (default true) }
   * duty: { reportMs, endMs, reportZone?, label, kind: 'flight'|'ground', done?, blocks?: [[depMs, arrMs]],
   *         flags?: ['early','night','late'] (computed when omitted), note?: right-column text, noteLevel?: 'caution'|'warning' }
   * Returns { W, H, shapes }: rect {x,y,w,h,rx}, line {x1,y1,x2,y2}, text {x,y,s,anchor}; each with `cls`
   * (the CSS classes) and an optional `title` (hover text). Units are the SVG viewBox (W = 1000).
   */
  function layout(opts) {
    const base = opts.baseZone || 'UTC';
    const W0 = Object.assign({}, DEFAULT_WINDOWS, opts.windows || {});
    const nDays = Math.round((Date.parse(opts.to) - Date.parse(opts.from)) / DAY) + 1;
    const W = 1000;
    const L = 70;
    const R = 190;
    const ROW = 20;
    const T = 26;
    const pw = W - L - R;
    const x = (mins) => L + (mins / 1440) * pw;
    const H = T + nDays * ROW + 26;
    const out = [];
    const rect = (cls, x0, y0, w, h, rx, title) => out.push({ k: 'rect', cls, x: x0, y: y0, w, h, rx: rx || 0, title });
    const line = (cls, x1, y1, x2, y2) => out.push({ k: 'line', cls, x1, y1, x2, y2 });
    const text = (cls, x0, y0, s, anchor, title) => out.push({ k: 'text', cls, x: x0, y: y0, s: String(s), anchor: anchor || 'start', title });
    // Shaded bands only make sense when the axis is a local clock (hidden on a UTC axis).
    [['late', 'rtl-band-late'], ['night', 'rtl-band-night'], ['early', 'rtl-band-early']].forEach(([k, cls]) => {
      const w = W0[k];
      if (!w || opts.bands === false) return;
      rect(cls, x(w.from), T, x(w.to) - x(w.from), nDays * ROW, 0, w.title);
      text(`rtl-band-label rtl-${k}`, (x(w.from) + x(w.to)) / 2, T - 8, w.label, 'middle');
    });
    for (let h = 0; h <= 24; h += 3) {
      line('rtl-grid', x(h * 60), T, x(h * 60), T + nDays * ROW);
      text('rtl-axis', x(h * 60), T + nDays * ROW + 16, pad(h), 'middle');
    }
    const dayIdx = (iso) => Math.round((Date.parse(iso) - Date.parse(opts.from)) / DAY);
    for (let i = 0; i < nDays; i++) {
      const y = T + i * ROW;
      text('rtl-label', 4, y + 14, dayLabel(addDays(opts.from, i)));
      line('rtl-row', L, y + ROW, W - R, y + ROW);
    }
    const busy = new Set();
    // A bar that crosses local midnight continues on the next row
    const bar = (aMs, bMs, cls, inner) => {
      let cur = aMs;
      let guard = 0;
      while (cur < bMs && guard++ < 4) {
        const lp = localParts(cur, base);
        const di = dayIdx(lp.date);
        const segEnd = Math.min(bMs, cur + (1440 - lp.mins) * MIN);
        const a = lp.mins;
        const b = a + (segEnd - cur) / MIN;
        if (di >= 0 && di < nDays) {
          busy.add(di);
          const y = T + di * ROW;
          if (inner) rect(cls, x(a) + 1, y + 7, Math.max(1, x(b) - x(a) - 2), ROW - 14, 2);
          else rect(cls, x(a), y + 3, Math.max(1, x(b) - x(a)), ROW - 6, 4);
        }
        cur = segEnd;
      }
    };
    const cap = (ms, cls) => {
      const p = localParts(ms, base);
      const di = dayIdx(p.date);
      if (di < 0 || di >= nDays) return;
      rect(cls, x(p.mins) - 2.5, T + di * ROW + 1, 5, ROW - 2, 1.5);
    };
    (opts.duties || []).forEach((d) => {
      if (!Number.isFinite(d.reportMs) || !Number.isFinite(d.endMs)) return;
      const fl = Array.isArray(d.flags) ? d.flags : computeFlags(d, base, opts.windows);
      const ground = d.kind === 'ground';
      bar(d.reportMs, d.endMs, `${ground ? 'rtl-bar-ground' : d.done ? 'rtl-bar-done' : 'rtl-bar'}${fl.includes('night') ? ' is-night' : ''}`);
      (d.blocks || []).forEach(([a, b]) => bar(a, b, 'rtl-bar-block', true));
      if (fl.includes('early')) cap(d.reportMs, 'rtl-cap-early');
      if (fl.includes('late')) cap(d.endMs, 'rtl-cap-late');
      const di = dayIdx(localParts(d.reportMs, base).date);
      if (di < 0 || di >= nDays) return;
      const y = T + di * ROW;
      let bx = W - R + 6;
      ['early', 'night', 'late'].forEach((f) => {
        if (!fl.includes(f)) return;
        const title = W0[f] ? W0[f].title : f;
        rect(`rtl-badge-${f}`, bx, y + 3, 14, ROW - 6, 3, title);
        text('rtl-badge', bx + 7, y + 14, f[0].toUpperCase(), 'middle', title);
        bx += 17;
      });
      text('rtl-label', Math.max(bx + 2, W - R + 8), y + 14, d.label || '');
      if (d.note) text(`rtl-note${d.noteLevel ? ' is-' + d.noteLevel : ''}`, W - 4, y + 14, d.note, 'end');
    });
    const codes = opts.dayCodes || {};
    for (let i = 0; i < nDays; i++) {
      const iso = addDays(opts.from, i);
      if (!busy.has(i) && codes[iso]) text('rtl-code', L + 6, T + i * ROW + 14, codes[iso]);
    }
    return { W, H, shapes: out };
  }

  /** Build the SVG markup (same opts as layout). */
  function svg(opts) {
    const { W, H, shapes } = layout(opts);
    const out = [`<svg class="rtl-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Month duty timeline, ${esc(opts.clockLabel || 'base local time')}">`];
    const tip = (t) => (t ? `<title>${esc(t)}</title>` : '');
    shapes.forEach((p) => {
      if (p.k === 'rect') out.push(`<rect class="${p.cls}" x="${p.x}" y="${p.y}" width="${p.w}" height="${p.h}"${p.rx ? ` rx="${p.rx}"` : ''}>${tip(p.title)}</rect>`);
      else if (p.k === 'line') out.push(`<line class="${p.cls}" x1="${p.x1}" x2="${p.x2}" y1="${p.y1}" y2="${p.y2}"/>`);
      else out.push(`<text class="${p.cls}" x="${p.x}" y="${p.y}"${p.anchor !== 'start' ? ` text-anchor="${p.anchor}"` : ''}>${tip(p.title)}${esc(p.s)}</text>`);
    });
    out.push('</svg>');
    return out.join('');
  }

  function legendHtml(opts) {
    const W0 = Object.assign({}, DEFAULT_WINDOWS, opts.windows || {});
    const bands = opts.bands;
    const done = (opts.duties || []).some((d) => d.done) ? ', green = done' : '';
    return `<p class="rtl-legend">Timeline clock: ${esc(opts.clockLabel || 'base local time')}. Solid = flight duty (inner bar = block)${done}, dashed = standby / ground duty.
      <span class="rtl-key rtl-key-early">E</span> ${esc(W0.early.title)} ·
      <span class="rtl-key rtl-key-night">N</span> ${esc(W0.night.title)}, outlined ·
      <span class="rtl-key rtl-key-late">L</span> ${esc(W0.late.title)}.
      ${bands === false ? 'Flags use the report station\'s local time; the shaded bands are not drawn on a UTC clock.' : 'Flags use the report station\'s local time, so an outstation duty can be marked outside the shaded bands.'}</p>`;
  }

  /** Render into a container element (replaces its content). Returns the container. */
  function render(el, opts) {
    if (!el) return null;
    el.innerHTML = `<div class="rtl-wrap">${svg(opts)}</div>${opts.showLegend === false ? '' : legendHtml(opts)}`;
    return el;
  }

  global.RosterTimeline = { render, svg, layout, computeFlags, localToUtc, localParts, offsetMins, DEFAULT_WINDOWS };
})(typeof window !== 'undefined' ? window : globalThis);
