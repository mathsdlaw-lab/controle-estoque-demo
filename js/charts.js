/* ============================================================
   charts.js — graficos SVG leves, com tooltip e animacao
   ============================================================ */
(function (global) {
  'use strict';
  const NS = 'http://www.w3.org/2000/svg';
  const COLORS = ['#1b7f63', '#2f80ed', '#e7a100', '#7c5cff', '#26a69a', '#ef6c00', '#5c6bc0', '#c2185b', '#7cb342', '#00838f'];
  Object.assign(COLORS, { brand: '#1b7f63', blue: '#2f80ed', amber: '#e7a100', red: '#d64545', violet: '#7c5cff', gray: '#a8b6b1' });
  const TOOLTIP = (() => {
    let el;
    return () => {
      if (!el) { el = document.createElement('div'); el.className = 'ctip'; document.body.appendChild(el); }
      return el;
    };
  })();

  function el(tag, attrs, parent) {
    const n = document.createElementNS(NS, tag);
    if (attrs) for (const k in attrs) n.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(n);
    return n;
  }
  const fmtInt = (n) => (Math.round(n * 10) / 10).toLocaleString('pt-BR');
  const fmtMoney = (n) => new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }).format(n);
  const fmtMoneyFull = (n) => new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(n);

  function niceMax(v) {
    if (v <= 0) return 1;
    const p = Math.pow(10, Math.floor(Math.log10(v)));
    const n = v / p;
    const m = n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10;
    return m * p;
  }

  function attachTip(node, html) {
    node.addEventListener('mouseenter', (e) => {
      const t = TOOLTIP();
      t.innerHTML = html;
      t.classList.add('on');
      moveTip(e);
    });
    node.addEventListener('mousemove', moveTip);
    node.addEventListener('mouseleave', () => TOOLTIP().classList.remove('on'));
  }
  function moveTip(e) {
    const t = TOOLTIP();
    t.style.left = e.clientX + 'px';
    t.style.top = (e.clientY - 8) + 'px';
  }

  function emptyCard(host, msg) {
    host.innerHTML = '<div class="empty"><svg viewBox="0 0 24 24"><path d="M3 3v18h18"/><path d="M7 14l3-3 3 2 4-5"/></svg><strong>' + (msg || 'Sem dados para exibir') + '</strong>Adicione produtos e movimentações para ver o gráfico.</div>';
  }

  /* ---------- barras verticais agrupadas (ou linha) ---------- */
  function columns(host, opts) {
    const labels = opts.labels || [];
    const series = opts.series || [];
    if (!labels.length || !series.length) return emptyCard(host, opts.empty);
    if (!series.some((s) => (s.values || []).some((v) => v > 0))) return emptyCard(host, opts.empty);
    const W = Math.max(host.clientWidth || 600, 320);
    const H = opts.height || 240;
    const pad = { l: 44, r: 12, t: 14, b: opts.rotate ? 46 : 26 };
    const iw = W - pad.l - pad.r, ih = H - pad.t - pad.b;
    const max = niceMax(Math.max(1, ...series.flatMap((s) => s.values)));
    const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', height: H, role: 'img', 'aria-label': opts.title || '' });
    svg.style.width = '100%';
    svg.style.height = H + 'px';
    svg.style.stroke = 'none';
    svg.style.overflow = 'visible';
    svg.style.display = 'block';
    host.innerHTML = '';
    host.appendChild(svg);
    const defs = el('defs', null, svg);
    series.forEach((s, si) => {
      const g = el('linearGradient', { id: `g${si}-${Math.random().toString(36).slice(2, 7)}`, x1: 0, y1: 0, x2: 0, y2: 1 }, defs);
      el('stop', { offset: '0%', 'stop-color': s.color || COLORS[si], 'stop-opacity': 1 }, g);
      el('stop', { offset: '100%', 'stop-color': s.color || COLORS[si], 'stop-opacity': .78 }, g);
      s._gid = g.getAttribute('id');
    });
    // grid + labels do eixo Y
    const ticks = 4;
    for (let i = 0; i <= ticks; i++) {
      const v = (max / ticks) * i;
      const y = pad.t + ih - (v / max) * ih;
      el('line', { x1: pad.l, x2: W - pad.r, y1: y, y2: y, stroke: i === 0 ? '#d5ded9' : '#eef2f0' }, svg);
      const t = el('text', { x: pad.l - 8, y: y + 3.5, 'text-anchor': 'end', 'font-size': 10.5, fill: '#8b9a95' }, svg);
      t.textContent = opts.yFormat === 'money' ? fmtCompact(v) : fmtCompact(v);
    }
    const n = labels.length;
    const band = iw / n;
    const gw = Math.min(band * 0.62, 26 * series.length + 8);
    const bw = Math.max(3, (gw - (series.length - 1) * 3) / series.length);
    // labels X
    const every = Math.ceil(n / Math.max(4, Math.floor(iw / (opts.rotate ? 70 : 46))));
    labels.forEach((lab, i) => {
      if (i % every !== 0 && i !== n - 1) return;
      const x = pad.l + band * i + band / 2;
      const t = el('text', { x: opts.rotate ? x : x, y: H - pad.b + 14, 'text-anchor': opts.rotate ? 'end' : 'middle', 'font-size': 10.5, fill: '#8b9a95' }, svg);
      if (opts.rotate) t.setAttribute('transform', `rotate(-38 ${x} ${H - pad.b + 14})`);
      t.textContent = lab.length > 18 && opts.rotate ? lab.slice(0, 17) + '…' : lab;
    });
    // barras
    const lineIdx = typeof opts.line === 'number' ? opts.line : -1;
    labels.forEach((lab, i) => {
      const x0 = pad.l + band * i + (band - gw) / 2;
      series.forEach((s, si) => {
        if (si === lineIdx) return;
        const v = s.values[i] || 0;
        const h = max ? (v / max) * ih : 0;
        const r = el('rect', {
          x: x0 + si * (bw + 3), y: pad.t + ih - h, width: bw, height: Math.max(h, v > 0 ? 2 : 0), rx: Math.min(4, bw / 2),
          fill: `url(#${s._gid})`,
        }, svg);
        attachTip(r, `<b>${esc(lab)}</b><br>${esc(s.name)}: ${opts.yFormat === 'money' ? fmtMoneyFull(v) : fmtInt(v)}`);
      });
      if (lineIdx >= 0 && series[lineIdx]) {
      const ls = series[lineIdx];
      const pts = ls.values.map((v, i) => [pad.l + band * i + band / 2, pad.t + ih - (v / max) * ih]);
      const d = pts.map((pt, i) => (i ? 'L' : 'M') + pt[0].toFixed(1) + ' ' + pt[1].toFixed(1)).join(' ');
      el('path', { d, fill: 'none', stroke: ls.color || COLORS[lineIdx], 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round', opacity: .9 }, svg);
      pts.forEach((pt, i) => {
        const c = el('circle', { cx: pt[0], cy: pt[1], r: 3, fill: '#fff', stroke: ls.color || COLORS[lineIdx], 'stroke-width': 2 }, svg);
        attachTip(c, `<b>${esc(labels[i])}</b><br>${esc(ls.name)}: ${opts.yFormat === 'money' ? fmtMoneyFull(ls.values[i] || 0) : fmtInt(ls.values[i] || 0)}`);
      });
    }
    // area de hover da banda
      const hit = el('rect', { x: pad.l + band * i, y: pad.t, width: band, height: ih, fill: 'transparent' }, svg);
      hit.style.cursor = 'default';
      attachTip(hit, `<b>${esc(lab)}</b>` + series.map((s) => `<br>${esc(s.name)}: ${opts.yFormat === 'money' ? fmtMoneyFull(s.values[i] || 0) : fmtInt(s.values[i] || 0)}`).join(''));
    });
  }

  /* ---------- barras horizontais ---------- */
  function bars(host, opts) {
    const items = (opts.items || []).filter((x) => x.value > 0);
    if (!items.length) return emptyCard(host, opts.empty);
    const W = Math.max(host.clientWidth || 500, 300);
    const rowH = opts.rowH || 34;
    const H = items.length * rowH + 6;
    const labelW = Math.min(180, Math.max(90, W * 0.32));
    const valueW = 70;
    const max = Math.max(...items.map((x) => x.value));
    const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', height: H, role: 'img' });
    svg.style.width = '100%';
    svg.style.height = H + 'px';
    svg.style.stroke = 'none';
    svg.style.overflow = 'visible';
    svg.style.display = 'block';
    host.innerHTML = '';
    host.appendChild(svg);
    const iw = W - labelW - valueW - 10;
    items.forEach((it, i) => {
      const y = i * rowH + 5;
      const name = el('text', { x: 0, y: y + 16, 'font-size': 12.5, fill: '#4a5a55' }, svg);
      name.textContent = it.label.length > 24 ? it.label.slice(0, 23) + '…' : it.label;
      const bg = el('rect', { x: labelW, y: y + 4, width: iw, height: rowH - 12, rx: 5, fill: '#f1f5f3' }, svg);
      const w = Math.max(3, (it.value / max) * iw);
      const r = el('rect', { x: labelW, y: y + 4, width: w, height: rowH - 12, rx: 5, fill: it.color || COLORS[0] }, svg);
      const val = el('text', { x: W - 4, y: y + 16, 'text-anchor': 'end', 'font-size': 12, 'font-weight': 700, fill: '#14211d' }, svg);
      val.textContent = opts.format === 'money' ? fmtCompact(it.value) : fmtInt(it.value);
      [name, bg, r, val].forEach((n) => attachTip(n, `<b>${esc(it.label)}</b><br>${opts.format === 'money' ? fmtMoneyFull(it.value) : fmtInt(it.value)}${it.extra ? '<br>' + esc(it.extra) : ''}`));
    });
  }

  /* ---------- donut ---------- */
  function donut(host, legendHost, opts) {
    const items = (opts.items || []).filter((x) => x.value > 0);
    const total = items.reduce((a, x) => a + x.value, 0);
    if (!total) { emptyCard(host, opts.empty); if (legendHost) legendHost.innerHTML = ''; return; }
    const size = 168, R = 76, r = 54, cx = size / 2, cy = size / 2;
    const svg = el('svg', { viewBox: `0 0 ${size} ${size}`, width: size, height: size, role: 'img' });
    svg.style.width = size + 'px';
    svg.style.height = size + 'px';
    svg.style.stroke = 'none';
    host.innerHTML = '';
    host.appendChild(svg);
    let a0 = -Math.PI / 2;
    const gap = items.length > 1 ? 0.02 : 0;
    items.forEach((it, i) => {
      const frac = it.value / total;
      const a1 = a0 + frac * Math.PI * 2;
      const path = el('path', { d: arc(cx, cy, R, r, a0 + gap / 2, Math.max(a0 + gap / 2, a1 - gap / 2)), fill: it.color || COLORS[i % COLORS.length] }, svg);
      path.style.transition = 'transform .18s ease, opacity .18s';
      path.style.transformOrigin = `${cx}px ${cy}px`;
      attachTip(path, `<b>${esc(it.label)}</b><br>${fmtInt(it.value)} · ${(frac * 100).toFixed(1)}%`);
      path.addEventListener('mouseenter', () => { path.style.transform = 'scale(1.04)'; });
      path.addEventListener('mouseleave', () => { path.style.transform = ''; });
      a0 = a1;
    });
    const c1 = el('text', { x: cx, y: cy - 2, 'text-anchor': 'middle', 'font-size': 23, 'font-weight': 750, fill: '#14211d' }, svg);
    c1.textContent = fmtInt(total);
    const c2 = el('text', { x: cx, y: cy + 16, 'text-anchor': 'middle', 'font-size': 10.5, fill: '#8b9a95' }, svg);
    c2.textContent = (opts.center || 'produtos') === 'produtos' && total === 1 ? 'produto' : (opts.center || 'produtos');
    if (legendHost) {
      legendHost.innerHTML = items.map((it, i) => `<li><span class="sw" style="background:${it.color || COLORS[i % COLORS.length]}"></span>${esc(it.label)}<span class="lp">${((it.value / total) * 100).toFixed(0)}%</span><span class="lv">${fmtInt(it.value)}</span></li>`).join('');
    }
  }

  function arc(cx, cy, R, r, a0, a1) {
    if (a1 - a0 >= Math.PI * 2 - 1e-6) a1 = a0 + Math.PI * 2 - 1e-4;
    const large = a1 - a0 > Math.PI ? 1 : 0;
    const p = (rad, a) => `${cx + rad * Math.cos(a)},${cy + rad * Math.sin(a)}`;
    return `M${p(R, a0)}A${R},${R} 0 ${large} 1 ${p(R, a1)}L${p(r, a1)}A${r},${r} 0 ${large} 0 ${p(r, a0)}Z`;
  }

  function fmtCompact(n) {
    const abs = Math.abs(n);
    if (abs >= 1e6) return (n / 1e6).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + 'M';
    if (abs >= 1000) return (n / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + 'k';
    return fmtInt(n);
  }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

  let resizeTimer;
  global.Charts = {
    COLORS, columns, bars, donut, fmtInt, fmtMoney, fmtMoneyFull, fmtCompact, esc,
    redrawDelay(fn) { clearTimeout(resizeTimer); resizeTimer = setTimeout(fn, 120); },
  };
})(window);