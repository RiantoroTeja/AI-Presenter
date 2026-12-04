/* pptx-render.js — renders .pptx slides to positioned HTML/SVG in the browser.
   Needs window.JSZip. API: const deck = await PptxRender.load(arrayBuffer);
   deck.W, deck.H (px), deck.count, await deck.render(i) -> HTMLElement (W x H). */
(function () {
'use strict';
const PX = 1 / 9525;               // EMU -> CSS px (96 dpi)
const PT = 4 / 3;                  // pt -> px
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SVGNS = 'http://www.w3.org/2000/svg';
const MIME = {png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff'};
const PRST = {black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080', darkGray: 'A9A9A9', lightGray: 'D3D3D3', darkBlue: '00008B', darkRed: '8B0000', navy: '000080'};
const ALG = {l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify', justLow: 'justify', thaiDist: 'justify'};
const WING = {'§': '■', 'Ø': '➢', 'ü': '✓', 'q': '❑', 'v': '❖', 'n': '■', 'l': '●', 'Ÿ': '•', 'ä': '➤', 'à': '➔', 'o': '○', 'w': '◆', 'u': '◆', 'Ø ': '➢'};
let uid = 0;

/* ---------- xml helpers (local names, so dsp:/p:/a: all work) ---------- */
const ch = el => el ? Array.from(el.children) : [];
function kid(el, n) { if (!el) return null; for (const c of el.children) if (c.localName === n) return c; return null; }
const kids = (el, n) => ch(el).filter(c => c.localName === n);
function at(el, ...ns) { for (const n of ns) { if (!el) return null; el = kid(el, n); } return el; }
const first = (el, n) => el ? (el.getElementsByTagNameNS('*', n)[0] || null) : null;
function num(el, a, d) { if (!el) return d; const v = el.getAttribute(a); return v == null || v === '' ? d : +v; }
const rid = (el, n) => el ? (el.getAttributeNS(R, n) || el.getAttribute('r:' + n) || null) : null;
function resolvePath(dir, t) {
  if (t.startsWith('/')) return t.slice(1);
  const out = [];
  for (const p of (dir + t).split('/')) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
  return out.join('/');
}
const escX = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));

/* ---------- colour ---------- */
function hex(h) {
  h = String(h || '000000').replace('#', '');
  if (h.length === 3) h = h.split('').map(c => c + c).join('');
  return [parseInt(h.slice(0, 2), 16) || 0, parseInt(h.slice(2, 4), 16) || 0, parseInt(h.slice(4, 6), 16) || 0, 1];
}
function rgb2hsl(r, g, b) {
  r /= 255; g /= 255; b /= 255;
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  return [h, s, l];
}
function hsl2rgb(h, s, l) {
  if (!s) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = t => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255];
}
function mods(c, el) {
  let [r, g, b, a] = c;
  for (const m of el.children) {
    const v = num(m, 'val', 0) / 100000;
    switch (m.localName) {
      case 'alpha': a = v; break;
      case 'alphaMod': a *= v; break;
      case 'alphaOff': a += v; break;
      case 'lumMod': case 'lumOff': case 'satMod': {
        let [h, s, l] = rgb2hsl(r, g, b);
        if (m.localName === 'lumMod') l *= v; else if (m.localName === 'lumOff') l += v; else s *= v;
        [r, g, b] = hsl2rgb(h, Math.min(1, Math.max(0, s)), Math.min(1, Math.max(0, l))); break;
      }
      case 'tint': r = 255 - (255 - r) * v; g = 255 - (255 - g) * v; b = 255 - (255 - b) * v; break;
      case 'shade': r *= v; g *= v; b *= v; break;
    }
  }
  return [r, g, b, Math.max(0, Math.min(1, a))];
}
const css = c => c ? 'rgba(' + Math.round(c[0]) + ',' + Math.round(c[1]) + ',' + Math.round(c[2]) + ',' + (+c[3].toFixed(3)) + ')' : 'transparent';
function scheme(name, C) { const v = (C.clrMap && C.clrMap[name]) || name; return hex(C.theme.colors[v] || (v === 'lt1' ? 'FFFFFF' : '000000')); }
function colorOf(parent, C) {
  if (!parent) return null;
  const c = ch(parent).find(x => /^(srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)$/.test(x.localName));
  if (!c) return null;
  let rgb;
  switch (c.localName) {
    case 'srgbClr': rgb = hex(c.getAttribute('val')); break;
    case 'sysClr': rgb = hex(c.getAttribute('lastClr') || (c.getAttribute('val') === 'window' ? 'FFFFFF' : '000000')); break;
    case 'prstClr': rgb = hex(PRST[c.getAttribute('val')] || '000000'); break;
    case 'scrgbClr': rgb = ['r', 'g', 'b'].map(k => Math.round(Math.pow(Math.max(0, num(c, k, 0) / 100000), 1 / 2.2) * 255)).concat(1); break;
    case 'hslClr': rgb = hsl2rgb(num(c, 'hue', 0) / 21600000, num(c, 'sat', 0) / 100000, num(c, 'lum', 0) / 100000).concat(1); break;
    default: { const v = c.getAttribute('val'); rgb = v === 'phClr' ? (C.phClr ? C.phClr.slice() : [0, 0, 0, 1]) : scheme(v, C); }
  }
  return mods(rgb, c);
}

/* ---------- fills & lines ---------- */
function fillEl(el, C) {
  switch (el && el.localName) {
    case 'noFill': return {t: 'none'};
    case 'solidFill': { const c = colorOf(el, C); return c ? {t: 'solid', c} : null; }
    case 'gradFill': {
      const stops = kids(kid(el, 'gsLst'), 'gs').map(g => ({p: num(g, 'pos', 0) / 1000, c: colorOf(g, C) || [0, 0, 0, 1]})).sort((a, b) => a.p - b.p);
      if (!stops.length) return null;
      const lin = kid(el, 'lin');
      return {t: 'grad', stops, ang: lin ? num(lin, 'ang', 0) / 60000 : 90, radial: !!kid(el, 'path')};
    }
    case 'blipFill': return {t: 'img', blip: kid(el, 'blip'), C};
    case 'pattFill': { const c = colorOf(kid(el, 'fgClr'), C); return c ? {t: 'solid', c} : null; }
    case 'grpFill': return C.grpFill || null;
  }
  return null;
}
const FILLS = /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
function fillFrom(spPr, C) { for (const c of ch(spPr)) if (FILLS.test(c.localName)) return fillEl(c, C); return null; }
function styleFill(style, C) {
  const ref = kid(style, 'fillRef'); if (!ref) return null;
  const idx = num(ref, 'idx', 0); if (!idx) return {t: 'none'};
  const phClr = colorOf(ref, C);
  const fs = idx >= 1000 ? C.theme.bgStyles[idx - 1001] : C.theme.fillStyles[idx - 1];
  return fs ? fillEl(fs, Object.assign({}, C, {phClr})) : (phClr ? {t: 'solid', c: phClr} : null);
}
function lineOf(spPr, style, C) {
  let w = null, color = null, none = false, dash = null, head = null, tail = null, seen = false;
  const apply = (l, CC) => {
    if (!l) return; seen = true;
    if (l.hasAttribute('w')) w = num(l, 'w', 9525) * PX;
    for (const c of ch(l)) {
      const n = c.localName;
      if (n === 'noFill') { none = true; color = null; }
      else if (n === 'solidFill') { none = false; color = colorOf(c, CC); }
      else if (n === 'gradFill') { none = false; const g = fillEl(c, CC); color = g && g.stops[0].c; }
      else if (n === 'prstDash') dash = c.getAttribute('val');
      else if (n === 'headEnd') head = c.getAttribute('type');
      else if (n === 'tailEnd') tail = c.getAttribute('type');
    }
  };
  const ref = kid(style, 'lnRef');
  if (ref && num(ref, 'idx', 0)) apply(C.theme.lnStyles[num(ref, 'idx', 0) - 1], Object.assign({}, C, {phClr: colorOf(ref, C)}));
  apply(kid(spPr, 'ln'), C);
  if (!seen || none || !color) return null;
  return {w: Math.max(w == null ? 0.75 : w, 0.5), c: color, dash, head, tail};
}
const DASH = {dash: [4, 3], sysDash: [3, 1], sysDot: [1, 1], dot: [1, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1]};

/* ---------- geometry ---------- */
function avOf(geom) {
  const av = {};
  for (const gd of kids(kid(geom, 'avLst'), 'gd')) { const m = (gd.getAttribute('fmla') || '').match(/val\s+(-?\d+)/); if (m) av[gd.getAttribute('name')] = +m[1]; }
  return av;
}
function presetPath(prst, w, h, av) {
  const ss = Math.min(w, h), A = (n, d) => (av[n] != null ? av[n] : d) / 100000;
  const P = pts => 'M' + pts.map(p => p[0].toFixed(2) + ' ' + p[1].toFixed(2)).join(' L') + ' Z';
  const ell = 'M0 ' + h / 2 + ' A' + w / 2 + ' ' + h / 2 + ' 0 1 0 ' + w + ' ' + h / 2 + ' A' + w / 2 + ' ' + h / 2 + ' 0 1 0 0 ' + h / 2 + ' Z';
  const rr = r => { r = Math.min(r, w / 2, h / 2); return 'M' + r + ' 0 H' + (w - r) + ' A' + r + ' ' + r + ' 0 0 1 ' + w + ' ' + r + ' V' + (h - r) + ' A' + r + ' ' + r + ' 0 0 1 ' + (w - r) + ' ' + h + ' H' + r + ' A' + r + ' ' + r + ' 0 0 1 0 ' + (h - r) + ' V' + r + ' A' + r + ' ' + r + ' 0 0 1 ' + r + ' 0 Z'; };
  switch (prst) {
    case 'ellipse': case 'flowChartConnector': return [{d: ell}];
    case 'roundRect': case 'flowChartAlternateProcess': case 'wedgeRoundRectCallout': return [{d: rr(ss * A('adj', 16667))}];
    case 'flowChartTerminator': return [{d: rr(h / 2)}];
    case 'line': case 'straightConnector1': return [{d: 'M0 0 L' + w + ' ' + h, fill: false}];
    case 'bentConnector2': return [{d: 'M0 0 H' + w + ' V' + h, fill: false}];
    case 'bentConnector3': { const x = w * A('adj1', 50000); return [{d: 'M0 0 H' + x + ' V' + h + ' H' + w, fill: false}]; }
    case 'bentConnector4': case 'bentConnector5': return [{d: 'M0 0 H' + w / 2 + ' V' + h + ' H' + w, fill: false}];
    case 'curvedConnector2': case 'curvedConnector3': case 'curvedConnector4': case 'curvedConnector5': return [{d: 'M0 0 C' + w / 2 + ' 0 ' + w / 2 + ' ' + h + ' ' + w + ' ' + h, fill: false}];
    case 'triangle': case 'flowChartExtract': { const x = w * A('adj', 50000); return [{d: P([[x, 0], [w, h], [0, h]])}]; }
    case 'flowChartMerge': return [{d: P([[0, 0], [w, 0], [w / 2, h]])}];
    case 'rtTriangle': return [{d: P([[0, 0], [w, h], [0, h]])}];
    case 'diamond': case 'flowChartDecision': return [{d: P([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]])}];
    case 'parallelogram': case 'flowChartInputOutput': { const x = ss * A('adj', 25000); return [{d: P([[x, 0], [w, 0], [w - x, h], [0, h]])}]; }
    case 'trapezoid': { const x = ss * A('adj', 25000); return [{d: P([[0, h], [x, 0], [w - x, 0], [w, h]])}]; }
    case 'hexagon': { const x = ss * A('adj', 25000); return [{d: P([[0, h / 2], [x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h]])}]; }
    case 'octagon': { const x = ss * A('adj', 29289); return [{d: P([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]])}]; }
    case 'pentagon': return [{d: P([[w / 2, 0], [w, h * 0.38], [w * 0.81, h], [w * 0.19, h], [0, h * 0.38]])}];
    case 'homePlate': { const x = w - ss * A('adj', 50000); return [{d: P([[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]])}]; }
    case 'chevron': { const a = ss * A('adj', 50000); return [{d: P([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h], [a, h / 2]])}]; }
    case 'rightArrow': case 'leftArrow': {
      const sh = h * A('adj1', 50000), hl = Math.min(w, ss * A('adj2', 50000)), y1 = (h - sh) / 2, y2 = (h + sh) / 2;
      let pts = [[0, y1], [w - hl, y1], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y2], [0, y2]];
      if (prst === 'leftArrow') pts = pts.map(p => [w - p[0], p[1]]);
      return [{d: P(pts)}];
    }
    case 'upArrow': case 'downArrow': {
      const sw = w * A('adj1', 50000), hl = Math.min(h, ss * A('adj2', 50000)), x1 = (w - sw) / 2, x2 = (w + sw) / 2;
      let pts = [[x1, h], [x1, hl], [0, hl], [w / 2, 0], [w, hl], [x2, hl], [x2, h]];
      if (prst === 'downArrow') pts = pts.map(p => [p[0], h - p[1]]);
      return [{d: P(pts)}];
    }
    case 'leftRightArrow': { const sh = h * A('adj1', 50000), hl = Math.min(w / 2, ss * A('adj2', 50000)), y1 = (h - sh) / 2, y2 = (h + sh) / 2; return [{d: P([[0, h / 2], [hl, 0], [hl, y1], [w - hl, y1], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y2], [hl, y2], [hl, h]])}]; }
    case 'plus': case 'mathPlus': { const a = ss * A('adj', 25000); return [{d: P([[a, 0], [w - a, 0], [w - a, a], [w, a], [w, h - a], [w - a, h - a], [w - a, h], [a, h], [a, h - a], [0, h - a], [0, a], [a, a]])}]; }
    case 'star5': case 'star4': case 'star6': case 'star8': {
      const n = +prst.slice(4), pts = [], ri = prst === 'star5' ? 0.382 : 0.5;
      for (let i = 0; i < n * 2; i++) { const ang = -Math.PI / 2 + i * Math.PI / n, r = i % 2 ? ri : 1; pts.push([w / 2 + Math.cos(ang) * w / 2 * r, h / 2 + Math.sin(ang) * h / 2 * r]); }
      return [{d: P(pts)}];
    }
    case 'donut': { const t = ss * A('adj', 25000), iw = w / 2 - t, ih = h / 2 - t; return [{d: ell + ' M' + t + ' ' + h / 2 + ' A' + iw + ' ' + ih + ' 0 1 1 ' + (w - t) + ' ' + h / 2 + ' A' + iw + ' ' + ih + ' 0 1 1 ' + t + ' ' + h / 2 + ' Z', evenodd: true}]; }
    case 'round2SameRect': { const r = Math.min(ss * A('adj1', 16667), w / 2, h / 2); return [{d: 'M' + r + ' 0 H' + (w - r) + ' A' + r + ' ' + r + ' 0 0 1 ' + w + ' ' + r + ' V' + h + ' H0 V' + r + ' A' + r + ' ' + r + ' 0 0 1 ' + r + ' 0 Z'}]; }
    case 'round1Rect': { const r = Math.min(ss * A('adj', 16667), w / 2, h / 2); return [{d: 'M0 0 H' + (w - r) + ' A' + r + ' ' + r + ' 0 0 1 ' + w + ' ' + r + ' V' + h + ' H0 Z'}]; }
    case 'snip1Rect': { const a = ss * A('adj', 16667); return [{d: P([[0, 0], [w - a, 0], [w, a], [w, h], [0, h]])}]; }
    case 'snip2SameRect': { const a = ss * A('adj1', 16667); return [{d: P([[a, 0], [w - a, 0], [w, a], [w, h], [0, h], [0, a]])}]; }
    case 'arc': {
      const st = A('adj1', 16200000) * 100000 / 60000 * Math.PI / 180, en = A('adj2', 0) * 100000 / 60000 * Math.PI / 180;
      let sw = en - st; if (sw <= 0) sw += Math.PI * 2;
      const x1 = w / 2 + w / 2 * Math.cos(st), y1 = h / 2 + h / 2 * Math.sin(st), x2 = w / 2 + w / 2 * Math.cos(en), y2 = h / 2 + h / 2 * Math.sin(en);
      return [{d: 'M' + x1 + ' ' + y1 + ' A' + w / 2 + ' ' + h / 2 + ' 0 ' + (sw > Math.PI ? 1 : 0) + ' 1 ' + x2 + ' ' + y2, fill: false}];
    }
    case 'wedgeRectCallout': case 'wedgeEllipseCallout': return [{d: prst === 'wedgeEllipseCallout' ? ell : P([[0, 0], [w, 0], [w, h], [0, h]])}];
    default: return [{d: 'M0 0 H' + w + ' V' + h + ' H0 Z'}];
  }
}
function textInset(spPr, w, h) {
  const pg = kid(spPr, 'prstGeom'); if (!pg) return null;
  const prst = pg.getAttribute('prst'), av = avOf(pg), ss = Math.min(w, h), A = (n, d) => (av[n] != null ? av[n] : d) / 100000;
  switch (prst) {
    case 'ellipse': case 'flowChartConnector': return {l: w * 0.1464, r: w * 0.1464, t: h * 0.1464, b: h * 0.1464};
    case 'roundRect': { const r = ss * A('adj', 16667) * 0.29289; return {l: r, r: r, t: r, b: r}; }
    case 'chevron': { const a = ss * A('adj', 50000); return {l: a, r: a, t: 0, b: 0}; }
    case 'homePlate': { const a = ss * A('adj', 50000); return {l: 0, r: a, t: 0, b: 0}; }
    case 'diamond': case 'flowChartDecision': return {l: w / 4, r: w / 4, t: h / 4, b: h / 4};
    case 'triangle': return {l: w / 4, r: w / 4, t: h / 2, b: 0};
    case 'hexagon': { const x = ss * A('adj', 25000); return {l: x, r: x, t: 0, b: 0}; }
    case 'parallelogram': { const x = ss * A('adj', 25000); return {l: x, r: x, t: 0, b: 0}; }
    case 'rightArrow': { const hl = ss * A('adj2', 50000); return {l: 0, r: hl / 2, t: h * (1 - A('adj1', 50000)) / 2, b: h * (1 - A('adj1', 50000)) / 2}; }
  }
  return null;
}
function custPaths(cg, w, h) {
  const out = [];
  for (const p of kids(kid(cg, 'pathLst'), 'path')) {
    const pw = num(p, 'w', 0) || w / PX, ph = num(p, 'h', 0) || h / PX;
    const sx = pw ? w / pw : 1, sy = ph ? h / ph : 1;
    let d = '', cx = 0, cy = 0, sx0 = 0, sy0 = 0;
    const pt = e => [num(e, 'x', 0), num(e, 'y', 0)];
    for (const c of ch(p)) {
      const pts = kids(c, 'pt').map(pt);
      switch (c.localName) {
        case 'moveTo': [cx, cy] = pts[0]; sx0 = cx; sy0 = cy; d += 'M' + cx * sx + ' ' + cy * sy + ' '; break;
        case 'lnTo': [cx, cy] = pts[0]; d += 'L' + cx * sx + ' ' + cy * sy + ' '; break;
        case 'cubicBezTo': d += 'C' + pts.map(q => q[0] * sx + ' ' + q[1] * sy).join(' ') + ' '; [cx, cy] = pts[2]; break;
        case 'quadBezTo': d += 'Q' + pts.map(q => q[0] * sx + ' ' + q[1] * sy).join(' ') + ' '; [cx, cy] = pts[1]; break;
        case 'arcTo': {
          const wR = num(c, 'wR', 0), hR = num(c, 'hR', 0), st = num(c, 'stAng', 0) / 60000 * Math.PI / 180, sw = num(c, 'swAng', 0) / 60000 * Math.PI / 180;
          const ox = cx - wR * Math.cos(st), oy = cy - hR * Math.sin(st);
          const seg = (a0, a1) => { const ex = ox + wR * Math.cos(a1), ey = oy + hR * Math.sin(a1); d += 'A' + wR * sx + ' ' + hR * sy + ' 0 ' + (Math.abs(a1 - a0) > Math.PI ? 1 : 0) + ' ' + (a1 > a0 ? 1 : 0) + ' ' + ex * sx + ' ' + ey * sy + ' '; cx = ex; cy = ey; };
          if (Math.abs(sw) >= Math.PI * 1.999) { seg(st, st + sw / 2); seg(st + sw / 2, st + sw); } else seg(st, st + sw);
          break;
        }
        case 'close': d += 'Z '; cx = sx0; cy = sy0; break;
      }
    }
    out.push({d, fill: p.getAttribute('fill') !== 'none', stroke: p.getAttribute('stroke') !== '0' && p.getAttribute('stroke') !== 'false'});
  }
  return out;
}
function shapePaths(spPr, w, h) {
  const cg = kid(spPr, 'custGeom'); if (cg) return custPaths(cg, w, h);
  const pg = kid(spPr, 'prstGeom');
  return presetPath(pg ? pg.getAttribute('prst') : 'rect', w, h, pg ? avOf(pg) : {});
}

/* ---------- placement ---------- */
function geo(xfrm, T) {
  const off = kid(xfrm, 'off'), ext = kid(xfrm, 'ext');
  return {x: T.ex + num(off, 'x', 0) * T.ax, y: T.ey + num(off, 'y', 0) * T.ay, w: num(ext, 'cx', 0) * T.ax, h: num(ext, 'cy', 0) * T.ay,
    rot: num(xfrm, 'rot', 0) / 60000, flipH: xfrm.getAttribute('flipH') === '1', flipV: xfrm.getAttribute('flipV') === '1'};
}
function boxDiv(g) {
  const d = document.createElement('div');
  d.style.cssText = 'position:absolute;left:' + g.x + 'px;top:' + g.y + 'px;width:' + g.w + 'px;height:' + g.h + 'px;' + (g.rot ? 'transform:rotate(' + g.rot + 'deg);' : '');
  return d;
}
function gradDef(defs, f) {
  const id = 'pg' + (++uid);
  let gr;
  if (f.radial) { gr = document.createElementNS(SVGNS, 'radialGradient'); gr.setAttribute('cx', '0.5'); gr.setAttribute('cy', '0.5'); gr.setAttribute('r', '0.7'); }
  else {
    gr = document.createElementNS(SVGNS, 'linearGradient');
    const a = f.ang * Math.PI / 180, c = Math.cos(a) / 2, s = Math.sin(a) / 2;
    gr.setAttribute('x1', 0.5 - c); gr.setAttribute('y1', 0.5 - s); gr.setAttribute('x2', 0.5 + c); gr.setAttribute('y2', 0.5 + s);
  }
  gr.id = id;
  for (const s of f.stops) { const st = document.createElementNS(SVGNS, 'stop'); st.setAttribute('offset', s.p + '%'); st.setAttribute('stop-color', css([s.c[0], s.c[1], s.c[2], 1])); st.setAttribute('stop-opacity', s.c[3]); gr.appendChild(st); }
  defs.appendChild(gr); return 'url(#' + id + ')';
}
function markerDef(defs, type, color, start) {
  const id = 'pm' + (++uid), m = document.createElementNS(SVGNS, 'marker');
  m.id = id; m.setAttribute('viewBox', '0 0 10 10'); m.setAttribute('refX', type === 'oval' ? '5' : '8'); m.setAttribute('refY', '5');
  m.setAttribute('markerWidth', '4'); m.setAttribute('markerHeight', '4'); m.setAttribute('orient', start ? 'auto-start-reverse' : 'auto');
  const p = document.createElementNS(SVGNS, type === 'oval' ? 'circle' : 'path');
  if (type === 'oval') { p.setAttribute('cx', '5'); p.setAttribute('cy', '5'); p.setAttribute('r', '4'); }
  else p.setAttribute('d', type === 'stealth' ? 'M0 0 L10 5 L0 10 L3 5 Z' : type === 'arrow' ? 'M0 0 L10 5 L0 10' : type === 'diamond' ? 'M0 5 L5 0 L10 5 L5 10 Z' : 'M0 0 L10 5 L0 10 Z');
  if (type === 'arrow') { p.setAttribute('fill', 'none'); p.setAttribute('stroke', color); p.setAttribute('stroke-width', '1.5'); } else p.setAttribute('fill', color);
  m.appendChild(p); defs.appendChild(m); return 'url(#' + id + ')';
}
async function drawGeom(div, g, paths, fill, line, C) {
  const vis = (fill && fill.t !== 'none') || line;
  if (!vis) return;
  const svg = document.createElementNS(SVGNS, 'svg');
  const pad = line ? line.w * 3 + 2 : 1, sw = g.w + pad * 2, sh = g.h + pad * 2;
  svg.setAttribute('width', sw); svg.setAttribute('height', sh); svg.setAttribute('viewBox', (-pad) + ' ' + (-pad) + ' ' + sw + ' ' + sh);
  svg.style.cssText = 'position:absolute;left:' + (-pad) + 'px;top:' + (-pad) + 'px;overflow:visible;' + (g.flipH || g.flipV ? 'transform:scale(' + (g.flipH ? -1 : 1) + ',' + (g.flipV ? -1 : 1) + ');' : '');
  const defs = document.createElementNS(SVGNS, 'defs'); svg.appendChild(defs);
  let fa = 'none';
  if (fill && fill.t === 'solid') fa = css(fill.c);
  else if (fill && fill.t === 'grad') fa = gradDef(defs, fill);
  else if (fill && fill.t === 'img') {
    const url = await blipUrl(fill.blip, fill.C || C);
    if (url) {
      const id = 'pi' + (++uid), pat = document.createElementNS(SVGNS, 'pattern');
      pat.id = id; pat.setAttribute('patternUnits', 'userSpaceOnUse'); pat.setAttribute('width', g.w); pat.setAttribute('height', g.h);
      const im = document.createElementNS(SVGNS, 'image'); im.setAttribute('href', url); im.setAttribute('width', g.w); im.setAttribute('height', g.h); im.setAttribute('preserveAspectRatio', 'none');
      pat.appendChild(im); defs.appendChild(pat); fa = 'url(#' + id + ')';
    }
  }
  for (const p of paths) {
    const e = document.createElementNS(SVGNS, 'path');
    e.setAttribute('d', p.d); e.setAttribute('fill', p.fill === false ? 'none' : fa);
    if (p.evenodd) e.setAttribute('fill-rule', 'evenodd');
    if (line && p.stroke !== false) {
      e.setAttribute('stroke', css(line.c)); e.setAttribute('stroke-width', line.w);
      e.setAttribute('stroke-linejoin', 'round');
      if (line.dash && DASH[line.dash]) e.setAttribute('stroke-dasharray', DASH[line.dash].map(v => v * Math.max(line.w, 1)).join(' '));
      if (line.head && line.head !== 'none') e.setAttribute('marker-start', markerDef(defs, line.head, css(line.c), true));
      if (line.tail && line.tail !== 'none') e.setAttribute('marker-end', markerDef(defs, line.tail, css(line.c), false));
    } else e.setAttribute('stroke', 'none');
    svg.appendChild(e);
  }
  div.appendChild(svg);
}
async function blipUrl(blip, C) {
  if (!blip) return null;
  const svgB = first(blip, 'svgBlip');
  const id = rid(svgB, 'embed') || rid(blip, 'embed');
  const r = id && C.rels[id];
  if (!r || !r.target) return null;
  let u = await C.deck.media(r.target);
  if (!u && svgB) { const r2 = C.rels[rid(blip, 'embed')]; if (r2 && r2.target) u = await C.deck.media(r2.target); }
  return u;
}

/* ---------- text ---------- */
function fontFace(face, C) {
  if (!face) return null;
  if (face.startsWith('+mj')) return C.theme.major;
  if (face.startsWith('+mn')) return C.theme.minor;
  return face;
}
function fontStack(face) {
  const f = String(face || 'Calibri').replace(/["'\\]/g, '');
  const extra = /calibri/i.test(f) ? ',Carlito' : /cambria/i.test(f) ? ',Caladea' : '';
  return '"' + f + '"' + extra + ',"Segoe UI",Arial,sans-serif';
}
const autoNum = (type, n) => {
  const t = type || 'arabicPeriod';
  let s = String(n);
  if (/alphaLc/.test(t)) s = String.fromCharCode(96 + ((n - 1) % 26) + 1);
  else if (/alphaUc/.test(t)) s = String.fromCharCode(64 + ((n - 1) % 26) + 1);
  else if (/roman/.test(t)) { const r = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let x = n; s = ''; for (const [v, k] of r) while (x >= v) { s += k; x -= v; } if (/Uc/.test(t)) s = s.toUpperCase(); }
  if (/ParenBoth/.test(t)) return '(' + s + ')';
  if (/ParenR/.test(t)) return s + ')';
  if (/Period/.test(t)) return s + '.';
  return s;
};
function hasText(txBody) {
  if (!txBody) return false;
  for (const t of txBody.getElementsByTagNameNS('*', 't')) if (t.textContent.trim()) return true;
  for (const f of txBody.getElementsByTagNameNS('*', 'fld')) if (f.getAttribute('type')) return true;
  return false;
}
/* opts: C, lst (own lstStyle first), bodies (own bodyPr first), fontRef, defColor, defBold, title */
function renderText(txBody, opts) {
  if (!hasText(txBody)) return null;
  const C = opts.C;
  const ba = n => { for (const b of opts.bodies) if (b && b.hasAttribute(n)) return b.getAttribute(n); return null; };
  const ins = (n, d) => { const v = ba(n); return (v == null ? d : +v) * PX; };
  const own = opts.bodies[0];
  const na = kid(own, 'normAutofit');
  const fs = na ? num(na, 'fontScale', 100000) / 100000 : 1, lr = na ? num(na, 'lnSpcReduction', 0) / 100000 : 0;
  const box = document.createElement('div');
  const anchor = {t: 'flex-start', ctr: 'center', b: 'flex-end', just: 'center', dist: 'center'}[ba('anchor') || 't'] || 'flex-start';
  box.style.cssText = 'position:absolute;inset:0;display:flex;flex-direction:column;justify-content:' + anchor + ';padding:' + ins('tIns', 45720) + 'px ' + ins('rIns', 91440) + 'px ' + ins('bIns', 45720) + 'px ' + ins('lIns', 91440) + 'px;overflow:visible;line-height:1.2;' + (ba('wrap') === 'none' ? 'white-space:nowrap;' : '');
  const vert = ba('vert');
  if (vert === 'vert' || vert === 'eaVert') box.style.writingMode = 'vertical-rl';
  else if (vert === 'vert270') { box.style.writingMode = 'vertical-rl'; box.style.transform = 'rotate(180deg)'; }
  const counters = {};
  kids(txBody, 'p').forEach((p, i) => box.appendChild(renderPara(p, opts, fs, lr, counters, i === 0)));
  return box;
}
function renderPara(p, opts, fs, lr, counters, isFirst) {
  const C = opts.C, pPr = kid(p, 'pPr'), L = num(pPr, 'lvl', 0), ln = 'lvl' + (L + 1) + 'pPr';
  const lvlOf = ls => ls ? (kid(ls, ln) || null) : null;
  const ownL = [pPr, lvlOf(opts.lst[0])].filter(Boolean);
  const restL = opts.lst.slice(1).map(lvlOf).filter(Boolean);
  const lvls = ownL.concat(restL);
  const pa = n => { for (const e of lvls) if (e.hasAttribute(n)) return e.getAttribute(n); return null; };
  const pk = n => { for (const e of lvls) { const k = kid(e, n); if (k) return k; } return null; };
  const colorIn = list => {
    for (const e of list) {
      const f = kid(e, 'solidFill'); if (f) return colorOf(f, C);
      const gf = kid(e, 'gradFill'); if (gf) { const g = fillEl(gf, C); if (g) return g.stops[0].c; }
      if (kid(e, 'noFill')) return [0, 0, 0, 0];
    }
    return null;
  };
  const runStyle = rPr => {
    const ownR = [rPr].concat(ownL.map(e => kid(e, 'defRPr'))).filter(Boolean);
    const restR = restL.map(e => kid(e, 'defRPr')).filter(Boolean);
    const all = ownR.concat(restR);
    const a = n => { for (const e of all) if (e.hasAttribute(n)) return e.getAttribute(n); return null; };
    let face = null; for (const e of all) { const l = kid(e, 'latin'); if (l && l.getAttribute('typeface')) { face = l.getAttribute('typeface'); break; } }
    face = fontFace(face, C) || (opts.title ? C.theme.major : C.theme.minor);
    const color = colorIn(ownR) || opts.fontRef || opts.defColor || colorIn(restR) || scheme('tx1', C);
    const b = a('b'), i = a('i'), u = a('u'), st = a('strike'), cap = a('cap'), spc = a('spc'), base = a('baseline');
    return {px: (+(a('sz') || 1800)) / 100 * PT * fs, bold: b === '1' || b === 'true' || (b == null && !!opts.defBold), ital: i === '1' || i === 'true', u: u && u !== 'none', strike: st && st !== 'noStrike', cap, spc: spc ? +spc / 100 * PT : 0, base: base ? +base : 0, face, color};
  };
  const span = (text, s) => {
    const e = document.createElement('span');
    e.textContent = text;
    e.style.cssText = 'font-size:' + s.px.toFixed(2) + 'px;font-family:' + fontStack(s.face) + ';color:' + css(s.color) + ';' + (s.bold ? 'font-weight:700;' : 'font-weight:400;') + (s.ital ? 'font-style:italic;' : '') +
      (s.u || s.strike ? 'text-decoration:' + (s.u ? 'underline ' : '') + (s.strike ? 'line-through' : '') + ';' : '') + (s.cap === 'all' ? 'text-transform:uppercase;' : s.cap === 'small' ? 'font-variant:small-caps;' : '') +
      (s.spc ? 'letter-spacing:' + s.spc.toFixed(2) + 'px;' : '') + (s.base ? 'vertical-align:' + (s.base > 0 ? 'super' : 'sub') + ';font-size:' + (s.px * 0.65).toFixed(2) + 'px;' : '') + 'white-space:pre-wrap;';
    return e;
  };
  const d = document.createElement('div');
  let maxPx = 0, firstStyle = null, any = false;
  const parts = [];
  for (const r of ch(p)) {
    if (r.localName === 'r' || r.localName === 'fld') {
      let t = (kid(r, 't') || {}).textContent || '';
      if (r.localName === 'fld' && /slidenum/i.test(r.getAttribute('type') || '')) t = String(C.slideNum || t);
      const s = runStyle(kid(r, 'rPr'));
      if (!firstStyle) firstStyle = s;
      maxPx = Math.max(maxPx, s.px);
      if (t) any = true;
      parts.push(span(t, s));
    } else if (r.localName === 'br') parts.push(document.createElement('br'));
  }
  if (!firstStyle) { firstStyle = runStyle(kid(p, 'endParaRPr')); maxPx = firstStyle.px; parts.push(span('\u200b', firstStyle)); }
  // bullets
  let bu = null;
  for (const e of lvls) {
    if (kid(e, 'buNone')) break;
    const c = kid(e, 'buChar'); if (c) { bu = {ch: c.getAttribute('char') || '•'}; break; }
    const an = kid(e, 'buAutoNum'); if (an) { bu = {auto: an.getAttribute('type'), start: num(an, 'startAt', 1)}; break; }
  }
  const marL = +(pa('marL') || 0) * PX, ind = +(pa('indent') || 0) * PX;
  if (bu && any) {
    let txt = bu.ch;
    if (bu.auto) { counters[L] = (counters[L] || bu.start - 1) + 1; for (const k in counters) if (+k > L) delete counters[k]; txt = autoNum(bu.auto, counters[L]); }
    else delete counters[L];
    const bf = pk('buFont'), face = bf ? bf.getAttribute('typeface') : null;
    if (face && /wingdings/i.test(face) && WING[txt]) txt = WING[txt];
    const szp = pk('buSzPct'), szpt = pk('buSzPts');
    const bpx = szpt ? num(szpt, 'val', 1800) / 100 * PT : firstStyle.px * (szp ? num(szp, 'val', 100000) / 100000 : 1);
    const bc = colorOf(pk('buClr'), C) || firstStyle.color;
    const b = document.createElement('span');
    b.textContent = txt;
    b.style.cssText = 'display:inline-block;text-indent:0;font-size:' + bpx.toFixed(2) + 'px;color:' + css(bc) + ';font-family:' + (face && !/wingdings|symbol/i.test(face) ? fontStack(face) : fontStack(firstStyle.face)) + ';' + (ind < 0 ? 'width:' + (-ind) + 'px;' : 'margin-right:0.4em;');
    parts.unshift(b);
  } else delete counters[L];
  for (const e of parts) d.appendChild(e);
  // spacing
  let lh = String(Math.max(0.6, 1 - lr) * 1.2);
  const lnS = pk('lnSpc');
  if (lnS) { const pc = kid(lnS, 'spcPct'), pt = kid(lnS, 'spcPts'); if (pc) lh = String(Math.max(0.5, num(pc, 'val', 100000) / 100000 - lr) * 1.2); else if (pt) lh = (num(pt, 'val', 0) / 100 * PT * fs).toFixed(2) + 'px'; }
  const sp = el => { if (!el) return 0; const pc = kid(el, 'spcPct'), pt = kid(el, 'spcPts'); if (pt) return num(pt, 'val', 0) / 100 * PT * fs; if (pc) return num(pc, 'val', 0) / 100000 * maxPx * 1.2; return 0; };
  d.style.cssText = 'margin:' + (isFirst ? 0 : sp(pk('spcBef'))) + 'px 0 ' + sp(pk('spcAft')) + 'px 0;padding-left:' + marL + 'px;text-indent:' + ind + 'px;text-align:' + (ALG[pa('algn') || 'l'] || 'left') + ';font-size:' + maxPx.toFixed(2) + 'px;line-height:' + lh + ';';
  return d;
}

/* ---------- shapes ---------- */
function phOf(el) { const nv = el.firstElementChild; return nv ? first(nv, 'ph') : null; }
const TITLE = t => t === 'title' || t === 'ctrTitle';
function makePhCtx(ldoc, mdoc, lC, mC) {
  const collect = doc => { const out = []; const tree = first(doc, 'spTree'); if (!tree) return out; for (const el of tree.getElementsByTagNameNS('*', 'ph')) { let sp = el; while (sp && !/^(sp|pic|graphicFrame)$/.test(sp.localName)) sp = sp.parentNode; if (sp) out.push({sp, type: el.getAttribute('type') || 'body', idx: el.getAttribute('idx')}); } return out; };
  const L = collect(ldoc), M = collect(mdoc), txStyles = first(mdoc, 'txStyles');
  return {
    lC, mC,
    find(ph) {
      const type = ph.getAttribute('type') || 'body', idx = ph.getAttribute('idx');
      let l = (idx != null && L.find(x => x.idx === idx)) || L.find(x => x.type === type) || (TITLE(type) && L.find(x => TITLE(x.type))) || null;
      const t2 = l ? l.type : type;
      const mt = TITLE(t2) ? 'title' : /^(dt|ftr|sldNum|hdr)$/.test(t2) ? t2 : 'body';
      const m = M.find(x => x.type === mt) || (mt === 'body' ? M.find(x => x.type === 'obj') : null) || null;
      const style = TITLE(t2) ? kid(txStyles, 'titleStyle') : /^(dt|ftr|sldNum|hdr)$/.test(t2) ? kid(txStyles, 'otherStyle') : kid(txStyles, 'bodyStyle');
      return {l: l && l.sp, m: m && m.sp, style, type: t2};
    }
  };
}
async function renderSp(sp, C, T, out, phCtx) {
  const spPr = kid(sp, 'spPr'), style = kid(sp, 'style'), txBody = kid(sp, 'txBody');
  const ph = phOf(sp);
  let P = null;
  if (ph && phCtx) P = phCtx.find(ph);
  const xf = kid(spPr, 'xfrm') || (P && P.l && at(P.l, 'spPr', 'xfrm')) || (P && P.m && at(P.m, 'spPr', 'xfrm'));
  if (!xf) return;
  const g = geo(xf, T);
  let fill = fillFrom(spPr, C);
  if (!fill && P) fill = (P.l && fillFrom(kid(P.l, 'spPr'), phCtx.lC)) || (P.m && fillFrom(kid(P.m, 'spPr'), phCtx.mC)) || null;
  if (!fill && style) fill = styleFill(style, C);
  let line = lineOf(spPr, style, C);
  if (!line && P && !kid(spPr, 'ln')) line = (P.l && lineOf(kid(P.l, 'spPr'), null, phCtx.lC)) || null;
  const div = boxDiv(g);
  await drawGeom(div, g, shapePaths(spPr, g.w, g.h), fill, line, C);
  if (txBody && hasText(txBody)) {
    const fr = kid(style, 'fontRef');
    const lst = [kid(txBody, 'lstStyle')], bodies = [kid(txBody, 'bodyPr')];
    if (P) {
      if (P.l) { lst.push(at(P.l, 'txBody', 'lstStyle')); bodies.push(at(P.l, 'txBody', 'bodyPr')); }
      if (P.m) { lst.push(at(P.m, 'txBody', 'lstStyle')); bodies.push(at(P.m, 'txBody', 'bodyPr')); }
      lst.push(P.style);
    } else lst.push(C.deck.defaultTextStyle);
    const tb = renderText(txBody, {C: Object.assign({}, C), lst, bodies, fontRef: fr ? colorOf(fr, C) : null, title: P && TITLE(P.type)});
    if (tb) {
      const tx = kid(sp, 'txXfrm');
      if (tx) { const tg = geo(tx, T); tb.style.inset = 'auto'; tb.style.left = (tg.x - g.x) + 'px'; tb.style.top = (tg.y - g.y) + 'px'; tb.style.width = tg.w + 'px'; tb.style.height = tg.h + 'px'; }
      else { const ti = textInset(spPr, g.w, g.h); if (ti) tb.style.inset = ti.t + 'px ' + ti.r + 'px ' + ti.b + 'px ' + ti.l + 'px'; }
      div.appendChild(tb);
    }
  }
  if (div.childNodes.length) out.appendChild(div);
}
async function renderPic(pic, C, T, out, phCtx) {
  const spPr = kid(pic, 'spPr');
  const ph = phOf(pic);
  const P = ph && phCtx ? phCtx.find(ph) : null;
  const xf = kid(spPr, 'xfrm') || (P && P.l && at(P.l, 'spPr', 'xfrm')) || (P && P.m && at(P.m, 'spPr', 'xfrm'));
  if (!xf) return;
  const g = geo(xf, T), bf = kid(pic, 'blipFill'), blip = kid(bf, 'blip');
  const url = await blipUrl(blip, C);
  const div = boxDiv(g);
  if (url) {
    const src = kid(bf, 'srcRect');
    const l = num(src, 'l', 0) / 1000, t = num(src, 't', 0) / 1000, r = num(src, 'r', 0) / 1000, b = num(src, 'b', 0) / 1000;
    const iw = g.w * 100 / Math.max(1, 100 - l - r), ih = g.h * 100 / Math.max(1, 100 - t - b);
    const img = document.createElement('img');
    img.src = url; img.alt = ''; img.draggable = false;
    const am = first(blip, 'alphaModFix');
    img.style.cssText = 'position:absolute;max-width:none;max-height:none;left:' + (-iw * l / 100) + 'px;top:' + (-ih * t / 100) + 'px;width:' + iw + 'px;height:' + ih + 'px;' + (am ? 'opacity:' + num(am, 'amt', 100000) / 100000 + ';' : '') + (g.flipH || g.flipV ? 'transform:scale(' + (g.flipH ? -1 : 1) + ',' + (g.flipV ? -1 : 1) + ');' : '');
    div.style.overflow = 'hidden';
    const pg = kid(spPr, 'prstGeom'), prst = pg ? pg.getAttribute('prst') : 'rect';
    if (prst !== 'rect') div.style.clipPath = 'path("' + presetPath(prst, g.w, g.h, avOf(pg))[0].d + '")';
    div.appendChild(img);
  }
  const line = lineOf(spPr, kid(pic, 'style'), C);
  if (line) { div.style.overflow = 'visible'; await drawGeom(div, g, shapePaths(spPr, g.w, g.h), null, line, C); }
  if (div.childNodes.length) out.appendChild(div);
}
async function renderGrp(gs, C, T, out, phCtx) {
  const gp = kid(gs, 'grpSpPr'), x = kid(gp, 'xfrm');
  let T2 = T;
  if (x) {
    const off = kid(x, 'off'), ext = kid(x, 'ext'), co = kid(x, 'chOff'), ce = kid(x, 'chExt');
    const sx = num(ce, 'cx', 0) ? num(ext, 'cx', 0) / num(ce, 'cx', 1) : 1, sy = num(ce, 'cy', 0) ? num(ext, 'cy', 0) / num(ce, 'cy', 1) : 1;
    T2 = {ax: T.ax * sx, ay: T.ay * sy, ex: T.ex + T.ax * (num(off, 'x', 0) - num(co, 'x', 0) * sx), ey: T.ey + T.ay * (num(off, 'y', 0) - num(co, 'y', 0) * sy)};
  }
  const gf = fillFrom(gp, C);
  await renderTree(gs, gf ? Object.assign({}, C, {grpFill: gf}) : C, T2, out, phCtx, false);
}
async function renderFrame(gf, C, T, out) {
  const xf = kid(gf, 'xfrm'); if (!xf) return;
  const g = geo(xf, T), gd = first(gf, 'graphicData'); if (!gd) return;
  const uri = gd.getAttribute('uri') || '';
  if (/table$/.test(uri)) renderTable(kid(gd, 'tbl'), g, C, out);
  else if (/chart$/.test(uri)) { const c = first(gd, 'chart'); const r = c && C.rels[rid(c, 'id')]; if (r && r.target) await renderChart(r.target, g, C, out); }
  else if (/diagram$/.test(uri)) await renderDiagram(gd, g, C, T, out);
  else { const pic = first(gf, 'pic'); if (pic) await renderPic(pic, C, T, out, null); }
}
async function renderDiagram(gd, g, C, T, out) {
  let path = null;
  const ids = first(gd, 'relIds'), dm = ids && C.rels[rid(ids, 'dm')];
  if (dm && dm.target) { const dd = await C.deck.xml(dm.target); const ext = first(dd, 'dataModelExt'); const r = ext && C.rels[ext.getAttribute('relId')]; if (r) path = r.target; }
  if (!path) { const r = Object.values(C.rels).find(x => /diagramDrawing$/.test(x.type)); if (r) path = r.target; }
  if (!path) return;
  const doc = await C.deck.xml(path); const tree = first(doc, 'spTree'); if (!tree) return;
  const rels = await C.deck.rels(path);
  const T2 = {ax: T.ax, ay: T.ay, ex: g.x, ey: g.y};
  await renderTree(tree, Object.assign({}, C, {rels}), T2, out, null, false);
}

/* ---------- tables ---------- */
function renderTable(tbl, g, C, out) {
  if (!tbl) return;
  const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(c => num(c, 'w', 0) * PX);
  const tp = kid(tbl, 'tblPr'), flag = n => tp && tp.getAttribute(n) === '1';
  const sid = (kid(tp, 'tableStyleId') || {}).textContent || '';
  const st = C.deck.tableStyles[sid.trim()] || null;
  const region = name => {
    if (st) { const e = kid(st, name); if (!e) return null; const tcs = kid(e, 'tcStyle'), tx = kid(e, 'tcTxStyle'); const f = at(tcs, 'fill'); return {fill: f ? fillFrom(f, C) : null, color: tx ? colorOf(tx, C) : null, bold: tx ? tx.getAttribute('b') === 'on' : null, bdr: kid(tcs, 'tcBdr')}; }
    const a1 = scheme('accent1', C), tint = v => [255 - (255 - a1[0]) * v, 255 - (255 - a1[1]) * v, 255 - (255 - a1[2]) * v, 1];
    if (!sid) return null;
    if (name === 'wholeTbl') return {fill: {t: 'solid', c: tint(0.2)}, color: scheme('tx1', C)};
    if (name === 'band1H') return {fill: {t: 'solid', c: tint(0.4)}};
    if (name === 'firstRow') return {fill: {t: 'solid', c: a1}, color: scheme('lt1', C), bold: true};
    if (name === 'lastRow') return {fill: {t: 'solid', c: a1}, color: scheme('lt1', C), bold: true};
    return null;
  };
  const bdrColor = (bdr, side) => { const e = kid(bdr, side); const ln = e && kid(e, 'ln'); if (!ln || kid(ln, 'noFill')) return null; const c = colorOf(kid(ln, 'solidFill'), C); return c ? {c, w: num(ln, 'w', 12700) * PX} : null; };
  const t = document.createElement('table');
  t.style.cssText = 'position:absolute;left:' + g.x + 'px;top:' + g.y + 'px;width:' + cols.reduce((a, b) => a + b, 0) + 'px;border-collapse:collapse;table-layout:fixed;border-spacing:0;';
  const cg = document.createElement('colgroup');
  for (const w of cols) { const c = document.createElement('col'); c.style.width = w + 'px'; cg.appendChild(c); }
  t.appendChild(cg);
  const rows = kids(tbl, 'tr'), nR = rows.length, whole = region('wholeTbl');
  rows.forEach((tr, ri) => {
    const row = document.createElement('tr'); row.style.height = num(tr, 'h', 0) * PX + 'px';
    const tcs = kids(tr, 'tc'); let ci = 0;
    tcs.forEach(tc => {
      const cIdx = ci; ci++;
      if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') return;
      const regs = [whole];
      const dataRow = flag('firstRow') ? ri - 1 : ri;
      if (flag('bandRow') && dataRow >= 0 && !(flag('lastRow') && ri === nR - 1)) regs.push(region(dataRow % 2 ? 'band2H' : 'band1H'));
      if (flag('bandCol')) regs.push(region(cIdx % 2 ? 'band2V' : 'band1V'));
      if (flag('firstCol') && cIdx === 0) regs.push(region('firstCol'));
      if (flag('lastCol') && cIdx === tcs.length - 1) regs.push(region('lastCol'));
      if (flag('firstRow') && ri === 0) regs.push(region('firstRow'));
      if (flag('lastRow') && ri === nR - 1) regs.push(region('lastRow'));
      let fill = null, color = null, bold = null;
      for (const r of regs) if (r) { if (r.fill) fill = r.fill; if (r.color) color = r.color; if (r.bold != null) bold = r.bold; }
      const tcPr = kid(tc, 'tcPr');
      const own = fillFrom(tcPr, C); if (own) fill = own;
      const td = document.createElement('td');
      if (tc.getAttribute('gridSpan')) td.colSpan = +tc.getAttribute('gridSpan');
      if (tc.getAttribute('rowSpan')) td.rowSpan = +tc.getAttribute('rowSpan');
      td.style.cssText = 'position:relative;padding:0;vertical-align:top;overflow:visible;' + (fill && fill.t === 'solid' ? 'background:' + css(fill.c) + ';' : '');
      const sides = {lnL: ['left', 'left', 'insideV', cIdx === 0], lnR: ['right', 'right', 'insideV', cIdx === tcs.length - 1], lnT: ['top', 'top', 'insideH', ri === 0], lnB: ['bottom', 'bottom', 'insideH', ri === nR - 1]};
      for (const k in sides) {
        const [cssSide, outer, inner, isOuter] = sides[k];
        const ln = kid(tcPr, k); let b = null;
        if (ln) { if (!kid(ln, 'noFill')) { const c = colorOf(kid(ln, 'solidFill'), C); if (c) b = {c, w: num(ln, 'w', 12700) * PX}; } }
        else if (whole && whole.bdr) b = bdrColor(whole.bdr, isOuter ? outer : inner);
        else if (!st && sid) b = {c: scheme('lt1', C), w: 1};
        if (b) td.style['border' + cssSide[0].toUpperCase() + cssSide.slice(1)] = Math.max(0.75, b.w) + 'px solid ' + css(b.c);
      }
      const body = kid(tc, 'txBody');
      const bp = document.createElementNS(body ? body.namespaceURI : 'http://schemas.openxmlformats.org/drawingml/2006/main', 'bodyPr');
      bp.setAttribute('lIns', num(tcPr, 'marL', 91440)); bp.setAttribute('rIns', num(tcPr, 'marR', 91440)); bp.setAttribute('tIns', num(tcPr, 'marT', 45720)); bp.setAttribute('bIns', num(tcPr, 'marB', 45720)); bp.setAttribute('anchor', (tcPr && tcPr.getAttribute('anchor')) || 't');
      const inner = document.createElement('div');
      inner.style.cssText = 'position:relative;width:100%;height:100%;min-height:' + num(tr, 'h', 0) * PX + 'px;display:flex;flex-direction:column;';
      const tb = body ? renderText(body, {C, lst: [kid(body, 'lstStyle'), C.deck.defaultTextStyle], bodies: [bp], defColor: color, defBold: bold}) : null;
      if (tb) { tb.style.position = 'relative'; tb.style.inset = 'auto'; tb.style.flex = '1'; inner.appendChild(tb); }
      td.appendChild(inner); row.appendChild(td);
    });
    t.appendChild(row);
  });
  out.appendChild(t);
}

/* ---------- charts ---------- */
function cacheOf(el) {
  if (!el) return {pts: [], fmt: ''};
  const c = first(el, 'strCache') || first(el, 'numCache') || first(el, 'strLit') || first(el, 'numLit') || first(el, 'multiLvlStrCache');
  if (!c) { const v = first(el, 'v'); return {pts: v ? [v.textContent] : [], fmt: ''}; }
  const arr = [], n = num(kid(c, 'ptCount'), 'val', 0);
  const src = c.localName === 'multiLvlStrCache' ? kid(c, 'lvl') : c;
  for (const p of kids(src, 'pt')) arr[num(p, 'idx', 0)] = (kid(p, 'v') || {}).textContent;
  const fc = kid(c, 'formatCode');
  return {pts: Array.from({length: Math.max(n, arr.length)}, (_, i) => arr[i] == null ? '' : arr[i]), fmt: fc ? fc.textContent : ''};
}
function fmtVal(v, fmt) {
  if (v == null || isNaN(v)) return '';
  if (/%/.test(fmt || '')) { const dm = (fmt.match(/\.(0+)/) || ['', ''])[1].length; return (v * 100).toFixed(dm) + '%'; }
  const dm = (String(fmt || '').match(/\.(0+)/) || ['', ''])[1].length;
  if (dm) return v.toLocaleString('en-US', {minimumFractionDigits: dm, maximumFractionDigits: dm});
  return Math.abs(v) >= 1000 ? Math.round(v).toLocaleString('en-US') : String(Math.round(v * 100) / 100);
}
function niceScale(min, max) {
  if (max === min) max = min + 1;
  const raw = (max - min) / 5, mag = Math.pow(10, Math.floor(Math.log10(raw))), n = raw / mag;
  const step = (n < 1.5 ? 1 : n < 3 ? 2 : n < 7 ? 5 : 10) * mag;
  return {lo: Math.floor(min / step) * step, hi: Math.ceil(max / step) * step, step};
}
async function renderChart(path, g, C, out) {
  const doc = await C.deck.xml(path); if (!doc) return;
  const chartEl = first(doc, 'chart'), plot = first(doc, 'plotArea'); if (!plot) return;
  const TYPES = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'ofPieChart', 'areaChart', 'area3DChart', 'scatterChart', 'radarChart'];
  const ct = ch(plot).find(e => TYPES.includes(e.localName)); if (!ct) return;
  const type = ct.localName.replace('3D', '').replace('Chart', '').replace('ofPie', 'pie');
  const accent = i => { const c = scheme('accent' + (i % 6 + 1), C); return i >= 6 ? mods(c, {children: [{localName: 'lumMod', getAttribute: () => '60000'}]}) : c; };
  const sers = kids(ct, 'ser').map((s, i) => {
    const vc = cacheOf(kid(s, 'val') || kid(s, 'yVal'));
    const sp = kid(s, 'spPr'), f = fillFrom(sp, C), lnc = colorOf(at(sp, 'ln', 'solidFill'), C);
    const pts = {};
    for (const dp of kids(s, 'dPt')) { const ff = fillFrom(kid(dp, 'spPr'), C); if (ff && ff.t === 'solid') pts[num(kid(dp, 'idx'), 'val', 0)] = ff.c; }
    const dl = kid(s, 'dLbls');
    return {name: cacheOf(kid(s, 'tx')).pts[0] || 'Series ' + (i + 1), cats: cacheOf(kid(s, 'cat') || kid(s, 'xVal')).pts, vals: vc.pts.map(v => v === '' ? null : +v), fmt: vc.fmt,
      color: (f && f.t === 'solid' && f.c) || (type === 'line' && lnc) || (f && f.t === 'grad' && f.stops[0].c) || accent(i), pts, showVal: dl ? num(kid(dl, 'showVal'), 'val', 0) === 1 : null, showPct: dl ? num(kid(dl, 'showPercent'), 'val', 0) === 1 : null};
  });
  if (!sers.length) return;
  const cdl = kid(ct, 'dLbls');
  const showVal = s => s.showVal != null ? s.showVal : (cdl ? num(kid(cdl, 'showVal'), 'val', 0) === 1 : false);
  const showPct = s => s.showPct != null ? s.showPct : (cdl ? num(kid(cdl, 'showPercent'), 'val', 0) === 1 : false);
  const defR = first(first(doc, 'txPr'), 'defRPr');
  const fpx = num(defR, 'sz', 1200) / 100 * PT, tcol = colorOf(kid(defR, 'solidFill'), C) || [89, 89, 89, 1], tc = css(tcol);
  const face = fontFace(defR && kid(defR, 'latin') ? kid(defR, 'latin').getAttribute('typeface') : null, C) || C.theme.minor;
  const W = g.w, H = g.h, pad = fpx * 0.6;
  let top = pad, bot = H - pad, left = pad, right = W - pad, svg = '';
  const T = (x, y, s, o) => '<text x="' + x.toFixed(1) + '" y="' + y.toFixed(1) + '" font-size="' + (o && o.size || fpx).toFixed(1) + '" fill="' + (o && o.fill || tc) + '" text-anchor="' + (o && o.anchor || 'middle') + '"' + (o && o.bold ? ' font-weight="700"' : '') + ' dominant-baseline="middle">' + escX(s) + '</text>';
  const titleEl = kid(chartEl, 'title'), atd = num(kid(chartEl, 'autoTitleDeleted'), 'val', 0) === 1;
  let title = titleEl ? Array.from(titleEl.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join('') : '';
  if (titleEl && !title && sers.length === 1) title = sers[0].name;
  if (!titleEl && !atd && sers.length === 1 && /pie|doughnut/.test(type)) title = sers[0].name;
  if (title) { svg += T(W / 2, top + fpx * 0.8, title, {size: fpx * 1.4}); top += fpx * 2.2; }
  const pie = /pie|doughnut/.test(type);
  const legEl = kid(chartEl, 'legend');
  const cats = sers.reduce((a, s) => s.cats.length > a.length ? s.cats : a, []);
  const nCat = Math.max(cats.length, ...sers.map(s => s.vals.length));
  const catLabels = Array.from({length: nCat}, (_, i) => cats[i] != null && cats[i] !== '' ? cats[i] : String(i + 1));
  if (legEl) {
    const pos = (kid(legEl, 'legendPos') || {getAttribute: () => 'r'}).getAttribute('val') || 'r';
    const items = pie ? catLabels.map((c, i) => [c, sers[0].pts[i] || accent(i)]) : sers.map(s => [s.name, s.color]);
    if (pos === 'b' || pos === 't') {
      const widths = items.map(it => fpx * 1.4 + String(it[0]).length * fpx * 0.55 + fpx);
      const tot = widths.reduce((a, b) => a + b, 0); let x = Math.max(pad, (W - tot) / 2); const y = pos === 'b' ? bot - fpx * 0.6 : top + fpx * 0.6;
      items.forEach((it, i) => { svg += '<rect x="' + x.toFixed(1) + '" y="' + (y - fpx * 0.35).toFixed(1) + '" width="' + (fpx * 0.7).toFixed(1) + '" height="' + (fpx * 0.7).toFixed(1) + '" fill="' + css(it[1]) + '"/>' + T(x + fpx, y, it[0], {anchor: 'start'}); x += widths[i]; });
      if (pos === 'b') bot -= fpx * 1.8; else top += fpx * 1.8;
    } else {
      const lw = Math.min(W * 0.35, fpx * 2 + Math.max(...items.map(it => String(it[0]).length)) * fpx * 0.55);
      const x = pos === 'l' ? left : right - lw; let y = (top + bot) / 2 - items.length * fpx * 1.5 / 2 + fpx * 0.75;
      for (const it of items) { svg += '<rect x="' + x.toFixed(1) + '" y="' + (y - fpx * 0.35).toFixed(1) + '" width="' + (fpx * 0.7).toFixed(1) + '" height="' + (fpx * 0.7).toFixed(1) + '" fill="' + css(it[1]) + '"/>' + T(x + fpx, y, it[0], {anchor: 'start'}); y += fpx * 1.5; }
      if (pos === 'l') left += lw + fpx; else right -= lw + fpx;
    }
  }
  if (pie) {
    const s = sers[0], vals = s.vals.map(v => Math.max(0, v || 0)), tot = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = (left + right) / 2, cy = (top + bot) / 2, r = Math.max(4, Math.min(right - left, bot - top) / 2 * 0.92);
    const hole = type === 'doughnut' ? r * num(kid(ct, 'holeSize'), 'val', 50) / 100 : 0;
    let a = -Math.PI / 2 + num(kid(ct, 'firstSliceAng'), 'val', 0) * Math.PI / 180;
    vals.forEach((v, i) => {
      const sw = v / tot * Math.PI * 2; if (!sw) return;
      const a2 = a + sw, lg = sw > Math.PI ? 1 : 0, col = css(s.pts[i] || accent(i));
      const p = (rr, an) => (cx + rr * Math.cos(an)).toFixed(2) + ' ' + (cy + rr * Math.sin(an)).toFixed(2);
      if (sw >= Math.PI * 2 - 1e-6) svg += '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="' + col + '"/>' + (hole ? '<circle cx="' + cx + '" cy="' + cy + '" r="' + hole + '" fill="#fff"/>' : '');
      else svg += '<path d="M' + p(hole, a) + ' L' + p(r, a) + ' A' + r + ' ' + r + ' 0 ' + lg + ' 1 ' + p(r, a2) + (hole ? ' L' + p(hole, a2) + ' A' + hole + ' ' + hole + ' 0 ' + lg + ' 0 ' + p(hole, a) : ' L' + cx + ' ' + cy) + ' Z" fill="' + col + '" stroke="#fff" stroke-width="1.5"/>';
      if (showVal(s) || showPct(s)) { const m = a + sw / 2, rr = hole ? (r + hole) / 2 : r * 0.62; const lab = [showVal(s) ? fmtVal(v, s.fmt) : '', showPct(s) ? Math.round(v / tot * 100) + '%' : ''].filter(Boolean).join('; '); svg += T(cx + rr * Math.cos(m), cy + rr * Math.sin(m), lab, {fill: '#fff', bold: true}); }
      a = a2;
    });
  } else {
    const horiz = type === 'bar' && (kid(ct, 'barDir') || {getAttribute: () => 'col'}).getAttribute('val') === 'bar';
    const grouping = (kid(ct, 'grouping') || {getAttribute: () => 'clustered'}).getAttribute('val') || 'clustered';
    const stacked = /stacked/i.test(grouping) && type !== 'line', pct = grouping === 'percentStacked';
    let lo = 0, hi = 0;
    if (stacked) for (let i = 0; i < nCat; i++) { let p = 0, n = 0, t = 0; for (const s of sers) { const v = s.vals[i] || 0; t += Math.abs(v); if (v > 0) p += v; else n += v; } if (pct) { p = 1; n = n < 0 ? -1 : 0; } hi = Math.max(hi, p); lo = Math.min(lo, n); }
    else for (const s of sers) for (const v of s.vals) if (v != null) { hi = Math.max(hi, v); lo = Math.min(lo, v); }
    const sc = niceScale(lo < 0 ? lo * 1.05 : lo, hi > 0 ? hi * 1.05 : hi), fmt0 = pct ? '0%' : sers[0].fmt;
    const ticks = []; for (let v = sc.lo; v <= sc.hi + sc.step / 2; v += sc.step) ticks.push(+v.toFixed(10));
    const vlw = Math.max(...ticks.map(t => fmtVal(t, fmt0).length)) * fpx * 0.6 + fpx * 0.5;
    const pl = left + (horiz ? Math.min(W * 0.3, Math.max(...catLabels.map(c => String(c).length)) * fpx * 0.55 + fpx * 0.5) : vlw);
    const pr = right - fpx * 0.3, pt = top + fpx * 0.3, pb = bot - fpx * 1.6;
    const span = sc.hi - sc.lo || 1;
    const vpos = v => horiz ? pl + (v - sc.lo) / span * (pr - pl) : pb - (v - sc.lo) / span * (pb - pt);
    const hasGrid = !!first(plot, 'majorGridlines');
    for (const t of ticks) {
      if (horiz) { const x = vpos(t); if (hasGrid) svg += '<line x1="' + x + '" y1="' + pt + '" x2="' + x + '" y2="' + pb + '" stroke="#d9d9d9" stroke-width="0.75"/>'; svg += T(x, pb + fpx * 0.8, fmtVal(t, fmt0)); }
      else { const y = vpos(t); if (hasGrid) svg += '<line x1="' + pl + '" y1="' + y + '" x2="' + pr + '" y2="' + y + '" stroke="#d9d9d9" stroke-width="0.75"/>'; svg += T(pl - fpx * 0.4, y, fmtVal(t, fmt0), {anchor: 'end'}); }
    }
    const band = (horiz ? (pb - pt) : (pr - pl)) / Math.max(1, nCat);
    const cpos = i => horiz ? pb - band * (i + 0.5) : pl + band * (i + 0.5);
    const maxChars = Math.max(3, Math.floor(band / (fpx * 0.55)));
    catLabels.forEach((c, i) => { const s = String(c); const lab = !horiz && s.length > maxChars ? s.slice(0, maxChars - 1) + '…' : s; svg += horiz ? T(pl - fpx * 0.4, cpos(i), lab, {anchor: 'end'}) : T(cpos(i), pb + fpx * 0.8, lab); });
    const base = vpos(Math.max(sc.lo, Math.min(0, sc.hi)));
    svg += horiz ? '<line x1="' + base + '" y1="' + pt + '" x2="' + base + '" y2="' + pb + '" stroke="#bfbfbf"/>' : '<line x1="' + pl + '" y1="' + base + '" x2="' + pr + '" y2="' + base + '" stroke="#bfbfbf"/>';
    if (type === 'bar') {
      const gap = num(kid(ct, 'gapWidth'), 'val', 150) / 100, gw = band / (1 + gap), bw = stacked ? gw : gw / sers.length;
      const posAcc = [], negAcc = [];
      sers.forEach((s, si) => s.vals.forEach((v0, i) => {
        if (v0 == null) return;
        let v = v0; if (pct) { const t = sers.reduce((a, q) => a + Math.abs(q.vals[i] || 0), 0) || 1; v = v0 / t; }
        let from = 0; if (stacked) { if (v >= 0) { from = posAcc[i] || 0; posAcc[i] = from + v; } else { from = negAcc[i] || 0; negAcc[i] = from + v; } }
        const a0 = vpos(from), a1 = vpos(from + v), off = cpos(i) - gw / 2 + (stacked ? 0 : bw * si);
        const col = css(s.pts[i] || s.color);
        svg += horiz ? '<rect x="' + Math.min(a0, a1).toFixed(2) + '" y="' + off.toFixed(2) + '" width="' + Math.abs(a1 - a0).toFixed(2) + '" height="' + bw.toFixed(2) + '" fill="' + col + '"/>'
          : '<rect x="' + off.toFixed(2) + '" y="' + Math.min(a0, a1).toFixed(2) + '" width="' + bw.toFixed(2) + '" height="' + Math.abs(a1 - a0).toFixed(2) + '" fill="' + col + '"/>';
        if (showVal(s)) { const lab = fmtVal(v0, s.fmt); svg += horiz ? T(stacked ? (a0 + a1) / 2 : a1 + fpx * 0.3, off + bw / 2, lab, {anchor: stacked ? 'middle' : 'start', fill: stacked ? '#fff' : tc}) : T(off + bw / 2, stacked ? (a0 + a1) / 2 : a1 - fpx * 0.6, lab, {fill: stacked ? '#fff' : tc}); }
      }));
    } else {
      const acc = [];
      sers.forEach(s => {
        const pts = s.vals.map((v, i) => { if (v == null) return null; let y = v; if (stacked) { y = (acc[i] || 0) + v; acc[i] = y; } return [cpos(i), vpos(y)]; }).filter(Boolean);
        if (!pts.length) return;
        const d = 'M' + pts.map(p => p[0].toFixed(2) + ' ' + p[1].toFixed(2)).join(' L');
        if (type === 'area') svg += '<path d="' + d + ' L' + pts[pts.length - 1][0] + ' ' + base + ' L' + pts[0][0] + ' ' + base + ' Z" fill="' + css(s.color) + '" fill-opacity="0.85"/>';
        else {
          svg += '<path d="' + d + '" fill="none" stroke="' + css(s.color) + '" stroke-width="' + (2.25 * PT).toFixed(2) + '" stroke-linejoin="round" stroke-linecap="round"/>';
          for (const p of pts) svg += '<circle cx="' + p[0].toFixed(2) + '" cy="' + p[1].toFixed(2) + '" r="' + (fpx * 0.28).toFixed(2) + '" fill="' + css(s.color) + '"/>';
        }
        if (showVal(s)) s.vals.forEach((v, i) => { if (v != null) svg += T(cpos(i), vpos(stacked ? acc[i] : v) - fpx * 0.8, fmtVal(v, s.fmt)); });
      });
    }
  }
  const box = document.createElement('div');
  box.style.cssText = 'position:absolute;left:' + g.x + 'px;top:' + g.y + 'px;width:' + W + 'px;height:' + H + 'px;';
  const sp = first(first(doc, 'chartSpace'), 'spPr');
  const cf = sp && sp.parentNode && sp.parentNode.localName === 'chartSpace' ? fillFrom(sp, C) : null;
  if (cf && cf.t === 'solid') box.style.background = css(cf.c);
  box.innerHTML = '<svg xmlns="http://www.w3.org/2000/svg" width="' + W + '" height="' + H + '" style="position:absolute;left:0;top:0;overflow:visible" font-family=\'' + fontStack(face).replace(/'/g, '') + '\'>' + svg + '</svg>';
  out.appendChild(box);
}

/* ---------- tree ---------- */
async function renderTree(tree, C, T, out, phCtx, skipPh) {
  for (const el of ch(tree)) {
    let list = [el];
    if (el.localName === 'AlternateContent') { const pick = kid(el, 'Fallback') || kid(el, 'Choice'); list = ch(pick); }
    for (const e of list) {
      try {
        const n = e.localName;
        if ((n === 'sp' || n === 'cxnSp') && !(skipPh && phOf(e))) await renderSp(e, C, T, out, phCtx);
        else if (n === 'pic' && !(skipPh && phOf(e))) await renderPic(e, C, T, out, phCtx);
        else if (n === 'grpSp') await renderGrp(e, C, T, out, phCtx);
        else if (n === 'graphicFrame' && !(skipPh && phOf(e))) await renderFrame(e, C, T, out);
      } catch (err) { if (window.console) console.warn('pptx-render: shape skipped', err); }
    }
  }
}
function bgOf(doc, C) {
  const bg = first(first(doc, 'cSld'), 'bg'); if (!bg || bg.parentNode.localName !== 'cSld') return null;
  const pr = kid(bg, 'bgPr'); if (pr) return fillFrom(pr, C);
  const ref = kid(bg, 'bgRef');
  if (ref) { const idx = num(ref, 'idx', 0), phClr = colorOf(ref, C); const fs = idx >= 1001 ? C.theme.bgStyles[idx - 1001] : C.theme.fillStyles[idx - 1]; return fs ? fillEl(fs, Object.assign({}, C, {phClr})) : (phClr ? {t: 'solid', c: phClr} : null); }
  return null;
}
function clrMapOf(el, base) {
  const m = Object.assign({}, base || {});
  if (el) for (const a of Array.from(el.attributes)) if (!a.name.includes(':')) m[a.name] = a.value;
  return m;
}

/* ---------- deck ---------- */
async function load(buf) {
  if (!window.JSZip) throw new Error('JSZip belum dimuat');
  const zip = await window.JSZip.loadAsync(buf);
  const xc = {}, rc = {}, mc = {}, themes = {};
  const xml = p => { if (!(p in xc)) xc[p] = (async () => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; })(); return xc[p]; };
  const rels = p => {
    if (!(p in rc)) rc[p] = (async () => {
      const dir = p.slice(0, p.lastIndexOf('/') + 1), d = await xml(dir + '_rels/' + p.slice(dir.length) + '.rels'), m = {};
      if (d) for (const r of d.getElementsByTagName('Relationship')) m[r.getAttribute('Id')] = {type: r.getAttribute('Type') || '', target: r.getAttribute('TargetMode') === 'External' ? null : resolvePath(dir, r.getAttribute('Target') || '')};
      return m;
    })();
    return rc[p];
  };
  const media = p => {
    if (!(p in mc)) mc[p] = (async () => { const f = zip.file(p); const mime = MIME[p.split('.').pop().toLowerCase()]; if (!f || !mime) return null; return URL.createObjectURL(new Blob([await f.async('arraybuffer')], {type: mime})); })();
    return mc[p];
  };
  const theme = async p => {
    if (themes[p]) return themes[p];
    const d = await xml(p), colors = {};
    for (const c of ch(first(d, 'clrScheme'))) { const v = c.firstElementChild; colors[c.localName] = v ? (v.localName === 'sysClr' ? (v.getAttribute('lastClr') || '000000') : (v.getAttribute('val') || '000000')) : '000000'; }
    const fmt = first(d, 'fmtScheme');
    const face = n => { const f = first(d, n), l = kid(f, 'latin'); return l ? l.getAttribute('typeface') : 'Calibri'; };
    return (themes[p] = {colors, major: face('majorFont'), minor: face('minorFont'), fillStyles: ch(kid(fmt, 'fillStyleLst')), lnStyles: ch(kid(fmt, 'lnStyleLst')), bgStyles: ch(kid(fmt, 'bgFillStyleLst'))});
  };
  const pres = await xml('ppt/presentation.xml'); if (!pres) throw new Error('Bukan file PPTX yang valid');
  const prel = await rels('ppt/presentation.xml');
  const sz = first(pres, 'sldSz');
  const W = num(sz, 'cx', 9144000) * PX, H = num(sz, 'cy', 6858000) * PX;
  let slides = [];
  for (const s of first(pres, 'sldIdLst') ? kids(first(pres, 'sldIdLst'), 'sldId') : []) { const r = prel[rid(s, 'id')]; if (r && r.target) slides.push(r.target); }
  if (!slides.length) slides = Object.keys(zip.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f)).sort((a, b) => +a.match(/\d+/)[0] - +b.match(/\d+/)[0]);
  const tableStyles = {};
  const ts = await xml('ppt/tableStyles.xml');
  if (ts) for (const s of kids(ts.documentElement, 'tblStyle')) tableStyles[(s.getAttribute('styleId') || '').trim()] = s;
  const deck = {W, H, count: slides.length, paths: slides, xml, rels, media, tableStyles, defaultTextStyle: first(pres, 'defaultTextStyle')};
  deck.render = async i => {
    const path = slides[i], sdoc = await xml(path), srels = await rels(path);
    const lp = (Object.values(srels).find(r => /slideLayout$/.test(r.type)) || {}).target;
    const ldoc = lp ? await xml(lp) : null, lrels = lp ? await rels(lp) : {};
    const mp = (Object.values(lrels).find(r => /slideMaster$/.test(r.type)) || {}).target;
    const mdoc = mp ? await xml(mp) : null, mrels = mp ? await rels(mp) : {};
    const tp = (Object.values(mrels).find(r => /theme$/.test(r.type)) || {}).target;
    const th = tp ? await theme(tp) : {colors: {}, major: 'Calibri', minor: 'Calibri', fillStyles: [], lnStyles: [], bgStyles: []};
    let cm = clrMapOf(first(mdoc, 'clrMap'), {bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2'});
    const lo = first(ldoc, 'overrideClrMapping'); if (lo) cm = clrMapOf(lo, cm);
    const so = first(sdoc, 'overrideClrMapping'); if (so) cm = clrMapOf(so, cm);
    const base = {theme: th, clrMap: cm, deck, slideNum: i + 1};
    const sC = Object.assign({}, base, {rels: srels}), lC = Object.assign({}, base, {rels: lrels}), mC = Object.assign({}, base, {rels: mrels});
    const root = document.createElement('div');
    root.className = 'pptx-slide';
    root.style.cssText = 'position:relative;overflow:hidden;width:' + W + 'px;height:' + H + 'px;background:#fff;color:#000;text-align:left;line-height:1.2;font-family:' + fontStack(th.minor) + ';-webkit-font-smoothing:antialiased;';
    const bg = bgOf(sdoc, sC) || bgOf(ldoc, lC) || bgOf(mdoc, mC);
    if (bg && bg.t === 'solid') root.style.background = css(bg.c);
    else if (bg && bg.t === 'grad') root.style.background = (bg.radial ? 'radial-gradient(circle,' : 'linear-gradient(' + (bg.ang + 90) + 'deg,') + bg.stops.map(s => css(s.c) + ' ' + s.p + '%').join(',') + ')';
    else if (bg && bg.t === 'img') { const u = await blipUrl(bg.blip, bg.C); if (u) { root.style.backgroundImage = 'url("' + u + '")'; root.style.backgroundSize = '100% 100%'; } }
    const T0 = {ax: PX, ay: PX, ex: 0, ey: 0};
    const sShow = sdoc.documentElement.getAttribute('showMasterSp') !== '0';
    const lShow = !ldoc || ldoc.documentElement.getAttribute('showMasterSp') !== '0';
    if (sShow && lShow && mdoc) await renderTree(first(mdoc, 'spTree'), mC, T0, root, null, true);
    if (sShow && ldoc) await renderTree(first(ldoc, 'spTree'), lC, T0, root, null, true);
    const phCtx = makePhCtx(ldoc, mdoc, lC, mC);
    await renderTree(first(sdoc, 'spTree'), sC, T0, root, phCtx, false);
    return root;
  };
  return deck;
}
window.PptxRender = {load};
})();
