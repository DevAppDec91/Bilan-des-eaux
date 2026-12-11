/* Graphiques SVG (courbes et histogrammes) du rapport ; conversion en PNG pour le document Word */
'use strict';
const Graph = {
  nice(lo, hi, n = 5) {
    if (lo === hi) { hi = lo + (lo ? Math.abs(lo) * 0.5 : 1); lo = lo ? lo - Math.abs(lo) * 0.5 : 0; }
    const step0 = (hi - lo) / n, p = Math.pow(10, Math.floor(Math.log10(step0))), m = step0 / p;
    const step = (m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10) * p;
    return { lo: Math.floor(lo / step) * step, hi: Math.ceil(hi / step) * step, step };
  },
  tick(v) {
    const a = Math.abs(v);
    if (a >= 1e5) { const e = Math.floor(Math.log10(a)); const m = v / Math.pow(10, e); return (Math.round(m * 100) / 100).toLocaleString('fr-FR') + '·10' + String(e).split('').map(c => '⁰¹²³⁴⁵⁶⁷⁸⁹'[c] || c).join(''); }
    return (Math.round(v * 1000) / 1000).toLocaleString('fr-FR');
  },
  /* g = { titre, type: 'ligne'|'barres', unite, points: [{ x, y }] } */
  svg(g, { w = 900, h = 420, couleur = '#1f4e79' } = {}) {
    const P = g.points || [], ys = P.map(p => p.y).filter(y => y !== null && y !== undefined && isFinite(y));
    const ml = 78, mr = 20, mt = 44, mb = 66, W = w - ml - mr, H = h - mt - mb;
    const e = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    let out = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="Arial, sans-serif"><rect width="${w}" height="${h}" fill="#fff"/>`;
    out += `<text x="${w / 2}" y="24" text-anchor="middle" font-size="16" font-weight="bold" fill="#1d2733">${e(g.titre)}</text>`;
    if (!ys.length) return out + `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" font-size="15" fill="#888">Aucune donnée</text></svg>`;
    const lo0 = g.type === 'barres' ? 0 : Math.min(...ys), sc = this.nice(lo0 > 0 && (Math.max(...ys) - lo0) / Math.max(...ys) < 0.6 ? lo0 * 0.9 : Math.min(0, lo0), Math.max(...ys) * 1.05);
    const Y = v => mt + H - (v - sc.lo) / (sc.hi - sc.lo) * H, n = P.length, bw = W / Math.max(1, n), X = i => ml + bw * (i + 0.5);
    for (let v = sc.lo; v <= sc.hi + sc.step / 2; v += sc.step) {
      out += `<line x1="${ml}" x2="${ml + W}" y1="${Y(v)}" y2="${Y(v)}" stroke="#e3e7ec"/><text x="${ml - 8}" y="${Y(v) + 4}" text-anchor="end" font-size="12" fill="#444">${e(this.tick(v))}</text>`;
    }
    out += `<line x1="${ml}" x2="${ml}" y1="${mt}" y2="${mt + H}" stroke="#888"/><line x1="${ml}" x2="${ml + W}" y1="${mt + H}" y2="${mt + H}" stroke="#888"/>`;
    const pas = Math.ceil(n / 20);
    P.forEach((p, i) => { if (i % pas) return; const rot = n > 8; out += `<text x="${X(i)}" y="${mt + H + 18}" font-size="12" fill="#444" text-anchor="${rot ? 'end' : 'middle'}" ${rot ? `transform="rotate(-40 ${X(i)} ${mt + H + 18})"` : ''}>${e(p.x)}</text>`; });
    if (g.unite) out += `<text x="16" y="${mt + H / 2}" font-size="12" fill="#444" transform="rotate(-90 16 ${mt + H / 2})" text-anchor="middle">${e(g.unite)}</text>`;
    if (g.type === 'barres') P.forEach((p, i) => { if (p.y === null || p.y === undefined) return; out += `<rect x="${X(i) - bw * 0.3}" y="${Y(p.y)}" width="${bw * 0.6}" height="${mt + H - Y(p.y)}" fill="${couleur}"/><text x="${X(i)}" y="${Y(p.y) - 5}" font-size="11" text-anchor="middle" fill="#333">${e(this.tick(p.y))}</text>`; });
    else {
      let d = '', prev = false;
      P.forEach((p, i) => { if (p.y === null || p.y === undefined || !isFinite(p.y)) { prev = false; return; } d += (prev ? 'L' : 'M') + X(i).toFixed(1) + ' ' + Y(p.y).toFixed(1); prev = true; });
      out += `<path d="${d}" fill="none" stroke="${couleur}" stroke-width="2.5"/>`;
      P.forEach((p, i) => { if (p.y === null || p.y === undefined || !isFinite(p.y)) return; out += `<circle cx="${X(i)}" cy="${Y(p.y)}" r="4" fill="${couleur}"/>${n <= 12 ? `<text x="${X(i)}" y="${Y(p.y) - 9}" font-size="11" text-anchor="middle" fill="#333">${e(this.tick(p.y))}</text>` : ''}`; });
    }
    return out + '</svg>';
  },
  /* plusieurs séries : g = { titre, type: 'ligne'|'barres', unite, cats: [libellés], series: [{ nom, ys: [] }] } */
  COULEURS: ['#1f4e79', '#c2410c', '#047857', '#7c3aed', '#b91c1c', '#0e7490'],
  multi(g, { w = 900, h = 420 } = {}) {
    const S = (g.series || []).filter(s => s.ys && s.ys.length), cats = g.cats || [];
    if (S.length <= 1) return this.svg({ titre: g.titre, type: g.type, unite: g.unite, points: cats.map((x, i) => ({ x, y: S[0] ? S[0].ys[i] : null })) }, { w, h });
    const ok = y => y !== null && y !== undefined && isFinite(y), ys = S.flatMap(s => s.ys.filter(ok));
    const ml = 78, mr = 20, mt = 44, mb = 96, W = w - ml - mr, H = h - mt - mb;
    const e = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    let out = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="Arial, sans-serif"><rect width="${w}" height="${h}" fill="#fff"/>`;
    out += `<text x="${w / 2}" y="24" text-anchor="middle" font-size="16" font-weight="bold" fill="#1d2733">${e(g.titre)}</text>`;
    if (!ys.length) return out + `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" font-size="15" fill="#888">Aucune donnée</text></svg>`;
    const lo0 = Math.min(...ys), sc = this.nice(g.type === 'barres' ? Math.min(0, lo0) : lo0 > 0 && (Math.max(...ys) - lo0) / Math.max(...ys) < 0.6 ? lo0 * 0.9 : Math.min(0, lo0), Math.max(...ys) * 1.05);
    const Y = v => mt + H - (v - sc.lo) / (sc.hi - sc.lo) * H, n = cats.length, bw = W / Math.max(1, n), X = i => ml + bw * (i + 0.5);
    for (let v = sc.lo; v <= sc.hi + sc.step / 2; v += sc.step) out += `<line x1="${ml}" x2="${ml + W}" y1="${Y(v)}" y2="${Y(v)}" stroke="#e3e7ec"/><text x="${ml - 8}" y="${Y(v) + 4}" text-anchor="end" font-size="12" fill="#444">${e(this.tick(v))}</text>`;
    out += `<line x1="${ml}" x2="${ml}" y1="${mt}" y2="${mt + H}" stroke="#888"/><line x1="${ml}" x2="${ml + W}" y1="${mt + H}" y2="${mt + H}" stroke="#888"/>`;
    const pas = Math.ceil(n / 20), rot = n > 8;
    cats.forEach((x, i) => { if (i % pas) return; out += `<text x="${X(i)}" y="${mt + H + 18}" font-size="12" fill="#444" text-anchor="${rot ? 'end' : 'middle'}" ${rot ? `transform="rotate(-40 ${X(i)} ${mt + H + 18})"` : ''}>${e(x)}</text>`; });
    if (g.unite) out += `<text x="16" y="${mt + H / 2}" font-size="12" fill="#444" transform="rotate(-90 16 ${mt + H / 2})" text-anchor="middle">${e(g.unite)}</text>`;
    S.forEach((s, k) => {
      const c = this.COULEURS[k % this.COULEURS.length];
      if (g.type === 'barres') { const bb = bw * 0.8 / S.length; s.ys.forEach((y, i) => { if (!ok(y)) return; const x = X(i) - bw * 0.4 + bb * k; out += `<rect x="${x}" y="${Math.min(Y(y), Y(Math.max(0, sc.lo)))}" width="${bb * 0.92}" height="${Math.abs(Y(Math.max(0, sc.lo)) - Y(y))}" fill="${c}"/>`; }); }
      else {
        let d = '', prev = false;
        s.ys.forEach((y, i) => { if (!ok(y)) { prev = false; return; } d += (prev ? 'L' : 'M') + X(i).toFixed(1) + ' ' + Y(y).toFixed(1); prev = true; });
        out += `<path d="${d}" fill="none" stroke="${c}" stroke-width="2.5"/>` + s.ys.map((y, i) => ok(y) ? `<circle cx="${X(i)}" cy="${Y(y)}" r="3.5" fill="${c}"/>` : '').join('');
      }
    });
    let lx = ml; const ly = h - 14;
    S.forEach((s, k) => { const c = this.COULEURS[k % this.COULEURS.length], t = e(s.nom).slice(0, 60); out += `<rect x="${lx}" y="${ly - 10}" width="14" height="10" fill="${c}"/><text x="${lx + 20}" y="${ly}" font-size="12" fill="#333">${t}</text>`; lx += 30 + t.length * 6.5; });
    return out + '</svg>';
  },
  png(svg, w = 900, h = 420) {
    return new Promise((ok, ko) => {
      const img = new Image();
      img.onload = () => { const c = document.createElement('canvas'); c.width = w * 2; c.height = h * 2; const x = c.getContext('2d'); x.scale(2, 2); x.drawImage(img, 0, 0, w, h); ok(c.toDataURL('image/png')); };
      img.onerror = () => ko(new Error('conversion du graphique impossible'));
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    });
  }
};
