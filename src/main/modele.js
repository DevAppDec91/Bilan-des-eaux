/* Modèle Word du rapport annuel.
   creer()   : à partir d'un rapport existant (ex. INB 40 Bilan des eaux 2025.docx), remplace dans le texte les années et les
               valeurs reconnues par des balises ({{N}}, {{N-1}}, {{DC.h3}}, {{DC.h3|N-1}}…) ; la mise en forme est conservée.
   generer() : pour l'année N, remplit les tableaux reconnus (lettre, tableaux 1 à 20), les données des graphiques, et
               remplace les balises du texte, des légendes, des en-têtes / pieds de page et des titres des graphiques. */
'use strict';
const zip = require('./zip');
const E = require('../shared/eaux');

/* ---------- XML : sérialisation, recherche, copie ---------- */
const escT = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
// retours à la ligne et tabulations des attributs ré-encodés (ex. o:gfxdata des formes VML des pieds de page), sinon ils deviennent des espaces
const escA = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/\n/g, '&#xA;').replace(/\r/g, '&#xD;').replace(/\t/g, '&#x9;');
function ser(el) {
  if (typeof el === 'string') return escT(el);
  if (el.n === '#root') return el.k.map(ser).join('');
  const a = Object.entries(el.a).map(([k, v]) => ` ${k}="${escA(v)}"`).join('');
  return el.k.length ? `<${el.n}${a}>${el.k.map(ser).join('')}</${el.n}>` : `<${el.n}${a}/>`;
}
const serDoc = root => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + ser(root);
const enfants = (el, n) => el.k.filter(x => typeof x === 'object' && x.n === n);
const enfant = (el, n) => el.k.find(x => typeof x === 'object' && x.n === n);
function tous(el, n, out = [], stop) { for (const x of el.k) if (typeof x === 'object') { if (x.n === n) out.push(x); else if (!stop || !stop.includes(x.n)) tous(x, n, out, stop); } return out; }
const clone = el => typeof el === 'string' ? el : { n: el.n, a: Object.assign({}, el.a), k: el.k.map(clone) };
const texteDe = el => el.k.filter(x => typeof x === 'string').join('');
const fixeTexte = (t, s) => { t.k = [s]; if (/^\s|\s$/.test(s)) t.a['xml:space'] = 'preserve'; };

/* runs d'un paragraphe, dans l'ordre (sans descendre dans les tableaux, zones de texte ou autres paragraphes) */
function runsDe(p) { return tous(p, 'w:r', [], ['w:p', 'w:tbl', 'w:txbxContent']); }
/* segments de texte d'un paragraphe : un exposant numérique après « 10 » est lu « ^7 » (comme Eaux.texteW) */
function segments(p) {
  const out = []; let virt = '';
  for (const r of runsDe(p)) {
    const rpr = enfant(r, 'w:rPr'), va = rpr && enfant(rpr, 'w:vertAlign'), sup = va && va.a['w:val'] === 'superscript';
    for (const t of enfants(r, 'w:t')) {
      const s = texteDe(t), pre = sup && /^\s*-?\d+\s*$/.test(s) && /10\s*$/.test(virt) ? '^' : '';
      out.push({ t, r, pre, debut: virt.length, s: pre + s });
      virt += pre + s;
    }
  }
  return { segs: out, texte: virt };
}
/* remplace [debut, fin[ du texte virtuel par « nouveau » : le premier segment reçoit le texte, les suivants sont vidés */
function remplacerPlage(sg, debut, fin, nouveau) {
  const tous_ = sg.segs.filter(x => x.debut < fin && x.debut + x.s.length > debut);
  if (!tous_.length) return;
  tous_.forEach((x, i) => {
    const a = Math.max(0, debut - x.debut), b = Math.min(x.s.length, fin - x.debut);
    const v = (i === 0 ? x.s.slice(0, a) + nouveau : '') + (i === tous_.length - 1 ? x.s.slice(b) : '');
    x.s = v;
    const reel = x.pre && v.startsWith('^') ? v.slice(1) : v;
    if (x.pre && !v.startsWith('^')) { const rpr = enfant(x.r, 'w:rPr'); if (rpr) rpr.k = rpr.k.filter(y => !(typeof y === 'object' && y.n === 'w:vertAlign')); x.pre = ''; }
    fixeTexte(x.t, reel);
  });
}
/* une valeur contenant « ^7 » dans un run normal : le run est coupé et l'exposant mis en exposant */
function exposants(p) {
  for (const r of runsDe(p)) {
    const ts = enfants(r, 'w:t'); if (ts.length !== 1) continue;
    const s = texteDe(ts[0]); if (!/\^-?\d/.test(s)) continue;
    if (r.k.some(x => typeof x === 'object' && !['w:rPr', 'w:t'].includes(x.n))) { fixeTexte(ts[0], E.supTxt(s)); continue; }
    const parent = trouverParent(p, r); if (!parent) continue;
    const morceaux = s.split(/(\^-?\d+)/).filter(Boolean), nouveaux = morceaux.map(m => {
      const c = clone(r), t = enfant(c, 'w:t');
      if (m.startsWith('^')) { let rpr = enfant(c, 'w:rPr'); if (!rpr) { rpr = { n: 'w:rPr', a: {}, k: [] }; c.k.unshift(rpr); } rpr.k = rpr.k.filter(y => !(typeof y === 'object' && y.n === 'w:vertAlign')); rpr.k.push({ n: 'w:vertAlign', a: { 'w:val': 'superscript' }, k: [] }); fixeTexte(t, m.slice(1)); }
      else fixeTexte(t, m);
      return c;
    });
    parent.k.splice(parent.k.indexOf(r), 1, ...nouveaux);
  }
}
function trouverParent(racine, cible) { for (const x of racine.k) if (typeof x === 'object') { if (x === cible) return racine; const r = trouverParent(x, cible); if (r) return r; } return null; }

/* ---------- Création du modèle : balises à la place des années et des valeurs du rapport ---------- */
const MOIS_RE = /(janvier|f[ée]vrier|mars|avril|mai|juin|juillet|ao[uû]t|septembre|octobre|novembre|d[ée]cembre)\s*$/i;
const MOTS = {   // mots du paragraphe qui désignent une série (pour départager des valeurs identiques)
  DC: /drain sous canal/, CAP: /capacit/, WS: /water.?stop/, P2: /puisard n.?2|\bp2\b/, P3: /puisard n.?3|\bp3\b/, VA: /vide annulaire/, BARB: /barbacane/,
  ISIS: /global isis|isis/, N2: /\bn2\b|neutro 2/, N3: /\bc3\b|couloir/, RA: /\bra\b/, RE: /\bre\b/, RARE: /\bra et re\b|regards/, PF: /puisards de drainage|sables/, F42: /f42|forage/, PLUIE: /pr[ée]cipitation|pluie/, OSIRIS: /puisards|vide annulaire|osiris|inb/, HDC: /mensuelle/
};
function creer(buf, nomFichier) {
  const fichiers = zip.ouvrir(buf);
  if (!fichiers['word/document.xml']) throw new Error("ce fichier n'est pas un document Word (.docx)");
  const charts = Object.keys(fichiers).filter(k => /^word\/charts\/chart\d+\.xml$/.test(k)).sort();
  const lu = E.lireWord(fichiers['word/document.xml'].toString('utf8'), charts.map(k => fichiers[k].toString('utf8')), nomFichier);
  const N0 = lu.annee; if (!N0) throw new Error("année du rapport introuvable (titre « … Année AAAA »)");
  // valeurs du rapport pour N et N-1 : historiques repris, données de l'année (tableaux 5 et 18) et valeurs déduites
  const recap = lu.recap.map(r => Object.assign({ source: nomFichier || 'modele.docx' }, r));
  const Rn = E.calculer({ annee: N0, mesures: lu.mesures.filter(x => x.annee === N0), volumes: lu.volumes.filter(x => +x.annee === N0) });
  const ctx = { annee: N0, recap, calc: a => a === N0 ? Rn : null };
  const cand = [];
  for (const s of E.SERIES) for (const an of [N0, N0 - 1]) {
    const o = E.valeurSerie(s.id, an, ctx); if (!o) continue;
    const suf = an === N0 ? '' : '|N-1';
    cand.push({ serie: s.id, u: s.u, v: o.v, an, balise: `{{${s.id}${suf}}}` });
    if (s.u === 'Bq/L') cand.push({ serie: s.id, u: 'kBq/L', v: o.v / 1000, an, balise: `{{${s.id}${suf}|kBq/L}}` });
    if (s.u === 'Bq') cand.push({ serie: s.id, u: 'MBq', v: o.v / 1e6, an, balise: `{{${s.id}${suf}|MBq}}` });
    const p = an === N0 ? E.valeurSerie(s.id, N0 - 1, ctx) : null;
    if (p && p.v && !o.inf) cand.push({ serie: s.id, u: '%evol', v: Math.abs((o.v - p.v) / p.v) * 100, an, balise: `{{pct ${s.id}}}`, evol: (o.v - p.v) / p.v }, { serie: s.id, u: 'facteur', v: o.v / p.v, an, balise: `{{facteur ${s.id}}}` });
  }
  const rapport = { annee: N0, balises: 0, paragraphes: [], ambigus: [] };
  const famille = id => { const f = id.split('.')[0]; return /^(RA|RE|RARE)$/.test(f) ? 'R' : f; };
  const famMot = k => /^(RA|RE|RARE)$/.test(k) ? 'R' : k;
  /* départage de plusieurs séries possibles pour une même valeur, d'après le contexte de la phrase */
  let contexte = '';
  function choisir(c, avant, idx, apres) {
    const filtre = f => { const x = c.filter(f); if (x.length) c = x; };
    // la valeur la plus proche du texte l'emporte nettement sur les autres (46 m3 : 45,9 plutôt que 45,5)
    if (!c.some(k => k.u === 'facteur' || k.u === '%evol')) {
      const ecarts = c.map(k => Math.abs(k.v - k.x)), dmin = Math.min(...ecarts);
      c = c.filter((k, i) => ecarts[i] <= dmin * 3 + Math.abs(k.x) * 1e-9);
    }
    const proche = avant.slice(Math.max(0, idx - 60), idx).toLowerCase(), proche2 = E.normTxt(avant.slice(Math.max(0, idx - 30), idx)), suite = E.normTxt(apres.slice(0, 30));
    // série : mot-clé du point le plus proche avant la valeur
    // série : point cité le plus près avant la valeur (paragraphes précédents compris), à défaut juste après
    const txtAvant = E.normTxt(contexte + ' . ' + avant.slice(0, idx)), txtApres = E.normTxt(apres.slice(0, 120));
    const pos = (k, txt, dernier) => { const re = MOTS[k] || (k === 'R' ? /\bra\b|\bre\b|regards/ : null); if (!re) return -1; let r = -1, mm; const g = new RegExp(re.source, 'g'); while ((mm = g.exec(txt))) { r = mm.index + mm[0].length; if (!dernier) break; } return r; };
    const fams = [...new Set(c.map(k => famille(k.serie)))];
    // point nommé dans le paragraphe avant la valeur : il doit faire partie des candidats, sinon la valeur n'est pas balisée
    const ici = E.normTxt(avant.slice(0, idx)), nomme = Object.keys(MOTS).filter(k => k !== 'HDC' && k !== 'OSIRIS').map(k => [famMot(k), pos(k, ici, true)]).filter(x => x[1] >= 0).sort((x, y) => y[1] - x[1])[0];
    // le même mot peut désigner plusieurs séries (« vide annulaire » : VA hebdomadaire ou OSIRIS) : accepté si l'une est candidate
    const memeMot = nomme && Object.keys(MOTS).some(k => fams.includes(famMot(k)) && pos(k, ici, true) === nomme[1]);
    if (nomme && !memeMot && !fams.includes(nomme[0]) && !(nomme[0] === 'DC' && fams.includes('HDC'))) return [];
    if (fams.length > 1) {
      let best = fams.map(f => [f, Math.max(...Object.keys(MOTS).filter(k => famMot(k) === f).map(k => pos(k, txtAvant, true)), -1)]).filter(x => x[1] >= 0).sort((x, y) => y[1] - x[1])[0];
      if (!best) best = fams.map(f => [f, Math.max(...Object.keys(MOTS).filter(k => famMot(k) === f).map(k => pos(k, txtApres, false)), -1)]).filter(x => x[1] >= 0).sort((x, y) => x[1] - y[1])[0];
      if (best) filtre(k => famille(k.serie) === best[0]);
    }
    // statistique : « entre X » → min, « et Y » → max, « moyenne … » → moyenne, « volume » → volume
    if (/entre\s*$/.test(proche2)) filtre(k => /\.min$|h3min$/.test(k.serie));
    else if (/\bet\s*$/.test(proche2)) filtre(k => /\.max$|h3max$/.test(k.serie));
    else if (/moyen/.test(proche2)) filtre(k => /\.moy$|\.h3$/.test(k.serie));
    // année : N-1 dans une parenthèse, après « contre » ou suivie de « l'année précédente » / « en N-1 »
    const nm1 = /\(\s*[^)]*$/.test(proche) || /contre\s*$/.test(proche2) || /contre\s*$/.test(proche) || /annee precedente/.test(suite) || new RegExp('\\ben ' + (N0 - 1)).test(suite) || /annee precedente/.test(E.normTxt(proche)) || /celle ci etait comprise/.test(E.normTxt(avant.slice(Math.max(0, idx - 80), idx)));
    filtre(k => k.an === (nm1 ? N0 - 1 : N0));
    if (/volume/.test(E.normTxt(avant.slice(Math.max(0, idx - 80), idx)))) filtre(k => /\.vol$/.test(k.serie));
    return [...new Set(c.map(k => k.balise))];
  }
  const tagParagraphe = (p, legende) => {
    const sg = segments(p); const avant = sg.texte; if (!avant.trim()) return;
    const rempl = [];
    let m;
    if (!legende) {
      // valeurs suivies d'une unité
      const reN = /(<\s*)?(\d{1,3}(?:[ \u00a0\u202f]\d{3})*(?:[.,]\d+)?(?:\s?[.,]\s?10\^-?\d+)?)\s?(kBq\/L|Bq\/L|MBq|Bq|m3|m³|L|%)(?![\wÀ-ÿ])/g;
      while ((m = reN.exec(avant))) {
        let unite = m[3] === 'm³' ? 'm3' : m[3]; const txt = m[2], x = E.nombreRapport(txt); if (!x) continue;
        const avantNb = avant.slice(Math.max(0, m.index - 45), m.index);
        const evolMot = /(baisse|hausse|diminution|augmentation|diminu\w*|augment\w*)\s+(de\s+)?$/i.exec(avantNb);
        if (unite === '%' && evolMot) unite = '%evol';
        const dec = (/[.,](\d+)(?:\s?[.,]\s?10|$)/.exec(txt.replace(/\s/g, '')) || ['', ''])[1].length;
        const e = /10\^(-?\d+)/.exec(txt);
        const tol = (unite === '%evol' ? 1 : 0.5 * Math.pow(10, -dec) * (e ? Math.pow(10, +e[1]) : 1)) * 1.0001;
        const c = cand.filter(k => k.u === unite && Math.abs(k.v - x.v) <= tol).map(k => Object.assign({ x: x.v }, k));
        if (!c.length) continue;
        const uniq = choisir(c, avant, m.index, avant.slice(m.index + m[0].length));
        const debut = m.index, finNb = m.index + m[0].length - m[3].length - (/\s$/.test(m[0].slice(0, m[0].length - m[3].length)) ? 1 : 0);
        if (uniq.length === 1) {
          if (unite === '%evol') {   // « en baisse de 7 % » → {{evolpct DC.h3}}
            const serie = uniq[0].replace(/^\{\{pct |\}\}$/g, ''), dEvol = m.index - (avantNb.length - evolMot.index) - (/\ben\s+$/.test(avant.slice(0, m.index - (avantNb.length - evolMot.index))) ? 3 : 0);
            if (/^(en\s+)?(baisse|hausse|diminution|augmentation)/i.test(avant.slice(dEvol))) rempl.push({ debut: dEvol, fin: m.index + m[0].length, texte: `{{evolpct ${serie}}}` });
            else rempl.push({ debut, fin: m.index + m[0].length, texte: uniq[0] + ' %' });
          } else rempl.push({ debut, fin: finNb, texte: uniq[0] });
        } else rapport.ambigus.push(`« ${(m[1] || '') + txt} ${m[3]} » : ${uniq.length ? uniq.join(' ou ') : 'point cité sans valeur correspondante'} — « …${avant.slice(Math.max(0, m.index - 60), m.index + 30)}… »`);
      }
      // « d'un facteur 0,93 »
      const reF = /facteur\s+(\d+[.,]\d+)/g;
      while ((m = reF.exec(avant))) { const x = E.nombreRapport(m[1]); const c = cand.filter(k => k.u === 'facteur' && Math.abs(k.v - x.v) <= 0.0151).map(k => Object.assign({ x: x.v }, k)); const uniq = choisir(c, avant, m.index, ''); if (uniq.length === 1) { const d = m.index + m[0].indexOf(m[1]); rempl.push({ debut: d, fin: d + m[1].length, texte: uniq[0] }); } }
    }
    // plages d'années (« de 2021 à 2025 », « ENTRE 2020 ET 2024 ») : dans une légende ou un titre, la fin de la plage devient N
    const pris = (i, j) => rempl.some(r => i < r.fin && j > r.debut);
    const reP = /\b(de|entre)\s+((?:19|20)\d\d)\s+(à|a|et)\s+((?:19|20)\d\d)\b/gi;
    while ((m = reP.exec(avant))) {
      const y1 = +m[2], y2 = +m[4]; let fin = y2;
      if (legende && (N0 - y2 === 0 || N0 - y2 === 1)) fin = N0;
      const k2 = N0 - y2 + (fin - y2), dec = fin - y2, k1 = N0 - y1 - dec;
      if (k1 < 0 || k1 > 9 || k2 < 0 || k2 > 9) continue;
      const i1 = m.index + m[0].indexOf(m[2]), i2 = m.index + m[0].lastIndexOf(m[4]);
      const b = k => k ? `{{N-${k}}}` : '{{N}}';
      rempl.push({ debut: i1, fin: i1 + 4, texte: b(k1) }, { debut: i2, fin: i2 + 4, texte: b(N0 - fin === 0 ? 0 : k2) });
    }
    // années isolées (pas les dates : « 25 juillet 2024 », « T3 2024 », « n° 2024 »)
    const reA = /\b(?:19|20)\d\d\b/g;
    while ((m = reA.exec(avant))) {
      const y = +m[0], k = N0 - y; if (k < 0 || k > 4 || pris(m.index, m.index + 4)) continue;
      const avantTxt = avant.slice(Math.max(0, m.index - 14), m.index);
      if (MOIS_RE.test(avantTxt) || /\bT[1-4]\s*$/.test(avantTxt) || /\d\s*$/.test(avantTxt) || /n[°o]\s*$/i.test(avantTxt)) continue;
      rempl.push({ debut: m.index, fin: m.index + 4, texte: legende && k <= 1 ? '{{N}}' : k ? `{{N-${k}}}` : '{{N}}' });
    }
    if (!rempl.length) return;
    rempl.sort((a, b) => b.debut - a.debut);
    for (const r of rempl) remplacerPlage(sg, r.debut, r.fin, r.texte);
    rapport.balises += rempl.length;
    rapport.paragraphes.push({ avant, apres: segments(p).texte });
  };
  const parties = Object.keys(fichiers).filter(k => /^word\/(document|header\d*|footer\d*)\.xml$/.test(k));
  for (const k of parties) {
    const root = E.xmlParse(fichiers[k].toString('utf8'));
    for (const p of tous(root, 'w:p')) {
      if (estDansTableau(root, p)) continue;
      const t = segments(p).texte;
      tagParagraphe(p, /^(Tableau|Graphique)\s+\d+\s*:/i.test(t.trim()) || /ENTRE \d{4} ET \d{4}/.test(t));
      if (t.trim() && !/^(Tableau|Graphique)\s+\d+\s*:/i.test(t.trim())) contexte = (contexte + ' . ' + t).slice(-400);
    }
    fichiers[k] = Buffer.from(serDoc(root), 'utf8');
  }
  // titres des graphiques : année du rapport → {{N}}
  for (const k of charts) {
    const s = fichiers[k].toString('utf8').replace(/(<a:t>[^<]*?)\b(\d{4})\b/g, (all, a, y) => (+y === N0 || +y === N0 - 1) ? a + '{{N}}' : all);
    fichiers[k] = Buffer.from(s, 'utf8');
  }
  return { buf: zip.creer(Object.entries(fichiers).map(([nom, data]) => ({ nom, data }))), rapport, annee: N0, tableaux: lu.reconnus.length };
}
function estDansTableau(root, p) {
  const chemin = []; const trouver = (el) => { for (const x of el.k) if (typeof x === 'object') { if (x === p) return true; chemin.push(x); if (trouver(x)) return true; chemin.pop(); } return false; };
  trouver(root); return chemin.some(x => x.n === 'w:tbl');
}

/* balises présentes dans le modèle (texte, en-têtes, pieds de page, titres des graphiques) */
function balises(buf) {
  const f = zip.ouvrir(buf, /^word\/(document|header\d*|footer\d*|charts\/chart\d+)\.xml$/), out = new Set();
  for (const [k, b] of Object.entries(f)) {
    const root = E.xmlParse(b.toString('utf8'));
    const textes = /chart/.test(k) ? tous(root, 'a:p').map(p => tous(p, 'a:t').map(texteDe).join('')) : tous(root, 'w:p').map(p => segments(p).texte);
    for (const t of textes) for (const x of E.balisesDe(t)) out.add(x);
  }
  return [...out];
}

/* ---------- Génération du rapport de l'année N ----------
   donnees = { annee, tableaux: [rapport().tableaux], graphiques: { G1: { cats:[], series: { principal:[], vol:[], bq:[], bql:[] } }, … }, balises: { tag: valeur } } */
function lignesLogiques(tbl) {
  return enfants(tbl, 'w:tr').map(tr => {
    const cells = []; let col = 0;
    for (const tc of enfants(tr, 'w:tc')) {
      const pr = enfant(tc, 'w:tcPr'), gs = pr && enfant(pr, 'w:gridSpan'), span = gs ? +gs.a['w:val'] || 1 : 1, vm = pr && enfant(pr, 'w:vMerge');
      cells.push({ tc, col, span, suite: !!(vm && vm.a['w:val'] !== 'restart'), texte: E.texteW(tc) });
      col += span;
    }
    return cells;
  });
}
function ecrireCellule(tc, texte) {
  const ps = enfants(tc, 'w:p'); if (!ps.length) return;
  const p = ps[0]; tc.k = tc.k.filter(x => !(typeof x === 'object' && x.n === 'w:p') || x === p);
  const modele = runsDe(p).find(r => enfant(r, 'w:t')) || runsDe(p)[0];
  const rpr = modele && enfant(modele, 'w:rPr') ? clone(enfant(modele, 'w:rPr')) : null;
  if (rpr) rpr.k = rpr.k.filter(y => !(typeof y === 'object' && y.n === 'w:vertAlign'));
  p.k = p.k.filter(x => typeof x === 'object' && x.n === 'w:pPr');
  const r = { n: 'w:r', a: {}, k: [] }; if (rpr) r.k.push(rpr);
  const t = { n: 'w:t', a: {}, k: [] }; fixeTexte(t, String(texte ?? '')); r.k.push(t); p.k.push(r);
  exposants(p);
}
/* renvoie false (tableau non reconnu) ou { ecart } : ecart = null si le modèle a autant de lignes que le tableau calculé ;
   sinon { modele, appli } — les lignes en trop du modèle sont vidées (jamais de valeurs d'une autre année) */
function remplirTableau(tbl, t, ans) {
  const L = lignesLogiques(tbl); if (!L.length) return false;
  const vider = rows => rows.forEach(row => row.forEach((c, j) => { if (j > 0 && !c.suite && /\d/.test(c.texte)) ecrireCellule(c.tc, ''); }));
  const bilan = n => ({ ecart: n === t.lignes.length ? null : { modele: n, appli: t.lignes.length } });
  const hdr = L.findIndex(r => r.filter(c => /^(19|20)\d\d$/.test(c.texte.trim())).length >= 3);
  const ecrire = (row, col, v) => { const c = row.find(x => x.col === col); if (c && !c.suite) ecrireCellule(c.tc, v); };
  if (hdr >= 0 && /^(C1|C2|T1|T2|T3|T4|T6|T7|T8|T9|T11|T12|T13|T14|T15|T16|T17)$/.test(t.id)) {
    const cols = L[hdr].filter(c => /^(19|20)\d\d$/.test(c.texte.trim())).map(c => c.col).slice(-5);
    cols.forEach((c, k) => ecrire(L[hdr], c, String(ans[ans.length - cols.length + k])));
    L.slice(hdr + 1).forEach((row, i) => {
      const nous = t.lignes[i]; if (!nous) return;
      if (nous.length === 3 && t.id === 'T1') { const c = row.find(x => x.col <= cols[0] && x.col + x.span > cols[0]); if (c && !c.suite) ecrireCellule(c.tc, nous[2]); cols.slice(1).forEach(cc => { const d = row.find(x => x.col === cc); if (d && !d.suite) ecrireCellule(d.tc, ''); }); return; }
      cols.forEach((c, k) => ecrire(row, c, nous[nous.length - cols.length + k] ?? ''));
    });
    const donnees = L.slice(hdr + 1);
    if (donnees.length > t.lignes.length) donnees.slice(t.lignes.length).forEach(row => row.filter(c => cols.includes(c.col)).forEach(c => { if (!c.suite) ecrireCellule(c.tc, ''); }));
    return bilan(donnees.length);
  }
  const premiere = { T5: 1, T10: 1, T18: 2, T19: 2, T20: 1 }[t.id];
  if (premiere === undefined) return false;
  const debut = t.entetes.length, donnees = L.slice(debut);
  donnees.forEach((row, i) => { const nous = t.lignes[i]; if (!nous) return; for (let j = premiere; j < nous.length; j++) ecrire(row, j, nous[j]); });
  if (donnees.length > t.lignes.length) vider(donnees.slice(t.lignes.length));
  return bilan(donnees.length);
}
function remplacerBalises(p, valeurs, inconnues) {
  let sg = segments(p); if (!sg.texte.includes('{{')) return false;
  // balise répartie sur plusieurs runs (correcteur d'orthographe de Word) : regroupée dans le premier run
  const re = /\{\{\s*([^{}]+?)\s*\}\}/g; let m; const l = [];
  while ((m = re.exec(sg.texte))) l.push({ debut: m.index, fin: m.index + m[0].length, tag: m[1] });
  for (const x of l.reverse()) {
    const v = Object.prototype.hasOwnProperty.call(valeurs, x.tag) && valeurs[x.tag] !== null ? valeurs[x.tag] : null;
    if (v === null) { inconnues.add(x.tag); continue; }
    remplacerPlage(sg, x.debut, x.fin, String(v));
  }
  exposants(p);
  return true;
}
function majCache(cache, valeurs) {   // c:numCache / c:strCache
  const pt0 = enfant(cache, 'c:pt'), fmtPt = pt0 && pt0.a && pt0.a.formatCode;
  let fmt = enfant(cache, 'c:formatCode');
  if (fmt && fmtPt && /^general$/i.test(texteDe(fmt))) fmt = { n: 'c:formatCode', a: {}, k: [fmtPt] };
  cache.k = (fmt ? [fmt] : []).concat([{ n: 'c:ptCount', a: { val: String(valeurs.length) }, k: [] }]);
  valeurs.forEach((v, i) => { if (v === null || v === undefined || v === '') return; cache.k.push({ n: 'c:pt', a: fmtPt ? { idx: String(i), formatCode: fmtPt } : { idx: String(i) }, k: [{ n: 'c:v', a: {}, k: [String(v)] }] }); });
}
function remplirGraphique(root, g) {
  // série en % (rapport drain / capacités) dans un graphique au format pourcentage : Excel attend une fraction (0,76 % = 0,0076)
  const fraction = (cache, vals) => { const fc = enfant(cache, 'c:formatCode'); return g.unite === '%' && fc && /%/.test(texteDe(fc)) ? vals.map(v => typeof v === 'number' ? v / 100 : v) : vals; };
  // les bornes fixes de l'axe des valeurs (400-650 Bq/L en 2025) ne conviennent plus aux nouvelles valeurs : échelle automatique
  for (const sc of tous(root, 'c:scaling')) sc.k = sc.k.filter(x => !x || (x.n !== 'c:min' && x.n !== 'c:max'));
  for (const ser of tous(root, 'c:ser')) {
    const nom = E.normTxt(tous(enfant(ser, 'c:tx') || { k: [] }, 'c:v').map(texteDe).join(' '));
    const vals = /volumique/.test(nom) && g.series.bql ? g.series.bql : /volume/.test(nom) && g.series.vol ? g.series.vol : /activit/.test(nom) && g.series.bq ? g.series.bq : g.series.principal;
    for (const [bloc, data, txt] of [['c:cat', g.cats, g.catsTxt], ['c:xVal', g.cats, g.catsTxt], ['c:val', vals], ['c:yVal', vals]]) {
      const b = enfant(ser, bloc); if (!b || !data) continue;
      for (const c of tous(b, 'c:numCache')) majCache(c, (bloc === 'c:val' || bloc === 'c:yVal' ? fraction(c, data) : data).map(v => typeof v === 'number' ? v : null));
      for (const c of tous(b, 'c:strCache')) majCache(c, txt || data.map(String));
    }
  }
  // données liées à un classeur externe de l'année précédente : lien retiré (les valeurs restent dans le graphique)
  const cs = enfant(root, 'c:chartSpace') || root.k.find(x => typeof x === 'object');
  if (cs) cs.k = cs.k.filter(x => !(typeof x === 'object' && x.n === 'c:externalData'));
}
function generer(modele, donnees) {
  const f = zip.ouvrir(modele), inconnues = new Set(), rapport = { tableaux: [], graphiques: [], liensRetires: 0, ecartsLignes: [] };
  const T = new Map(donnees.tableaux.map(t => [t.id, t]));
  for (const k of Object.keys(f).filter(x => /^word\/(document|header\d*|footer\d*)\.xml$/.test(x))) {
    const root = E.xmlParse(f[k].toString('utf8'));
    if (k === 'word/document.xml') {
      const body = tous(root, 'w:body')[0] || root;
      let legende = '', precedent = '';
      for (const el of body.k) {
        if (typeof el !== 'object') continue;
        if (el.n === 'w:p') { const t = E.texteW(el); if (/^(Tableau|Graphique)\s+\d+\s*:/i.test(t)) legende = t; if (t) precedent = t; continue; }
        if (el.n !== 'w:tbl') continue;
        const lignes = lignesLogiques(el).map(r => r.map(c => c.texte));
        const id = E.identifierTableau(legende, precedent, lignes);
        const r = id && T.has(id) ? remplirTableau(el, T.get(id), donnees.ans) : false;
        if (r) { rapport.tableaux.push(id); if (r.ecart) rapport.ecartsLignes.push(Object.assign({ id }, r.ecart)); }
        legende = ''; precedent = '';
      }
    }
    for (const p of tous(root, 'w:p')) remplacerBalises(p, donnees.balises || {}, inconnues);
    f[k] = Buffer.from(serDoc(root), 'utf8');
  }
  for (const k of Object.keys(f).filter(x => /^word\/charts\/chart\d+\.xml$/.test(x))) {
    const root = E.xmlParse(f[k].toString('utf8'));
    for (const p of tous(root, 'a:p')) {
      const ts = tous(p, 'a:t'); const txt = ts.map(texteDe).join('');
      if (!txt.includes('{{')) continue;
      const nv = txt.replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (all, tag) => { const v = (donnees.balises || {})[tag]; if (v === undefined || v === null) { inconnues.add(tag); return all; } return E.supTxt(v); });
      ts.forEach((t, i) => fixeTexte(t, i ? '' : nv));
    }
    const titre = tous(root, 'a:t').map(texteDe).join(' ');
    const id = E.identifierGraphique(titre), g = id && donnees.graphiques[id];
    const avant = /c:externalData/.test(f[k].toString('utf8'));
    if (g) { remplirGraphique(root, g); rapport.graphiques.push(id); if (avant) rapport.liensRetires++; }
    f[k] = Buffer.from(serDoc(root), 'utf8');
    if (g && avant) { const rk = k.replace(/charts\/(chart\d+\.xml)$/, 'charts/_rels/$1.rels'); if (f[rk]) f[rk] = Buffer.from(f[rk].toString('utf8').replace(/<Relationship [^>]*oleObject[^>]*\/>/g, ''), 'utf8'); }
  }
  rapport.balisesInconnues = [...inconnues];
  return { buf: zip.creer(Object.entries(f).map(([nom, data]) => ({ nom, data }))), rapport };
}
/* balises d'une partie XML (en-tête, pied de page) remplacées par leurs valeurs */
function remplacerBalisesXml(xml, valeurs) {
  if (!xml.includes('{{')) return xml;
  const root = E.xmlParse(xml), inconnues = new Set();
  for (const p of tous(root, 'w:p')) remplacerBalises(p, valeurs || {}, inconnues);
  return serDoc(root);
}
module.exports = { creer, generer, balises, ser, serDoc, remplacerBalisesXml };
