/* Tests du modèle Word (création des balises, génération) et des analyses (comparaisons, plages, tendances,
   effet volume, valeurs atypiques, balises). Fichiers synthétiques ; vrai rapport 2025 s'il est dans test/reels. */
'use strict';
const assert = require('assert'), fs = require('fs'), path = require('path');
const E = require('../src/shared/eaux'), M = require('../src/main/modele'), D = require('../src/main/docx'), Z = require('../src/main/zip');
let n = 0; const ok = (c, m) => { assert.ok(c, m); n++; };
const REEL = f => path.join(__dirname, 'reels', f);
const texte = buf => { const z = Z.ouvrir(buf, /^word\/document\.xml$/); return E.texteW(E.xmlParse(z['word/document.xml'].toString())); };

/* ---------- analyses ---------- */
const H = { 'OSIRIS.vol': [409, 258, 399, 509, 337], 'OSIRIS.bq': [3.6e7, 3.7e7, 3.0e7, 4.7e7, 1.84e7], 'DC.h3': [920, 796, 629, 500, 465], 'DC.vol': [32, 41.3, 55.2, 71.1, 32], 'DC.bq': [2.95e7, 3.29e7, 3.47e7, 3.56e7, 1.49e7], 'ISIS.vol': [55, 64, 88, 77, 45.9], 'ISIS.bq': [1.4e6, 1.3e6, 1.7e6, 1.4e6, 0.96e6] };
const recap = []; for (const [s, l] of Object.entries(H)) l.forEach((v, i) => recap.push({ serie: s, annee: 2021 + i, periode: '', valeur: v, source: 'rapport.docx' }));
const ctx = { annee: 2025, calc: () => null, recap };
const c = E.comparer(ctx, 2025).find(x => x.id === 'DC.h3');
ok(c.a.v === 465 && c.b.v === 500 && Math.abs(c.pct + 0.07) < 1e-9 && Math.abs(c.facteur - 0.93) < 1e-9 && c.sens === 'diminution', 'comparaison N / N-1 : écart, %, facteur, sens');
ok(E.comparer(ctx, 2025, 2021).find(x => x.id === 'DC.h3').b.v === 920, 'comparaison à une année de référence choisie');
const p = E.plage(ctx, 'OSIRIS.vol', 2025);
ok(p.min.v === 258 && p.min.annee === 2022 && p.max.v === 509 && p.max.annee === 2024 && Math.abs(p.moy - 382.4) < 1e-9 && p.n === 5, 'plage sur 5 ans');
const t = E.tendance([10, 8, 6, 4, 2]);
ok(Math.abs(t.pente + 2) < 1e-12 && Math.abs(t.r2 - 1) < 1e-12, 'tendance : moindres carrés, R²');
const ev = E.effetVolume(ctx, 2025, 'DC');
ok(ev && Math.abs(ev.effetVolume + ev.effetActivite - ev.dA) < 1e-3 && ev.dominant === 'volume', 'effet volume + effet activité = variation (Shapley)');
ok(E.valeurBalise('N-1', ctx) === '2024' && E.valeurBalise('DC.h3', ctx) === '465' && E.valeurBalise('DC.h3|N-1', ctx) === '500', 'balises : année, valeur, année précédente');
ok(E.valeurBalise('evolpct DC.h3', ctx) === 'en diminution de 7 %' && E.valeurBalise('facteur DC.h3', ctx) === '0,93', 'balises : évolution et facteur');
ok(E.valeurBalise('TOTAL.vol', ctx) === E.fmtNb(337 + 45.9, 1), 'série déduite : volume total = OSIRIS + ISIS');
ok(E.valeurBalise('min5 DC.h3', ctx) === '465' && E.valeurBalise('an_max5 DC.h3', ctx) === '2021', 'balises : plage sur 5 ans');
const R = E.calculer({ annee: 2025, mesures: [['P2', 'T1', 480], ['P2', 'T2', 470], ['P2', 'T3', 15], ['P2', 'T4', 500]].map(([point, periode, valeur]) => ({ point, periode, nucl: 'H3', valeur })) });
const at = E.atypiques(R);
ok(at.length === 1 && at[0].point === 'P2' && at[0].periode === 'T3', 'valeur atypique (15 Bq/L au puisard P2)');
ok(E.commentaires(ctx, R, null, null).some(x => x.type === 'atypique') && E.commentaires(ctx, R, null, null).some(x => x.type === 'plage'), 'commentaires d\'évolution');

/* ---------- modèle Word synthétique ---------- */
const rap24 = E.rapport({ annee: 2024, calc: () => null, recap: recap.filter(r => r.annee <= 2024) });
const blocs = [
  { t: 'p', texte: 'Le volume des eaux recueillies dans le vide annulaire au cours de l\'année 2024 est de 509 m3 (contre 399 m3 l\'année précédente).' },
  { t: 'p', texte: 'L\'activité volumique moyenne en tritium du drain sous canal est de 500 Bq/L, en baisse de 21 % par rapport à 2023 (629 Bq/L).' }
];
for (const tb of rap24.tableaux) blocs.push({ t: 'legende', texte: (tb.id[0] === 'T' ? 'Tableau ' + tb.id.slice(1) + ' : ' : '') + tb.titre }, { t: 'tableau', tableau: tb });
const src = D.generer({ titre: 'Bilan 2024', blocs });
const cr = M.creer(src, 'Rapport_2024.docx');
const txt = texte(cr.buf);
ok(cr.annee === 2024 && /\{\{N\}\} est de \{\{OSIRIS\.vol\}\} m3 \(contre \{\{OSIRIS\.vol\|N-1\}\} m3/.test(txt), 'modèle : volume N et N-1 balisés');
ok(/est de \{\{DC\.h3\}\} Bq\/L, \{\{evolpct DC\.h3\}\} par rapport à \{\{N-1\}\} \(\{\{DC\.h3\|N-1\}\} Bq\/L\)/.test(txt), 'modèle : activité, évolution en %, année et valeur N-1');
ok(M.balises(cr.buf).includes('OSIRIS.vol|N-1'), 'modèle : liste des balises');
const ctx25 = Object.assign({}, ctx, { annee: 2025 }), rap25 = E.rapport(ctx25);
const g = M.generer(cr.buf, { annee: 2025, ans: rap25.ans, tableaux: rap25.tableaux, graphiques: {}, balises: E.valeursBalises(M.balises(cr.buf), ctx25) });
const out = texte(g.buf);
ok(!/\{\{/.test(out) && /au cours de l'année 2025 est de 337 m3 \(contre 509 m3/.test(out) && /de 465 Bq\/L, en diminution de 7 % par rapport à 2024 \(500 Bq\/L\)/.test(out), 'génération 2025 : phrases');
const zg = Z.ouvrir(g.buf, /^word\/document\.xml$/), W = E.lireWord(zg['word/document.xml'].toString(), [], 'x.docx');
const rv = (s, a) => { const r = W.recap.find(q => q.serie === s && q.annee === a && !q.periode); return r ? +r.valeur.toPrecision(6) : null; };
ok(g.rapport.tableaux.length >= 20 && rv('DC.h3', 2025) === 465 && rv('DC.h3', 2021) === 920 && rv('OSIRIS.vol', 2025) === 337, 'génération 2025 : tableaux remplis (colonnes 2021 à 2025)');

/* ---------- seuil « stable », total INB 40, export dans la mise en page du modèle ---------- */
const S0 = E.SEUIL.stable;
E.SEUIL.stable = 0.1; ok(E.valeurBalise('sens DC.h3', ctx) === 'stable' && /stable/.test(E.comparer(ctx, 2025).find(x => x.id === 'DC.h3').texte), 'seuil « stable » réglable, le même partout (10 %)');
E.SEUIL.stable = S0; ok(E.valeurBalise('sens DC.h3', ctx) === 'diminution' && E.comparer(ctx, 2025).find(x => x.id === 'DC.h3').sens === 'diminution' && !/stable/.test(E.comparer(ctx, 2025).find(x => x.id === 'DC.h3').texte), 'seuil 5 % : sens et commentaire cohérents');
const ctxSansIsis = { annee: 2025, calc: () => null, recap: recap.filter(r => !(r.serie === 'ISIS.vol' && r.annee === 2025)) };
ok(E.valeurSerie('TOTAL.vol', 2025, ctxSansIsis) === null && E.rapport(ctxSansIsis).alertes.some(a => /2025 \(volume\).*ISIS/.test(a)), 'total INB 40 non calculé si ISIS manque, alerte');
const ex = D.generer({ titre: 'Export', blocs: [{ t: 'h1', texte: 'Titre' }, { t: 'legende', texte: 'Tableau 1 : x' }, { t: 'tableau', tableau: { entetes: [['a', 'b']], lignes: [['1', '2']] } }] }, { gabarit: cr.buf, balises: { N: '2025' } });
const zx = Z.ouvrir(ex), docx = zx['word/document.xml'].toString(), sectM = cr.buf && Z.ouvrir(cr.buf, /^word\/document\.xml$/)['word/document.xml'].toString().match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g).pop();
ok(sectM && docx.includes((/<w:pgMar[^>]*>/.exec(sectM) || [''])[0]) && /<w:tblW w:w="\d+"/.test(docx), 'export Word : marges et largeur du texte du modèle');
ok(Object.keys(zx).every(k => !/\.(xml|rels)$/.test(k) || E.xmlParse(zx[k].toString()).k.length), 'export Word : paquet lisible');

/* ---------- dossier et nom génériques des rapports LASE ---------- */
ok(E.resoudreAnnee('CEP-{ANNEE+1}/C-DA-{AA}-{AA-1}-{ANNEE}', 2026) === 'CEP-2027/C-DA-26-25-2026', 'LASE : {ANNEE}, {AA} et décalages');
const lc = E.laseCible({}, 2026);
ok(/\\CEP-2027\\01-Contrôle de l'activité volumique des capacités eau des piscines et canaux$/.test(lc.chemin) && lc.prefixe === 'C-DA-26' && lc.auto, 'LASE : réglage par défaut (bilan 2026 → CEP-2027, C-DA-26)');
const lm = E.laseCible({ chemin: 'X\\{ANNEE}', prefixe: 'R{AA}', annee: 2024 }, 2026);
ok(lm.chemin === 'X\\2024' && lm.prefixe === 'R24' && !lm.auto && lm.annee === 2024, 'LASE : année choisie à la main');

/* ---------- vrai rapport 2025 ---------- */
if (fs.existsSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx'))) {
  const r = M.creer(fs.readFileSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx')), 'INB_40_Bilan_des_eaux_2025_SRP.docx');
  const P = re => r.rapport.paragraphes.find(x => re.test(x.avant)) || { apres: '' };
  ok(r.annee === 2025 && r.rapport.balises >= 120, 'rapport réel : au moins 120 balises (' + r.rapport.balises + ')');
  ok(/entre \{\{RA\.min\}\} Bq\/L et \{\{RA\.max\}\} Bq\/L en \{\{N\}\}.*entre \{\{RA\.min\|N-1\}\} Bq\/L et \{\{RA\.max\|N-1\}\}/.test(P(/points RA et RE/).apres), 'rapport réel : plages des regards RA et RE');
  ok(/de \{\{WS\.vol\}\} L .*facteur \{\{facteur WS\.vol\}\} .*\(\{\{WS\.vol\|N-1\}\} L\)/.test(P(/joint water-stop un volume/).apres), 'rapport réel : joint water-stop (volume, facteur)');
  ok(/de \{\{ISIS\.vol\}\} m3 \(contre \{\{ISIS\.vol\|N-1\}\}/.test(P(/ces quatre points/).apres), 'rapport réel : volume ISIS');
  const ctxR = { annee: 2026, calc: () => null, recap: E.lireWord(Z.ouvrir(fs.readFileSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx')), /^word\/document\.xml$/)['word/document.xml'].toString(), [], 'r.docx').recap.map(x => Object.assign({ source: 'r.docx' }, x)) };
  const rp = E.rapport(ctxR);
  const gr = M.generer(r.buf, { annee: 2026, ans: rp.ans, tableaux: rp.tableaux, graphiques: E.donneesGraphiquesWord(rp, null), balises: E.valeursBalises(M.balises(r.buf), ctxR) });
  const zr = Z.ouvrir(gr.buf);
  ok(!Object.entries(zr).some(([k, v]) => /\.xml$/.test(k) && /\{\{[^}]*\}\}/.test(v.toString())), 'rapport réel 2026 : aucune balise restante (texte, en-têtes, graphiques)');
  ok(gr.rapport.tableaux.length === 22 && gr.rapport.graphiques.length === 9 && gr.rapport.liensRetires === 9 && !gr.rapport.ecartsLignes.length, 'rapport réel 2026 : 22 tableaux (lignes identiques au modèle), 9 graphiques, liens Excel retirés');
  const g9 = Object.entries(zr).find(([k, v]) => /charts\/chart\d+\.xml$/.test(k) && /Rapport d'activit/.test(v.toString()));
  const v9 = g9 && (g9[1].toString().split(/<c:(?:val|yVal)>/)[1] || '').match(/<c:v>([^<]*)<\/c:v>/g).map(x => +x.replace(/<\/?c:v>/g, ''));
  ok(v9 && v9.length && v9.every(v => v > 0 && v < 0.05), 'graphique 9 : rapport drain / capacités en fraction (format pourcentage du graphique)');
  const mr = Z.ouvrir(r.buf), orig = Z.ouvrir(fs.readFileSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx')));
  ok(['word/styles.xml', 'word/settings.xml', 'word/theme/theme1.xml', 'word/numbering.xml'].every(k => mr[k].equals(orig[k])) && JSON.stringify(mr['word/document.xml'].toString().match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)) === JSON.stringify(orig['word/document.xml'].toString().match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)), 'modèle : styles, réglages, sections (format, marges) identiques au rapport');
  ok(['word/footer2.xml', 'word/footer4.xml'].every(k => mr[k].toString().includes('&#xA;')), 'modèle : formes des pieds de page intactes (retours à la ligne des attributs)');
}
console.log(`${n} vérifications réussies (analyses, modèle Word${fs.existsSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx')) ? ', rapport réel 2025' : ''})`);
