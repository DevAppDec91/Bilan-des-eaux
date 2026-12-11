/* Tests des calculs (npm test) : règles des feuilles, ancien bilan et rapport Word synthétiques (npm run fixtures).
   Si les vrais fichiers sont présents dans test/reels (non versionnés) : bilan_des_eaux_2026.xlsm (valeurs relues et
   recalculées, comparées aux résultats des formules enregistrés par Excel) et INB_40_Bilan_des_eaux_2025_SRP.docx
   (tableaux et graphiques repris, tableaux du rapport recalculés à l'identique). */
'use strict';
const assert = require('assert'), fs = require('fs'), path = require('path');
const E = require('../src/shared/eaux'), X = require('../src/main/excel'), Z = require('../src/main/zip'), D = require('../src/main/docx');
let n = 0; const ok = (c, m) => { assert.ok(c, m); n++; };
const proche = (a, b, m, tol = 1e-6) => ok(a !== null && b !== null && Math.abs(a - b) <= Math.abs(b) * tol + 1e-9, `${m} : ${a} ≠ ${b}`);
const FX = f => path.join(__dirname, 'fixtures', f), REEL = f => path.join(__dirname, 'reels', f);
const reels = fs.existsSync(REEL('bilan_des_eaux_2026.xlsm')) && fs.existsSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx'));

/* ---------- outils ---------- */
ok(E.semaine('2026-01-05') === 2 && E.semaine('2026-01-01') === 1 && E.semaine('2025-12-31') === 53, 'semaine du bilan');
ok(E.semaine('2024-12-30') === 53 && E.semaine('2027-01-01') === 1 && E.semaine('2026-06-15') === 25, 'semaine : fin décembre → 53, début janvier → 1');
ok(JSON.stringify(E.trimestre('2026-08-12')) === '{"annee":2026,"t":2}' && JSON.stringify(E.trimestre('2027-02-03')) === '{"annee":2026,"t":4}' && E.trimestre('2026-04-01').t === 1, 'trimestre du bilan (T4 = janvier-mars N+1)');
ok(E.lundis(2026, 0).join() === '2026-01-05,2026-01-12,2026-01-19,2026-01-26', 'lundis de janvier 2026');
ok(E.fmtSci(1.86e6) === '1,86.10^6' && E.fmtSci(3e7) === '3,0.10^7' && E.fmtNb(0.76, '2f') === '0,76' && E.fmtNb(0.8, '2f') === '0,80', 'notation du rapport');
for (const [s, v, inf] of [['3,6.10^7', 3.6e7, false], ['7,01. 10^7', 7.01e7, false], ['< 0,1', 0.1, true], ['<2,81', 2.81, true], ['0,76 %', 0.76, false], ['15*', 15, false], ['43.22', 43.22, false]]) {
  const x = E.nombreRapport(s); ok(x && Math.abs(x.v - v) < 1e-9 && x.inf === inf, 'nombre du rapport « ' + s + ' »');
}
ok(E.nombreRapport('(1)') === null && E.nombreRapport('*') === null && E.nombreRapport('Aucune venue d’eau') === null, 'cellules sans valeur');

/* H - DC : volumes et activités (règle de la feuille) */
const H = E.calculer({ annee: 2026, hdc: [{ date: '2026-01-05', debit: 150, act: 0.52 }, { date: '2026-01-12', debit: 160, act: 0.49 }, { date: '2026-02-02', debit: 100, act: 0.5 }], depart: '2025-12-29' });
proche(H.hdc.lignes[0].vol, 7 * 1440 * 150e-6, 'H - DC : volume = jours × 24 × 60 × débit × 10⁻⁶');
proche(H.hdc.lignes[0].bq, 0.52 * 7 * 1440 * 150e-6 * 1e6, 'H - DC : activité = MBq/m3 × volume × 10⁶');
proche(H.hdc.mois[0].bql, (H.hdc.lignes[0].bq + H.hdc.lignes[1].bq) / (H.hdc.lignes[0].vol + H.hdc.lignes[1].vol) / 1000, 'H - DC : activité volumique mensuelle = K / J / 1000');
ok(H.hdc.lignes[2].jours === 21, 'H - DC : écart depuis le prélèvement précédent');

/* DC-Puisard : volumes et activités annuelles */
const V = E.calculer({ annee: 2025, mesures: [['DC', 'T1', 478], ['DC', 'T2', 413], ['DC', 'T3', 470], ['DC', 'T4', 501], ['P2', 'T1', 480], ['P3', 'T1', 12]].map(([point, periode, valeur]) => ({ point, periode, nucl: 'H3', valeur })),
  volumes: [['DC', 1, 11.71], ['DC', 2, 7.43], ['DC', 3, 7.43], ['DC', 4, 5.38], ['PTOT', 1, 100]].map(([point, trimestre, volume]) => ({ point, trimestre, volume })) });
proche(V.dc.bql, 464.9, 'DC : activité volumique annuelle pondérée (rapport 2025 : 465 Bq/L)', 1e-3);
proche(V.dc.bq, 1.4853e7, 'DC : activité totale (rapport 2025 : 1,49.10⁷ Bq)', 1e-3);
ok(V.puisards.P2.t[0].vol === 11.71 && Math.abs(V.puisards.P3.t[0].vol - 88.29) < 1e-9, 'P2 = DC, P3 = total − DC');
proche(V.osiris.bq, 11.71 * 480 * 1000 + 88.29 * 12 * 1000, 'vide annulaire : activité P2 + P3');

/* ---------- ancien bilan et rapport Word synthétiques (mêmes dispositions que les vrais) ---------- */
{
  const x = X.readExcel(FX('bilan_des_eaux_2025_synthetique.xlsx')), b = E.lireAncienBilan(x.sheets, x.name);
  ok(b.annee === 2025 && b.feuilles.length === 9 && b.depart === '2024-12-30' && b.hdc.length === 2, 'ancien bilan synthétique : année, feuilles, H - DC');
  const R = E.calculer({ annee: 2025, mesures: b.mesures.filter(m => m.annee === 2025), volumes: b.volumes, hdc: b.hdc, depart: b.depart });
  proche(R.dc.bql, 464.9, 'DC : activité pondérée (feuille DC-Puisard, AC5)', 1e-3);
  proche(R.osiris.vol, 337, 'vide annulaire : volume P1+P2+P3');
  proche(R.osiris.bq, 1.839e7, 'vide annulaire : activité P2 + P3 (AB11 + AB12)', 1e-3);
  ok(R.dc.nucl.A.moy.inf && !R.dc.nucl.B.moy.inf, 'DC : α « < », β mesuré');
  ok(b.recap.filter(r => r.serie === 'DC.h3').length === 4 && b.recap.some(r => r.serie === 'ISIS.h3.T' && r.annee === 2024 && r.periode === 'T4' && r.valeur === 25), 'ancien bilan synthétique : historiques');
  const z = Z.ouvrir(fs.readFileSync(FX('Rapport_bilan_des_eaux_2024_synthetique.docx')));
  const w = E.lireWord(z['word/document.xml'].toString(), [], 'Rapport_bilan_des_eaux_2024_synthetique.docx');
  ok(w.annee === 2024 && !w.nonReconnus.length && w.reconnus.length >= 20, 'rapport produit par l\'application : relu (tous les tableaux reconnus)');
  const g = (s2, a2) => { const r = w.recap.find(q => q.serie === s2 && q.annee === a2); return r ? r.valeur : null; };
  ok(g('OSIRIS.vol', 2024) === 509 && g('CAP.ratio', 2021) === 0.83 && g('DC.bq', 2023) === 3.47e7 && g('PF.moy', 2024) === 17, 'rapport produit par l\'application : valeurs relues');
  const recap = w.recap.map(r => Object.assign({ source: 'Rapport_bilan_des_eaux_2024_synthetique.docx' }, r)).concat(b.recap.map(r => Object.assign({ source: x.name }, r)));
  const rap = E.rapport({ annee: 2025, calc: a2 => a2 === 2025 ? R : null, recap });
  const L = (id, i) => rap.tableaux.find(t => t.id === id).lignes[i].join(' | ');
  ok(L('T3', 0) === 'Activité volumique moyenne annuelle en H-3 (Bq/L) | 920 | 796 | 629 | 500 | 465', 'rapport 2025 : 2021-2024 publiés, 2025 calculé');
  ok(L('C1', 0) === 'Osiris (Vide annulaire) | m3 | 409 | 258 | 399 | 509 | 337' && L('C1', 1) === ' | Bq | 3,6.10^7 | 3,7.10^7 | 3,0.10^7 | 4,7.10^7 | 1,84.10^7', 'lettre tableau 1 : 2025 calculé comme dans le rapport réel');
  ok(L('T1', 0) === 'Salle de vidange (SV) |  | Aucune venue d’eau' && rap.tableaux.find(t => t.id === 'T1').spans.length === 3, 'tableau 1 : « Aucune venue d’eau » sur les 5 années');
  /* document Word généré : lisible, tableaux et exposants */
  const buf = D.generer({ titre: 'Test', blocs: rap.tableaux.map(t => ({ t: 'tableau', tableau: t })).concat([{ t: 'p', texte: '1,86.10^6 Bq' }]) });
  const zz = Z.ouvrir(buf), doc = zz['word/document.xml'].toString();
  ok(zz['[Content_Types].xml'] && (doc.match(/<w:tbl>/g) || []).length === rap.tableaux.length && /<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t>6<\/w:t>/.test(doc), 'document Word généré (tableaux, exposants)');
  const T2 = E.tableauxWord(doc);
  ok(T2.length === rap.tableaux.length && T2[0].lignes[2][0] === 'Osiris (Vide annulaire)' && T2[0].lignes[3].join('|') === 'Isis|m3|55|64|88|77|45,9', 'document Word relu (cellules fusionnées)');
}

if (reels) {
/* ---------- classeur 2026 : relecture et recalcul ---------- */
const xl = X.readExcel(REEL('bilan_des_eaux_2026.xlsm'));
const sh = n2 => { const s = xl.sheets.find(x => x.name === n2); return (r, c) => (s.rows[r - 1] || [])[c - 1]; };
const B = E.lireAncienBilan(xl.sheets, xl.name);
ok(B.annee === 2026 && !B.erreur && B.feuilles.length === 9, 'ancien bilan : année et feuilles reconnues');
ok(B.depart === '2026-10-19', 'H - DC : date de départ (C4)');
const R = E.calculer({ annee: 2026, mesures: B.mesures.filter(m => m.annee === 2026), volumes: B.volumes, hdc: B.hdc, depart: B.depart });
const N = sh('T - N1 N2 C3 LE'), BB = sh('T - Barbacanes'), C = sh('M - Capacités'), RA = sh('T - RA RB RC RD RE'), VP = sh('H - VA PI');
[[10, 7, 0], [10, 13, 1], [10, 19, 2]].forEach(([r, c, i]) => proche(R.isis.moyT[i], N(r, c), 'ISIS moyenne T' + (i + 1) + ' (ligne 10)'));
proche(R.barb.zones.NO.t[0], BB(15, 7), 'barbacanes zone nord-ouest T1 (G15)');
proche(R.barb.zones.SO.t[2], BB(24, 15), 'barbacanes zone sud-ouest T3 (O24)');
proche(R.barb.moy, BB(27, 21), 'barbacanes moyenne des 2 zones (U27)');
proche(R.barb.min, BB(11, 24), 'barbacanes min (X11)');
proche(R.barb.max, BB(12, 24), 'barbacanes max (X12)');
for (let i = 0; i < 10; i++) proche(R.cap.mois[i].moy, C(5 + i, 7), 'capacités moyenne mensuelle G' + (5 + i));
[[5, 0], [8, 1], [11, 2], [14, 3]].forEach(([r, q]) => proche(R.cap.trim[q], C(r, 9), 'capacités trimestre I' + r));
[[5, 0], [8, 1], [11, 2]].forEach(([r, q]) => proche(R.cap.ratioT[q], C(r, 11), 'rapport drain / capacités K' + r));
proche(R.cap.moy, C(18, 9), 'capacités moyenne annuelle (I18)');
proche(R.regards.moy, RA(4, 24), 'regards RA / RE moyenne (X4)');
proche(R.pf.moy, RA(11, 24), 'puits à sable moyenne (X11)');
[['VA', 'H3', 26], ['VA', 'A', 28], ['VA', 'B', 30], ['VA', 'CO60', 32], ['VA', 'CS137', 34], ['PI', 'H3', 37], ['PI', 'A', 39], ['PI', 'B', 41], ['PI', 'CO60', 43], ['PI', 'CS137', 45]].forEach(([p, nu, c]) => proche(R.hebdo[p][nu].v, VP(60, c), `${p} ${nu} moyenne annuelle (ligne 60)`));
ok(R.hebdo.VA.CO60.inf && R.hebdo.PI.CS137.inf && !R.hebdo.VA.H3.inf, 'moyennes hebdomadaires : « < » si toutes les valeurs sont inférieures');
proche(R.hebdo.VA.H3.min, VP(63, 26), 'VA ³H min (Z63)'); proche(R.hebdo.VA.H3.max, VP(64, 26), 'VA ³H max (Z64)');
ok(R.dc.t.map(t => t.bql).slice(0, 3).join() === '409,429,401' && R.dc.bqlSansVolume, 'DC : ³H trimestriels (Bq/L), moyenne sans volume signalée');
ok(B.recap.some(r => r.serie === 'DC.h3' && r.annee === 2023 && r.valeur === 629) && B.recap.some(r => r.serie === 'ISIS.h3.T' && r.annee === 2022 && r.periode === 'T1' && r.valeur === 23), 'historiques du classeur repris');

/* ---------- rapport Word 2025 ---------- */
const z = Z.ouvrir(fs.readFileSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx')), /^word\/(document|charts\/chart\d+)\.xml$/);
const W = E.lireWord(z['word/document.xml'].toString(), Object.keys(z).filter(k => /chart/.test(k)).sort().map(k => z[k].toString()), 'INB_40_Bilan_des_eaux_2025_SRP.docx');
const rv = (s, a, p = '') => { const r = W.recap.find(x => x.serie === s && x.annee === a && x.periode === p); return r ? (r.inf ? '<' : '') + +r.valeur.toPrecision(6) : null; };
ok(W.annee === 2025 && W.nonReconnus.length === 2, 'Word : année et tableaux reconnus (hors cartouches)');
ok(['DC.h3', 'DC.vol', 'DC.bq'].every(s => rv(s, 2021) !== null) && rv('DC.h3', 2021) === '920' && rv('DC.bq', 2025) === '14900000', 'Word : drain sous canal sur 5 ans');
ok(rv('DC.a', 2025) === '<0.2' && rv('DC.b', 2021) === '0.4' && rv('VA.b', 2023) === '0.24' && rv('ISIS.cs137', 2025) === '<1.8', 'Word : α, β, γ (caractères Symbol) et « < »');
ok(rv('WS.h3', 2025) === '1073' && rv('WS.vol', 2025) === '43.22', 'Word : joint water-stop (kBq/L → Bq/L)');
ok(rv('CAP.ratio', 2024) === '0.71' && rv('CAP.h3', 2020) === '130000', 'Word : capacités et rapport (y compris 2020 du graphique)');
ok(rv('P2.min', 2023) === '15' && rv('N3.vol', 2025) === '11.7' && rv('PF.max', 2025) === '184' && rv('F42.moy', 2021) === '34', 'Word : puisards, ISIS, extérieur');
ok(rv('ISIS.h3.T', 2021, 'T1') === '34' && rv('HDC.mois', 2025, 'M12') !== null && rv('CAP.mois', 2025, 'M01') === '65540', 'Word : valeurs des graphiques (trimestres ISIS, mois DC et capacités)');
ok(W.ecarts.length === 1 && W.ecarts[0].serie === 'ISIS.bq', 'Word : écart signalé entre la lettre (1,96.10⁵ Bq) et le graphique 4 (8,05.10⁵ Bq)');
ok(W.mesures.filter(m => m.point === 'PLUIE').length === 12 && W.mesures.filter(m => m.point === 'F42').length === 12 && W.mesures.some(m => m.point === 'PF35-2' && m.periode === 'T4' && m.valeur === 184), 'Word : tableau 18 (pluie, F42, regards, puits à sable)');
ok(W.volumes.length === 4 && W.mesures.filter(m => m.point === 'DC').length === 4, 'Word : tableau 5 (volumes et ³H trimestriels du DC)');

/* tableaux du rapport recalculés avec les valeurs reprises : identiques au rapport 2025 */
const recap = W.recap.map(r => Object.assign({ source: 'INB_40_Bilan_des_eaux_2025_SRP.docx' }, r));
const calc = an => an === 2025 ? E.calculer({ annee: 2025, mesures: W.mesures.map(m => Object.assign({}, m)), volumes: W.volumes }) : null;
const rap = E.rapport({ annee: 2025, calc, recap });
const T = id => rap.tableaux.find(t => t.id === id), L = (id, i) => T(id).lignes[i].join(' | ');
ok(L('C1', 0) === 'Osiris (Vide annulaire) | m3 | 409 | 258 | 399 | 509 | 337', 'lettre tableau 1 : volumes OSIRIS (publiés, non recalculés)');
ok(L('C2', 4) === 'Rapport Drain sous canal / Capacités |  | 0,83 % | 0,80 % | 0,74 % | 0,71 % | 0,76 %', 'lettre tableau 2 : rapport drain / capacités');
ok(L('T3', 0) === 'Activité volumique moyenne annuelle en H-3 (Bq/L) | 920 | 796 | 629 | 500 | 465', 'tableau 3');
ok(L('T2', 0) === 'α | < 0,1 | < 0,1 | < 0,1 | < 0,1 | < 0,2', 'tableau 2 (α)');
ok(L('T5', 1) === "Activité volumique moyenne en tritium de l'eau recueillie au drain sous canal (Bq/L) | 478 | 413 | 470 | 501", 'tableau 5 (données 2025 du tableau 5)');
ok(L('T13', 3) === 'Volume total des eaux recueillies (m3) | 23,3 | 33,4 | 55,2 | 45,5 | 34,2', 'tableau 13');
ok(T('T18').lignes[0].slice(2).join() === 'Janvier : 24,Avril : 10,Juillet : 5,Octobre : 15', 'tableau 18 : précipitations');
ok(rap.graphiques.length === 9 && rap.graphiques.find(g => g.id === 'G3').points.filter(p => p.y !== null).length === 20, 'graphiques (ISIS : 20 trimestres)');

} else console.log('  (vrais fichiers absents de test/reels : vérifications complémentaires non faites)');

/* priorité des valeurs : correction manuelle > publiée > calculée > reprise d'un classeur */
const ctx = { calc: an => an === 2024 ? E.calculer({ annee: 2024, mesures: [{ point: 'DC', periode: 'T1', nucl: 'H3', valeur: 999 }] }) : null, recap: [{ serie: 'DC.h3', annee: 2024, valeur: 500, source: 'rapport.docx' }] };
ok(E.valeurSerie('DC.h3', 2024, ctx).src === 'publie', 'valeur publiée (Word) prioritaire sur le calcul');
ctx.recap[0].source = 'bilan_des_eaux_2024.xlsm'; ok(E.valeurSerie('DC.h3', 2024, ctx).v === 999, 'valeur calculée prioritaire sur un récapitulatif de classeur');
ctx.recap.push({ serie: 'DC.h3', annee: 2024, valeur: 777, manuel: 1 }); ok(E.valeurSerie('DC.h3', 2024, ctx).v === 777, 'correction manuelle prioritaire');

console.log(`${n} vérifications réussies (calculs, reprises synthétiques${reels ? ', classeur 2026 et rapport Word 2025 réels' : ''})`);
