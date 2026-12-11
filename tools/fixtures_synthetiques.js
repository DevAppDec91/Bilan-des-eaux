/* Fichiers résultats LARP synthétiques pour les tests (npm run fixtures) : disposition attendue par les macros
   d'import (ImporterTrimestriel, ImporterPuisards) — feuille « tableau » (Date de prélèvement, blocs Eau filtrée,
   Matières en suspension, Bilan des Activités Cumulées ; symbole « £ » = inférieur au seuil) et feuillet « 3H ». */
'use strict';
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');
const OUT = path.join(__dirname, '..', 'test', 'fixtures', 'larp');
fs.mkdirSync(OUT, { recursive: true });
const d = s => new Date(s + 'T00:00:00Z');
function ecrire(nom, feuilles) {
  const wb = XLSX.utils.book_new();
  for (const [n, aoa] of feuilles) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa, { cellDates: false, dateNF: 'dd/mm/yyyy' }), n);
  XLSX.writeFile(wb, path.join(OUT, nom));
}
const L = (n) => Array(n).fill(null);
function grille(lignes, nc = 14) { return lignes.map(r => { const x = L(nc); r.forEach((v, i) => { x[i] = v; }); return x; }); }

/* Trimestriel : prélevé le 12/08/2026 → T2 du bilan 2026 */
const tab = grille([
  ['RAPPORT D\'ANALYSES N° : LARP-2026-0812'], [],
  ['Date de prélèvement', null, d('2026-08-12')], [], [],
  ['Radionucléide', 'Eau filtrée', null, null, null, null, 'Matières en suspension', null, null, null, 'Bilan des Activités Cumulées'],
  ['3 H', null, 429000, 'Bq/m3', 21000],
  ['14 C', null, 3090, 'Bq/m3', null],
  ['a', '£', 80, 'Bq/m3', null, null, '£', 4.77, null, null, '£', 84.77],
  ['b', null, 300, 'Bq/m3', 40, null, null, 7.8, null, null, null, 307.8],
  ['60 Co', '£', 600, 'Bq/m3', null, null, '£', 40, null, null, '£', 640],
  ['137 Cs', '£', 700, 'Bq/m3', null, null, '£', 40]
]);
const h3 = grille([
  ['Feuillet 3H'], [null, '3H', 'Résultat', null, 'Incertitude'],
  ['P1', null, 6900, null, 500], ['P2', null, 416524.5, null, 20000], ['P3', '£', 4195, null, null],
  ['RA', null, 9477.6, null, 800], ['RE', null, 14027.7, null, 900], ['33-1', null, 16437, null, 1000],
  ['B1', null, 46600, null, 2000], ['B15.2', null, 21200, null, 1500], ['B4-1', null, 51072, null, 2500], ['B 16', null, 19241, null, 1200],
  ['NEUTRO2', null, 18053.7, null, 900], ['C-4M', null, 16400, null, 900], ['WS', null, 1421039, null, 50000]
], 6);
ecrire('Resultats_Trimestriel_T2_2026.xlsx', [['tableau', tab], ['3H', h3]]);

/* Puisards (nouveau format PI / VA) : prélevé le 12/01/2026 → semaine 3 */
const pu = (ancien, date) => grille([
  ['RAPPORT D\'ANALYSES N° : LARP-PUIS'],
  ['Date de prélèvement', null, d(date)], [], [],
  [null, 'Eau filtrée', null, null, null, null, null, null, null, null, 'Matières en suspension'],
  [null, null, ancien ? 'Puisard Isis' : 'PI', null, null, null, ancien ? 'Vide Annulaire' : 'VA', null, null, null, null, ancien ? 'Puisard Isis' : 'PI', null, null, null, ancien ? 'Vide Annulaire' : 'VA'],
  ['3 H', null, 13300, null, 700, null, 10600, null, 600],
  ['a', '£', 90, null, null, '£', 95, null, null, null, '£', 8.3, null, null, '£', 8.1],
  ['b', null, 160, null, 20, null, 240, null, 30, null, null, 11.6, null, null, null, 16.3],
  ['60 Co', '£', 1700, null, null, '£', 1600, null, null, null, '£', 12.5, null, null, '£', 9.3],
  ['137 Cs', '£', 1350, null, null, '£', 1360, null, null, null, '£', 3.6, null, null, '£', 8.7],
  [], [], [], [], [], [], [], [],
  ['Bilan des Activités Cumulées'],
  [null, null, 'Puisard Isis', null, null, null, 'Vide Annulaire'],
  ['a', '£', 98.3, null, null, '£', 103.1],
  ['b', null, 171.6, null, null, null, 256.3],
  ['60 Co', '£', 1712.5, null, null, '£', 1609.3],
  ['137 Cs', '£', 1353.6, null, null, '£', 1368.7]
], 16);
ecrire('Puisards_2026-01-12.xlsx', [['tableau', pu(false, '2026-01-12')]]);
ecrire('Anciens-Puisards_2026-01-19.xlsx', [['tableau', pu(true, '2026-01-19')]]);
/* même semaine 3 qu'un fichier déjà importé, autre date : doit être refusé */
ecrire('Puisards_2026-01-14.xlsx', [['tableau', pu(false, '2026-01-14')]]);
fs.writeFileSync(path.join(OUT, 'Saisie_bilan_20260302_0915.csv'), 'BILAN_DES_EAUX_SAISIE;1;2026\r\nHDC;2026-01-05;150;0,52\r\nHDC;2026-01-12;160;0,49\r\nCAP;2026-11;OSIRIS;0,0505\r\nCAP;2026-11;C1;0,0501\r\nVOL;DC;1;11,71\r\nVOL;WS;1;12,5\r\nVOL;XX;1;3\r\n');
fs.writeFileSync(path.join(OUT, 'notes.txt'), 'fichier ignoré');
console.log('Fichiers LARP synthétiques écrits dans ' + OUT);

/* ---------- Ancien bilan synthétique (même disposition que bilan_des_eaux_AAAA.xlsm) et rapport Word synthétique ---------- */
const FIX = path.join(__dirname, '..', 'test', 'fixtures');
function feuille(cellules) {   // { 'A1': v, … } → tableau de lignes
  const aoa = [];
  for (const [ref, v] of Object.entries(cellules)) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64;
    const r = +m[2]; while (aoa.length < r) aoa.push([]); const row = aoa[r - 1]; while (row.length < c) row.push(null); row[c - 1] = v;
  }
  return aoa;
}
const B25 = {
  'Accueil': { B2: 'Bilan des eaux – outils', B5: 'Année du bilan', C5: 2025 },
  'T - WS': { A1: "Eau recueillies dans l'enceinte réacteur OSIRIS en 2025", A8: 'Joint Water-Stop (WS)', B8: 12, C8: 1100000, E8: 10, F8: 1050000, H8: 11.22, I8: 1080000, K8: 10, L8: 1060000 },
  'DC-Puisard': { A1: 'Eau recueillies sous le réacteur OSIRIS en 2025', A5: 'Drain sous-canal (DC)', C5: 11.71, E5: 478000, I5: 7.43, K5: 413000, O5: 7.43, Q5: 470000, U5: 5.38, W5: 501000,
    A9: 'Puisards n°1 (P1+P2+P3)', C9: 120, I9: 80, O9: 77, U9: 60, A11: 'Puisard n°2 (P2)', E11: 480000, K11: 410000, Q11: 470000, W11: 500000, A12: 'Puisard n°3 (P3)', E12: 12000, K12: 5000, Q12: 16000, W12: 14000,
    D14: 'α', D16: '<', E16: 200, J16: '<', K16: 150, E19: 1000, K19: 900, D22: '<', E22: 2810, D25: '<', E25: 3000,
    A40: 'Historique annuel  3H Drain sous canal', C41: 'Activité totale (Bq)', E41: 'Volume total (m3)', G41: 'Activité volumique moyenne (Bq/L)',
    A42: 2021, C42: 29500000, E42: 32, G42: 920, A43: 2022, C43: 32900000, E43: 41.3, G43: 796, A44: 2023, C44: 34700000, E44: 55.2, G44: 629, A45: 2024, C45: 35600000, E45: 71.1, G45: 500 },
  'T - N1 N2 C3 LE': { A1: 'Eau recueillies sous le réacteur ISIS en 2025', A6: 'Puisard casemate est neutro 2 (N2)', C6: 9, E6: 18000, I6: 8, K6: 22000, O6: 9, Q6: 9000, U6: 8.2, W6: 21000, A7: 'Puits couloir -4m (N3)', C7: 3, E7: 14000, I7: 3, K7: 22000, O7: 3, Q7: 17000, U7: 2.7, W7: 15000,
    A17: 'Historique trimestriel activité volumiques 3H Global ISIS', A18: 'T1 2024', C18: 30, A19: 'T2 2024', C19: 27, A20: 'T3 2024', C20: 29, A21: 'T4 2024', C21: 25,
    A39: 'Historique annuel activité totale 3H Global ISIS', A40: 2021, C40: 1400000, A41: 2022, C41: 1300000, A42: 2023, C42: 1700000, A43: 2024, C43: 1400000 },
  'T - Barbacanes': { A1: 'Eau recueillies sous le réacteur OSIRIS en 2025', B4: 'Points', B5: 'B1', E5: 24000, I5: 29000, M5: 19000, Q5: 24000, B20: 'B4', E20: 30000, I20: 34000, M20: 29000, Q20: 35000 },
  'T - RA RB RC RD RE': { A1: "Eau de l'environnement recueillies sous le bâtiment en 2025", A5: 'RA', D5: 11000, I5: 7000, N5: 13000, S5: 14000, A9: 'RE', D9: 12000, I9: 10000, N9: 12000, S9: 10000, A11: 'Puit à sable 33-1', D11: 17000, I11: 11000, A12: 'Puit à sable 35', D12: 12000 },
  'M - Capacités': Object.assign({ A1: 'Eaux des capacités ', A22: 'Historique annuel 3H Drain sous canal', A25: 2021, B25: 112000, C25: 0.0083, A26: 2022, B26: 99800, C26: 0.008 },
    ...[65540, 64960, 64600, 63740, 62720, 62000, 61800, 60240, 60060, 59260, 58160, 57580].map((v, i) => ({ ['A' + (5 + i)]: d(`2025-${String(i + 1).padStart(2, '0')}-01`), ['B' + (5 + i)]: v / 1e6, ['C' + (5 + i)]: v / 1e6, ['D' + (5 + i)]: v / 1e6, ['E' + (5 + i)]: v / 1e6, ['F' + (5 + i)]: v / 1e6 }))),
  'H - DC': { A1: 'Eaux du lundi recueillies au drain sous canal par le SPRE en 2025', C4: d('2024-12-30'), B5: 1, C5: d('2025-01-06'), D5: 150, E5: 0.47, B6: 2, C6: d('2025-01-13'), D6: 140, E6: 0.48 },
  'H - VA PI': { A1: 'Eaux du jeudi recueillies au VA/PI par le SPRE en 2025', A7: 2, B7: d('2025-01-09'), D7: 55000, E7: '<', F7: 120, H7: 230, I7: '<', J7: 1670, K7: '<', L7: 1740, O7: 17000, P7: '<', Q7: 100, S7: 170, T7: '<', U7: 1750, V7: '<', W7: 1800 }
};
ecrireFix('bilan_des_eaux_2025_synthetique.xlsx', B25);
function ecrireFix(nom, feuilles) {
  const wb = XLSX.utils.book_new();
  for (const [n, cel] of Object.entries(feuilles)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(feuille(cel), { cellDates: false, dateNF: 'dd/mm/yyyy' }), n);
  XLSX.writeFile(wb, path.join(FIX, nom));
}
/* rapport 2024 : produit avec l'export Word de l'application à partir d'historiques connus (valeurs du rapport réel) */
const E = require('../src/shared/eaux'), D = require('../src/main/docx');
const H = { 'OSIRIS.vol': [409, 258, 399, 509], 'OSIRIS.bq': [3.6e7, 3.7e7, 3.0e7, 4.7e7], 'ISIS.vol': [55, 64, 88, 77], 'ISIS.bq': [1.4e6, 1.3e6, 1.7e6, 1.4e6], 'DC.h3': [920, 796, 629, 500], 'DC.vol': [32, 41.3, 55.2, 71.1], 'DC.bq': [2.95e7, 3.29e7, 3.47e7, 3.56e7],
  'CAP.h3': [112000, 99800, 85500, 70100], 'CAP.ratio': [0.83, 0.8, 0.74, 0.71], 'P2.moy': [921, 810, 479, 504], 'BARB.moy': [34, 30, 31, 32], 'PF.moy': [22, 21, 32, 17], 'F42.moy': [34, 27, 22, 21] };
const recapH = []; for (const [s, l] of Object.entries(H)) l.forEach((v, i) => recapH.push({ serie: s, annee: 2021 + i, periode: '', valeur: v, source: 'x.docx' }));
const rap = E.rapport({ annee: 2024, calc: () => null, recap: recapH });
const blocs = [];
for (const t of rap.tableaux) { if (t.id[0] === 'T') blocs.push({ t: 'legende', texte: 'Tableau ' + t.id.slice(1) + ' : ' + t.titre }); else blocs.push({ t: 'legende', texte: t.titre }); blocs.push({ t: 'tableau', tableau: t }); }
fs.writeFileSync(path.join(FIX, 'Rapport_bilan_des_eaux_2024_synthetique.docx'), D.generer({ titre: "Bilan de la surveillance des venues d'eaux dans la zone d'OSIRIS – Année 2024", blocs }));
console.log('Ancien bilan 2025 et rapport 2024 synthétiques écrits dans ' + FIX);
