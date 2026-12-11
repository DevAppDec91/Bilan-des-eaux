/* Tests de lecture des fichiers résultats (npm test) : fichiers LARP synthétiques (npm run fixtures) disposés comme
   l'attendent les macros d'import, fichier CSV de l'ancienne interface de saisie, rapport d'analyses du LASE */
'use strict';
const assert = require('assert'), fs = require('fs'), path = require('path');
const E = require('../src/shared/eaux'), X = require('../src/main/excel');
let n = 0; const ok = (c, m) => { assert.ok(c, m); n++; };
const F = f => path.join(__dirname, 'fixtures', 'larp', f);
const lire = f => E.lireLarp(X.readExcel(F(f)).sheets, f, E.POINTS);
const val = (r, p, nu = 'H3') => { const m = r.mesures.find(x => x.point === p && x.nucl === nu); return m ? (m.inf ? '<' : '') + +m.valeur.toPrecision(6) : null; };

const t = lire('Resultats_Trimestriel_T2_2026.xlsx');
ok(t.type === 'TRIMESTRIEL' && t.date === '2026-08-12' && t.annee === 2026 && t.periode === 'T2', 'Trimestriel : date de prélèvement → T2 du bilan 2026');
ok(val(t, 'DC') === '429' && val(t, 'DC', 'C14') === '<3.09', 'Trimestriel : ³H du DC (eau filtrée), ¹⁴C sans incertitude → « < »');
ok(val(t, 'DC', 'A') === '<0.08477' && val(t, 'DC', 'B') === '0.3078' && val(t, 'DC', 'CO60') === '<0.64', 'Trimestriel : α, β, ⁶⁰Co du bilan des activités cumulées (symbole £ → « < »)');
ok(val(t, 'DC', 'CS137') === '<0.74', 'Trimestriel : ¹³⁷Cs = eau filtrée + MES à défaut de bilan cumulé');
ok(val(t, 'P3') === '<4.195' && val(t, 'P2') === '416.524' && val(t, 'WS') === '1421.04', 'Trimestriel : feuillet 3H (puisards, enceinte)');
ok(val(t, 'B4') === '51.072' && val(t, 'N3') === '16.4' && val(t, 'N2') === '18.0537' && val(t, 'B16') === '19.241' && val(t, 'PF33-1') === '16.437', 'Trimestriel : noms du feuillet 3H (B4-1, C-4M, NEUTRO2, « B 16 », 33-1)');
ok(t.manquants.includes('B19') && t.manquants.includes('PF35-2') && !t.manquants.includes('RB') && !t.manquants.includes('N1'), 'Trimestriel : points absents signalés (sauf RB, RC, RD, N1, LE, SV, SM, MC)');

const p = lire('Puisards_2026-01-12.xlsx');
ok(p.type === 'PUISARDS' && p.semaine === 3 && p.periode === 'S03' && p.annee === 2026, 'Puisards : semaine de la date de prélèvement');
ok(val(p, 'PI') === '13.3' && val(p, 'VA') === '10.6' && val(p, 'VA', 'B') === '0.2563' && val(p, 'PI', 'CO60') === '<1.7125', 'Puisards : ³H (eau filtrée) et bilan cumulé PI / VA');
const a = lire('Anciens-Puisards_2026-01-19.xlsx');
ok(a.type === 'ANCIENS-PUISARDS' && a.semaine === 4 && val(a, 'VA', 'CS137') === '<1.3687', 'Anciens-Puisards : colonnes « Puisard Isis » / « Vide Annulaire »');
const a2 = E.lireLarp(X.readExcel(F('Anciens-Puisards_2026-01-19.xlsx')).sheets, 'resultats.xlsx', E.POINTS);
ok(a2.type === 'ANCIENS-PUISARDS', 'Anciens-Puisards reconnu par son contenu (nom de fichier quelconque)');
ok(E.lireLarp([{ name: 'Feuil1', rows: [['x']] }], 'divers.xlsx').type === '', 'fichier non reconnu');

const c = E.lireSaisieCsv(fs.readFileSync(F('Saisie_bilan_20260302_0915.csv'), 'utf8'));
ok(c.annee === 2026 && c.hdc.length === 2 && c.hdc[0].act === 0.52, 'CSV : lignes H - DC');
ok(c.mesures.length === 2 && c.mesures[0].point === 'CAP_OSIRIS' && Math.abs(c.mesures[0].valeur - 50500) < 1e-6 && c.mesures[0].periode === 'M11', 'CSV : capacités (GBq/m3 → Bq/L)');
ok(c.volumes.length === 2 && c.volumes[1].point === 'WS' && Math.abs(c.volumes[1].volume - 0.0125) < 1e-12 && c.rejets.length === 1, 'CSV : volumes (enceinte en L → m3), point inconnu rejeté');
ok(E.lireSaisieCsv('autre;contenu').erreur, 'CSV non reconnu');

/* rapport du LASE (texte extrait du PDF, avec les confusions habituelles de la reconnaissance optique) */
const lase = `RAPPORT D'ANALYSES N° : LASE-26-118 V1\nEchantillon : Piscine Osiris 03/2026 | 3H = 5,61E-02 GBq/m3\nÉchantillon : Canal 1 03/2026 | 3 H = S.52E-02\nEchantillon : Canal 3 03/2026 | 3H < LD (LD = 1,0E-03)\nEchantillon : Piscine Isis 03/2026 | 3H = 5.62E-O2`;
const L = E.analyserLase(lase);
ok(L.rapport === 'LASE-26-118 V1' && L.vals.length === 4, 'LASE : rapport et échantillons');
ok(L.vals[0].cle === 'CAP_OSIRIS' && L.vals[0].mois === 3 && Math.abs(L.vals[0].gbq - 0.0561) < 1e-12, 'LASE : Piscine Osiris');
ok(Math.abs(L.vals[1].gbq - 0.0552) < 1e-12 && Math.abs(L.vals[3].gbq - 0.0562) < 1e-12, 'LASE : corrections S → 5, O → 0');
ok(L.vals[2].cle === 'CAP_C3' && L.vals[2].inf && L.vals[2].gbq === 0.001, 'LASE : valeur inférieure à la limite de détection');
console.log(`${n} vérifications réussies (fichiers LARP, CSV, LASE)`);
