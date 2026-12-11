/* Valeurs initiales d'une base neuve : points de prélèvement du classeur bilan_des_eaux_AAAA.xlsm, dossiers des résultats.
   Horodatage fixe très ancien : toute modification réelle (sur n'importe quel poste) reste prioritaire à la synchronisation. */
'use strict';
const Eaux = require('../shared/eaux');
const SEED_TIME = '2000-01-01T00:00:00.000Z';
/* dossiers repris des constantes des macros (CHEMIN_RESULTAT_DEFAUT, CHEMIN_TRAITE_DEFAUT) */
const DOSSIERS_DEFAUT = { resultats: '\\\\alba\\SPR\\ECHANGES\\R3-R1\\RESULTATS-ANALYSES-SRP', exporte: '\\\\alba\\SPR\\PARTAGES\\SRP\\SPR-OSIRIS\\05 - Suivi des eaux\\Exporte', deplacer: true, auto: false };

function put(store, table, obj) {
  if (store.get(table, obj.id)) return false;
  const { SCHEMA } = require('./db');
  const row = { id: obj.id, updated_at: SEED_TIME, deleted: 0, origin: 'seed' };
  for (const c of SCHEMA[table].cols) {
    const v = obj[c];
    row[c] = v === undefined ? null : (SCHEMA[table].json.includes(c) ? JSON.stringify(v) : typeof v === 'boolean' ? (v ? 1 : 0) : v);
  }
  const cols = Object.keys(row);
  store.db.run(`INSERT INTO ${table} (${cols.map(c => `"${c}"`).join(',')}) VALUES (${cols.map(() => '?').join(',')})`, cols.map(c => row[c]));
  return true;
}
function run(store) {
  put(store, 'params', { id: 'dossiers', valeur: DOSSIERS_DEFAUT });
  for (const p of Eaux.POINTS) put(store, 'points', p);
}
module.exports = { run, DOSSIERS_DEFAUT, SEED_TIME };
