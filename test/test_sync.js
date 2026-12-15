/* Synchronisation avec la base réseau : une modification enregistrée pendant l'écriture réseau doit rester « à envoyer »
   et partir à la synchronisation suivante (elle était marquée comme envoyée avant la version 1.1.1). */
'use strict';
const assert = require('assert'), fs = require('fs'), os = require('os'), path = require('path');
const { Store, initSql } = require('../src/main/db');
(async () => {
  let n = 0; const ok = (c, m) => { assert.ok(c, m); n++; };
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'eaux-sync-'));
  const net = path.join(dir, 'reseau', 'bilan_eaux.sqlite'); fs.mkdirSync(path.dirname(net));
  const s = new Store({ localPath: path.join(dir, 'local.sqlite'), deviceId: 'P-TEST', netPath: net });
  await s.open();
  s.save('recap', { id: 'DC.h3|2026|', serie: 'DC.h3', annee: 2026, periode: '', valeur: 465 });
  // pendant l'écriture du fichier réseau, une saisie arrive
  const ecrire = fs.promises.writeFile; let fait = false;
  fs.promises.writeFile = async (...a) => { if (!fait && String(a[0]).includes('.tmp-')) { fait = true; s.save('recap', { id: 'DC.vol|2026|', serie: 'DC.vol', annee: 2026, periode: '', valeur: 32 }); } return ecrire.apply(fs.promises, a); };
  const r1 = await s.sync('test');
  fs.promises.writeFile = ecrire;
  ok(r1.ok && fait, 'première synchronisation');
  ok(s.status.pending === true, 'modification faite pendant la synchronisation : toujours à envoyer');
  await new Promise(r => setTimeout(r, 900)); if (s._syncing) await s._syncing;
  const SQL = await initSql(), db = new SQL.Database(fs.readFileSync(net));
  const ids = db.exec('SELECT id FROM recap')[0].values.map(v => v[0]);
  ok(ids.includes('DC.vol|2026|') && ids.includes('DC.h3|2026|'), 'valeur saisie pendant la synchronisation envoyée ensuite');
  ok(s.status.pending === false, 'plus rien à envoyer');
  clearTimeout(s._saveTimer); clearTimeout(s._syncTimer);
  console.log(`${n} vérifications réussies (synchronisation)`);
  process.exit(0);
})().catch(e => { console.error(e); process.exit(1); });
