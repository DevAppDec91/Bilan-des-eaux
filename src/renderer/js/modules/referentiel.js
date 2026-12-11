/* Référentiel : points de prélèvement (feuilles du classeur), zones des barbacanes, noms reconnus dans les fichiers LARP */
'use strict';
const CHAMPS_POINT = [
  { k: 'code', l: 'Code', hint: 'Identifiant (ex. B21, PF35-2) : ne plus le changer une fois des résultats saisis.' },
  { k: 'libelle', l: 'Libellé', wide: true },
  { k: 'groupe', l: 'Feuille', t: 'select', empty: false, opts: Object.entries(Eaux.GROUPES).map(([v, l]) => ({ v, l })) },
  { k: 'freq', l: 'Fréquence', t: 'seg', opts: [{ v: 'T', l: 'Trimestrielle' }, { v: 'S', l: 'Hebdomadaire' }, { v: 'M', l: 'Mensuelle' }] },
  { k: 'zone', l: 'Zone (barbacanes)', t: 'select', opts: Object.entries(Eaux.ZONES).map(([v, l]) => ({ v, l })) },
  { k: 'vol', l: 'Volume relevé', t: 'seg', opts: [{ v: '', l: 'Aucun' }, { v: 'm3', l: 'm3' }, { v: 'L', l: 'L' }] },
  { k: 'nucls', l: 'Radionucléides', t: 'multi', opts: Object.entries(Eaux.NUCL).map(([v, l]) => ({ v, l })) },
  { k: 'alias', l: 'Noms dans le feuillet « 3H » des fichiers LARP (séparés par des virgules)', wide: true, hint: 'Comparés sans espaces ni casse, « . » et « _ » lus comme « - » (ex. B15.1 = B15-1).' },
  { k: 'signaler', l: 'Signaler son absence à l\'import', t: 'check' },
  { k: 'actif', l: 'Point actif', t: 'check' },
  { k: 'commentaire', l: 'Commentaire', t: 'textarea' }
];
App.route('referentiel', {
  title: 'Points de prélèvement', admin: true,
  async render(v) {
    await Data.recharger();
    v.innerHTML = `<div class="wrap"><div class="bar"><span class="muted small">Points des feuilles du bilan. Un point inactif n'apparaît plus dans la saisie ni dans les calculs. L'ordre des lignes est celui des tableaux.</span><span class="sp"></span><button class="btn pri" id="p-new">＋ Nouveau point</button></div>
      ${Object.entries(Eaux.GROUPES).map(([g, lg]) => `<div class="card"><h3>${esc(lg)}</h3>${UI.table([
        { l: 'Code', f: p => `<b>${esc(p.code)}</b>` }, { l: 'Libellé', k: 'libelle' }, { l: 'Fréquence', f: p => ({ T: 'Trimestrielle', S: 'Hebdomadaire', M: 'Mensuelle' }[p.freq] || '') },
        { l: 'Radionucléides', f: p => (p.nucls || []).map(n => Eaux.NUCL[n]).join(' ') }, { l: 'Volume', k: 'vol' }, { l: 'Zone', f: p => esc(Eaux.ZONES[p.zone] || '') },
        { l: 'Noms LARP', f: p => esc((p.alias || []).join(', ')) }, { l: 'Actif', f: p => UI.yn(p.actif !== 0 && p.actif !== false) },
        { l: '', f: p => `<button class="btn sm" data-up="${esc(p.id)}">↑</button><button class="btn sm" data-dn="${esc(p.id)}">↓</button>` }],
      Data.points.filter(p => p.groupe === g && !p.deleted), { click: true, empty: 'Aucun point.' }).replace(/<tr class="click" data-i="(\d+)">/g, (m, i) => `<tr class="click" data-id="${esc(Data.points.filter(p => p.groupe === g && !p.deleted)[+i].id)}">`)}</div>`).join('')}</div>`;
    $('#p-new', v).onclick = () => editerPoint(null);
    v.onclick = async e => {
      const up = e.target.closest('[data-up]'), dn = e.target.closest('[data-dn]');
      if (up || dn) { e.stopPropagation(); return deplacerPoint((up || dn).dataset.up || (up || dn).dataset.dn, up ? -1 : 1); }
      const tr = e.target.closest('tr[data-id]'); if (tr) editerPoint(Data.points.find(p => p.id === tr.dataset.id));
    };
  }
});
async function deplacerPoint(id, sens) {
  const p = Data.points.find(x => x.id === id), l = Data.points.filter(x => x.groupe === p.groupe).sort((a, b) => (+a.ordre || 0) - (+b.ordre || 0));
  const i = l.indexOf(p), j = i + sens; if (j < 0 || j >= l.length) return;
  try { await api.save('points', { id: p.id, ordre: l[j].ordre }, { motif: 'ordre' }); await api.save('points', { id: l[j].id, ordre: p.ordre }, { motif: 'ordre' }); App.render(); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); }
}
function editerPoint(p) {
  const val = p ? Object.assign({}, p, { alias: (p.alias || []).join(', '), signaler: p.signaler !== 0 && p.signaler !== false, actif: p.actif !== 0 && p.actif !== false }) : { groupe: 'BARB', freq: 'T', nucls: ['H3'], vol: '', signaler: true, actif: true };
  const m = UI.modal({ title: p ? 'Point ' + p.code : 'Nouveau point', wide: true, body: UI.form(CHAMPS_POINT, val),
    buttons: [...(p ? [{ label: 'Historique', onClick: () => { UI.historique('points', p.id, p.code); return false; } }] : []), '|', { label: 'Annuler' }, { label: 'Enregistrer', cls: 'pri', onClick: async mm => {
      const o = UI.read(mm.body, CHAMPS_POINT);
      o.code = o.code.trim(); if (!o.code) { UI.toast('Code obligatoire.', 'bad'); return false; }
      if (!p && Data.points.some(x => x.code === o.code)) { UI.toast('Ce code existe déjà.', 'bad'); return false; }
      o.alias = o.alias.split(/[,;]/).map(x => x.trim()).filter(Boolean);
      o.signaler = o.signaler ? 1 : 0; o.actif = o.actif ? 1 : 0;
      if (!p) o.ordre = Math.max(0, ...Data.points.map(x => +x.ordre || 0)) + 1;
      try { await api.save('points', Object.assign({ id: p ? p.id : o.code }, o), { motif: p ? 'modification du point' : 'nouveau point' }); UI.toast('Point enregistré.', 'ok'); App.render(); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); return false; }
    } }] });
  UI.bind(m.body);
}
