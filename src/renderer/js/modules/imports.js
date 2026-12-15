/* Imports : résultats LARP du dossier des résultats (macro ThisWorkbook.ImporterResultats), anciens bilans Excel,
   rapports Word (historiques et données publiées), fichiers CSV de l'ancienne interface de saisie ; journal des imports */
'use strict';
const STATUT = { ok: ['Importé', 'b-ok'], ignore: ['Ignoré', 'b-mut'], erreur: ['Erreur', 'b-bad'] };
function tableRapport(rap) {
  return UI.table([{ l: 'Fichier', f: r => esc(r.fichier) }, { l: 'Résultat', f: r => `<span class="badge ${(STATUT[r.statut] || STATUT.erreur)[1]}">${(STATUT[r.statut] || STATUT.erreur)[0]}</span>` }, { l: 'Détail', f: r => esc(r.message) }], rap, { empty: 'Aucun fichier traité.' });
}
App.route('imports', {
  title: 'Imports', sub: () => 'Résultats LARP, anciens bilans Excel et Word',
  async render(v, p) {
    const tabs = [['larp', 'Résultats LARP'], ['bilans', 'Anciens bilans (Excel, Word)'], ['modele', 'Modèle du rapport Word'], ['journal', 'Journal']];
    const tab = tabs.some(([k]) => k === p.tab) ? p.tab : 'larp';
    if (tab !== p.tab) App.setParams({ tab });
    v.innerHTML = `<div class="wrap"><div class="tabs">${tabs.map(([k, l]) => `<button data-t="${k}" data-ro-ok="1" class="${k === tab ? 'on' : ''}">${l}</button>`).join('')}</div><div id="pane"></div></div>`;
    $$('.tabs button', v).forEach(b => b.onclick = () => { App.setParams({ tab: b.dataset.t }); App.render(); });
    const pane = $('#pane', v);
    if (tab === 'larp') return impLarp(pane);
    if (tab === 'bilans') return impBilans(pane);
    if (tab === 'modele') {
      pane.innerHTML = `<div class="card" id="i-modele"><h3>Modèle du rapport Word</h3></div><div class="small muted">Le rapport complet de l'année se produit ensuite avec le bouton « 📝 Rapport Word » de l'écran <a href="#" id="i-rap">Rapport annuel</a>. Détail : Aide › Modèle et balises.</div>`;
      $('#i-rap', pane).onclick = e => { e.preventDefault(); App.go('rapport'); };
      await Data.chargerPlage(Data.annee, 5);
      return carteModele($('#i-modele', pane), Data.annee, Eaux.rapport(Data.ctx(Data.annee)));
    }
    const L = (await api.list('imports')).sort((a, b) => String(b.updated_at).localeCompare(String(a.updated_at)));
    pane.innerHTML = `<div class="card"><h3>Fichiers importés</h3>${UI.table([{ l: 'Date', f: r => UI.dateTime(r.updated_at) }, { l: 'Fichier', f: r => esc(r.fichier) }, { l: 'Type', k: 'type' }, { l: 'Année', k: 'annee' },
      { l: 'Résultat', f: r => `<span class="badge ${(STATUT[r.statut] || STATUT.erreur)[1]}">${(STATUT[r.statut] || STATUT.erreur)[0]}</span>` }, { l: 'Détail', f: r => esc(r.message) }, { l: 'Opérateur', k: 'operateur' }], L, { empty: 'Aucun import.' })}</div>`;
  }
});

async function impLarp(pane) {
  const d = await api.getParam('dossiers', {});
  pane.innerHTML = `<div class="card"><h3>Dossier des résultats</h3>
      <div class="kv"><span>Résultats (sources)</span><span><code>${esc(d.resultats || '(non configuré)')}</code></span><span>Export (fichiers traités)</span><span><code>${esc(d.exporte || '(non configuré)')}</code></span>
        <span>Après import</span><span>${d.deplacer !== false ? 'fichiers déplacés vers le dossier d\'export' : 'fichiers laissés dans le dossier des résultats'}</span><span>Au démarrage</span><span>${d.auto ? 'import automatique' : 'import à la demande'}</span></div>
      <p class="muted small">Fichiers reconnus : « Puisards_… » (nouveau format PI / VA) et « Anciens-Puisards_… » → hebdomadaire VA / PI (semaine de la date de prélèvement) ; « …Trimestriel… » (feuilles « tableau » et « 3H ») → drain sous canal, puisards, enceinte, ISIS, barbacanes, regards et puits à sable (trimestre : T1 avril-juin … T4 janvier-mars N+1) ; « Saisie_….csv » de l'ancienne interface. Une semaine déjà occupée par un autre prélèvement n'est pas écrasée : le fichier reste dans le dossier. Dossiers modifiables dans Configuration → Dossiers (mode administrateur).</p>
      <div class="bar" style="margin-bottom:0"><button class="btn" id="l-scan">Analyser le dossier</button><button class="btn" id="l-fic">Choisir des fichiers…</button><span class="sp"></span><button class="btn pri" id="l-go">Importer les fichiers du dossier</button></div></div>
    <div class="card"><h3 id="l-titre">Fichiers en attente</h3><div id="l-res"><div class="muted">Analyse…</div></div></div>`;
  const res = $('#l-res', pane);
  const scan = async () => {
    const r = await api.larpScan();
    $('#l-titre', pane).textContent = 'Fichiers en attente';
    res.innerHTML = !r.ok ? `<ul class="alerts"><li class="bad">${esc(r.msg)}</li></ul>` : UI.table([{ l: 'Fichier', f: x => esc(x.nom) }, { l: 'Taille', f: x => Math.round(x.taille / 1024) + ' Ko' }, { l: 'Date', f: x => UI.dateTime(x.date) }], r.fichiers, { empty: 'Aucun fichier résultat à importer.' });
  };
  const fini = async rap => {
    if (!rap) return;
    $('#l-titre', pane).textContent = 'Résultat de l\'import';
    const n = s => rap.filter(r => r.statut === s).length;
    res.innerHTML = `<ul class="alerts"><li class="${n('erreur') ? 'bad' : 'ok'}">${n('ok')} importé(s), ${n('ignore')} ignoré(s), ${n('erreur')} en erreur.</li></ul>${tableRapport(rap)}`;
    await Data.recharger();
  };
  $('#l-scan', pane).onclick = scan;
  $('#l-go', pane).onclick = async () => { res.innerHTML = '<div class="muted">Import en cours…</div>'; try { await fini(await api.larpImporter(null)); } catch (e) { res.innerHTML = `<ul class="alerts"><li class="bad">${esc(UI.errMsg(e))}</li></ul>`; } };
  $('#l-fic', pane).onclick = async () => { try { await fini(await api.larpFichiers()); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); } };
  scan();
}

async function impBilans(pane) {
  pane.innerHTML = `<div class="tiles">
      <button class="tile" style="--tc:var(--c4)" id="b-xls"><div><div class="ic">📗</div><div class="tt">Ancien bilan Excel</div></div><div class="st">bilan_des_eaux_AAAA.xlsm / .xlsx : toutes les feuilles (valeurs saisies et importées, pas les formules), date de départ H - DC, tableaux récapitulatifs (historiques DC, capacités, ISIS)</div></button>
      <button class="tile" style="--tc:var(--c2)" id="b-doc"><div><div class="ic">📘</div><div class="tt">Rapport annuel Word</div></div><div class="st">INB 40 Bilan des eaux AAAA.docx : historiques sur 5 ans des tableaux 1 à 20 et de la lettre (valeurs publiées), données de l'année (tableaux 5 et 18), valeurs des graphiques</div></button>
      <button class="tile" style="--tc:var(--c6)" id="b-csv"><div><div class="ic">🧾</div><div class="tt">Fichier de saisie CSV</div></div><div class="st">Saisie_bilan_AAAAMMJJ_HHMM.csv de l'ancienne interface HTML (H - DC, capacités, volumes)</div></button></div>
    <div class="card" style="margin-top:16px"><h3>Conseils</h3><ul class="small"><li>Reprendre d'abord les classeurs des années passées (2021 → 2025), puis les rapports Word : pour les années passées, les valeurs publiées dans le rapport sont prioritaires sur les valeurs recalculées.</li>
      <li>Un aperçu indique ce qui sera créé et les valeurs différentes de celles déjà en base. « Compléter » n'écrase rien ; « Remplacer » met à jour les valeurs différentes (les corrections manuelles des historiques sont toujours conservées).</li>
      <li>Chaque valeur garde le nom du fichier d'origine ; toutes les modifications sont tracées (Configuration → Historique).</li></ul></div><div id="b-res"></div>`;
  const apercu = async type => {
    let r;
    try { r = await api.importLire(type); } catch (e) { return UI.info('Lecture impossible', `<p>${esc(UI.errMsg(e))}</p>`); }
    if (!r) return;
    const diff = Object.values(r.differents).reduce((a, b) => a + b, 0);
    const m = UI.modal({ title: (type === 'word' ? 'Rapport Word : ' : 'Ancien bilan : ') + r.nom, wide: true, body: `<div class="kv">
        <span>Année du bilan</span><span><b>${r.annee || '?'}</b></span>
        <span>Résultats d'analyse</span><span>${r.mesures}${r.annees.length ? ' (années ' + r.annees.join(', ') + ')' : ''}</span>
        <span>Volumes</span><span>${r.volumes}</span><span>Prélèvements H - DC</span><span>${r.hdc}${r.depart ? ' · date de départ ' + Eaux.dateFr(r.depart) : ''}</span>
        <span>Valeurs d'historique</span><span>${r.recap} (${r.series} série(s), années ${r.anneesRecap.join(', ') || '—'})</span>
        <span>Différentes de la base</span><span>${diff ? `<span class="badge b-warn">${diff}</span> (${Object.entries(r.differents).filter(([, n]) => n).map(([k, n]) => n + ' ' + k).join(', ')})` : '<span class="badge b-ok">aucune</span>'}</span></div>
      <h4>Éléments reconnus</h4><div class="small">${(r.reconnus || []).map(esc).join(' · ') || '—'}</div>
      ${r.ecarts.length ? `<h4>Valeurs différentes dans le document</h4><ul class="small">${r.ecarts.map(x => `<li>${esc((Eaux.SERIE[x.serie] || { l: x.serie }).l)} ${x.annee}${x.periode ? ' ' + x.periode : ''} : ${esc(Eaux.supTxt(Eaux.fmtSci(x.garde)))} retenue (tableau), ${esc(Eaux.supTxt(Eaux.fmtSci(x.ecarte)))} écartée (graphique)</li>`).join('')}</ul>` : ''}
      ${r.nonReconnus.length ? `<h4>Tableaux non repris</h4><div class="small muted">${r.nonReconnus.map(esc).join(' · ')}</div>` : ''}
      <div class="form" style="margin-top:14px"><div class="fld wide"><label>Valeurs déjà présentes</label><div class="seg" id="b-mode" data-v="completer"><button data-v="completer" class="on">Compléter : ne rien écraser</button><button data-v="remplacer">Remplacer les valeurs différentes</button></div></div></div>`,
      buttons: ['|', { label: 'Annuler' }, { label: 'Importer', cls: 'pri', onClick: async mm => {
        const mode = $('#b-mode .on', mm.body).dataset.v;
        try {
          const c = await api.importAppliquer(r.jeton, { mode });
          await Data.recharger();
          $('#b-res', pane).innerHTML = `<ul class="alerts"><li class="ok">${esc(r.nom)} : ${c.crees} valeur(s) créée(s), ${c.modifies} modifiée(s), ${c.identiques} identique(s), ${c.gardes} conservée(s).</li></ul>`;
          UI.toast('Import terminé.', 'ok');
        } catch (e) { UI.toast(UI.errMsg(e), 'bad'); return false; }
      } }] });
    $$('#b-mode button', m.body).forEach(b => b.onclick = () => $$('#b-mode button', m.body).forEach(x => x.classList.toggle('on', x === b)));
  };
  $('#b-xls', pane).onclick = () => apercu('excel');
  $('#b-doc', pane).onclick = () => apercu('word');
  $('#b-csv', pane).onclick = async () => { try { const rap = await api.larpFichiers(); if (rap) { await Data.recharger(); $('#b-res', pane).innerHTML = tableRapport(rap); } } catch (e) { UI.toast(UI.errMsg(e), 'bad'); } };
}
