/* Accueil : année du bilan, état d'avancement, tuiles des écrans */
'use strict';
App.route('home', {
  title: 'Bilan des eaux',
  async render(v) {
    const N = Data.annee;
    await Data.charger(N); await Data.charger(N - 1);
    const R = Data.calc(N), d = Data.cache.get(N);
    const T = (route, ic, tt, st, c, bdg, params) =>
      `<button class="tile" style="--tc:var(${c})" data-go="${route}" ${params ? `data-p='${esc(JSON.stringify(params))}'` : ''}>
        ${bdg !== undefined && bdg !== '' ? `<span class="bdg">${String(bdg).startsWith('<') ? bdg : esc(bdg)}</span>` : ''}
        <div><div class="ic">${ic}</div><div class="tt">${tt}</div></div><div class="st">${st}</div></button>`;
    const db = App.status.db || {};
    // avancement : trimestres LARP reçus, lundis saisis, mois de capacités, semaines VA / PI, volumes relevés
    const trimOk = Eaux.TRIM.map(t => d.mesures.some(m => m.periode === t && m.point === 'DC'));
    const nCap = R.cap.mois.filter(m => m.v.some(x => x !== null)).length;
    const nSem = new Set(d.mesures.filter(m => m.point === 'VA' || m.point === 'PI').map(m => m.periode)).size;
    const nVol = new Set(d.volumes.map(x => x.trimestre)).size;
    const kpi = (l, val, u) => `<div class="kpi"><span>${l}</span><b>${val === null || val === undefined || val === '' ? '—' : Eaux.supTxt(val)}</b>${u ? `<small>${u}</small>` : ''}</div>`;
    v.innerHTML = `<div class="wrap">
      ${!db.netPath ? `<ul class="alerts"><li>Aucun emplacement de base réseau configuré : l'application fonctionne sur la base locale de ce poste. <a href="#" data-go="config" data-p='{"tab":"base"}'>Configurer</a></li></ul>` : ''}
      <div class="bar">${App.selAnnee()}<span class="muted small">T1 = avril-juin ${N}, T2 = juillet-septembre, T3 = octobre-décembre, T4 = janvier-mars ${N + 1} ; tableaux hebdomadaires et mensuels : année civile ${N}.</span></div>
      ${!R.aDonnees && !Data.recap.length ? `<div class="card"><h3>Première utilisation</h3><p style="margin-top:0">Reprenez les bilans des années précédentes : <b>classeurs Excel</b> <code>bilan_des_eaux_AAAA.xlsm</code> (toutes les feuilles et leurs tableaux récapitulatifs) et <b>rapports Word</b> <code>INB 40 Bilan des eaux AAAA</code> (historiques sur 5 ans, valeurs publiées). Le rapport de l'année en cours aura ainsi ses colonnes N-1 à N-4.</p>
        <div class="bar" style="margin:0"><button class="btn pri" data-go="imports" data-p='{"tab":"bilans"}'>Reprendre un ancien bilan…</button><button class="btn" data-go="imports" data-p='{"tab":"larp"}'>Importer les résultats LARP</button></div></div>` : ''}
      <div class="card"><h3>Bilan ${N} : avancement</h3>
        <div class="avanc">
          ${Eaux.TRIM.map((t, i) => `<span class="badge ${trimOk[i] ? 'b-ok' : 'b-mut'}">${t} LARP ${trimOk[i] ? '✓' : '—'}</span>`).join('')}
          <span class="badge ${nVol === 4 ? 'b-ok' : nVol ? 'b-warn' : 'b-mut'}">Volumes : ${nVol}/4 trimestres</span>
          <span class="badge ${R.hdc.lignes.length ? 'b-ok' : 'b-mut'}">Lundis H - DC : ${R.hdc.lignes.length}</span>
          <span class="badge ${nCap === 12 ? 'b-ok' : nCap ? 'b-warn' : 'b-mut'}">Capacités : ${nCap}/12 mois</span>
          <span class="badge ${nSem ? 'b-ok' : 'b-mut'}">VA / PI : ${nSem} semaine(s)</span>
        </div>
        <div class="kpis">
          ${kpi('Drain sous canal ³H (LARP)', Eaux.fmtNb(R.dc.bql, 0), 'Bq/L' + (R.dc.bqlSansVolume ? ' · moyenne sans volume' : ''))}
          ${kpi('Capacités ³H', Eaux.fmtSci(R.cap.moy), 'Bq/L')}
          ${kpi('Rapport drain / capacités', R.cap.ratio === null ? '' : Eaux.fmtDec(R.cap.ratio * 100, 2, true), '%')}
          ${kpi('Global ISIS ³H', Eaux.fmtNb(R.isis.moy, 0), 'Bq/L')}
          ${kpi('Vide annulaire ³H (hebdo)', Eaux.fmtNb(R.hebdo.VA.H3.v, 0), 'Bq/L')}
          ${kpi('Barbacanes ³H', Eaux.fmtNb(R.barb.moy, 0), 'Bq/L')}
        </div></div>
      <h2 class="sec">Saisie et feuilles du bilan</h2>
      <div class="tiles">
        ${T('saisie', '💧', 'Drain sous canal — lundis', 'H - DC : date, débit, activité ; volumes et activités mensuels', '--c2', R.hdc.lignes.length + ' prélèvement(s)', { tab: 'hdc' })}
        ${T('saisie', '🧪', 'Capacités (LASE)', 'Rapport PDF du LASE glissé ou saisie : piscines, canaux, rapport drain / capacités', '--c2', nCap + '/12 mois', { tab: 'cap' })}
        ${T('saisie', '📏', 'Volumes trimestriels', "Fiches d'essais n°437 : enceinte (L), DC, drains, puisards, ISIS", '--c2', nVol + '/4', { tab: 'vol' })}
        ${T('saisie', '🔬', 'Résultats trimestriels', 'DC-Puisard, enceinte, ISIS, barbacanes, regards, puits à sable (LARP)', '--c3', trimOk.filter(Boolean).length + '/4', { tab: 'trim' })}
        ${T('saisie', '🗓️', 'Hebdomadaire VA / PI', 'Vide annulaire et global ISIS : ³H, α, β, ⁶⁰Co, ¹³⁷Cs', '--c3', nSem + ' sem.', { tab: 'hebdo' })}
        ${T('saisie', '🌧️', 'Précipitations & forage F42', 'Résultats mensuels des eaux de pluie (ORPHÉE) et du forage F42', '--c3', '', { tab: 'ext' })}
      </div>
      <h2 class="sec">Imports</h2>
      <div class="tiles">
        ${T('imports', '📥', 'Résultats LARP', 'Fichiers Puisards / Anciens-Puisards / Trimestriel du dossier des résultats, puis déplacement vers Exporte', '--c1', '<span id="nb-larp"></span>', { tab: 'larp' })}
        ${T('imports', '🗄️', 'Anciens bilans (Excel, Word)', 'Classeurs bilan_des_eaux_AAAA.xlsm et rapports Word : données et historiques', '--c4', '', { tab: 'bilans' })}
      </div>
      <h2 class="sec">Rapport</h2>
      <div class="tiles">
        ${T('rapport', '📄', 'Rapport annuel ' + N, 'Tableaux 1 à 20, graphiques 1 à 9, phrases chiffrées ; rapport Word depuis le modèle ; exports', '--c5', '')}
        ${T('imports', '📝', 'Modèle du rapport Word', 'Créer le modèle depuis un rapport publié, le télécharger, le remplacer ; rapport Word complet de l\'année', '--c5', '', { tab: 'modele' })}
        ${T('analyses', '📊', 'Analyses', 'Graphiques personnalisés, comparaisons entre années et points, calculs complémentaires, commentaires d\'évolution', '--c5', '')}
        ${T('recap', '📈', 'Historiques sur 5 ans', 'Séries annuelles (calculées, publiées, corrigées) ; enregistrement de l\'année dans l\'historique', '--c5', '')}
      </div>
      <h2 class="sec">Système</h2>
      <div class="tiles">
        ${T('referentiel', '📍', 'Points de prélèvement', 'Points, zones des barbacanes, noms reconnus dans les fichiers LARP', '--c6', Data.actifs().length)}
        ${T('config', '⚙️', 'Configuration', "Dossiers d'import, base réseau, interface, historique des modifications, poste", '--c6', '', { tab: 'dossiers' })}
        ${T('config', '⬆️', 'Mise à jour', App.majDispo ? 'Version ' + App.majDispo + ' disponible : installer' : 'Version installée : ' + App.version, App.majDispo ? '--c1' : '--c6', App.majDispo ? 'Nouvelle version' : '', { tab: 'maj' })}
        ${T('aide', '❓', 'Aide', "Mode d'emploi (touche F1 ou bouton ? sur chaque écran)", '--c6', '')}
      </div></div>`;
    App.lierAnnee(v);
    v.onclick = e => {
      const t = e.target.closest('[data-go]'); if (!t) return;
      e.preventDefault();
      if (t.dataset.go === 'aide') return App.aide('index');
      App.go(t.dataset.go, t.dataset.p ? JSON.parse(t.dataset.p) : {});
    };
    // fichiers en attente dans le dossier des résultats (sans bloquer l'affichage)
    api.larpScan().then(r => { const b = $('#nb-larp', v); if (!b) return; b.textContent = r.ok ? (r.fichiers.length ? r.fichiers.length + ' en attente' : 'aucun en attente') : 'dossier inaccessible'; }).catch(() => {});
  }
});
