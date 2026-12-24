/* Configuration : dossiers d'import des résultats, base réseau (emplacement, test, synchro), interface, mise à jour, historique, poste et journal */
'use strict';
App.route('config', {
  title: 'Configuration', live: false,
  admin: p => ['dossiers', 'base'].includes(p.tab),
  async render(v, p) {
    const tabs = [['dossiers', 'Dossiers'], ['base', 'Base de données'], ['ui', 'Interface'], ['maj', 'Mise à jour'], ['histo', 'Historique'], ['poste', 'Poste & journal']];
    const tab = tabs.some(([k]) => k === p.tab) ? p.tab : 'dossiers';
    if (tab !== p.tab) App.setParams({ tab });
    v.innerHTML = `<div class="wrap"><div class="tabs">${tabs.map(([k, l]) => `<button data-t="${k}" data-ro-ok="1" class="${k === tab ? 'on' : ''}">${l}</button>`).join('')}</div><div id="pane"></div></div>`;
    $$('.tabs button', v).forEach(b => b.onclick = () => { App.setParams({ tab: b.dataset.t }); App.render(); });
    const pane = $('#pane', v);
    const cfg = await api.getConfig();
    ({ dossiers: cfgDossiers, base: cfgBase, ui: cfgUi, maj: cfgMaj, histo: cfgHisto, poste: cfgPoste })[tab](pane, cfg);
  },
  onStatus() { const f = App._cfgPaint; if (f) f(); }
});

/* ---------- Dossiers des résultats (anciennes cellules C9 / C10 de la feuille Accueil) ---------- */
const CHAMPS_DOSSIERS = [
  { k: 'resultats', l: 'Dossier des fichiers résultats (sources)', t: 'dir', wide: true, ph: '\\\\alba\\SPR\\ECHANGES\\R3-R1\\RESULTATS-ANALYSES-SRP', hint: 'Fichiers Puisards, Anciens-Puisards, Trimestriel du LARP et fichiers Saisie_….csv.' },
  { k: 'exporte', l: 'Dossier d\'export (fichiers traités)', t: 'dir', wide: true, ph: '\\\\alba\\SPR\\PARTAGES\\SRP\\SPR-OSIRIS\\05 - Suivi des eaux\\Exporte' },
  { k: 'deplacer', l: 'Déplacer les fichiers importés vers le dossier d\'export', t: 'check' },
  { k: 'auto', l: 'Importer automatiquement au démarrage de l\'application (comme à l\'ouverture de l\'ancien classeur)', t: 'check' }
];
async function cfgDossiers(pane) {
  const s = Object.assign({ deplacer: true, auto: false }, await api.getParam('dossiers', {}));
  const pb = Object.assign({ stable: 5 }, await api.getParam('bilan_params', {}));
  const la = Object.assign({}, Eaux.LASE_DEFAUT, await api.getParam('lase', {}));
  pane.innerHTML = `<div class="card"><h3>Paramètres du bilan</h3><div class="form"><label class="fld"><span class="lbl">Seuil « stable » (%)</span><input id="b-stable" type="number" min="0" max="50" step="0.5" value="${+pb.stable}"></label></div>
    <div class="small muted">Écart avec l'année précédente en dessous duquel une évolution est dite « stable » : colonnes Observation des tableaux 19 et 20, phrases chiffrées, comparaisons, commentaires d'évolution, balises {{sens}} et {{evolpct}} du modèle Word.</div>
    <div class="bar" style="margin:10px 0 0"><span class="sp"></span><button class="btn pri" id="b-save">Enregistrer</button></div></div>
    <div class="card"><h3>Rapports des capacités (LASE)</h3>
      <div class="form">
        <label class="fld" style="grid-column:1/-1"><span class="lbl">Dossier générique des rapports PDF (recherche dans tous ses sous-dossiers)</span><input id="l-chemin" value="${esc(la.chemin)}"></label>
        <label class="fld"><span class="lbl">Début du nom des fichiers</span><input id="l-prefixe" value="${esc(la.prefixe)}"></label>
        <label class="fld"><span class="lbl">Année</span><select id="l-mode" data-kb="none"><option value="auto">Automatique (année du bilan)</option><option value="manuel">Choisie à la main</option></select></label>
        <label class="fld" id="l-an-f"><span class="lbl">Année choisie</span><input id="l-an" type="number" min="2000" max="2100" value="${la.annee === 'auto' ? Data.annee : +la.annee}"></label>
      </div>
      <div class="small muted">Dans le dossier et le début du nom, <code>{ANNEE}</code> est remplacé par l'année sur 4 chiffres et <code>{AA}</code> par ses 2 derniers chiffres ; un décalage est possible : <code>{ANNEE+1}</code>, <code>{AA-1}</code>. Seuls les fichiers PDF dont le nom commence ainsi sont proposés.</div>
      <div class="small" id="l-apercu" style="margin-top:6px"></div>
      <div class="bar" style="margin:10px 0 0"><button class="btn" id="l-test" data-ro-ok="1">Chercher les rapports</button><button class="btn" id="l-defaut">Valeurs par défaut</button><span id="l-res"></span><span class="sp"></span><button class="btn pri" id="l-save">Enregistrer</button></div></div>
    <div class="card"><h3>Import des résultats LARP</h3>${UI.form(CHAMPS_DOSSIERS, s)}
    <div class="bar" style="margin:14px 0 0"><button class="btn" id="d-test" data-ro-ok="1">Tester les dossiers</button><span id="d-res"></span><span class="sp"></span><button class="btn pri" id="d-save">Enregistrer</button></div></div>`;
  UI.bind(pane);
  $('#d-test', pane).onclick = async () => {
    const o = UI.read(pane, CHAMPS_DOSSIERS), out = [];
    for (const [k, l] of [['resultats', 'Résultats'], ['exporte', 'Export']]) { if (!o[k]) continue; const r = await api.dirTest(o[k]); out.push(`<span class="badge ${!r.ok ? 'b-bad' : r.writable ? 'b-ok' : 'b-warn'}">${l} : ${!r.ok ? 'inaccessible' : r.writable ? 'accessible (' + r.ms + ' ms)' : 'lecture seule'}</span>`); }
    $('#d-res', pane).innerHTML = out.join(' ');
  };
  $('#d-save', pane).onclick = async () => {
    try { await api.setParam('dossiers', Object.assign({}, s, UI.read(pane, CHAMPS_DOSSIERS))); UI.toast('Dossiers enregistrés.', 'ok'); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); }
  };
  const laLire = () => ({ chemin: $('#l-chemin', pane).value.trim(), prefixe: $('#l-prefixe', pane).value.trim(), annee: $('#l-mode', pane).value === 'auto' ? 'auto' : +$('#l-an', pane).value });
  const laApercu = () => {
    const r = laLire(); $('#l-an-f', pane).style.display = r.annee === 'auto' ? 'none' : '';
    const c = Eaux.laseCible(r, Data.annee);
    $('#l-apercu', pane).innerHTML = `${c.auto ? `Pour le bilan ${Data.annee}` : `Année ${c.annee}`} : <code>${esc(c.chemin)}</code> — fichiers <code>${esc(c.prefixe)}…pdf</code>`;
  };
  $('#l-mode', pane).value = la.annee === 'auto' ? 'auto' : 'manuel';
  ['#l-chemin', '#l-prefixe', '#l-an'].forEach(k => { $(k, pane).oninput = laApercu; }); $('#l-mode', pane).onchange = laApercu; laApercu();
  $('#l-defaut', pane).onclick = () => { $('#l-chemin', pane).value = Eaux.LASE_DEFAUT.chemin; $('#l-prefixe', pane).value = Eaux.LASE_DEFAUT.prefixe; $('#l-mode', pane).value = 'auto'; laApercu(); };
  $('#l-save', pane).onclick = async () => {
    const r = laLire();
    if (!r.chemin || !r.prefixe) { UI.toast('Dossier et début du nom obligatoires.', 'bad'); return; }
    if (r.annee !== 'auto' && !(r.annee >= 2000 && r.annee <= 2100)) { UI.toast('Année entre 2000 et 2100.', 'bad'); return; }
    try { await api.setParam('lase', r); Object.assign(la, r); UI.toast('Réglage des rapports LASE enregistré.', 'ok'); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); }
  };
  $('#l-test', pane).onclick = async () => {
    const r = laLire(), res = $('#l-res', pane);
    if (JSON.stringify(r) !== JSON.stringify({ chemin: la.chemin, prefixe: la.prefixe, annee: la.annee })) { res.innerHTML = '<span class="badge b-warn">Enregistrez d\'abord le réglage</span>'; return; }
    res.innerHTML = '<span class="badge">Recherche…</span>';
    try {
      const x = await api.laseChercher(Data.annee);
      res.innerHTML = !x.accessible ? '<span class="badge b-bad">Dossier inaccessible</span>' : `<span class="badge ${x.fichiers.length ? 'b-ok' : 'b-warn'}">${x.fichiers.length} rapport(s) ${esc(x.prefixe)}…pdf${x.tronque ? ' (recherche incomplète)' : ''}</span>`;
    } catch (e) { res.innerHTML = `<span class="badge b-bad">${esc(UI.errMsg(e))}</span>`; }
  };
  $('#b-save', pane).onclick = async () => {
    const v = Eaux.num($('#b-stable', pane).value);
    if (v === null || v < 0 || v > 50) { UI.toast('Seuil entre 0 et 50 %.', 'bad'); return; }
    try { await api.setParam('bilan_params', Object.assign({}, pb, { stable: v })); Eaux.SEUIL.stable = v / 100; Data.calcs.clear(); UI.toast('Seuil « stable » : ' + v + ' %.', 'ok'); } catch (e) { UI.toast(UI.errMsg(e), 'bad'); }
  };
  App._cfgPaint = null;
}

function cfgBase(pane, cfg) {
  pane.innerHTML = `
    <div class="card"><h3>Emplacement de la base réseau</h3>
      <p class="muted" style="margin-top:0">Fichier SQLite partagé sur le réseau (ex. <code>\\\\serveur\\partage\\SPRE\\bilan_eaux.sqlite</code>). Le poste travaille toujours sur sa base locale et la synchronise avec ce fichier dès que le réseau est accessible ; hors réseau, il bascule automatiquement en mode local et envoie ses modifications à la reconnexion.</p>
      <div class="form"><div class="fld wide"><label for="c-net">Fichier de la base réseau</label><div class="inrow"><input id="c-net" type="text" value="${esc(cfg.netDbPath || '')}" placeholder="\\\\serveur\\partage\\SPRE\\bilan_eaux.sqlite"><button class="btn" id="c-browse">Choisir le dossier…</button></div></div>
      <div class="fld"><label for="c-int">Synchronisation périodique (s)</label><input id="c-int" type="text" inputmode="numeric" data-kb="num" value="${esc(cfg.syncIntervalSec)}"></div></div>
      <div class="bar" style="margin-top:14px"><button class="btn" id="c-test">Tester l'emplacement</button><span id="c-tres"></span><span class="sp"></span><button class="btn pri" id="c-save">Enregistrer</button></div>
    </div>
    <div class="card"><h3>État</h3><div class="kv" id="c-st"></div>
      <div class="bar" style="margin-top:14px"><button class="btn pri" id="c-sync">Synchroniser maintenant</button><button class="btn" id="c-chk">Vérifier le réseau</button><span class="sp"></span>
      <button class="btn" id="c-exp">Copie de la base locale…</button><button class="btn" id="c-imp">Fusionner une base…</button></div></div>`;
  const paint = () => {
    const d = App.status.db || {};
    $('#c-st', pane).innerHTML = [
      ['Mode', d.mode === 'reseau' ? '<span class="badge b-ok">Réseau</span>' : '<span class="badge b-warn">Local</span>'],
      ['Base réseau', d.netPath ? esc(d.netPath) : '<span class="muted">non configurée</span>'],
      ['Accessible', d.netPath ? UI.yn(!!d.reachable) : '—'],
      ['Dernière synchronisation', UI.dateTime(d.lastSync)],
      ['Modifications locales en attente', d.pending ? '<span class="badge b-warn">Oui</span>' : '<span class="badge b-ok">Non</span>'],
      ['Synchronisation en cours', d.syncing ? 'Oui' : 'Non'],
      ['Message', esc(d.error || '—')],
      ['Horloge', d.horloge ? `<span class="badge b-bad">${esc(d.horloge)}</span>` : '<span class="badge b-ok">cohérente avec le serveur</span>'],
      ['Conflits depuis le démarrage', d.conflits ? `<span class="badge b-warn">${d.conflits}</span> (voir l'onglet Historique)` : '0']
    ].map(([k, x]) => `<span>${k}</span><span>${x}</span>`).join('');
  };
  App._cfgPaint = paint; paint();
  $('#c-browse', pane).onclick = async () => { const d = await api.openDir({ title: 'Dossier réseau de la base' }); if (d) $('#c-net', pane).value = d.replace(/[\\/]+$/, '') + (d.includes('/') && !d.includes('\\') ? '/' : '\\') + 'bilan_eaux.sqlite'; };
  $('#c-test', pane).onclick = async () => {
    const r = await api.netTest($('#c-net', pane).value.trim());
    $('#c-tres', pane).innerHTML = !r.ok ? '<span class="badge b-bad">Dossier inaccessible</span>' : !r.writable ? '<span class="badge b-warn">Accessible en lecture seule</span>'
      : `<span class="badge b-ok">OK (${r.ms} ms) · ${r.exists ? 'base existante' : 'la base sera créée'}</span>`;
  };
  $('#c-save', pane).onclick = async () => {
    const netDbPath = $('#c-net', pane).value.trim();
    if (netDbPath && !/\.(sqlite|db)$/i.test(netDbPath)) return UI.toast('Indique le chemin complet du fichier (…\\bilan_eaux.sqlite).', 'bad');
    App.config = await api.setConfig({ netDbPath, syncIntervalSec: Math.max(15, Eaux.num($('#c-int', pane).value) || 60) });
    UI.toast('Configuration enregistrée.', 'ok');
  };
  $('#c-sync', pane).onclick = async () => { const r = await api.syncNow(); UI.toast(r.ok ? `Synchronisé : ${r.recues} reçue(s), ${r.envoyees} envoyée(s).` : r.msg, r.ok ? 'ok' : 'bad'); };
  $('#c-chk', pane).onclick = () => api.netCheck();
  $('#c-exp', pane).onclick = async () => { const f = await api.exportDb(); if (f) UI.toast('Copie enregistrée.', 'ok'); };
  $('#c-imp', pane).onclick = async () => { const r = await api.importDb(); if (r) { UI.toast(`Fusion : ${r.toA} ligne(s) reçue(s).`, 'ok'); await Data.recharger(); App.render(); } };
}

function cfgUi(pane, cfg) {
  pane.innerHTML = `<div class="card"><h3>Interface tactile</h3><div class="form">
      <div class="fld"><span class="lbl">&nbsp;</span><label class="chk"><input type="checkbox" id="u-kb" ${cfg.vkbd === true ? 'checked' : ''}> Clavier virtuel automatique (tablette tactile : chiffres, calendrier, lettres)</label></div>
      <div class="fld"><span class="lbl">&nbsp;</span><label class="chk"><input type="checkbox" id="u-fs" ${cfg.fullscreen ? 'checked' : ''}> Plein écran</label></div>
      <div class="fld"><label>Taille de l'affichage</label><div class="seg" id="u-zoom"><button data-z="auto" class="${cfg.zoom === 'auto' || cfg.zoom === undefined ? 'on' : ''}">Automatique</button>${[0.8, 0.9, 1, 1.1, 1.25, 1.4].map(z => `<button data-z="${z}" class="${+cfg.zoom === z ? 'on' : ''}">${Math.round(z * 100)} %</button>`).join('')}</div><span class="small muted">Automatique : l'affichage s'adapte à la taille de l'écran et de la fenêtre (et de la fenêtre).</span></div>
    </div><div class="bar" style="margin-top:14px"><button class="btn" id="u-logo">Logo des rapports (PNG)…</button><span class="sp"></span><button class="btn pri" id="u-save">Enregistrer</button></div></div>
    <div class="card"><h3>Essai du clavier</h3><div class="form"><div class="fld"><label>Texte</label><input type="text"></div><div class="fld"><label>Nombre</label><input type="text" inputmode="decimal" data-kb="num"></div><div class="fld"><label>Date</label><input type="date"></div></div></div>`;
  $$('#u-zoom button', pane).forEach(b => b.onclick = () => $$('#u-zoom button', pane).forEach(x => x.classList.toggle('on', x === b)));
  $('#u-logo', pane).onclick = async () => { if (await api.setLogo()) UI.toast('Logo enregistré.', 'ok'); };
  $('#u-save', pane).onclick = async () => {
    const z = $('#u-zoom .on', pane);
    App.config = await api.setConfig({ vkbd: $('#u-kb', pane).checked, fullscreen: $('#u-fs', pane).checked, zoom: !z || z.dataset.z === 'auto' ? 'auto' : +z.dataset.z });
    window.VKBD_ENABLED = App.config.vkbd === true; if (!window.VKBD_ENABLED && window.VKBD) VKBD.hide();
    UI.toast('Préférences enregistrées.', 'ok');
  };
}

async function cfgPoste(pane, cfg) {
  const s = await api.status();
  pane.innerHTML = `<div class="card"><h3>Poste</h3><div class="form"><div class="fld"><label for="p-name">Nom du poste</label><input id="p-name" type="text" value="${esc(cfg.deviceName || '')}"></div>
      <div class="fld"><label>Identifiant</label><input type="text" readonly data-kb="none" value="${esc(cfg.deviceId)}"></div></div>
      <div class="kv" style="margin-top:12px"><span>Version</span><span>${esc(s.version)}</span><span>Dossier des données</span><span>${esc(s.dataDir)}</span></div>
      <div class="bar" style="margin-top:14px"><button class="btn" id="p-dir">Ouvrir le dossier des données</button><button class="btn" id="p-lnk">Créer un raccourci sur le Bureau</button><span class="sp"></span><button class="btn danger" id="p-quit">Quitter l'application</button><button class="btn pri" id="p-save">Enregistrer</button></div></div>
    <div class="card"><h3>Journal</h3><div id="p-log" style="font:13px/1.5 Consolas,monospace;max-height:45vh;overflow:auto;background:var(--field);border-radius:10px;padding:10px">${s.log.slice().reverse().map(esc).join('<br>') || '—'}</div></div>`;
  $('#p-dir', pane).onclick = () => api.openDataDir();
  $('#p-lnk', pane).onclick = async () => { const r = await api.createShortcut(); UI.toast(r.ok ? 'Raccourci « Bilan des eaux » créé sur le Bureau.' : (r.msg || 'Création du raccourci impossible.'), r.ok ? 'ok' : 'bad'); };
  $('#p-quit', pane).onclick = async () => { if (await UI.confirm("Quitter l'application ? Les modifications en attente sont envoyées si le réseau est accessible.", { ok: 'Quitter' })) api.quit(); };
  $('#p-save', pane).onclick = async () => { App.config = await api.setConfig({ deviceName: $('#p-name', pane).value.trim() }); UI.toast('Enregistré.', 'ok'); };
  App._cfgPaint = null;
}

/* ---------- Mise à jour de l'application ---------- */
const mo = n => n ? (n / 1048576).toLocaleString('fr-FR', { maximumFractionDigits: 1 }) + ' Mo' : '—';
async function cfgMaj(pane, cfg) {
  const e = await api.majEtat();
  pane.innerHTML = `
    <div class="card"><h3>Version installée</h3><div class="kv">
      <span>Bilan des eaux</span><span>${esc(e.actuelle)}</span><span>Moteur Electron</span><span>${esc(e.electron)}</span>
      <span>Dossier du programme</span><span>${esc(e.dossierProgramme)}</span>
      <span>Installation automatique</span><span>${e.installable ? (e.ecriture ? '<span class="badge b-ok">possible</span>' : '<span class="badge b-bad">dossier du programme en lecture seule</span>') : '<span class="badge b-mut">uniquement dans l\'application Windows</span>'}</span>
      <span>Version précédente conservée</span><span>${e.precedente ? esc(e.precedente) : '—'}</span></div></div>
    <div class="card"><h3>Où chercher les mises à jour</h3><div class="form">
      <div class="fld"><label>Source</label><div class="seg" id="mj-src"><button data-v="github" class="${cfg.majSource !== 'dossier' ? 'on' : ''}">GitHub (Internet)</button><button data-v="dossier" class="${cfg.majSource === 'dossier' ? 'on' : ''}">Dossier réseau</button></div></div>
      <div class="fld wide" id="mj-dir-f"><label for="mj-dir">Dossier contenant les fichiers Bilan_Eaux-x.y.z-mise-a-jour.zip (et .sha256)</label><div class="inrow"><input id="mj-dir" type="text" value="${esc(cfg.majDossier || '')}" placeholder="\\\\serveur\\partage\\SPRE\\mises_a_jour"><button class="btn" id="mj-dir-b">Parcourir…</button></div></div>
      <div class="fld"><span class="lbl">&nbsp;</span><label class="chk"><input type="checkbox" id="mj-auto" ${cfg.majAuto !== false ? 'checked' : ''}> Rechercher automatiquement au démarrage</label></div></div>
      <div class="bar" style="margin-top:12px"><span class="muted small">GitHub : releases « Bilan des eaux » du dépôt DevAppDec91/bilan-des-eaux. Dossier réseau : utile si les postes n'ont pas accès à Internet.</span><span class="sp"></span><button class="btn" id="mj-save">Enregistrer</button></div></div>
    <div class="card"><h3>Rechercher et installer</h3>
      <div class="bar"><button class="btn pri" id="mj-chk">Rechercher une mise à jour</button><button class="btn" id="mj-file">Installer depuis un fichier zip…</button><span class="sp"></span>${e.precedente ? `<button class="btn danger" id="mj-back">Revenir à la version ${esc(e.precedente)}</button>` : ''}</div>
      <div id="mj-res"></div></div>`;
  const src = () => $('#mj-src .on', pane).dataset.v;
  const showDir = () => { $('#mj-dir-f', pane).style.display = src() === 'dossier' ? '' : 'none'; };
  $$('#mj-src button', pane).forEach(b => b.onclick = () => { $$('#mj-src button', pane).forEach(x => x.classList.toggle('on', x === b)); showDir(); });
  showDir();
  $('#mj-dir-b', pane).onclick = async () => { const d = await api.openDir({ title: 'Dossier des mises à jour' }); if (d) $('#mj-dir', pane).value = d; };
  const save = async () => { App.config = await api.setConfig({ majSource: src(), majDossier: $('#mj-dir', pane).value.trim(), majAuto: $('#mj-auto', pane).checked }); };
  $('#mj-save', pane).onclick = async () => { await save(); UI.toast('Réglages de mise à jour enregistrés.', 'ok'); };
  const res = $('#mj-res', pane);
  const pret = (r) => {
    res.innerHTML = `<ul class="alerts"><li class="ok">Version ${esc(r.version)} téléchargée et contrôlée${r.sha ? ' (empreinte SHA-256 vérifiée)' : ''}${r.plusRecente ? '' : ' — attention : elle n\'est pas plus récente que la version installée'}.</li></ul>
      <div class="bar"><span class="muted">L'application va se fermer, remplacer son code (app.asar ; le programme .exe et vos données ne changent pas) puis redémarrer. Les modifications en attente sont d'abord envoyées sur la base réseau.</span><span class="sp"></span><button class="btn pri" id="mj-go">Installer et redémarrer</button></div>`;
    $('#mj-go', res).onclick = async () => {
      if (!await UI.confirm(`Installer la version ${esc(r.version)} et redémarrer Bilan des eaux ?`, { ok: 'Installer et redémarrer' })) return;
      const x = await api.majInstaller(); if (!x.ok) UI.info('Installation impossible', `<p>${esc(x.msg)}</p>`); else res.innerHTML = '<ul class="alerts"><li>Installation en cours : l\'application redémarre…</li></ul>';
    };
  };
  const telecharger = async (info) => {
    res.innerHTML = `<div class="subcard"><b>Téléchargement de la version ${esc(info.version)}…</b><div style="height:14px;background:var(--line);border-radius:8px;margin-top:10px;overflow:hidden"><div id="mj-bar" style="height:100%;width:0;background:var(--accent)"></div></div><div class="small muted" id="mj-txt"></div></div>`;
    try { pret(await api.majTelecharger(info)); } catch (err) { res.innerHTML = `<ul class="alerts"><li class="bad">Échec : ${esc(String(err.message || err).replace(/^Error invoking remote method '[^']+': (Error: )?/, ''))}</li></ul>`; }
  };
  App._majProgress = p => { const b = $('#mj-bar', pane); if (!b) return; const pc = p.t ? Math.round(100 * p.d / p.t) : 0; b.style.width = pc + '%'; $('#mj-txt', pane).textContent = `${mo(p.d)} / ${mo(p.t)}`; };
  $('#mj-chk', pane).onclick = async () => {
    await save();
    res.innerHTML = '<div class="muted">Recherche…</div>';
    const r = await api.majCheck();
    if (r.erreur) { res.innerHTML = `<ul class="alerts"><li class="bad">Recherche impossible (${r.source === 'dossier' ? 'dossier réseau' : 'GitHub'}) : ${esc(r.erreur)}</li></ul>`; return; }
    if (!r.dispo) { res.innerHTML = '<ul class="alerts"><li>Aucun fichier de mise à jour trouvé.</li></ul>'; return; }
    if (!r.nouvelle) { res.innerHTML = `<ul class="alerts"><li class="ok">Bilan des eaux est à jour (version ${esc(r.actuelle)} ; dernière publiée : ${esc(r.dispo.version)}).</li></ul>`; return; }
    res.innerHTML = `<div class="subcard"><b style="font-size:17px">Version ${esc(r.dispo.version)} disponible</b> <span class="muted">(installée : ${esc(r.actuelle)}) · ${esc(r.dispo.nom)} · ${mo(r.dispo.taille)}${r.dispo.date ? ' · ' + UI.dateTime(r.dispo.date) : ''}</span>
      ${r.dispo.notes ? `<div class="small" style="white-space:pre-wrap;max-height:180px;overflow:auto;margin-top:8px">${esc(r.dispo.notes.replace(/[*#`]/g, '').trim())}</div>` : ''}
      <div class="bar" style="margin:10px 0 0"><span class="sp"></span><button class="btn pri" id="mj-dl">Télécharger et vérifier</button></div></div>`;
    $('#mj-dl', res).onclick = () => telecharger(r.dispo);
  };
  $('#mj-file', pane).onclick = async () => { try { const r = await api.majFichier(); if (r) pret(r); } catch (err) { res.innerHTML = `<ul class="alerts"><li class="bad">${esc(String(err.message || err).replace(/^Error invoking remote method '[^']+': (Error: )?/, ''))}</li></ul>`; } };
  const back = $('#mj-back', pane);
  if (back) back.onclick = async () => { if (!await UI.confirm(`Revenir à la version ${esc(e.precedente)} et redémarrer ?`, { ok: 'Revenir et redémarrer', danger: true })) return; const x = await api.majRetour(); if (!x.ok) UI.info('Retour impossible', `<p>${esc(x.msg)}</p>`); };
  App._cfgPaint = null;
}

/* ---------- Historique des modifications (traçabilité) ---------- */
async function cfgHisto(pane) {
  pane.innerHTML = `<div class="bar"><select id="h-t" data-kb="none" style="max-width:260px"><option value="">Toutes les données</option>${Object.entries(UI.LIB_TABLES).map(([k, l]) => `<option value="${k}">${esc(l)}</option>`).join('')}</select>
    <select id="h-a" data-kb="none" style="max-width:220px"><option value="">Toutes les actions</option><option value="création">Créations</option><option value="modification">Modifications</option><option value="suppression">Suppressions</option><option value="conflit">Conflits de synchronisation</option></select>
    <input type="text" id="h-q" placeholder="Rechercher (opérateur, motif, valeur…)" style="max-width:320px"><span class="sp"></span><button class="btn" id="h-xl">Export Excel</button></div><div id="h-l"></div>`;
  let L = [];
  const load = async () => { L = await api.historique({ table: $('#h-t', pane).value || undefined, action: $('#h-a', pane).value || undefined, limite: 1500 }); paint(); };
  const paint = () => { const q = UI.norm($('#h-q', pane).value); $('#h-l', pane).innerHTML = UI.histoTable(L.filter(h => !q || UI.norm([h.auteur, h.motif, h.poste, JSON.stringify(h.avant), JSON.stringify(h.apres)].join(' ')).includes(q)).slice(0, 500)); };
  $('#h-t', pane).onchange = load; $('#h-a', pane).onchange = load; $('#h-q', pane).oninput = paint;
  $('#h-xl', pane).onclick = () => api.writeExcel('Historique_Bilan_Eaux_' + UI.today() + '.xlsx', [{ name: 'Historique', cols: [20, 14, 18, 22, 12, 40, 60, 60],
    rows: [['Date', 'Action', 'Données', 'Opérateur', 'Poste', 'Motif', 'Avant', 'Après'], ...L.map(h => [UI.dateTime(h.updated_at), h.action, UI.LIB_TABLES[h.table_nom] || h.table_nom, h.auteur || '', h.poste || '', h.motif || '', JSON.stringify(h.avant || {}), JSON.stringify(h.apres || {})])] }]);
  App._cfgPaint = null;
  load();
}

