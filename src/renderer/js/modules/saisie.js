/* Saisie et feuilles du bilan : H - DC (lundis), capacités (LASE), volumes, résultats trimestriels (LARP),
   hebdomadaire VA / PI, précipitations et F42. Chaque onglet reprend une feuille du classeur avec ses calculs.
   Valeurs : « < 96,02 » pour une valeur inférieure au seuil de décision. */
'use strict';
const Saisie = { rapportsLase: [], datesSem: {}, laseDossier: null };
const fN = (x, d = 0) => Eaux.fmtNb(x, d), fS = x => Eaux.supTxt(Eaux.fmtSci(x));
const unitesSaisie = { bqm3: { l: 'Bq/m3', versBqL: x => x / 1000, deBqL: x => x * 1000 }, gbqm3: { l: 'GBq/m3', versBqL: x => x * 1e6, deBqL: x => x / 1e6 }, bql: { l: 'Bq/L', versBqL: x => x, deBqL: x => x } };
/* champ de saisie d'une mesure (point|période|radionucléide) dans l'unité de la feuille */
function champM(I, point, periode, nucl = 'H3', u = 'bqm3', extra = '') {
  const m = I.m(point, periode, nucl), U = unitesSaisie[u];
  const val = m ? ecrireCellule({ v: U.deBqL(+m.valeur), inf: !!+m.inf }) : '';
  return `<input class="cell${m && +m.inf ? ' lt' : ''}" type="text" inputmode="decimal" data-kb="num" data-m="${esc(point)}|${periode}|${nucl}|${u}" value="${esc(val)}" title="${esc(point)} ${periode} ${Eaux.NUCL_TXT[nucl] || nucl} (${U.l})${m && m.source && m.source !== 'saisie' ? ' — ' + esc(m.source) : ''}" ${extra}>`;
}
function champV(I, point, t, unite = 'm3') {
  const x = I.v(point, t);
  const val = x ? String(+(unite === 'L' ? +x.volume * 1000 : +x.volume).toPrecision(8)).replace('.', ',') : '';
  return `<input class="cell" type="text" inputmode="decimal" data-kb="num" data-v="${esc(point)}|${t}|${unite}" value="${esc(val)}" title="${esc(point)} T${t} (${unite})">`;
}
const sous = (x, d = 0) => x === null || x === undefined ? '' : `<small class="calc">${fN(x, d)}</small>`;

App.route('saisie', {
  title: p => ({ hdc: 'Drain sous canal — prélèvements du lundi', cap: 'Capacités', vol: 'Volumes trimestriels', trim: 'Résultats trimestriels (LARP)', hebdo: 'Hebdomadaire VA / PI', ext: 'Précipitations et forage F42' }[p.tab] || 'Saisie'),
  sub: () => `Bilan des eaux ${Data.annee}`,
  async render(v, p) {
    const tabs = [['hdc', 'H - DC (lundis)'], ['cap', 'Capacités'], ['vol', 'Volumes'], ['trim', 'Trimestriels (LARP)'], ['hebdo', 'VA / PI hebdo'], ['ext', 'Pluie & F42']];
    const tab = tabs.some(([k]) => k === p.tab) ? p.tab : 'hdc';
    if (tab !== p.tab) App.setParams({ tab });
    const N = Data.annee;
    await Data.charger(N); await Data.charger(N - 1);
    v.innerHTML = `<div class="wrap"><div class="bar">${App.selAnnee()}<div class="tabs" style="margin:0">${tabs.map(([k, l]) => `<button data-t="${k}" class="${k === tab ? 'on' : ''}">${l}</button>`).join('')}</div></div><div id="pane"></div></div>`;
    App.lierAnnee(v);
    $$('.tabs button', v).forEach(b => b.onclick = () => { App.setParams({ tab: b.dataset.t }); App.render(); });
    const pane = $('#pane', v);
    const peindre = () => {
      pane._onK = null; pane.onclick = null;
      const sc = $('#view').scrollTop, f = document.activeElement, cle = f && (f.dataset.m || f.dataset.v || f.dataset.k), nx = Saisie._suivant;
      ({ hdc: ongletHdc, cap: ongletCap, vol: ongletVol, trim: ongletTrim, hebdo: ongletHebdo, ext: ongletExt })[tab](pane, N, peindre);
      $('#view').scrollTop = sc;
      const cible = nx ? $(`[data-m="${nx}"], [data-v="${nx}"], [data-k="${nx}"]`, pane) : cle ? $(`[data-m="${cle}"], [data-v="${cle}"], [data-k="${cle}"]`, pane) : null;
      Saisie._suivant = null;
      if (cible && document.activeElement !== cible) cible.focus();
    };
    peindre();
    // enregistrement des cellules (mesures et volumes) : à la validation de chaque champ
    pane.onchange = async e => {
      const el = e.target;
      try {
        if (el.dataset.k) { if (pane._onK) await pane._onK(e); return; }
        if (el.dataset.m) {
          const [point, periode, nucl, u] = el.dataset.m.split('|'), x = lireCellule(el.value);
          if (x === undefined) { el.classList.add('err'); return UI.toast('Valeur illisible : nombre attendu (ex. 96,02 ou < 96,02).', 'bad'); }
          const extra = {};
          if (/^S\d+$/.test(periode)) { const dt = Saisie.datesSem[N + '|' + periode] || ($(`[data-k="date|${periode}"]`, pane) || {}).value; if (dt) extra.date = dt; }
          await Data.ecrireMesure(N, point, periode, nucl, x ? { v: unitesSaisie[u].versBqL(x.v), inf: x.inf } : null, extra);
        } else if (el.dataset.v) {
          const [point, t, unite] = el.dataset.v.split('|'), x = lireCellule(el.value);
          if (x === undefined || (x && x.inf)) { el.classList.add('err'); return UI.toast('Volume illisible.', 'bad'); }
          await Data.ecrireVolume(N, point, +t, x ? (unite === 'L' ? x.v / 1000 : x.v) : null);
        } else return;
        await Data.charger(N); peindre();
      } catch (err) { UI.toast(UI.errMsg(err), 'bad'); }
    };
    // Entrée : passe au champ suivant (comme dans le classeur)
    pane.onkeydown = e => {
      if (e.key !== 'Enter' || !e.target.classList.contains('cell')) return;
      e.preventDefault();
      const l = $$('input.cell, input[data-k]', pane), i = l.indexOf(e.target), nx = l[i + 1];
      if (nx) Saisie._suivant = nx.dataset.m || nx.dataset.v || nx.dataset.k;
      e.target.blur(); if (nx && !Saisie._suivant) nx.focus();
      setTimeout(() => { if (Saisie._suivant) { const c = $(`[data-m="${Saisie._suivant}"], [data-v="${Saisie._suivant}"], [data-k="${Saisie._suivant}"]`, pane); Saisie._suivant = null; if (c) c.focus(); } }, 400);
    };
  }
});

/* ---------- H - DC : prélèvements du lundi au drain sous canal (SPRE, Tricarb) ---------- */
function ongletHdc(pane, N, peindre) {
  const R = Data.calc(N), d = Data.cache.get(N), dep = Data.depart(N), depSaisi = d.bilan && d.bilan.depart_hdc;
  const semDoubles = {}; for (const l of R.hdc.lignes) semDoubles[l.semaine] = (semDoubles[l.semaine] || 0) + 1;
  const ligne = (l) => {
    const h = d.hdc.find(x => x.date === l.date) || {};
    const msg = l.date.slice(0, 4) !== String(N) ? ['année ≠ ' + N, 'b-bad'] : semDoubles[l.semaine] > 1 ? ['plusieurs prélèvements en semaine ' + l.semaine, 'b-warn'] : l.debit === null || l.act === null ? ['valeur manquante', 'b-warn'] : !l.prec ? ['date de départ manquante', 'b-warn'] : null;
    return `<tr data-id="${esc(h.id)}"><td><input type="date" data-k="hdc-date|${esc(h.id)}" value="${esc(l.date)}"></td><td class="n">S${l.semaine}</td>
      <td><input class="cell" type="text" inputmode="decimal" data-kb="num" data-k="hdc-debit|${esc(h.id)}" value="${esc(ecrireCellule(l.debit === null ? null : { v: l.debit }))}"></td>
      <td><input class="cell" type="text" inputmode="decimal" data-kb="num" data-k="hdc-act|${esc(h.id)}" value="${esc(ecrireCellule(l.act === null ? null : { v: l.act }))}"></td>
      <td class="n">${l.jours === null ? '' : l.jours}</td><td class="n">${fN(l.vol, 3)}</td><td class="n">${fS(l.bq)}</td><td class="n">${fN(l.bql, 0)}</td>
      <td>${msg ? `<span class="badge ${msg[1]}">${esc(msg[0])}</span>` : ''}</td><td><button class="btn sm" data-sup="${esc(h.id)}" title="Supprimer la ligne">✕</button></td></tr>`;
  };
  pane.innerHTML = `<div class="card"><h3>Prélèvements hebdomadaires du drain sous canal</h3>
      <p class="muted small" style="margin-top:0">Volume = (date − date précédente) × 24 × 60 × débit × 10⁻⁶ m3 ; activité = activité volumique (MBq/m3) × volume × 10⁶ Bq. Le premier volume part de la date de départ : dernier prélèvement de ${N - 1}${dep && !depSaisi ? ` (${Eaux.dateFr(dep)})` : ''}, ou date saisie ci-dessous.</p>
      <div class="bar"><label>Date de départ <input type="date" data-k="hdc-depart" value="${esc(depSaisi || '')}" placeholder="${esc(dep || '')}"></label>${!depSaisi && dep ? `<span class="small muted">automatique : ${Eaux.dateFr(dep)}</span>` : ''}${R.hdc.departIncoherent ? `<span class="badge b-bad">date de départ postérieure au premier prélèvement : ignorée</span>` : ''}
        <span class="sp"></span><button class="btn" id="h-add">＋ Ajouter une ligne</button><label>Lundis de <select id="h-mois" data-kb="none">${Eaux.MOIS.map((m, i) => `<option value="${i}" ${i === new Date().getMonth() ? 'selected' : ''}>${m} ${N}</option>`).join('')}</select></label><button class="btn" id="h-lundis">Ajouter les lundis</button></div>
      <div class="tbl-wrap" style="max-height:52vh"><table class="t saisie"><thead><tr><th>Date de prélèvement</th><th class="n">Semaine</th><th>Débit (ml/min)</th><th>Activité volumique (MBq/m3)</th><th class="n">Jours</th><th class="n">Volume (m3)</th><th class="n">Activité (Bq)</th><th class="n">Bq/L</th><th></th><th></th></tr></thead>
      <tbody>${R.hdc.lignes.map(ligne).join('') || '<tr><td colspan="10" class="empty">Aucun prélèvement : ajoutez une ligne ou les lundis d\'un mois.</td></tr>'}</tbody></table></div></div>
    <div class="card"><h3>Bilan mensuel ${N}</h3><div class="tbl-wrap"><table class="t"><thead><tr><th>Mois</th><th class="n">Prélèvements</th><th class="n">Volume mensuel (m3)</th><th class="n">Activité mensuelle totale (Bq)</th><th class="n">Activité volumique (Bq/L)</th></tr></thead><tbody>
      ${R.hdc.mois.map((m, i) => `<tr><td>${Eaux.MOIS[i]}</td><td class="n">${m.n || ''}</td><td class="n">${fN(m.vol, 2)}</td><td class="n">${fS(m.bq)}</td><td class="n">${fN(m.bql, 0)}</td></tr>`).join('')}
      <tr class="tot"><td>Total ${N}</td><td class="n">${R.hdc.lignes.length}</td><td class="n">${fN(R.hdc.vol, 2)}</td><td class="n">${fS(R.hdc.bq)}</td><td class="n">${fN(R.hdc.bqlPond, 0)}</td></tr></tbody></table></div>
      <div class="kv" style="margin-top:12px"><span>Activité volumique mensuelle min / max</span><span>${fN(R.hdc.min, 0)} / ${fN(R.hdc.max, 0)} Bq/L</span><span>Moyenne des mois</span><span>${fN(R.hdc.moy, 0)} Bq/L</span><span>Dernier prélèvement</span><span>${R.hdc.dernier ? Eaux.dateFr(R.hdc.dernier) : '—'}</span></div>
      <div class="graph">${Graph.svg({ titre: `${N} - Activité volumique du tritium au niveau du drain sous canal (Bq/L)`, unite: 'Bq/L', type: 'ligne', points: R.hdc.mois.map((m, i) => ({ x: Eaux.MOIS[i].slice(0, 4) + '.', y: m.bql })) }, { w: 900, h: 330 })}</div></div>`;
  const sauver = async (date, patch, ancien) => {
    const sem = Eaux.semaine(date), an = +date.slice(0, 4);
    if (an !== N) { UI.toast(`Date hors de l'année ${N}.`, 'bad'); return false; }
    const occ = Data.cache.get(N).hdc.find(x => +x.semaine === sem && x.date !== date && x.id !== ancien);
    if (occ) UI.toast(`Semaine ${sem} déjà occupée par le prélèvement du ${Eaux.dateFr(occ.date)}.`, 'bad', 5000);
    await api.save('hdc', Object.assign({ id: `${N}|${date}`, annee: N, semaine: sem, date, source: 'saisie' }, patch), { motif: 'saisie H - DC' });
    return true;
  };
  pane._onK = async e => {
    const k = e.target.dataset.k; if (!k || !k.startsWith('hdc')) return;
    const i = k.indexOf('|'), quoi = i < 0 ? k : k.slice(0, i), id = i < 0 ? '' : k.slice(i + 1);
    try {
      if (quoi === 'hdc-depart') await Data.majBilan(N, { depart_hdc: e.target.value || null });
      else {
        const cur = Data.cache.get(N).hdc.find(x => x.id === id); if (!cur) return;
        if (quoi === 'hdc-date') {
          const nd = e.target.value; if (!nd || nd === cur.date) return;
          if (await sauver(nd, { debit: cur.debit, act: cur.act }, id)) await api.remove('hdc', id, { motif: 'date modifiée' });
        } else {
          const x = lireCellule(e.target.value); if (x === undefined || (x && x.inf)) return UI.toast('Nombre attendu.', 'bad');
          await api.save('hdc', { id, [quoi === 'hdc-debit' ? 'debit' : 'act']: x ? x.v : null }, { motif: 'saisie H - DC' });
        }
      }
      Data.invalider(N); await Data.charger(N); peindre();
    } catch (err) { UI.toast(UI.errMsg(err), 'bad'); }
  };
  pane.onclick = async e => {
    const b = e.target.closest('[data-sup]');
    if (b) { if (!await UI.confirm('Supprimer ce prélèvement ?', { ok: 'Supprimer', danger: true })) return; await api.remove('hdc', b.dataset.sup, { motif: 'suppression' }); Data.invalider(N); await Data.charger(N); peindre(); }
  };
  $('#h-add', pane).onclick = async () => {
    const der = R.hdc.dernier; let d0 = der ? new Date(Date.parse(der) + 7 * 86400000).toISOString().slice(0, 10) : Eaux.lundis(N, 0)[0];
    if (+d0.slice(0, 4) !== N) d0 = `${N}-12-31`;
    if (Data.cache.get(N).hdc.some(x => x.date === d0)) return UI.toast('Une ligne existe déjà à cette date.', 'bad');
    await sauver(d0, { debit: null, act: null }); Data.invalider(N); await Data.charger(N); peindre();
  };
  $('#h-lundis', pane).onclick = async () => {
    const ex = new Set(Data.cache.get(N).hdc.map(x => x.date)); let n = 0;
    for (const d of Eaux.lundis(N, +$('#h-mois', pane).value)) if (!ex.has(d)) { await api.save('hdc', { id: `${N}|${d}`, annee: N, semaine: Eaux.semaine(d), date: d, source: 'saisie' }, { motif: 'lundis ajoutés' }); n++; }
    UI.toast(n + ' lundi(s) ajouté(s).', 'ok'); Data.invalider(N); await Data.charger(N); peindre();
  };
}

/* ---------- M - Capacités : rapports du LASE ---------- */
const srcLase = x => x.fichier && x.fichier !== x.rapport ? `${x.rapport} — ${x.fichier}` : (x.rapport || 'LASE');
function ongletCap(pane, N, peindre) {
  const R = Data.calc(N), I = Data.index(N);
  const pts = ['CAP_OSIRIS', 'CAP_C1', 'CAP_C2', 'CAP_C3', 'CAP_ISIS'];
  const place = id => Saisie.rapportsLase.some(r => r.vals.some(x => x.id === id && x.place));
  pane.innerHTML = `<div class="card"><h3>1. Rapport d'analyses du LASE</h3>
      <p class="muted small" style="margin-top:0">Glissez le rapport PDF du LASE (ou un .txt / .md converti), ou collez son texte : les valeurs ³H de Piscine Osiris, Canal 1, Canal 2, Canal 3 et Piscine Isis sont extraites. Le PDF est lu sur ce poste (reconnaissance optique si le texte n'est pas exploitable), rien n'est envoyé.</p>
      <div class="lase-dossier">
        <div class="bar" style="margin:0 0 6px"><button class="btn" id="c-chercher" data-ro-ok="1" title="Dossier et début du nom : Configuration → Dossiers → Rapports des capacités (LASE)">📂 Chercher les rapports dans le dossier LASE</button><span class="small muted" id="c-cible"></span></div>
        <div id="c-liste"></div>
      </div>
      <div class="drop" id="c-drop" tabindex="0">Glisser le fichier ici, ou <label class="btn" style="margin-left:6px">choisir un fichier<input type="file" id="c-file" accept=".pdf,.md,.txt,application/pdf,text/plain" multiple hidden></label> <button class="btn" id="c-coller">coller le texte</button></div>
      <div id="c-texte" hidden style="margin-top:10px"><textarea id="c-txt" rows="6" style="width:100%;font:12px monospace" placeholder="Contenu du rapport"></textarea><div class="bar"><button class="btn pri" id="c-analyser">Extraire les valeurs</button></div></div>
      <div id="c-etat" class="small" style="margin-top:8px"></div>
      <div class="cards">${Saisie.rapportsLase.map((r, ri) => `<div class="group"><div class="group-head" draggable="true" data-rap="${ri}" title="Glisser sur un mois pour placer les 5 valeurs">⠿ ${esc(r.rapport)} ${r.vals[0] ? `<span class="tag">${Eaux.MOIS[r.vals[0].mois - 1]} ${r.vals[0].annee}</span>` : ''}${r.ocr ? ' <span class="badge b-warn">lu par reconnaissance optique : vérifier</span>' : ''}</div>
        ${r.vals.map((x, xi) => `<div class="lcard${place(x.id) ? ' placed' : ''}" draggable="true" data-val="${ri}|${xi}"><b>${esc(x.nom)} ${Eaux.pad(x.mois)}/${x.annee}</b><span>${x.inf ? '< ' : ''}${esc(String(x.gbq).replace('.', ','))} GBq/m3</span></div>`).join('')}
        <div class="bar" style="margin:6px 0 0"><button class="btn sm" data-placer="${ri}">Placer selon le mois du rapport</button><button class="btn sm" data-retirer="${ri}">Retirer</button></div></div>`).join('')}</div></div>
    <div class="card"><h3>2. Activités volumiques mensuelles (GBq/m3, comme « M - Capacités »)</h3>
      <p class="muted small" style="margin-top:0">Glissez une valeur (ou l'en-tête d'un rapport pour ses 5 valeurs) sur la ligne du mois ; les cases restent modifiables. Moyenne mensuelle : 5 points (4 si le canal 3 manque). Rapport drain / capacités : activité du drain sous canal du trimestre du bilan / moyenne des capacités du trimestre (I5, I8, I11, I14 du classeur).</p>
      <div class="tbl-wrap"><table class="t saisie grid"><thead><tr><th>Mois</th><th>Piscine Osiris</th><th>Canal 1</th><th>Canal 2</th><th>Canal 3</th><th>Piscine Isis</th><th class="n">Moyenne (Bq/L)</th><th class="n">Trimestre (Bq/L)</th><th class="n">Rapport drain / capacités</th></tr></thead><tbody>
      ${R.cap.mois.map((m, i) => `<tr class="dropzone" data-mois="${i + 1}"><td>${Eaux.MOIS[i]} ${N}</td>${pts.map(p => `<td>${champM(I, p, Eaux.periodeM(i + 1), 'H3', 'gbqm3')}</td>`).join('')}<td class="n">${fS(m.moy)}</td>
        ${i % 3 === 0 ? `<td class="n" rowspan="3">${fS(R.cap.trim[i / 3])}</td><td class="n" rowspan="3">${R.cap.ratioT[i / 3] === null ? '' : Eaux.fmtDec(R.cap.ratioT[i / 3] * 100, 2, true) + ' %'}<br><small class="calc">DC T${i / 3 + 1} : ${fN(R.dc.t[i / 3].bql, 0)} Bq/L</small></td>` : ''}</tr>`).join('')}
      <tr class="tot"><td>${N}</td>${R.cap.moyPts.map(x => `<td class="n">${x === null ? '' : Eaux.fmtDec(x / 1e6, 5)}</td>`).join('')}<td class="n" colspan="2">${fS(R.cap.moy)} Bq/L</td><td class="n">${R.cap.ratio === null ? '' : Eaux.fmtDec(R.cap.ratio * 100, 2, true) + ' %'}</td></tr></tbody></table></div>
      <div class="graph">${Graph.svg({ titre: `${N} - Activité volumique du tritium au niveau des capacités (Bq/L)`, unite: 'Bq/L', type: 'ligne', points: R.cap.mois.map((m, i) => ({ x: Eaux.MOIS[i].slice(0, 4) + '.', y: m.moy })) }, { w: 900, h: 330 })}</div></div>`;
  const etat = (t, cls) => { const e = $('#c-etat', pane); e.textContent = t || ''; e.className = 'small ' + (cls ? 'msg-' + cls : ''); };
  const poser = async (vals, mois) => {
    for (const x of vals) { await Data.ecrireMesure(N, x.cle, Eaux.periodeM(mois), 'H3', { v: x.gbq * 1e6, inf: x.inf }, { source: srcLase(x) }); x.place = true; }
    await Data.charger(N); peindre(); UI.toast(`${vals.length} valeur(s) placée(s) en ${Eaux.MOIS[mois - 1]} ${N}.`, 'ok');
  };
  const charger = async fichiers => {
    const lus = [];
    for (const f of fichiers) {
      try {
        etat('Lecture de ' + f.name + '…');
        const r = await Lase.lire(f, m => etat(f.name + ' : ' + m));
        if (!r.vals.length) { etat(f.name + ' : aucune valeur ³H trouvée (échantillons Canal 1-3, Piscine Osiris, Piscine Isis).', 'bad'); continue; }
        r.vals.forEach(x => { x.rapport = r.rapport; x.fichier = f.name; }); r.fichier = f.name; lus.push(r);
        Saisie.rapportsLase = Saisie.rapportsLase.filter(x => x.rapport !== r.rapport).concat([r]);
        peindre(); etat(f.name + (r.ocr ? ' lu par reconnaissance optique : vérifiez les valeurs avant de les placer.' : ' lu.'), r.ocr ? 'warn' : 'ok');
      } catch (e) { etat(f.name + ' : PDF illisible (' + (e.message || e) + ').', 'bad'); }
    }
    return lus;
  };
  /* rapports PDF trouvés dans le dossier configuré (recherche dans tous les sous-dossiers) */
  const normNom = t => String(t || '').toUpperCase().replace(/\.PDF$/, '').replace(/[\s_]+/g, '');
  const sources = new Set(((Data.cache.get(N) || {}).mesures || []).filter(m => /^CAP_/.test(m.point) && m.source && m.source !== 'saisie').map(m => normNom(m.source)));
  // source d'une valeur placée depuis un PDF : « n° du rapport — nom du fichier » (le n° LASE-… diffère du nom C-DA-…)
  const dejaPlace = nom => { const b = normNom(nom); return [...sources].some(x => x.includes(b)); };
  const dejaLu = nom => Saisie.rapportsLase.some(r => normNom(r.fichier || r.rapport) === normNom(nom));
  const peindreListe = () => {
    const L = Saisie.laseDossier, el = $('#c-liste', pane); if (!el) return;
    if (!L || L.annee !== N) { el.innerHTML = ''; $('#c-cible', pane).textContent = ''; return; }
    $('#c-cible', pane).innerHTML = `${esc(L.chemin)} — <b>${esc(L.prefixe)}…pdf</b>`;
    if (!L.accessible) { el.innerHTML = '<div class="msg-bad small">Dossier inaccessible (réseau, droits ou chemin à corriger dans Configuration → Dossiers).</div>'; return; }
    if (!L.fichiers.length) { el.innerHTML = `<div class="small muted">Aucun fichier ${esc(L.prefixe)}…pdf dans ce dossier ni dans ses sous-dossiers.</div>`; return; }
    const nouveaux = L.fichiers.filter(f => !dejaPlace(f.nom)).length;
    el.innerHTML = `<div class="tbl-wrap" style="max-height:260px"><table class="t"><thead><tr><th><input type="checkbox" id="c-tous"></th><th>Fichier</th><th>Sous-dossier</th><th>Modifié</th><th>État</th></tr></thead><tbody>
      ${L.fichiers.map((f, i) => `<tr><td><input type="checkbox" data-f="${i}" ${dejaPlace(f.nom) ? '' : 'checked'}></td><td>${esc(f.nom)}</td><td class="small muted">${esc(f.dossier)}</td><td class="small">${f.date ? UI.dateTime(f.date) : ''}</td><td>${dejaPlace(f.nom) ? '<span class="badge b-ok">placé</span>' : dejaLu(f.nom) ? '<span class="badge">lu</span>' : '<span class="badge b-warn">nouveau</span>'}</td></tr>`).join('')}</tbody></table></div>
      ${L.tronque ? '<div class="small msg-warn">Recherche interrompue (dossier très volumineux ou réseau lent) : la liste peut être incomplète.</div>' : ''}
      <div class="bar" style="margin:6px 0 10px"><span class="small muted">${L.fichiers.length} rapport(s), ${nouveaux} pas encore placé(s)</span><span class="sp"></span><button class="btn" id="c-lire">Lire la sélection</button><button class="btn pri" id="c-lire-placer" title="Lit les rapports cochés et place leurs valeurs selon le mois du rapport (rapports de l'année ${N} seulement)">Lire et placer la sélection</button></div>`;
    $('#c-tous', el).onchange = e => $$('[data-f]', el).forEach(c => { c.checked = e.target.checked; });
    const lireSel = async placer => {
      const sel = $$('[data-f]:checked', el).map(c => L.fichiers[+c.dataset.f]);
      if (!sel.length) { UI.toast('Cochez au moins un rapport.', 'bad'); return; }
      const fichiers = [];
      for (const f of sel) {
        try { etat('Ouverture de ' + f.nom + '…'); const b = await api.laseLire(f.chemin); fichiers.push(new File([b], f.nom, { type: 'application/pdf' })); }
        catch (e) { etat(f.nom + ' : ' + UI.errMsg(e), 'bad'); }
      }
      const lus = await charger(fichiers);
      if (!placer) return;
      let n = 0; const autres = [];
      for (const r of lus) {
        const x = r.vals[0]; if (!x) continue;
        if (x.annee !== N || r.ocr) { autres.push(`${r.rapport}${r.ocr ? ' (lu par reconnaissance optique : à vérifier)' : ` (${x.annee})`}`); continue; }
        for (const v of r.vals) { await Data.ecrireMesure(N, v.cle, Eaux.periodeM(v.mois), 'H3', { v: v.gbq * 1e6, inf: v.inf }, { source: srcLase(v) }); v.place = true; n++; }
      }
      await Data.charger(N); peindre();
      UI.toast(`${n} valeur(s) placée(s)${autres.length ? ` ; à placer à la main : ${autres.join(', ')}` : ''}.`, autres.length ? 'warn' : 'ok', autres.length ? 8000 : 4000);
    };
    $('#c-lire', el).onclick = () => lireSel(false);
    $('#c-lire-placer', el).onclick = () => lireSel(true);
  };
  $('#c-chercher', pane).onclick = async () => {
    const b = $('#c-chercher', pane); b.disabled = true; etat('Recherche des rapports dans le dossier LASE…');
    try { Saisie.laseDossier = await api.laseChercher(N); etat(''); peindreListe(); }
    catch (e) { etat(UI.errMsg(e), 'bad'); }
    finally { b.disabled = false; }
  };
  peindreListe();
  const drop = $('#c-drop', pane);
  drop.ondragover = e => { if ([...e.dataTransfer.types].includes('Files')) { e.preventDefault(); drop.classList.add('over'); } };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); charger(e.dataTransfer.files); };
  $('#c-file', pane).onchange = e => charger(e.target.files);
  $('#c-coller', pane).onclick = () => { $('#c-texte', pane).hidden = !$('#c-texte', pane).hidden; };
  $('#c-analyser', pane).onclick = () => { const r = Eaux.analyserLase($('#c-txt', pane).value, 'Texte collé'); if (!r.vals.length) return etat('Aucune valeur ³H trouvée.', 'bad'); r.vals.forEach(x => { x.rapport = r.rapport; }); Saisie.rapportsLase = Saisie.rapportsLase.filter(x => x.rapport !== r.rapport).concat([r]); peindre(); };
  $$('[data-rap], [data-val]', pane).forEach(el => el.ondragstart = e => { e.dataTransfer.setData('text/plain', el.dataset.rap !== undefined ? 'r|' + el.dataset.rap : 'v|' + el.dataset.val); e.dataTransfer.effectAllowed = 'copy'; });
  $$('tr.dropzone', pane).forEach(tr => {
    tr.ondragover = e => { e.preventDefault(); tr.classList.add('over'); };
    tr.ondragleave = () => tr.classList.remove('over');
    tr.ondrop = e => { e.preventDefault(); tr.classList.remove('over'); const [k, a, b] = (e.dataTransfer.getData('text/plain') || '').split('|'); const r = Saisie.rapportsLase[+a]; if (!r) return; poser(k === 'r' ? r.vals : [r.vals[+b]], +tr.dataset.mois); };
  });
  pane.onclick = async e => {
    const p = e.target.closest('[data-placer]'), q = e.target.closest('[data-retirer]');
    if (p) { const r = Saisie.rapportsLase[+p.dataset.placer], x = r.vals[0]; if (x.annee !== N && !await UI.confirm(`Ce rapport porte sur ${x.annee} et non sur ${N}. Le placer quand même en ${Eaux.MOIS[x.mois - 1]} ${N} ?`)) return; poser(r.vals, x.mois); }
    if (q) { Saisie.rapportsLase.splice(+q.dataset.retirer, 1); peindre(); }
  };
}

/* ---------- Volumes relevés (fiches d'essais trimestriels n°437) ---------- */
function ongletVol(pane, N, peindre) {
  const R = Data.calc(N), I = Data.index(N);
  const pts = Data.actifs().filter(p => p.vol === 'm3' || p.vol === 'L');
  const lignes = g => pts.filter(p => p.groupe === g).map(p => `<tr><td>${esc(p.libelle)}</td><td>${p.vol}</td>${[1, 2, 3, 4].map(t => `<td>${champV(I, p.code, t, p.vol)}</td>`).join('')}<td class="n">${fN(Eaux.somme([1, 2, 3, 4].map(t => { const x = I.v(p.code, t); return x ? +x.volume * (p.vol === 'L' ? 1000 : 1) : null; })), 2)}</td></tr>`).join('');
  const deriv = (lib, arr) => `<tr class="deriv"><td>${lib}</td><td>m3</td>${arr.map(x => `<td class="n">${fN(x, 3)}</td>`).join('')}<td class="n">${fN(Eaux.somme(arr), 2)}</td></tr>`;
  pane.innerHTML = `<div class="card"><h3>Volumes ${N}</h3><p class="muted small" style="margin-top:0">${Object.values(Eaux.LIB_TRIM).join(' · ')}. Règle du bilan : P2 = DC, P3 = total des puisards (P1+P2+P3) − DC − P1 (P1 sec sauf saisie).</p>
    <div class="tbl-wrap"><table class="t saisie"><thead><tr><th>Point</th><th>Unité</th><th>T1</th><th>T2</th><th>T3</th><th>T4</th><th class="n">Total</th></tr></thead><tbody>
      <tr class="grp"><td colspan="7">${esc(Eaux.GROUPES.WS)}</td></tr>${lignes('WS')}
      <tr class="grp"><td colspan="7">${esc(Eaux.GROUPES.VA)}</td></tr>${lignes('VA')}
      ${deriv('Puisard P2 (= DC)', R.puisards.P2.t.map(x => x.vol))}${deriv('Puisard P3 (= total − DC − P1)', R.puisards.P3.t.map(x => x.vol))}
      <tr class="grp"><td colspan="7">${esc(Eaux.GROUPES.ISIS)}</td></tr>${lignes('ISIS')}
      ${deriv('Total ISIS', R.isis.volT)}</tbody></table></div></div>`;
}

/* ---------- Résultats trimestriels (LARP) : feuilles T - WS, DC-Puisard, T - N1 N2 C3 LE, T - Barbacanes, T - RA… ---------- */
function ongletTrim(pane, N, peindre) {
  const R = Data.calc(N), I = Data.index(N);
  const tete = (extra = '') => `<thead><tr><th>Point</th>${Eaux.TRIM.map(t => `<th>${t} <small>(Bq/m3)</small></th>`).join('')}${extra}</tr></thead>`;
  const cellT = (code, i, nucl = 'H3') => { const m = I.m(code, Eaux.TRIM[i], nucl); return `<td>${champM(I, code, Eaux.TRIM[i], nucl)}${m ? sous(+m.valeur, 2) : ''}</td>`; };
  const ws = R.ws.map(p => `<tr><td>${esc(p.libelle)}</td>${[0, 1, 2, 3].map(i => cellT(p.code, i)).join('')}<td class="n">${fN(p.volL, 2)}</td><td class="n">${fS(p.bq)}</td><td class="n">${fN(p.bql, 0)}</td></tr>`).join('');
  const dcN = ['H3', 'A', 'B', 'CO60', 'CS137', 'C14'].map(n => `<tr><td>Drain sous canal (DC) — ${Eaux.NUCL[n]}</td>${[0, 1, 2, 3].map(i => cellT('DC', i, n)).join('')}<td class="n">${n === 'H3' ? fN(R.dc.bql, 0) + (R.dc.bqlSansVolume ? '*' : '') : Eaux.fmtVI(R.dc.nucl[n].moy, 2)}</td></tr>`).join('');
  const puis = ['P1', 'P2', 'P3'].map(c => `<tr><td>${esc((Data.point(c) || {}).libelle || c)}</td>${[0, 1, 2, 3].map(i => cellT(c, i)).join('')}<td class="n">${fN(R.puisards[c].moy, 0)}</td></tr>`).join('');
  const isis = R.isis.pts.map(p => `<tr><td>${esc(p.libelle)}</td>${[0, 1, 2, 3].map(i => cellT(p.code, i)).join('')}<td class="n">${fN(p.vol, 2)}</td><td class="n">${fN(p.moy, 0)}</td><td class="n">${fS(p.bq)}</td></tr>`).join('');
  const zones = Object.entries(Eaux.ZONES).filter(([z]) => R.barb.pts.some(p => p.zone === z));
  const barb = zones.map(([z, lz]) => `<tr class="grp"><td colspan="6">Zone ${lz}</td></tr>` + R.barb.pts.filter(p => p.zone === z).map(p => `<tr><td>${esc(p.code)}</td>${[0, 1, 2, 3].map(i => cellT(p.code, i)).join('')}<td class="n">${fN(p.moy, 1)}</td></tr>`).join('') +
    `<tr class="tot"><td>Moyenne de la zone (Bq/L)</td>${R.barb.zones[z].t.map(x => `<td class="n">${fN(x, 1)}</td>`).join('')}<td class="n">${fN(R.barb.zones[z].moy, 1)}</td></tr>`).join('');
  const ext = Object.values(R.ext).map(p => `<tr><td>${esc((Data.point(p.code) || {}).libelle || p.code)}</td>${[0, 1, 2, 3].map(i => cellT(p.code, i)).join('')}<td class="n">${fN(p.moy, 1)}</td></tr>`).join('');
  pane.innerHTML = `<p class="muted small">Résultats du LARP en Bq/m3, comme dans les rapports et le classeur (activité volumique en Bq/L sous chaque valeur). Saisir « &lt; 96,02 » pour une valeur inférieure au seuil de décision. Les fichiers Trimestriel du LARP remplissent ces tableaux automatiquement (Imports → Résultats LARP).</p>
    <div class="card"><h3>Enceinte du réacteur OSIRIS (T - WS)</h3><div class="tbl-wrap"><table class="t saisie">${tete('<th class="n">Volume (L)</th><th class="n">Activité (Bq)</th><th class="n">Bq/L</th>')}<tbody>${ws}</tbody></table></div></div>
    <div class="card"><h3>Sous le réacteur OSIRIS : drain sous canal et puisards (DC-Puisard)</h3><div class="tbl-wrap"><table class="t saisie">${tete('<th class="n">Moyenne annuelle (Bq/L)</th>')}<tbody>${dcN}
      <tr class="deriv"><td>DC : volume (m3) / activité (Bq)</td>${R.dc.t.map(x => `<td class="n">${fN(x.vol, 2)} / ${fS(x.bq)}</td>`).join('')}<td class="n">${fN(R.dc.vol, 2)} / ${fS(R.dc.bq)}</td></tr>${puis}
      <tr class="deriv"><td>Vide annulaire (P1+P2+P3) : volume / activité</td>${R.osiris.volT.map(x => `<td class="n">${fN(x, 2)}</td>`).join('')}<td class="n">${fN(R.osiris.vol, 1)} m3 / ${fS(R.osiris.bq)} Bq</td></tr></tbody></table></div>
      ${R.dc.bqlSansVolume ? '<p class="small muted">* Sans volume relevé : moyenne simple des trimestres.</p>' : ''}</div>
    <div class="card"><h3>Sous le réacteur ISIS (T - N1 N2 C3 LE)</h3><div class="tbl-wrap"><table class="t saisie">${tete('<th class="n">Volume (m3)</th><th class="n">Moyenne (Bq/L)</th><th class="n">Activité (Bq)</th>')}<tbody>${isis}
      <tr class="tot"><td>Moyenne = global ISIS (Bq/L)</td>${R.isis.moyT.map(x => `<td class="n">${fN(x, 1)}</td>`).join('')}<td class="n">${fN(R.isis.vol, 2)}</td><td class="n">${fN(R.isis.moy, 1)}</td><td class="n">${fS(R.isis.bq)}</td></tr></tbody></table></div></div>
    <div class="card"><h3>Barbacanes (T - Barbacanes)</h3><div class="tbl-wrap"><table class="t saisie">${tete('<th class="n">Moyenne (Bq/L)</th>')}<tbody>${barb}
      <tr class="tot"><td>Toutes zones : min / max / moyenne (Bq/L)</td><td colspan="4" class="n">${fN(R.barb.min, 1)} / ${fN(R.barb.max, 1)}</td><td class="n">${fN(R.barb.moy, 1)}</td></tr></tbody></table></div></div>
    <div class="card"><h3>Extérieur : regards du drain -4 m et puits à sable (T - RA RB RC RD RE)</h3><div class="tbl-wrap"><table class="t saisie">${tete('<th class="n">Moyenne (Bq/L)</th>')}<tbody>${ext}
      <tr class="tot"><td>RA et RE : moyenne (Bq/L)</td><td colspan="4"></td><td class="n">${fN(R.regards.moy, 1)}</td></tr><tr class="tot"><td>Puits à sable : moyenne (Bq/L)</td><td colspan="4"></td><td class="n">${fN(R.pf.moy, 1)}</td></tr></tbody></table></div></div>`;
}

/* ---------- H - VA PI : prélèvements hebdomadaires ---------- */
function ongletHebdo(pane, N, peindre) {
  const R = Data.calc(N), I = Data.index(N), d = Data.cache.get(N);
  const NU = ['H3', 'A', 'B', 'CO60', 'CS137'];
  const dateSem = s => { const per = Eaux.periodeS(s); const m = d.mesures.find(x => x.periode === per && (x.point === 'VA' || x.point === 'PI') && x.date); return m ? m.date : Saisie.datesSem[N + '|' + per] || ''; };
  const lignes = []; for (let s = 1; s <= 53; s++) {
    const per = Eaux.periodeS(s);
    lignes.push(`<tr><td class="n">${s}</td><td><input type="date" data-k="date|${per}" value="${esc(dateSem(s))}"></td>${['VA', 'PI'].map(c => NU.map(n => `<td>${champM(I, c, per, n, 'bqm3', 'style="width:84px"')}</td>`).join('')).join('')}</tr>`);
  }
  const moyL = c => NU.map(n => `<td class="n">${Eaux.fmtVI(R.hebdo[c][n], n === 'H3' ? 1 : 3)}</td>`).join('');
  pane.innerHTML = `<div class="card"><h3>Eaux du jeudi recueillies au VA / PI par le SPRE en ${N}</h3>
    <p class="muted small" style="margin-top:0">Valeurs en Bq/m3 (« &lt; » : inférieur au seuil de décision). Ligne = semaine du prélèvement (semaine ISO ; fin décembre en semaine 53, début janvier en semaine 1). Les fichiers « Puisards » du LARP remplissent ce tableau automatiquement.</p>
    <div class="tbl-wrap" style="max-height:62vh"><table class="t saisie hebdo"><thead><tr><th rowspan="2">Sem.</th><th rowspan="2">Date</th><th colspan="5">VA (vide annulaire)</th><th colspan="5">PI (global ISIS)</th></tr>
      <tr>${['VA', 'PI'].map(() => NU.map(n => `<th>${Eaux.NUCL[n]}</th>`).join('')).join('')}</tr></thead>
      <tbody>${lignes.join('')}</tbody><tfoot><tr class="tot"><td colspan="2">Moyenne ${N} (Bq/L)</td>${moyL('VA')}${moyL('PI')}</tr></tfoot></table></div>
    <div class="kv" style="margin-top:10px"><span>VA ³H min / max (Bq/L)</span><span>${fN(R.hebdo.VA.H3.min, 1)} / ${fN(R.hebdo.VA.H3.max, 1)}</span><span>PI ³H min / max (Bq/L)</span><span>${fN(R.hebdo.PI.H3.min, 1)} / ${fN(R.hebdo.PI.H3.max, 1)}</span></div></div>`;
  pane._onK = async e => {
    const k = e.target.dataset.k; if (!k || !k.startsWith('date|')) return;
    const per = k.split('|')[1], dt = e.target.value;
    Saisie.datesSem[N + '|' + per] = dt;
    if (dt && (Eaux.semaine(dt) !== +per.slice(1) || +dt.slice(0, 4) !== N)) UI.toast(`Le ${Eaux.dateFr(dt)} est en semaine ${Eaux.semaine(dt)} : vérifier la ligne.`, 'bad', 5000);
    const l = d.mesures.filter(x => x.periode === per && (x.point === 'VA' || x.point === 'PI'));
    for (const m of l) await api.save('mesures', { id: m.id, date: dt || null }, { motif: 'date de prélèvement' });
    if (l.length) { Data.invalider(N); await Data.charger(N); peindre(); }
  };
}

/* ---------- Précipitations (ORPHÉE) et forage F42 : résultats mensuels en Bq/L ---------- */
function ongletExt(pane, N, peindre) {
  const R = Data.calc(N), I = Data.index(N);
  pane.innerHTML = `<div class="card"><h3>Précipitations et eaux souterraines ${N} (Bq/L)</h3>
    <p class="muted small" style="margin-top:0">Précipitations à ORPHÉE : mesure sur l'échantillon moyen mensuel ; forage F42 : échantillon ponctuel prélevé mensuellement (tableau 18 du rapport).</p>
    <div class="tbl-wrap"><table class="t saisie"><thead><tr><th>Mois</th><th>Précipitations (Bq/L)</th><th>Forage F42 (Bq/L)</th></tr></thead><tbody>
    ${Eaux.MOIS.map((m, i) => `<tr><td>${m}</td><td>${champM(I, 'PLUIE', Eaux.periodeM(i + 1), 'H3', 'bql')}</td><td>${champM(I, 'F42', Eaux.periodeM(i + 1), 'H3', 'bql')}</td></tr>`).join('')}
    <tr class="tot"><td>Moyenne (min – max)</td><td class="n">${fN(R.pluie.moy, 1)} (${fN(R.pluie.min, 0)} – ${fN(R.pluie.max, 0)})</td><td class="n">${fN(R.f42.moy, 1)} (${fN(R.f42.min, 0)} – ${fN(R.f42.max, 0)})</td></tr></tbody></table></div></div>`;
}
