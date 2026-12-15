/* Analyses : graphiques personnalisés, comparaisons entre années et entre points, calculs complémentaires du rapport
   Word (plages sur 5 ans, tendances, effet volume / activité, valeurs atypiques, points secs) et commentaires d'évolution.
   Les graphiques personnalisés sont partagés (paramètre « analyses » de la base). Exports Word et Excel sélectifs. */
'use strict';
const Analyses = {
  /* ---------- graphiques personnalisés ---------- */
  async lire() { const p = await api.getParam('analyses', null); return p && Array.isArray(p.graphiques) ? p : { graphiques: [] }; },
  async ecrire(p) { await api.setParam('analyses', p); },
  nouveau() { return { id: 'g' + Date.now().toString(36), titre: 'Nouveau graphique', type: 'ligne', mode: 'annuel', series: ['DC.h3'], nb: 5, point: 'DC', nucl: 'H3', per: 'T' }; },
  async donnees(def, N) {
    const nb = Math.max(1, Math.min(30, +def.nb || 5)), de = N - nb + 1;
    if (def.mode === 'detail') {
      await Data.chargerPlage(N, nb - 1);
      const pts = Eaux.serieDetail(an => (Data.cache.get(an) || {}).mesures || [], { point: def.point, nucl: def.nucl, de, a: N, per: def.per });
      const p = Data.point(def.point);
      return { titre: def.titre, type: def.type, unite: 'Bq/L', cats: pts.map(x => x.x), series: [{ nom: `${p ? p.libelle : def.point} — ${Eaux.NUCL[def.nucl] || def.nucl}`, ys: pts.map(x => x.y) }], infs: pts.map(x => x.inf) };
    }
    await Data.chargerPlage(N, Math.min(nb, 5));
    const ctx = Data.ctx(N), ans = []; for (let a = de; a <= N; a++) ans.push(a);
    const ids = (def.series || []).filter(id => Eaux.SERIE[id]);
    const unites = [...new Set(ids.map(id => Eaux.SERIE[id].u))];
    return { titre: def.titre, type: def.type, unite: unites.join(' / '), cats: ans.map(String), series: ids.map(id => ({ nom: Eaux.SERIE[id].l + ' (' + Eaux.SERIE[id].u + ')', ys: ans.map(a => { const o = Eaux.valeurSerie(id, a, ctx); return o ? o.v : null; }) })) };
  },
  tableauGraphique(d) {
    return { titre: d.titre, entetes: [['', ...d.cats]], lignes: d.series.map(s => [s.nom, ...s.ys.map(y => y === null || y === undefined ? '' : Eaux.fmtSci(y))]), notes: [] };
  },

  /* ---------- calculs ---------- */
  calculs(N) {
    const ctx = Data.ctx(N), R = Data.calc(N), Rp = Data.calc(N - 1), Rs = Data.calc(N + 1);
    return {
      N, ctx, R, Rp,
      comparaison: (ref) => Eaux.comparer(ctx, N, ref).filter(c => c.a || c.b),
      points: Eaux.comparerPoints(R, Rp),
      volumesDC: Eaux.volumesDC(R, Rs),
      plages: Eaux.SERIES.map(s => ({ s, p: Eaux.plage(ctx, s.id, N) })).filter(x => x.p && x.p.n >= 2),
      tendances: ['CAP.mois', 'HDC.mois'].map(id => Eaux.tendanceMensuelle(ctx, id, N)).filter(Boolean),
      effets: ['DC', 'OSIRIS', 'ISIS'].map(k => Eaux.effetVolume(ctx, N, k)).filter(Boolean),
      atypiques: Eaux.atypiques(R),
      secs: Eaux.sansPrelevement(R, Data.points),
      commentaires: Eaux.commentaires(ctx, R, Rp, Data.points)
    };
  },
  nb: (v, f = 2) => v === null || v === undefined || !isFinite(v) ? '' : Math.abs(v) >= 1e4 || (Math.abs(v) < 0.01 && v) ? Eaux.supTxt(Eaux.fmtSci(v)) : Eaux.fmtNb(v, f),
  pct: v => v === null || v === undefined || !isFinite(v) ? '' : (v > 0 ? '+' : v < 0 ? '−' : '') + Eaux.fmtDec(Math.abs(v) * 100, 1, true) + ' %',
  vi: (o, f) => o ? Eaux.supTxt(Eaux.fmtVI(o, f === undefined ? 2 : f)) : '',
  /* tableaux des calculs complémentaires (affichage, Word, Excel) */
  tableaux(C, ref) {
    const N = C.N, T = [];
    const cmp = C.comparaison(ref);
    T.push({ id: 'cmp', titre: `Comparaison ${N} / ${ref} (toutes les séries)`, entetes: [['Série', 'Unité', String(N), String(ref), 'Écart', 'Évolution', 'Facteur']], lignes: cmp.map(c => [c.l, c.u, this.vi(c.a, c.f), this.vi(c.b, c.f), c.ecart === null ? '' : this.nb(c.ecart, c.f), c.pct === null ? c.sens || '' : this.pct(c.pct), c.facteur === null ? '' : Eaux.fmtDec(c.facteur, 2)]), notes: ['Évolution = (N − référence) / référence ; facteur = N / référence. Valeurs « < » : comparaison non chiffrée.'] });
    T.push({ id: 'pts', titre: `Moyennes annuelles ³H point par point : ${N} / ${N - 1}`, entetes: [['Point', 'Groupe', String(N) + ' (Bq/L)', String(N - 1) + ' (Bq/L)', 'Évolution']], lignes: C.points.map(x => [x.code, x.groupe, this.nb(x.n, 1), this.nb(x.p, 1), this.pct(x.pct)]), notes: [] });
    T.push({ id: 'vdc', titre: `Drain sous canal ${N} : volumes relevés (fiches n°437) et volumes calculés aux lundis`, entetes: [['Trimestre', 'Relevé (m3)', 'Somme des lundis (m3)', 'Prélèvements', 'Écart']], lignes: C.volumesDC.map(x => [x.t, this.nb(x.releve, 2), this.nb(x.lundis, 2), String(x.n), this.pct(x.ecart)]), notes: ['Écart = (lundis − relevé) / relevé : un écart important signale un relevé ou un débit à vérifier.'] });
    T.push({ id: 'plg', titre: `Plages sur 5 ans (${N - 4} à ${N})`, entetes: [['Série', 'Unité', 'Minimum', 'Année', 'Maximum', 'Année', 'Moyenne', 'Années']], lignes: C.plages.map(({ s, p }) => [s.l, s.u, this.nb(p.min.v, s.f), String(p.min.annee), this.nb(p.max.v, s.f), String(p.max.annee), this.nb(p.moy, s.f), String(p.n)]), notes: [] });
    T.push({ id: 'tdc', titre: `Tendances mensuelles ${N} (moindres carrés)`, entetes: [['Série', 'Pente (Bq/L par mois)', 'Variation sur 12 mois', 'R²', 'Profil']], lignes: C.tendances.map(t => [Eaux.SERIE[t.serie] ? Eaux.SERIE[t.serie].l : t.serie, this.nb(t.pente, 1), this.pct(t.variationAnnuelle), Eaux.fmtDec(t.r2, 3, true), t.lineaire ? 'linéaire' : 'non linéaire']), notes: ['Profil linéaire si R² ≥ 0,9.'] });
    T.push({ id: 'eff', titre: `Variation de l'activité ³H entre ${N - 1} et ${N} : part du volume et de l'activité volumique`, entetes: [['Ensemble', 'Volume N-1 (m3)', 'Volume N (m3)', 'Bq/L N-1', 'Bq/L N', 'Variation (Bq)', 'Effet volume (Bq)', 'Effet activité (Bq)', 'Effet principal']], lignes: C.effets.map(e => [{ DC: 'Drain sous canal', OSIRIS: 'Vide annulaire (P1+P2+P3)', ISIS: 'ISIS' }[e.cle], this.nb(e.V0, 1), this.nb(e.V1, 1), this.nb(e.C0, 0), this.nb(e.C1, 0), this.nb(e.dA), this.nb(e.effetVolume), this.nb(e.effetActivite), e.dominant]), notes: ['Décomposition symétrique (Shapley) : effet volume = ΔV × (C0 + C1) / 2, effet activité = ΔC × (V0 + V1) / 2 ; leur somme est la variation totale.'] });
    T.push({ id: 'aty', titre: `Valeurs atypiques ${N} (≥ 5 fois ou ≤ 1/5 de la médiane des autres valeurs du point)`, entetes: [['Point', 'Période', 'Valeur (Bq/L)', 'Médiane des autres (Bq/L)', 'Rapport']], lignes: C.atypiques.map(a => [a.libelle, a.periode, this.nb(a.v, 1), this.nb(a.mediane, 1), Eaux.fmtDec(a.ratio, 2)]), notes: [] });
    T.push({ id: 'sec', titre: `Points sans prélèvement en ${N}`, entetes: [['Point', 'Groupe', 'Trimestres sans résultat', 'Sec toute l\'année']], lignes: C.secs.map(x => [x.code + ' — ' + x.libelle, x.groupe, x.manquants.join(', '), x.sec ? 'oui' : '']), notes: [] });
    return T;
  },

  /* valeurs des balises du modèle Word (en-têtes et pieds de page des exports mis en page comme le rapport) */
  async balisesModele(N) {
    try { const e = await api.modeleEtat(); return e.present ? Eaux.valeursBalises(e.balises, Data.ctx(N)) : {}; } catch (x) { return {}; }
  },
  /* ---------- export sélectif (Word / Excel) ---------- */
  async exporter(N, def = {}) {
    await Data.chargerPlage(N, 5);
    const perso = (await this.lire()).graphiques;
    const opts = [['tableaux', 'Tableaux du rapport (lettre, tableaux 1 à 20)', true], ['graphiques', 'Graphiques du rapport (1 à 9)', true], ['phrases', 'Phrases chiffrées', false], ['commentaires', 'Commentaires d\'évolution', true], ['calculs', 'Calculs complémentaires et comparaisons', true], ['perso', `Graphiques personnalisés (${perso.length})`, perso.length > 0]];
    const body = `<div class="exp-opts">${opts.map(([k, l, on]) => `<label><input type="checkbox" data-k="${k}" ${(def[k] ?? on) ? 'checked' : ''}> ${esc(l)}</label>`).join('')}</div>
      <div class="form" style="margin-top:10px"><label class="fld"><span class="lbl">Format</span><select id="ex-fmt" data-kb="none"><option value="docx">Document Word</option><option value="xlsx">Classeur Excel</option></select></label>
      <label class="fld" style="grid-column:1/-1;flex-direction:row;align-items:center;gap:8px"><input type="checkbox" id="ex-mep" checked> Word : mise en page du rapport (marges, largeur du texte, en-têtes et pieds de page du modèle, s'il existe)</label>
      <label class="fld"><span class="lbl">Année de comparaison</span><select id="ex-ref" data-kb="none">${[1, 2, 3, 4, 5].map(k => `<option value="${N - k}">${N - k}</option>`).join('')}</select></label></div>`;
    UI.modal({ title: `Exporter — bilan ${N}`, body, buttons: [{ label: 'Annuler' }, { label: 'Exporter', cls: 'pri', onClick: async (m) => {
      const o = {}; $$('[data-k]', m.body).forEach(c => { o[c.dataset.k] = c.checked; });
      if (!Object.values(o).some(Boolean)) { UI.toast('Cochez au moins un élément.', 'bad'); return false; }
      o.miseEnPage = $('#ex-mep', m.body).checked;
      try { await this.produire(N, o, $('#ex-fmt', m.body).value, +$('#ex-ref', m.body).value, perso); } catch (e) { UI.toast('Export impossible : ' + UI.errMsg(e), 'bad', 6000); }
    } }] });
  },
  async produire(N, o, fmt, ref, perso) {
    const rap = Eaux.rapport(Data.ctx(N)), C = this.calculs(N);
    const libT = id => id === 'C1' ? 'Lettre — tableau 1' : id === 'C2' ? 'Lettre — tableau 2' : 'Tableau ' + id.slice(1);
    const persoD = o.perso ? await Promise.all(perso.map(g => this.donnees(g, N))) : [];
    const nom = `Bilan_des_eaux_${N}_export`;
    if (fmt === 'xlsx') {
      const sh = [], ligne = t => [[t.titre], [], ...t.entetes.map(r => r.map(Eaux.supTxt)), ...t.lignes.map(r => r.map(Eaux.supTxt)), [], ...(t.notes || []).map(n => [n])];
      if (o.commentaires) sh.push({ name: 'Commentaires', rows: [['Type', 'Commentaire'], ...C.commentaires.map(c => [c.type, c.texte])], cols: [14, 160] });
      if (o.phrases) sh.push({ name: 'Phrases', rows: rap.textes.map(t => [t]), cols: [160] });
      if (o.tableaux) rap.tableaux.forEach(t => sh.push({ name: libT(t.id).replace(/[—:]/g, '-').slice(0, 31), rows: ligne(Object.assign({}, t, { titre: libT(t.id) + ' : ' + t.titre })), cols: [44, 18, 14, 14, 14, 14, 14, 40] }));
      if (o.graphiques) rap.graphiques.forEach(g => sh.push({ name: ('Graphique ' + g.id.slice(1)).slice(0, 31), rows: [[g.titre], [], ['', g.unite || ''], ...g.points.map(p => [p.x, p.y])], cols: [20, 16] }));
      if (o.calculs) this.tableaux(C, ref).forEach(t => sh.push({ name: ('Calc ' + t.id + ' ' + t.titre).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31), rows: ligne(t), cols: [44, 16, 16, 16, 16, 16, 16, 16, 16] }));
      persoD.forEach((d, i) => sh.push({ name: ('Perso ' + (i + 1) + ' ' + d.titre).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31), rows: [[d.titre], [], ['', ...d.cats], ...d.series.map(s => [s.nom, ...s.ys])], cols: [50, ...d.cats.map(() => 12)] }));
      const f = await api.writeExcel(nom + '.xlsx', sh); if (f) UI.toast('Classeur enregistré.', 'ok');
      return;
    }
    const blocs = [], tab = (t, titre) => [{ t: 'legende', texte: titre }, { t: 'tableau', tableau: t }, ...(t.notes || []).map(n => ({ t: 'note', texte: n }))];
    if (o.commentaires) { blocs.push({ t: 'h1', texte: `Commentaires d'évolution ${N}` }); for (const c of C.commentaires) blocs.push({ t: 'p', texte: c.texte }); }
    if (o.phrases) { blocs.push({ t: 'h1', texte: 'Phrases chiffrées' }, ...rap.textes.map(x => ({ t: 'p', texte: x }))); }
    if (o.tableaux) { blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Tableaux du rapport' }); rap.tableaux.forEach(t => blocs.push(...tab(t, (t.id[0] === 'T' ? libT(t.id) + ' : ' : '') + t.titre))); }
    if (o.graphiques) { blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Graphiques du rapport' }); for (const g of rap.graphiques) blocs.push({ t: 'image', png: await Graph.png(Graph.svg(g), 900, 420), w: 900, h: 420 }, { t: 'legendeFig', texte: 'Graphique ' + g.id.slice(1) + ' : ' + g.titre }); }
    if (o.calculs) { blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Calculs complémentaires et comparaisons' }); this.tableaux(C, ref).forEach(t => { if (t.lignes.length) blocs.push(...tab(t, t.titre)); }); }
    if (persoD.length) { blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Graphiques personnalisés' }); for (const d of persoD) blocs.push({ t: 'image', png: await Graph.png(Graph.multi(d), 900, 420), w: 900, h: 420 }, { t: 'legendeFig', texte: d.titre }); }
    const r = await api.rapportDocx(nom + '.docx', { titre: `Bilan de la surveillance des venues d'eaux dans la zone d'OSIRIS – Année ${N}`, sousTitre: `Export du ${new Date().toLocaleDateString('fr-FR')} (Bilan des eaux ${App.version})`, blocs, balises: await this.balisesModele(N), miseEnPage: o.miseEnPage !== false });
    if (r && r.ok) { UI.toast('Document Word enregistré.', 'ok'); api.openPath(r.chemin).catch(() => {}); }
  }
};

function htmlT(t) {
  if (!t.lignes.length) return '<div class="empty">Aucun élément.</div>';
  return `<div class="tbl-wrap"><table class="t rap"><thead>${t.entetes.map(r => `<tr>${r.map(c => `<th>${esc(c)}</th>`).join('')}</tr>`).join('')}</thead><tbody>${t.lignes.map(r => `<tr>${r.map((c, j) => `<td class="${j === 0 ? 'lib' : 'n'}${/^\+/.test(c) ? ' up' : /^−/.test(c) ? ' down' : ''}">${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>${(t.notes || []).map(n => `<div class="small muted">${esc(n)}</div>`).join('')}`;
}

async function editerGraphique(def, apres) {
  const pts = Data.points.filter(p => p.actif !== 0 && p.actif !== false);
  const body = `<div class="an-ed"><div class="form">
      <label class="fld" style="grid-column:1/-1"><span class="lbl">Titre</span><input id="g-t" value="${esc(def.titre)}"></label>
      <label class="fld"><span class="lbl">Type</span><select id="g-ty" data-kb="none"><option value="ligne">Courbe</option><option value="barres">Histogramme</option></select></label>
      <label class="fld"><span class="lbl">Données</span><select id="g-m" data-kb="none"><option value="annuel">Séries annuelles (historiques)</option><option value="detail">Résultats d'un point (trimestre, mois, semaine)</option></select></label>
      <label class="fld"><span class="lbl">Nombre d'années (jusqu'au bilan affiché)</span><input id="g-nb" type="number" min="1" max="30" value="${+def.nb || 5}"></label></div>
    <div id="g-an" style="margin-top:10px"><div class="small muted">Séries (4 au plus ; mêmes unités de préférence)</div><input id="g-f" placeholder="Filtrer les séries…" style="margin:6px 0;width:100%">
      <div class="an-series">${Eaux.SERIES.map(s => `<label data-l="${esc(UI.norm(s.l + ' ' + s.id))}" class="${(def.series || []).includes(s.id) ? 'on' : ''}"><input type="checkbox" value="${s.id}" ${(def.series || []).includes(s.id) ? 'checked' : ''}> ${esc(s.l)} <span class="muted">(${esc(s.u)})</span></label>`).join('')}</div></div>
    <div id="g-de" class="form" style="margin-top:10px">
      <label class="fld"><span class="lbl">Point</span><select id="g-p" data-kb="none">${pts.map(p => `<option value="${esc(p.code)}" ${p.code === def.point ? 'selected' : ''}>${esc(p.code + ' — ' + p.libelle)}</option>`).join('')}</select></label>
      <label class="fld"><span class="lbl">Radionucléide</span><select id="g-n" data-kb="none">${Object.entries(Eaux.NUCL).map(([k, l]) => `<option value="${k}" ${k === def.nucl ? 'selected' : ''}>${l}</option>`).join('')}</select></label>
      <label class="fld"><span class="lbl">Période</span><select id="g-per" data-kb="none"><option value="T">Trimestre</option><option value="M">Mois</option><option value="S">Semaine</option></select></label></div></div>`;
  const m = UI.modal({ title: 'Graphique personnalisé', wide: true, body, buttons: [{ label: 'Annuler' }, { label: 'Enregistrer', cls: 'pri', onClick: async (m) => {
    const b = m.body, series = $$('.an-series input:checked', b).map(c => c.value);
    const d = Object.assign({}, def, { titre: $('#g-t', b).value.trim() || 'Graphique', type: $('#g-ty', b).value, mode: $('#g-m', b).value, nb: Math.max(1, Math.min(30, +$('#g-nb', b).value || 5)), series, point: $('#g-p', b).value, nucl: $('#g-n', b).value, per: $('#g-per', b).value });
    if (d.mode === 'annuel' && !series.length) { UI.toast('Choisissez au moins une série.', 'bad'); return false; }
    if (series.length > 4) { UI.toast('4 séries au plus.', 'bad'); return false; }
    await apres(d);
  } }] }).body;
  $('#g-ty', m).value = def.type; $('#g-m', m).value = def.mode; $('#g-per', m).value = def.per || 'T';
  const maj = () => { const det = $('#g-m', m).value === 'detail'; $('#g-an', m).style.display = det ? 'none' : ''; $('#g-de', m).style.display = det ? '' : 'none'; };
  $('#g-m', m).onchange = maj; maj();
  $('#g-f', m).oninput = e => { const q = UI.norm(e.target.value); $$('.an-series label', m).forEach(l => { l.style.display = !q || l.dataset.l.includes(q) ? '' : 'none'; }); };
  $$('.an-series input', m).forEach(c => c.onchange = () => c.parentElement.classList.toggle('on', c.checked));
}

App.route('analyses', {
  title: 'Analyses', sub: () => `Graphiques personnalisés, comparaisons et calculs complémentaires – bilan ${Data.annee}`,
  async render(v, p) {
    const N = Data.annee;
    const tabs = [['graphiques', 'Graphiques personnalisés'], ['comparaisons', 'Comparaisons'], ['calculs', 'Calculs complémentaires'], ['commentaires', 'Commentaires d\'évolution']];
    const tab = tabs.some(([k]) => k === p.tab) ? p.tab : 'graphiques';
    if (tab !== p.tab) App.setParams({ tab });
    v.innerHTML = `<div class="wrap"><div class="bar">${App.selAnnee()}<span class="sp"></span><button class="btn pri" id="a-exp">Exporter…</button></div>
      <div class="tabs">${tabs.map(([k, l]) => `<button data-t="${k}" data-ro-ok="1" class="${k === tab ? 'on' : ''}">${l}</button>`).join('')}</div><div id="pane"><div class="empty">Calcul…</div></div></div>`;
    App.lierAnnee(v);
    $$('.tabs button', v).forEach(b => b.onclick = () => { App.setParams({ tab: b.dataset.t }); App.render(); });
    $('#a-exp', v).onclick = () => Analyses.exporter(N, tab === 'graphiques' ? { tableaux: false, graphiques: false, perso: true } : { tableaux: false, graphiques: false });
    await Data.chargerPlage(N, 5); await Data.charger(N + 1);
    const pane = $('#pane', v);
    if (tab === 'graphiques') return paneGraphiques(pane, N);
    const C = Analyses.calculs(N);
    if (tab === 'comparaisons') {
      const ref = +(p.ref || N - 1), T = Analyses.tableaux(C, ref);
      pane.innerHTML = `<div class="bar"><label class="an-sel">Comparer ${N} à <select id="a-ref" data-kb="none">${[1, 2, 3, 4, 5, 10].map(k => `<option value="${N - k}" ${N - k === ref ? 'selected' : ''}>${N - k}</option>`).join('')}</select></label></div>
        ${['cmp', 'pts', 'vdc'].map(id => { const t = T.find(x => x.id === id); return `<div class="card"><h3>${esc(t.titre)}</h3>${htmlT(t)}</div>`; }).join('')}`;
      $('#a-ref', pane).onchange = e => { App.setParams({ tab, ref: +e.target.value }); App.render(); };
    } else if (tab === 'calculs') {
      const T = Analyses.tableaux(C, N - 1);
      pane.innerHTML = ['plg', 'tdc', 'eff', 'aty', 'sec'].map(id => { const t = T.find(x => x.id === id); return `<div class="card"><h3>${esc(t.titre)}</h3>${htmlT(t)}</div>`; }).join('') +
        `<div class="small muted">Détail des formules : Aide › Calculs et comparaisons.</div>`;
    } else {
      pane.innerHTML = `<div class="card"><h3>Commentaires d'évolution ${N} <button class="btn sm" id="a-cp" style="float:right">Copier</button></h3>${C.commentaires.length ? `<ul class="comm">${C.commentaires.map(c => `<li><span class="ty">${esc(c.type)}</span>${esc(c.texte)}</li>`).join('')}</ul>` : '<div class="empty">Aucune donnée.</div>'}</div>`;
      const cp = $('#a-cp', pane); if (cp) cp.onclick = async () => { try { await navigator.clipboard.writeText(C.commentaires.map(c => c.texte).join('\n')); UI.toast('Commentaires copiés.', 'ok'); } catch (e) { UI.toast('Copie impossible.', 'bad'); } };
    }
  }
});

async function paneGraphiques(pane, N) {
  const conf = await Analyses.lire();
  const enreg = async () => { await Analyses.ecrire(conf); App.render(); };
  const ds = await Promise.all(conf.graphiques.map(g => Analyses.donnees(g, N)));
  pane.innerHTML = `<div class="bar"><span class="small muted">Graphiques partagés entre les postes ; ils suivent l'année du bilan affichée.</span><span class="sp"></span><button class="btn pri" id="g-new">+ Nouveau graphique</button></div>
    ${conf.graphiques.length ? `<div class="an-grid">${conf.graphiques.map((g, i) => `<div class="card graph">${Graph.multi(ds[i])}<div class="bar" style="margin-top:6px"><span class="small muted">${g.mode === 'detail' ? 'Résultats ' + esc(g.point) + ' ' + (Eaux.NUCL[g.nucl] || '') : ds[i].series.length + ' série(s)'} — ${g.nb} an(s)</span><span class="sp"></span>
      <button class="btn sm" data-tab="${i}">Valeurs</button><button class="btn sm" data-ed="${i}">Modifier</button><button class="btn sm" data-dup="${i}">Dupliquer</button><button class="btn sm danger" data-del="${i}">Supprimer</button></div></div>`).join('')}</div>`
      : '<div class="empty">Aucun graphique personnalisé. « + Nouveau graphique » : choisissez des séries des historiques (par exemple ³H du drain sous canal et des capacités) ou les résultats d\'un point.</div>'}`;
  $('#g-new', pane).onclick = () => editerGraphique(Analyses.nouveau(), async d => { conf.graphiques.push(d); await enreg(); });
  $$('[data-ed]', pane).forEach(b => b.onclick = () => editerGraphique(conf.graphiques[+b.dataset.ed], async d => { conf.graphiques[+b.dataset.ed] = d; await enreg(); }));
  $$('[data-dup]', pane).forEach(b => b.onclick = async () => { const g = Object.assign({}, conf.graphiques[+b.dataset.dup], { id: 'g' + Date.now().toString(36) }); g.titre += ' (copie)'; conf.graphiques.splice(+b.dataset.dup + 1, 0, g); await enreg(); });
  $$('[data-del]', pane).forEach(b => b.onclick = async () => { if (!await UI.confirm(`Supprimer le graphique « ${esc(conf.graphiques[+b.dataset.del].titre)} » ?`, { ok: 'Supprimer', danger: true })) return; conf.graphiques.splice(+b.dataset.del, 1); await enreg(); });
  $$('[data-tab]', pane).forEach(b => b.onclick = () => UI.info(ds[+b.dataset.tab].titre, htmlT(Analyses.tableauGraphique(ds[+b.dataset.tab]))));
}
