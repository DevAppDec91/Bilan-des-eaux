/* Rapport annuel : éléments du rapport Word « INB 40 Bilan des eaux AAAA » calculés à partir des données
   (tableaux de la lettre de couverture, tableaux 1 à 20, graphiques 1 à 9, phrases chiffrées) ; exports Word, Excel, PDF */
'use strict';
const supHtml = s => esc(s).replace(/\^(-?\d+)/g, '<sup>$1</sup>');
const libTableau = id => id === 'C1' ? 'Lettre — tableau 1' : id === 'C2' ? 'Lettre — tableau 2' : 'Tableau ' + id.slice(1);
const libGraphique = id => 'Graphique ' + id.slice(1);
function htmlTableau(t) {
  const fus = new Map(); for (const [a, b] of t.fusion || []) { fus.set(a, b - a + 1); for (let i = a + 1; i <= b; i++) fus.set(i, 0); }
  const span = new Map((t.spans || []).map(([i, j, n]) => [i + '|' + j, n]));
  return `<div class="tbl-wrap"><table class="t rap"><thead>${t.entetes.map(r => `<tr>${r.map(c => `<th>${supHtml(c)}</th>`).join('')}</tr>`).join('')}</thead><tbody>${t.lignes.map((r, i) =>
    `<tr>${r.map((c, j) => j === 0 && fus.has(i) ? (fus.get(i) ? `<td rowspan="${fus.get(i)}" class="lib">${supHtml(c)}</td>` : '') : span.has(i + '|' + j) ? `<td colspan="${span.get(i + '|' + j)}" class="center">${supHtml(c)}</td>` : `<td class="${j === 0 || (j === 1 && t.lignes.some(l => /[a-z]{4}/i.test(l[1] || '') && !/:/.test(l[1] || ''))) ? 'lib' : 'n'}">${supHtml(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>${t.notes.map(n => `<div class="small muted">${esc(n)}</div>`).join('')}`;
}
async function figerAnnee(N) {
  await Data.chargerPlage(N, 1);
  const R = Data.calc(N), vals = Eaux.valeursAFiger(R);
  if (!vals.length) return UI.toast(`Aucune valeur calculée pour ${N}.`, 'bad');
  if (!await UI.confirm(`Enregistrer dans l'historique les ${vals.length} valeurs calculées du bilan ${N} ?<br><span class="small muted">Elles deviennent les valeurs publiées de ${N} pour les rapports suivants (colonnes N-1 à N-4), comme le bouton « Mise à jour graphiques » de l'ancien classeur. Les corrections manuelles ne sont pas remplacées. À refaire si les données de ${N} changent.</span>`, { ok: 'Enregistrer' })) return;
  const c = await api.lotEcrire({ recap: vals }, { mode: 'remplacer', source: `historique ${N} (calcul du ${new Date().toLocaleDateString('fr-FR')})`, motif: 'historique ' + N });
  await Data.recapRecharger();
  UI.toast(`Historique ${N} : ${c.crees} valeur(s) créée(s), ${c.modifies} mise(s) à jour, ${c.gardes} correction(s) manuelle(s) conservée(s).`, 'ok', 6000);
}

App.route('rapport', {
  title: 'Rapport annuel', sub: () => `Bilan de la surveillance des venues d'eaux dans la zone d'OSIRIS – Année ${Data.annee}`,
  async render(v) {
    const N = Data.annee;
    await Data.chargerPlage(N, 5);
    const rap = Eaux.rapport(Data.ctx(N));
    v.innerHTML = `<div class="wrap">
      <div class="bar">${App.selAnnee()}<span class="sp"></span><button class="btn" id="r-fig" title="Enregistrer les valeurs calculées de l'année dans l'historique">📌 Enregistrer ${N} dans l'historique</button><button class="btn" id="r-xls">Excel</button><button class="btn" id="r-pdf">PDF</button><button class="btn pri" id="r-docx">Document Word</button></div>
      <ul class="alerts"><li>Colonnes ${N - 4} à ${N - 1} : valeurs publiées (rapports Word repris ou historique enregistré), à défaut calculées à partir des données de l'année ou reprises des anciens classeurs. Détail et corrections : écran <a href="#" id="r-recap">Historiques sur 5 ans</a>.</li></ul>
      <div class="card"><h3>Phrases chiffrées ${N}</h3>${rap.textes.length ? `<ul class="phrases">${rap.textes.map(t => `<li>${esc(t)}</li>`).join('')}</ul>` : '<div class="empty">Aucune donnée pour ' + N + '.</div>'}</div>
      <h2 class="sec">Tableaux</h2>
      ${rap.tableaux.map(t => `<div class="card"><h3>${libTableau(t.id)} : ${esc(t.titre)}</h3>${htmlTableau(t)}</div>`).join('')}
      <h2 class="sec">Graphiques</h2>
      <div class="graphs">${rap.graphiques.map(g => `<div class="card graph">${Graph.svg(g)}<div class="small muted center">${libGraphique(g.id)} : ${esc(g.titre)}</div></div>`).join('')}</div></div>`;
    App.lierAnnee(v);
    $('#r-recap', v).onclick = e => { e.preventDefault(); App.go('recap'); };
    $('#r-fig', v).onclick = async () => { await figerAnnee(N); App.render(); };
    $('#r-pdf', v).onclick = () => UI.pdf(`<h1>Bilan des eaux ${N} — tableaux et graphiques</h1>${rap.tableaux.map(t => `<h3>${libTableau(t.id)} : ${esc(t.titre)}</h3>${htmlTableau(t)}`).join('')}${rap.graphiques.map(g => `<div class="pgraph">${Graph.svg(g)}<div class="small center">${libGraphique(g.id)} : ${esc(g.titre)}</div></div>`).join('')}`, `Bilan_des_eaux_${N}_tableaux.pdf`);
    $('#r-xls', v).onclick = async () => {
      const sheets = rap.tableaux.map(t => ({ name: libTableau(t.id).replace(/[—:]/g, '-').slice(0, 31), rows: [[libTableau(t.id) + ' : ' + t.titre], [], ...t.entetes.map(r => r.map(Eaux.supTxt)), ...t.lignes.map(r => r.map(Eaux.supTxt)), [], ...t.notes.map(n => [n])], cols: [44, 18, 14, 14, 14, 14, 14, 40] }));
      sheets.unshift({ name: 'Historiques', rows: [['Série', 'Unité', ...rap.ans.map(String)], ...Eaux.SERIES.map(s => [s.l, s.u, ...rap.ans.map(a => { const o = Eaux.valeurSerie(s.id, a, Data.ctx(N)); return o ? (o.inf ? '< ' + o.v : o.v) : ''; })])], cols: [60, 8, 14, 14, 14, 14, 14] });
      sheets.unshift({ name: 'Phrases', rows: rap.textes.map(t => [t]), cols: [160] });
      const f = await api.writeExcel(`Bilan_des_eaux_${N}_tableaux.xlsx`, sheets); if (f) UI.toast('Classeur enregistré.', 'ok');
    };
    $('#r-docx', v).onclick = async () => {
      const b = $('#r-docx', v); b.disabled = true; b.textContent = 'Préparation…';
      try {
        const blocs = [{ t: 'h1', texte: 'Lettre de couverture' }];
        const tab = t => [{ t: 'legende', texte: (t.id[0] === 'T' ? libTableau(t.id) + ' : ' : '') + t.titre }, { t: 'tableau', tableau: t }, ...t.notes.map(n => ({ t: 'note', texte: n }))];
        rap.tableaux.filter(t => t.id[0] === 'C').forEach(t => blocs.push(...tab(t)));
        blocs.push({ t: 'h1', texte: 'Phrases chiffrées' }, ...rap.textes.map(x => ({ t: 'p', texte: x })));
        blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Tableaux' });
        rap.tableaux.filter(t => t.id[0] === 'T').forEach(t => blocs.push(...tab(t)));
        blocs.push({ t: 'saut' }, { t: 'h1', texte: 'Graphiques' });
        for (const g of rap.graphiques) blocs.push({ t: 'image', png: await Graph.png(Graph.svg(g), 900, 420), w: 900, h: 420 }, { t: 'legendeFig', texte: libGraphique(g.id) + ' : ' + g.titre });
        const r = await api.rapportDocx(`Bilan_des_eaux_${N}_tableaux_graphiques.docx`, { titre: `Bilan de la surveillance des venues d'eaux dans la zone d'OSIRIS – Année ${N}`, sousTitre: `Tableaux, graphiques et phrases chiffrées — généré le ${new Date().toLocaleDateString('fr-FR')} (Bilan des eaux ${App.version})`, blocs });
        if (r && r.ok) { UI.toast('Document Word enregistré.', 'ok'); api.openPath(r.chemin).catch(() => {}); }
      } catch (e) { UI.toast('Document Word impossible : ' + UI.errMsg(e), 'bad', 6000); }
      finally { b.disabled = false; b.textContent = 'Document Word'; }
    };
  }
});
