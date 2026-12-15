/* Historiques sur 5 ans (tableaux récapitulatifs de l'ancien classeur et du rapport) : une ligne par série, une colonne par année.
   Origine de chaque valeur : corrigée à la main, publiée (rapport Word repris ou historique enregistré), calculée, reprise d'un classeur. */
'use strict';
const SRC = { manuel: ['Corrigée à la main', 'src-man'], publie: ['Publiée (rapport ou historique enregistré)', 'src-pub'], calcul: ['Calculée à partir des données de l\'année', 'src-cal'], repris: ['Reprise d\'un ancien classeur', 'src-rep'], derive: ['Déduite d\'autres séries (somme, min/max des mois…)', 'src-der'] };
App.route('recap', {
  title: 'Historiques sur 5 ans', sub: () => 'Séries annuelles du rapport — bilan ' + Data.annee,
  async render(v, p) {
    const N = Data.annee, nb = +p.nb || 5, ANS = []; for (let a = N - nb + 1; a <= N; a++) ANS.push(a);
    await Data.chargerPlage(N, nb);
    const ctx = Data.ctx(N);
    const cellule = (s, a, per = '') => {
      const o = Eaux.valeurSerie(s, a, ctx, per); if (!o) return `<td class="n vide" data-s="${s}" data-a="${a}" data-p="${per}">—</td>`;
      const sp = Eaux.SERIE[s] || {};
      return `<td class="n ${SRC[o.src][1]}" data-s="${s}" data-a="${a}" data-p="${per}" title="${esc(SRC[o.src][0])}${o.source ? ' — ' + esc(o.source) : ''}">${Eaux.supTxt(Eaux.fmtVI(o, sp.f === undefined ? 2 : sp.f))}</td>`;
    };
    v.innerHTML = `<div class="wrap"><div class="bar">${App.selAnnee()}<div class="seg" id="h-nb">${[5, 10].map(n => `<button data-n="${n}" class="${n === nb ? 'on' : ''}">${n} ans</button>`).join('')}</div><span class="sp"></span>
        <button class="btn" id="h-word">Reprendre un rapport Word…</button><button class="btn pri" id="h-fig">📌 Enregistrer ${N} dans l'historique</button></div>
      <div class="legende-src">${Object.values(SRC).map(([l, c]) => `<span class="${c}">${esc(l)}</span>`).join('')}<span class="muted small">Cliquer une valeur pour la détailler ou la corriger.</span></div>
      <div class="card"><div class="tbl-wrap" style="max-height:66vh"><table class="t recap"><thead><tr><th>Série</th><th>Unité</th>${ANS.map(a => `<th class="n">${a}</th>`).join('')}</tr></thead><tbody>
        ${Eaux.SERIES.map(s => `<tr><td>${esc(s.l)}</td><td>${esc(s.u)}</td>${ANS.map(a => cellule(s.id, a)).join('')}</tr>`).join('')}</tbody></table></div></div>
      <div class="card"><h3>Global ISIS : ³H moyen trimestriel (Bq/L)</h3><div class="tbl-wrap"><table class="t recap"><thead><tr><th>Année</th>${Eaux.TRIM.map(t => `<th class="n">${t}</th>`).join('')}</tr></thead><tbody>
        ${ANS.map(a => `<tr><td>${a}</td>${Eaux.TRIM.map(t => cellule('ISIS.h3.T', a, t)).join('')}</tr>`).join('')}</tbody></table></div></div>
      <div class="card"><h3>Valeurs mensuelles ${N} (Bq/L)</h3><div class="tbl-wrap"><table class="t recap"><thead><tr><th>Série</th>${Eaux.MOIS.map(m => `<th class="n">${m.slice(0, 4)}.</th>`).join('')}</tr></thead><tbody>
        ${['HDC.mois', 'CAP.mois'].map(s => `<tr><td>${esc(Eaux.SERIES_P[s].l)}</td>${Eaux.MOIS.map((m, i) => cellule(s, N, Eaux.periodeM(i + 1))).join('')}</tr>`).join('')}</tbody></table></div></div></div>`;
    App.lierAnnee(v);
    $$('#h-nb button', v).forEach(b => b.onclick = () => { App.setParams({ nb: +b.dataset.n }); App.render(); });
    $('#h-word', v).onclick = () => App.go('imports', { tab: 'bilans' });
    $('#h-fig', v).onclick = async () => { await figerAnnee(N); App.render(); };
    v.querySelector('.card').onclick = e => { const td = e.target.closest('td[data-s]'); if (td) detailSerie(td.dataset.s, +td.dataset.a, td.dataset.p || ''); };
    $$('.card', v).slice(1).forEach(c => c.onclick = e => { const td = e.target.closest('td[data-s]'); if (td) detailSerie(td.dataset.s, +td.dataset.a, td.dataset.p || ''); });
  }
});
async function detailSerie(id, an, per) {
  const s = Eaux.SERIE[id] || Eaux.SERIES_P[id] || { l: id, u: '' }, f = s.f === undefined ? 2 : s.f;
  const lr = Data.recap.filter(x => !x.deleted && x.serie === id && +x.annee === an && (x.periode || '') === per);
  const r = lr.find(x => !+x.manuel), rm = lr.find(x => +x.manuel);
  await Data.charger(an - 1); await Data.charger(an);
  const R = Data.calc(an);
  let calc = null;
  if (R && R.aDonnees) { const x = per ? Eaux.SERIES_P[id] && Eaux.SERIES_P[id].get(R, +per.slice(1)) : Eaux.SERIE[id] && Eaux.SERIE[id].get(R); calc = x === null || x === undefined ? null : typeof x === 'object' ? x : { v: x, inf: false }; }
  const ret = Eaux.valeurSerie(id, an, Data.ctx(an), per);
  const fv = o => o ? Eaux.supTxt(Eaux.fmtVI(o, f)) + ' ' + esc(s.u) : '—';
  const m = UI.modal({ title: `${s.l} — ${an}${per ? ' ' + per : ''}`, body: `<div class="kv">
      <span>Valeur retenue</span><span><b>${fv(ret)}</b> ${ret ? `<span class="${SRC[ret.src][1]}">${esc(SRC[ret.src][0])}</span>` : ''}</span>
      <span>Calculée (données ${an})</span><span>${fv(calc)}</span>
      <span>Historique enregistré</span><span>${r ? fv({ v: +r.valeur, inf: !!+r.inf }) + ' · ' + esc(r.source || '') : '—'}</span>
      <span>Correction à la main</span><span>${rm ? fv({ v: +rm.valeur, inf: !!+rm.inf }) + ' · ' + esc(rm.source || '') : '—'}</span></div>
    <div class="form" style="margin-top:14px"><div class="fld"><label for="hs-v">Correction (« &lt; » autorisé), prioritaire sur le calcul et les valeurs publiées</label><input id="hs-v" type="text" inputmode="decimal" data-kb="num" value="${rm ? esc(ecrireCellule({ v: +rm.valeur, inf: !!+rm.inf })) : ''}"></div></div>`,
    buttons: [...(r || rm ? [{ label: 'Historique', onClick: () => { UI.historique('recap', (rm || r).id, s.l + ' ' + an); return false; } }] : []), ...(rm ? [{ label: 'Retirer la correction', cls: 'danger', onClick: async () => { const motif = await UI.motif('Retirer la correction', `${esc(s.l)} ${an}`); if (!motif) return false; await api.remove('recap', rm.id, { motif }); await Data.recapRecharger(); App.render(); } }] : []), '|', { label: 'Annuler' },
      { label: 'Enregistrer la correction', cls: 'pri', onClick: async mm => {
        const x = lireCellule($('#hs-v', mm.body).value); if (!x) { UI.toast('Valeur attendue.', 'bad'); return false; }
        const motif = await UI.motif('Correction de l\'historique', `${esc(s.l)} ${an} : ${esc(Eaux.supTxt(Eaux.fmtVI(x, f)))} ${esc(s.u)}`); if (!motif) return false;
        await api.save('recap', { id: `${id}|${an}|${per}|M`, serie: id, annee: an, periode: per, valeur: x.v, inf: x.inf ? 1 : 0, manuel: 1, source: 'correction ' + App.droits.compte }, { motif });
        await Data.recapRecharger(); App.render();
      } }] });
  m.el.dataset.roOk = 1;
}
