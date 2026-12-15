/* Données du bilan côté interface : année affichée, cache par année (mesures, volumes, H - DC, bilan),
   référentiel des points, historiques ; calculs mémorisés (module partagé Eaux) */
'use strict';
const Data = {
  annee: null, points: [], recap: [], bilans: [], cache: new Map(), calcs: new Map(),

  defaut() { const d = new Date(); return d.getMonth() < 3 ? d.getFullYear() - 1 : d.getFullYear(); },
  async init() {
    await this.recharger();
    const a = +App.config.annee;
    this.annee = a >= 2000 && a <= 2100 ? a : this.defaut();
  },
  async recharger() {
    const [points, recap, bilans, pb] = await Promise.all([api.list('points'), api.list('recap'), api.list('bilans'), api.getParam('bilan_params', {})]);
    if (pb && Eaux.num(pb.stable) !== null) Eaux.SEUIL.stable = Eaux.num(pb.stable) / 100;
    this.points = points.sort((a, b) => (+a.ordre || 0) - (+b.ordre || 0));
    this.recap = recap; this.bilans = bilans;
    for (const a of this.cache.keys()) this.gen.set(a, (this.gen.get(a) || 0) + 1);
    this.cache.clear(); this.calcs.clear();
  },
  async choisirAnnee(a) { this.annee = +a; App.config = await api.setConfig({ annee: +a }); },
  anneesDisponibles() {
    const s = new Set([this.annee, this.defaut(), this.defaut() + 1]);
    for (const b of this.bilans) if (!b.deleted && b.annee) s.add(+b.annee);
    for (const r of this.recap) if (r.annee) s.add(+r.annee);
    for (const a of this.cache.keys()) s.add(a);
    const l = [...s].filter(a => a >= 1990 && a <= 2100).sort((a, b) => b - a);
    return l;
  },
  actifs(groupe) { return this.points.filter(p => p.actif !== 0 && p.actif !== false && (!groupe || p.groupe === groupe)); },
  point(code) { return this.points.find(p => p.code === code); },

  gen: new Map(),
  async charger(an) {
    an = +an;
    if (this.cache.has(an)) return this.cache.get(an);
    const g = this.gen.get(an) || 0;
    const [mesures, volumes, hdc] = await Promise.all([api.list('mesures', { where: { annee: an } }), api.list('volumes', { where: { annee: an } }), api.list('hdc', { where: { annee: an } })]);
    // données modifiées pendant la lecture (deux saisies rapprochées) : relire, ne jamais garder une version périmée
    if ((this.gen.get(an) || 0) !== g) return this.charger(an);
    const d = { annee: an, mesures, volumes, hdc, bilan: this.bilans.find(b => +b.annee === an && !b.deleted) || null };
    this.cache.set(an, d);
    this.calcs.delete(an + 1);   // le départ H - DC de l'année suivante dépend du dernier lundi de cette année
    return d;
  },
  async chargerPlage(n, nb = 5) { for (let a = n - nb - 1; a <= n; a++) await this.charger(a); },   // + l'année d'avant : départ H - DC de la plus ancienne
  invalider(an) { this.gen.set(+an, (this.gen.get(+an) || 0) + 1); this.cache.delete(+an); this.calcs.clear(); },
  /* date de départ du calcul des volumes H - DC : date saisie pour le bilan, sinon dernier lundi de l'année précédente */
  depart(an) {
    const d = this.cache.get(+an), b = d && d.bilan;
    if (b && b.depart_hdc) return b.depart_hdc;
    const p = this.cache.get(+an - 1);
    if (p && p.hdc.length) return p.hdc.map(h => h.date).sort().pop();
    return null;
  },
  calc(an) {
    an = +an;
    if (this.calcs.has(an)) return this.calcs.get(an);
    const d = this.cache.get(an); if (!d) return null;
    const r = Eaux.calculer({ annee: an, points: this.points, mesures: d.mesures, volumes: d.volumes, hdc: d.hdc, depart: this.depart(an) });
    // départ H - DC encore inconnu (année précédente pas chargée) : résultat non mémorisé, recalculé quand elle le sera
    const departSur = !!(d.bilan && d.bilan.depart_hdc) || this.cache.has(an - 1) || !d.hdc.length;
    if (departSur) this.calcs.set(an, r);
    return r;
  },
  ctx(n) { return { annee: n, calc: a => this.calc(a), recap: this.recap }; },

  /* ---------- écritures (saisie à la main) ---------- */
  index(an) {
    const d = this.cache.get(+an) || { mesures: [], volumes: [], hdc: [] };
    const M = new Map(d.mesures.map(m => [m.point + '|' + m.periode + '|' + m.nucl, m])), V = new Map(d.volumes.map(v => [v.point + '|' + v.trimestre, v]));
    return { m: (p, per, n = 'H3') => M.get(p + '|' + per + '|' + n) || null, v: (p, t) => V.get(p + '|' + t) || null };
  },
  async ecrireMesure(an, point, periode, nucl, x, extra = {}) {
    const id = `${an}|${point}|${periode}|${nucl}`;
    if (!x || x.v === null) { await api.remove('mesures', id, { motif: 'saisie' }).catch(() => {}); }
    else await api.save('mesures', Object.assign({ id, annee: +an, point, periode, nucl, valeur: x.v, inf: x.inf ? 1 : 0, source: 'saisie' }, extra), { motif: 'saisie' });
    await this.assurerBilan(an); this.invalider(an);
  },
  async ecrireVolume(an, point, t, v) {
    const id = `${an}|${point}|T${t}`;
    if (v === null || v === undefined) await api.remove('volumes', id, { motif: 'saisie' }).catch(() => {});
    else await api.save('volumes', { id, annee: +an, point, trimestre: +t, volume: v, source: 'saisie' }, { motif: 'saisie' });
    await this.assurerBilan(an); this.invalider(an);
  },
  async assurerBilan(an) {
    if (this.bilans.some(b => +b.annee === +an && !b.deleted)) return;
    const b = await api.save('bilans', { id: String(an), annee: +an }, { motif: 'nouveau bilan' });
    this.bilans.push(b);
  },
  async majBilan(an, patch) {
    await this.assurerBilan(an);
    const b = await api.save('bilans', Object.assign({ id: String(an) }, patch), { motif: 'bilan ' + an });
    this.bilans = this.bilans.filter(x => +x.annee !== +an).concat([b]);
    this.invalider(an);
  },
  async recapRecharger() { this.recap = await api.list('recap'); this.calcs.clear(); }
};

/* saisie d'une valeur : « < 96,02 » → { v: 96.02, inf: true } ; vide → null ; texte invalide → undefined */
function lireCellule(s) {
  const t = String(s ?? '').trim(); if (!t) return null;
  const inf = /^[<≤£]/.test(t);
  const v = Eaux.num(t.replace(/^[<≤£]\s*/, ''));
  return v === null ? undefined : { v, inf };
}
const ecrireCellule = (x, f = 4) => !x ? '' : (x.inf ? '< ' : '') + (x.v === null || x.v === undefined ? '' : String(+(+x.v).toPrecision(8)).replace('.', ','));
