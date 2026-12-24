/* Bilan des eaux (INB 40 — OSIRIS / ISIS) : calculs repris du classeur « bilan_des_eaux_AAAA.xlsm »
   (feuilles T - WS, DC-Puisard, T - N1 N2 C3 LE, T - Barbacanes, T - RA RB RC RD RE, M - Capacités, H - DC, H - VA PI)
   et des macros (ThisWorkbook.Importer*, Outils.MajRecapitulatifs), séries annuelles des historiques sur 5 ans,
   tableaux et graphiques du rapport annuel (« INB 40 Bilan des eaux AAAA SRP.docx »).
   Module sans dépendance, utilisé par l'interface (script), le processus principal et les tests (Node).
   Unités enregistrées : activités volumiques en Bq/L, volumes en m3 (y compris l'enceinte, saisie en L),
   H - DC : débit en ml/min et activité en MBq/m3 comme sur la feuille. */
'use strict';
(function (root) {
  const MOIS = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
  const NUCL = { H3: '³H', A: 'α', B: 'β', CO60: '⁶⁰Co', CS137: '¹³⁷Cs', C14: '¹⁴C' };
  const NUCL_TXT = { H3: 'H-3', A: 'alpha', B: 'beta', CO60: 'Co-60', CS137: 'Cs-137', C14: 'C-14' };
  const TRIM = ['T1', 'T2', 'T3', 'T4'];
  /* écart relatif en dessous duquel une évolution est dite « stable » (un seul seuil pour tous les textes ;
     réglable dans Configuration → Dossiers → Paramètres du bilan) */
  const SEUIL = { stable: 0.05 };
  const estStable = e => Math.abs(e) < SEUIL.stable;
  const LIB_TRIM = { T1: 'T1 (avril-juin)', T2: 'T2 (juillet-septembre)', T3: 'T3 (octobre-décembre)', T4: 'T4 (janvier-mars N+1)' };

  /* ---------- outils ---------- */
  function num(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (typeof v === 'boolean') return null;
    const s = String(v).trim().replace(/[\s\u00a0\u202f]/g, '').replace(',', '.');
    if (!s || !/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null;
    return Number(s);
  }
  const pad = n => String(n).padStart(2, '0');
  const moy = l => { const x = l.filter(v => v !== null && v !== undefined && isFinite(v)); return x.length ? x.reduce((a, b) => a + b, 0) / x.length : null; };
  const somme = l => { const x = l.filter(v => v !== null && v !== undefined && isFinite(v)); return x.length ? x.reduce((a, b) => a + b, 0) : null; };
  const min = l => { const x = l.filter(v => v !== null && v !== undefined && isFinite(v)); return x.length ? Math.min(...x) : null; };
  const max = l => { const x = l.filter(v => v !== null && v !== undefined && isFinite(v)); return x.length ? Math.max(...x) : null; };
  const div = (a, b) => (a === null || b === null || !b) ? null : a / b;
  /* normalisation des libellés, comme Norm() des macros : majuscules, sans espaces, « . » et « _ » → « - » */
  const normPt = v => v === null || v === undefined ? '' : String(v).toUpperCase().trim().replace(/[\s\u00a0]/g, '').replace(/[._]/g, '-');
  const sansAccent = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  const normTxt = s => sansAccent(s).toLowerCase().replace(/[^a-z0-9%]+/g, ' ').trim();

  /* date → AAAA-MM-JJ ; accepte AAAA-MM-JJ, JJ/MM/AAAA, nombre de série Excel, objet Date */
  function dateIso(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
    if (typeof v === 'number' && v > 20000 && v < 80000) { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000); return d.toISOString().slice(0, 10); }
    const s = String(v).trim();
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s); if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
    m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/.exec(s); if (m) { const y = m[3].length === 2 ? 2000 + +m[3] : +m[3]; return `${y}-${pad(m[2])}-${pad(m[1])}`; }
    return null;
  }
  const dateFr = iso => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); return m ? `${m[3]}/${m[2]}/${m[1]}` : (iso || ''); };
  const jourNum = iso => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 : null; };

  /* Semaine du bilan (macro SemaineBilan, feuilles H - DC et H - VA PI) : semaine ISO, mais fin décembre en
     semaine 1 → 53 et début janvier en semaine 52/53 → 1 (le tableau hebdomadaire est par année civile). */
  function semaine(iso) {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); if (!m) return null;
    const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    const wd = (d.getUTCDay() + 6) % 7 + 1;              // lundi = 1 … dimanche = 7
    const jeudi = new Date(d.getTime() + (4 - wd) * 86400000);
    let s = Math.floor((jeudi - Date.UTC(jeudi.getUTCFullYear(), 0, 1)) / 86400000 / 7) + 1;
    if (+m[2] === 12 && s === 1) s = 53;
    if (+m[2] === 1 && s >= 52) s = 1;
    return s;
  }
  /* Trimestre du bilan (macro Trimestre) : T1 = avril-juin, T2 = juillet-septembre, T3 = octobre-décembre (année N),
     T4 = janvier-mars (année N+1). */
  function trimestre(iso) {
    const m = /^(\d{4})-(\d{2})/.exec(iso || ''); if (!m) return null;
    const mo = +m[2], an = +m[1];
    return { annee: mo <= 3 ? an - 1 : an, t: mo <= 3 ? 4 : mo <= 6 ? 1 : mo <= 9 ? 2 : 3 };
  }
  /* lundis d'un mois (onglet H - DC : « ajouter les lundis ») */
  function lundis(annee, mois) {
    const out = [], d = new Date(Date.UTC(annee, mois, 1));
    while (d.getUTCDay() !== 1) d.setUTCDate(d.getUTCDate() + 1);
    for (; d.getUTCMonth() === mois; d.setUTCDate(d.getUTCDate() + 7)) out.push(d.toISOString().slice(0, 10));
    return out;
  }
  const periodeT = t => 'T' + t, periodeM = m => 'M' + pad(m), periodeS = s => 'S' + pad(s);

  /* ---------- Référentiel par défaut : points de prélèvement (feuilles du classeur) ----------
     groupe : WS (enceinte OSIRIS), VA (vide annulaire : drain sous canal, drains, puisards), BARB (barbacanes), ISIS,
              EXT (extérieur : regards du drain -4 m, puits à sable, précipitations, forage F42), CAP (capacités), HEBDO
     freq : T (trimestriel, LARP), S (hebdomadaire), M (mensuel) ; vol : volume relevé (m3, ou L pour l'enceinte)
     alias : noms reconnus dans le feuillet « 3H » des fichiers LARP (comparés après normalisation) ;
     signaler : absence signalée à l'import (comme le paramètre « signaler » des macros) */
  const POINTS = [
    ['SV', 'Salle de vidange (SV)', 'WS', 'T', ['H3'], 'L', ['SV'], false],
    ['SM', 'Salle des mécanismes (SM)', 'WS', 'T', ['H3'], 'L', ['SM'], false],
    ['MC', 'Fosse sous le monte-charges (MC)', 'WS', 'T', ['H3'], 'L', ['MC'], false],
    ['WS', 'Joint Water-Stop (WS)', 'WS', 'T', ['H3'], 'L', ['WS'], true],
    ['DC', 'Drain sous canal (DC)', 'VA', 'T', ['H3', 'A', 'B', 'CO60', 'CS137', 'C14'], 'm3', [], true],
    ['D1', 'Drain sous joint multicouche n°1 (D1)', 'VA', 'T', [], 'm3', ['D1'], false],
    ['D2', 'Drain sous joint multicouche n°2 (D2)', 'VA', 'T', [], 'm3', ['D2'], false],
    ['D3', 'Drain sous joint multicouche n°3 (D3)', 'VA', 'T', [], 'm3', ['D3'], false],
    ['PTOT', 'Puisards P1 + P2 + P3 (relevé des mécanos)', 'VA', 'T', [], 'm3', [], false],
    ['P1', 'Puisard n°1 (P1)', 'VA', 'T', ['H3'], 'm3', ['P1'], true],
    ['P2', 'Puisard n°2 (P2) — volume = DC', 'VA', 'T', ['H3'], '', ['P2'], true],
    ['P3', 'Puisard n°3 (P3) — volume = total − DC − P1', 'VA', 'T', ['H3'], '', ['P3'], true],
    ['B1', 'B1', 'BARB', 'T', ['H3'], '', ['B1'], true, 'NO'],
    ['B15.1', 'B15.1', 'BARB', 'T', ['H3'], '', ['B15.1'], true, 'NO'],
    ['B15.2', 'B15.2', 'BARB', 'T', ['H3'], '', ['B15.2'], true, 'NO'],
    ['B15.3', 'B15.3', 'BARB', 'T', ['H3'], '', ['B15.3'], true, 'NO'],
    ['B16', 'B16', 'BARB', 'T', ['H3'], '', ['B16'], true, 'NO'],
    ['B17', 'B17', 'BARB', 'T', ['H3'], '', ['B17'], true, 'NO'],
    ['B17.1', 'B17.1', 'BARB', 'T', ['H3'], '', ['B17.1'], true, 'NO'],
    ['B19', 'B19', 'BARB', 'T', ['H3'], '', ['B19'], true, 'NO'],
    ['B20', 'B20', 'BARB', 'T', ['H3'], '', ['B20'], true, 'NO'],
    ['B4', 'B4', 'BARB', 'T', ['H3'], '', ['B4', 'B4-1'], true, 'SO'],
    ['B5', 'B5', 'BARB', 'T', ['H3'], '', ['B5'], true, 'SO'],
    ['B5.1', 'B5.1', 'BARB', 'T', ['H3'], '', ['B5.1'], true, 'SO'],
    ['N1', 'Puisard casemate nord neutro 1 (N1)', 'ISIS', 'T', ['H3'], 'm3', ['NEUTRO1', 'N1'], false],
    ['N2', 'Puisard casemate est neutro 2 (N2)', 'ISIS', 'T', ['H3'], 'm3', ['NEUTRO2', 'N2'], true],
    ['N3', 'Puits couloir -4 m (C3)', 'ISIS', 'T', ['H3'], 'm3', ['NEUTRO3', 'C-4M', 'C-3M', 'C4', 'C3', 'N3'], true],
    ['LE', 'Linteau casemate est neutro 2 (LE)', 'ISIS', 'T', ['H3'], 'm3', ['LE', 'LINTEAU'], false],
    ['RA', 'Regard du drain -4 m RA', 'EXT', 'T', ['H3'], '', ['RA'], true],
    ['RB', 'Regard du drain -4 m RB', 'EXT', 'T', ['H3'], '', ['RB'], false],
    ['RC', 'Regard du drain -4 m RC', 'EXT', 'T', ['H3'], '', ['RC'], false],
    ['RD', 'Regard du drain -4 m RD', 'EXT', 'T', ['H3'], '', ['RD'], false],
    ['RE', 'Regard du drain -4 m RE', 'EXT', 'T', ['H3'], '', ['RE'], true],
    ['PF33-1', 'Puits à sable PF 33-1', 'EXT', 'T', ['H3'], '', ['33-1', 'PF33-1'], true],
    ['PF35-1', 'Puits à sable PF 35-1', 'EXT', 'T', ['H3'], '', ['35-1', 'PF35-1'], false],
    ['PF35-2', 'Puits à sable PF 35-2', 'EXT', 'T', ['H3'], '', ['35-2', 'PF35-2', '35'], true],
    ['PLUIE', 'Précipitations à ORPHÉE (échantillon moyen mensuel)', 'EXT', 'M', ['H3'], '', [], false],
    ['F42', 'Forage F42 (échantillon ponctuel mensuel)', 'EXT', 'M', ['H3'], '', [], false],
    ['CAP_OSIRIS', 'Piscine Osiris', 'CAP', 'M', ['H3'], '', [], false],
    ['CAP_C1', 'Canal 1', 'CAP', 'M', ['H3'], '', [], false],
    ['CAP_C2', 'Canal 2', 'CAP', 'M', ['H3'], '', [], false],
    ['CAP_C3', 'Canal 3', 'CAP', 'M', ['H3'], '', [], false],
    ['CAP_ISIS', 'Piscine Isis', 'CAP', 'M', ['H3'], '', [], false],
    ['VA', 'Vide annulaire (VA : P1 + P2 + P3)', 'HEBDO', 'S', ['H3', 'A', 'B', 'CO60', 'CS137'], '', ['VA', 'VIDEANNULAIRE'], true],
    ['PI', 'Global ISIS (PI : puisard ISIS)', 'HEBDO', 'S', ['H3', 'A', 'B', 'CO60', 'CS137'], '', ['PI', 'PUISARDISIS'], true]
  ].map(([code, libelle, groupe, freq, nucls, vol, alias, signaler, zone], i) => ({ id: code, code, libelle, groupe, freq, nucls, vol, alias, signaler, zone: zone || '', ordre: i + 1, actif: true }));
  const GROUPES = {
    WS: "Enceinte du réacteur OSIRIS (T - WS)", VA: 'Vide annulaire OSIRIS : drain sous canal et puisards (DC-Puisard)', BARB: 'Barbacanes (T - Barbacanes)',
    ISIS: 'ISIS : N1, N2, C3, LE (T - N1 N2 C3 LE)', EXT: 'Extérieur : regards du drain -4 m, puits à sable, précipitations, F42', CAP: 'Capacités (M - Capacités)', HEBDO: 'Prélèvements hebdomadaires VA / PI (H - VA PI)'
  };
  const ZONES = { NO: 'Nord-Ouest', SO: 'Sud-Ouest', SE: 'Sud-Est', NE: 'Nord-Est' };

  /* ---------- Accès aux données d'une année ----------
     d = { annee, points, mesures:[{point, periode, nucl, valeur, inf, date}], volumes:[{point, trimestre, volume}], hdc:[{date, debit, act}], depart } */
  function indexer(d) {
    const M = new Map(), V = new Map();
    for (const m of d.mesures || []) if (!m.deleted && m.valeur !== null && m.valeur !== undefined && m.valeur !== '') M.set(m.point + '|' + m.periode + '|' + m.nucl, { v: +m.valeur, inf: !!m.inf && m.inf !== '0', date: m.date || null });
    for (const v of d.volumes || []) if (!v.deleted && v.volume !== null && v.volume !== undefined && v.volume !== '') V.set(v.point + '|' + v.trimestre, +v.volume);
    return {
      m: (p, per, n = 'H3') => M.get(p + '|' + per + '|' + n) || null,
      v: (p, per, n = 'H3') => { const x = M.get(p + '|' + per + '|' + n); return x ? x.v : null; },
      vol: (p, t) => V.has(p + '|' + t) ? V.get(p + '|' + t) : null,
      aDonnees: M.size > 0 || V.size > 0 || (d.hdc || []).length > 0
    };
  }
  /* moyenne avec indicateur « < » : « < » si toutes les valeurs prises en compte sont inférieures au seuil */
  function moyInf(l) {
    const x = l.filter(m => m && isFinite(m.v));
    if (!x.length) return null;
    return { v: x.reduce((a, b) => a + b.v, 0) / x.length, inf: x.every(m => m.inf), n: x.length };
  }
  function pondInf(l) {   // l = [{vol, m}] : moyenne pondérée par les volumes (à défaut moyenne simple)
    const x = l.filter(e => e.m && isFinite(e.m.v));
    if (!x.length) return null;
    const avecVol = x.filter(e => e.vol);
    if (avecVol.length) { const sv = avecVol.reduce((a, e) => a + e.vol, 0); return { v: avecVol.reduce((a, e) => a + e.vol * e.m.v, 0) / sv, inf: avecVol.every(e => e.m.inf), n: avecVol.length }; }
    return moyInf(x.map(e => e.m));
  }
  const mm = (lst) => ({ min: min(lst), max: max(lst), moy: moy(lst) });

  /* ---------- Calcul d'une année (toutes les feuilles du classeur) ---------- */
  function calculer(d) {
    const I = indexer(d), annee = +d.annee;
    const pts = (d.points && d.points.length ? d.points : POINTS).filter(p => p.actif !== false && p.actif !== 0);
    const grp = g => pts.filter(p => p.groupe === g).sort((a, b) => (+a.ordre || 0) - (+b.ordre || 0));
    const R = { annee, aDonnees: I.aDonnees };

    /* T - WS : volumes en L, activité moyenne pondérée = Σ(V·A) / ΣV */
    R.ws = grp('WS').map(p => {
      const t = TRIM.map((T, i) => { const vol = I.vol(p.code, i + 1), m = I.m(p.code, T); return { vol, volL: vol === null ? null : vol * 1000, m, bql: m ? m.v : null }; });
      const volL = somme(t.map(x => x.volL)), bq = somme(t.map(x => x.volL !== null && x.bql !== null ? x.volL * x.bql : null));
      return { code: p.code, libelle: p.libelle, t, volL, bq, bql: div(bq, volL) };
    });

    /* DC-Puisard : drain sous canal (volume trimestriel, ³H, α, β, ⁶⁰Co, ¹³⁷Cs, ¹⁴C) et puisards P1, P2, P3 */
    const dcT = TRIM.map((T, i) => { const vol = I.vol('DC', i + 1), m = I.m('DC', T); const bq = vol !== null && m ? vol * m.v * 1000 : null; return { vol, m, bql: m ? m.v : null, bq }; });
    const dcVol = somme(dcT.map(x => x.vol)), dcBq = somme(dcT.map(x => x.bq));
    const dcVolAvecAct = somme(dcT.map(x => x.bq !== null ? x.vol : null));
    // sans volume relevé : moyenne simple des trimestres (la feuille afficherait #DIV/0!)
    R.dc = { t: dcT, vol: dcVol, bq: dcBq, bql: dcVolAvecAct ? dcBq / (dcVolAvecAct * 1000) : moy(dcT.map(x => x.bql)), bqlSansVolume: !dcVolAvecAct && dcT.some(x => x.bql !== null), nucl: {} };
    for (const n of ['A', 'B', 'CO60', 'CS137', 'C14']) R.dc.nucl[n] = { t: TRIM.map(T => I.m('DC', T, n)), moy: pondInf(TRIM.map((T, i) => ({ vol: I.vol('DC', i + 1), m: I.m('DC', T, n) }))) };
    R.drains = ['D1', 'D2', 'D3'].map(c => ({ code: c, t: [1, 2, 3, 4].map(t => I.vol(c, t)), vol: somme([1, 2, 3, 4].map(t => I.vol(c, t))) }));
    const puis = { P1: [], P2: [], P3: [] };
    for (let t = 1; t <= 4; t++) {
      const tot = I.vol('PTOT', t), p1 = I.vol('P1', t), dc = I.vol('DC', t);
      const p2 = I.vol('P2', t) !== null ? I.vol('P2', t) : dc;                                     // « on part du principe que volume P2 = volume DC »
      const p3 = I.vol('P3', t) !== null ? I.vol('P3', t) : (tot !== null ? tot - (p2 || 0) - (p1 || 0) : null);   // P3 = total mécanos − DC (− P1)
      for (const [c, vol] of [['P1', p1], ['P2', p2], ['P3', p3]]) { const m = I.m(c, 'T' + t); puis[c].push({ vol, m, bql: m ? m.v : null, bq: vol !== null && m ? vol * m.v * 1000 : null }); }
    }
    R.puisards = {};
    for (const c of ['P1', 'P2', 'P3']) {
      const t = puis[c], vals = t.map(x => x.bql);
      R.puisards[c] = Object.assign({ t, vol: somme(t.map(x => x.vol)), bq: somme(t.map(x => x.bq)) }, mm(vals));
    }
    const ptot = [1, 2, 3, 4].map(t => I.vol('PTOT', t) !== null ? I.vol('PTOT', t) : somme(['P1', 'P2', 'P3'].map(c => puis[c][t - 1].vol)));
    const releves = [1, 2, 3, 4].some(t => I.vol('PTOT', t) !== null || I.vol('P3', t) !== null);
    R.osiris = { volT: ptot, releves, vol: releves ? somme(ptot) : null, bq: releves ? somme(['P1', 'P2', 'P3'].map(c => R.puisards[c].bq)) : null };
    const v23 = somme([R.puisards.P2.vol, R.puisards.P3.vol]);
    R.osiris.bqlP23 = v23 ? (somme([R.puisards.P2.bq, R.puisards.P3.bq]) || 0) / (v23 * 1000) : null;

    /* T - N1 N2 C3 LE (ISIS) : moyenne trimestrielle des points = « global ISIS » trimestriel, activité annuelle Σ V·A */
    R.isis = { pts: grp('ISIS').map(p => {
      const t = TRIM.map((T, i) => { const vol = I.vol(p.code, i + 1), m = I.m(p.code, T); return { vol, m, bql: m ? m.v : null, bq: vol !== null && m ? vol * m.v * 1000 : null }; });
      return Object.assign({ code: p.code, libelle: p.libelle, t, vol: somme(t.map(x => x.vol)), bq: somme(t.map(x => x.bq)) }, mm(t.map(x => x.bql)));
    }) };
    R.isis.moyT = TRIM.map((T, i) => moy(R.isis.pts.map(p => p.t[i].bql)));
    R.isis.volT = TRIM.map((T, i) => somme(R.isis.pts.map(p => p.t[i].vol)));
    R.isis.vol = somme(R.isis.pts.map(p => p.vol));
    R.isis.bq = R.isis.vol === null ? null : somme(R.isis.pts.map(p => p.bq));
    R.isis.moy = moy(R.isis.moyT);

    /* T - Barbacanes : moyennes par point, par zone et par trimestre ; min / max / moyenne annuels */
    const barb = grp('BARB');
    R.barb = { pts: barb.map(p => { const t = TRIM.map(T => I.m(p.code, T)); return { code: p.code, zone: p.zone || '', t, moy: moy(t.map(x => x && x.v)) }; }), zones: {} };
    for (const z of Object.keys(ZONES)) {
      const zp = R.barb.pts.filter(p => p.zone === z);
      R.barb.zones[z] = { n: zp.length, t: TRIM.map((T, i) => moy(zp.map(p => p.t[i] && p.t[i].v))), moy: moy([].concat(...zp.map(p => p.t.map(x => x && x.v)))) };
    }
    Object.assign(R.barb, mm([].concat(...R.barb.pts.map(p => p.t.map(x => x && x.v)))));

    /* T - RA RB RC RD RE + puits à sable ; précipitations et forage F42 (mensuels) */
    const ext = c => { const t = TRIM.map(T => I.m(c, T)); return Object.assign({ code: c, t }, mm(t.map(x => x && x.v))); };
    R.ext = {};
    for (const p of grp('EXT').filter(p => p.freq === 'T')) R.ext[p.code] = ext(p.code);
    const regard = ['RA', 'RB', 'RC', 'RD', 'RE'].filter(c => R.ext[c]);
    R.regards = Object.assign({ codes: regard }, mm([].concat(...['RA', 'RE'].filter(c => R.ext[c]).map(c => R.ext[c].t.map(x => x && x.v)))));
    const pf = Object.keys(R.ext).filter(c => /^PF/.test(c));
    R.pf = Object.assign({ codes: pf }, mm([].concat(...pf.map(c => R.ext[c].t.map(x => x && x.v)))));
    const mens = c => { const m = []; for (let k = 1; k <= 12; k++) m.push(I.m(c, periodeM(k))); return Object.assign({ m }, mm(m.map(x => x && x.v))); };
    R.pluie = mens('PLUIE'); R.f42 = mens('F42');

    /* M - Capacités (GBq/m3 sur la feuille, Bq/L ici) : moyenne mensuelle (Piscine Osiris, canaux 1-3, Piscine Isis ;
       moyenne de 4 points si le canal 3 manque, vide si un autre point manque), moyenne trimestrielle (trimestres civils,
       comme les cellules I5, I8, I11, I14), rapport drain / capacités = activité DC du trimestre du bilan / moyenne du trimestre */
    const capPts = ['CAP_OSIRIS', 'CAP_C1', 'CAP_C2', 'CAP_C3', 'CAP_ISIS'];
    R.cap = { mois: [] };
    for (let k = 1; k <= 12; k++) {
      const v = capPts.map(c => I.v(c, periodeM(k)));
      const req = [v[0], v[1], v[2], v[4]];
      R.cap.mois.push({ v, moy: req.some(x => x === null) ? null : moy(v) });
    }
    R.cap.trim = [0, 1, 2, 3].map(q => moy([].concat(...R.cap.mois.slice(q * 3, q * 3 + 3).map(m => m.v))));
    R.cap.ratioT = R.cap.trim.map((c, q) => div(dcT[q].bql, c));
    R.cap.moy = moy([].concat(...R.cap.mois.map(m => m.v)));
    R.cap.ratio = moy(R.cap.ratioT);
    R.cap.moyPts = capPts.map((c, i) => moy(R.cap.mois.map(m => m.v[i])));

    /* H - DC : prélèvements du lundi au drain sous canal (SPRE, Tricarb) ;
       volume = (date − date précédente) × 24 × 60 × débit × 10⁻⁶ m3, activité = MBq/m3 × volume × 10⁶ Bq */
    const lignes = (d.hdc || []).filter(h => !h.deleted && dateIso(h.date)).map(h => ({ date: dateIso(h.date), semaine: semaine(dateIso(h.date)), debit: num(h.debit), act: num(h.act) })).sort((a, b) => a.date.localeCompare(b.date));
    // date de départ postérieure au premier prélèvement (ex. C4 mal renseignée) : ignorée et signalée
    let prec = dateIso(d.depart) || null;
    const departIncoherent = !!(prec && lignes.length && prec >= lignes[0].date);
    if (departIncoherent) prec = null;
    for (const l of lignes) {
      l.prec = prec;
      l.jours = prec ? jourNum(l.date) - jourNum(prec) : null;
      l.vol = l.jours !== null && l.debit !== null ? l.jours * 24 * 60 * l.debit * 1e-6 : null;
      l.bq = l.vol !== null && l.act !== null ? l.act * l.vol * 1e6 : null;
      l.bql = l.act !== null ? l.act * 1000 : null;
      prec = l.date;
    }
    const hm = [];
    for (let k = 1; k <= 12; k++) {
      const L = lignes.filter(l => +l.date.slice(5, 7) === k && +l.date.slice(0, 4) === annee);
      const vol = somme(L.map(l => l.vol)), bq = somme(L.map(l => l.bq));
      hm.push({ n: L.length, vol, bq, bql: vol ? (bq || 0) / vol / 1000 : null });
    }
    R.hdc = { departIncoherent, depart: departIncoherent ? null : dateIso(d.depart), lignes, mois: hm, vol: somme(hm.map(m => m.vol)), bq: somme(hm.map(m => m.bq)), dernier: lignes.length ? lignes[lignes.length - 1].date : null };
    R.hdc.bqlPond = R.hdc.vol ? (R.hdc.bq || 0) / R.hdc.vol / 1000 : null;
    Object.assign(R.hdc, { min: min(hm.map(m => m.bql)), max: max(hm.map(m => m.bql)), moy: moy(hm.map(m => m.bql)) });

    /* H - VA PI : moyennes annuelles des prélèvements hebdomadaires (³H, α, β, ⁶⁰Co, ¹³⁷Cs) */
    R.hebdo = {};
    for (const c of ['VA', 'PI']) {
      const sem = []; for (let s = 1; s <= 53; s++) sem.push(s);
      R.hebdo[c] = {};
      for (const n of ['H3', 'A', 'B', 'CO60', 'CS137']) {
        const l = sem.map(s => I.m(c, periodeS(s), n));
        R.hebdo[c][n] = Object.assign({ n: l.filter(Boolean).length }, moyInf(l) || { v: null, inf: false }, mm(l.map(x => x && x.v)));
      }
    }
    return R;
  }

  /* ---------- Séries annuelles (historiques sur 5 ans du rapport) ----------
     f : nombre de décimales ou 'sci' ; u : unité affichée ; get : valeur calculée à partir des données de l'année */
  const val = x => x === null || x === undefined || !isFinite(x) ? null : x;
  const vi = o => o && o.v !== null && o.v !== undefined ? { v: o.v, inf: !!o.inf } : null;
  const SERIES = [
    ['OSIRIS.vol', 'OSIRIS (vide annulaire) : volume P1 + P2 + P3', 'm3', 1, R => val(R.osiris.vol)],
    ['OSIRIS.bq', 'OSIRIS (vide annulaire) : activité ³H rejetée', 'Bq', 'sci', R => val(R.osiris.bq)],
    ['ISIS.vol', 'ISIS : volume N1 + N2 + C3 + LE', 'm3', 1, R => val(R.isis.vol)],
    ['TOTAL.vol', 'INB 40 : volume total recueilli (OSIRIS + ISIS)', 'm3', 1, () => null],
    ['TOTAL.bq', 'INB 40 : activité ³H totale rejetée (OSIRIS + ISIS)', 'Bq', 'sci', () => null],
    ['ISIS.bq', 'ISIS : activité ³H annuelle', 'Bq', 'sci', R => val(R.isis.bq)],
    ['WS.vol', 'Joint water-stop : volume', 'L', 2, R => R.ws.find(x => x.code === 'WS') ? val(R.ws.find(x => x.code === 'WS').volL) : null],
    ['WS.h3', 'Joint water-stop : activité volumique moyenne ³H', 'Bq/L', 0, R => R.ws.find(x => x.code === 'WS') ? val(R.ws.find(x => x.code === 'WS').bql) : null],
    ['DC.vol', 'Drain sous canal : volume (relevés trimestriels)', 'm3', 1, R => val(R.dc.vol)],
    ['DC.h3', 'Drain sous canal : activité volumique moyenne ³H (LARP)', 'Bq/L', 0, R => val(R.dc.bql)],
    ['DC.bq', 'Drain sous canal : activité totale ³H', 'Bq', 'sci', R => val(R.dc.bq)],
    ['DC.a', 'Drain sous canal : α', 'Bq/L', 2, R => vi(R.dc.nucl.A.moy)],
    ['DC.b', 'Drain sous canal : β', 'Bq/L', 2, R => vi(R.dc.nucl.B.moy)],
    ['DC.co60', 'Drain sous canal : ⁶⁰Co', 'Bq/L', 2, R => vi(R.dc.nucl.CO60.moy)],
    ['DC.cs137', 'Drain sous canal : ¹³⁷Cs', 'Bq/L', 2, R => vi(R.dc.nucl.CS137.moy)],
    ['DC.c14', 'Drain sous canal : ¹⁴C', 'Bq/L', 2, R => vi(R.dc.nucl.C14.moy)],
    ['HDC.moy', 'Drain sous canal (lundis, SPRE) : moyenne des activités mensuelles', 'Bq/L', 0, R => val(R.hdc.moy)],
    ['HDC.min', 'Drain sous canal (lundis, SPRE) : activité mensuelle min', 'Bq/L', 0, R => val(R.hdc.min)],
    ['HDC.max', 'Drain sous canal (lundis, SPRE) : activité mensuelle max', 'Bq/L', 0, R => val(R.hdc.max)],
    ['CAP.h3', 'Capacités : activité volumique moyenne ³H', 'Bq/L', 'sci', R => val(R.cap.moy)],
    ['CAP.ratio', 'Rapport drain sous canal / capacités', '%', '2f', R => R.cap.ratio === null ? null : R.cap.ratio * 100],
    ['P2.min', 'Puisard P2 : ³H min', 'Bq/L', 0, R => val(R.puisards.P2.min)],
    ['P2.max', 'Puisard P2 : ³H max', 'Bq/L', 0, R => val(R.puisards.P2.max)],
    ['P2.moy', 'Puisard P2 : ³H moyenne', 'Bq/L', 0, R => val(R.puisards.P2.moy)],
    ['P3.min', 'Puisard P3 : ³H min', 'Bq/L', 0, R => val(R.puisards.P3.min)],
    ['P3.max', 'Puisard P3 : ³H max', 'Bq/L', 0, R => val(R.puisards.P3.max)],
    ['P3.moy', 'Puisard P3 : ³H moyenne', 'Bq/L', 0, R => val(R.puisards.P3.moy)],
    ['VA.h3', 'Vide annulaire (hebdo) : ³H moyen', 'Bq/L', 0, R => vi(R.hebdo.VA.H3)],
    ['VA.a', 'Vide annulaire (hebdo) : α', 'Bq/L', 2, R => vi(R.hebdo.VA.A)],
    ['VA.b', 'Vide annulaire (hebdo) : β', 'Bq/L', 2, R => vi(R.hebdo.VA.B)],
    ['VA.co60', 'Vide annulaire (hebdo) : ⁶⁰Co', 'Bq/L', 2, R => vi(R.hebdo.VA.CO60)],
    ['VA.cs137', 'Vide annulaire (hebdo) : ¹³⁷Cs', 'Bq/L', 2, R => vi(R.hebdo.VA.CS137)],
    ['BARB.min', 'Barbacanes : ³H min', 'Bq/L', 0, R => val(R.barb.min)],
    ['BARB.max', 'Barbacanes : ³H max', 'Bq/L', 0, R => val(R.barb.max)],
    ['BARB.moy', 'Barbacanes : ³H moyenne', 'Bq/L', 0, R => val(R.barb.moy)],
    ['ISIS.h3', 'Global ISIS : ³H moyen (moyenne des trimestres N1, N2, C3, LE)', 'Bq/L', 0, R => val(R.isis.moy)],
    ['ISIS.h3min', 'Global ISIS : ³H trimestriel min', 'Bq/L', 0, R => val(min(R.isis.moyT))],
    ['ISIS.h3max', 'Global ISIS : ³H trimestriel max', 'Bq/L', 0, R => val(max(R.isis.moyT))],
    ['ISIS.a', 'Global ISIS (hebdo) : α', 'Bq/L', 2, R => vi(R.hebdo.PI.A)],
    ['ISIS.b', 'Global ISIS (hebdo) : β', 'Bq/L', 2, R => vi(R.hebdo.PI.B)],
    ['ISIS.co60', 'Global ISIS (hebdo) : ⁶⁰Co', 'Bq/L', 2, R => vi(R.hebdo.PI.CO60)],
    ['ISIS.cs137', 'Global ISIS (hebdo) : ¹³⁷Cs', 'Bq/L', 2, R => vi(R.hebdo.PI.CS137)],
    ['N2.min', 'Point N2 : ³H min', 'Bq/L', 0, R => pt(R, 'N2', 'min')],
    ['N2.max', 'Point N2 : ³H max', 'Bq/L', 0, R => pt(R, 'N2', 'max')],
    ['N2.moy', 'Point N2 : ³H moyenne', 'Bq/L', 0, R => pt(R, 'N2', 'moy')],
    ['N2.vol', 'Point N2 : volume total', 'm3', 1, R => pt(R, 'N2', 'vol')],
    ['N3.min', 'Point C3 : ³H min', 'Bq/L', 0, R => pt(R, 'N3', 'min')],
    ['N3.max', 'Point C3 : ³H max', 'Bq/L', 0, R => pt(R, 'N3', 'max')],
    ['N3.moy', 'Point C3 : ³H moyenne', 'Bq/L', 0, R => pt(R, 'N3', 'moy')],
    ['N3.vol', 'Point C3 : volume total', 'm3', 1, R => pt(R, 'N3', 'vol')],
    ['RA.min', 'Regard RA : ³H min', 'Bq/L', 0, R => R.ext.RA ? val(R.ext.RA.min) : null],
    ['RA.max', 'Regard RA : ³H max', 'Bq/L', 0, R => R.ext.RA ? val(R.ext.RA.max) : null],
    ['RE.min', 'Regard RE : ³H min', 'Bq/L', 0, R => R.ext.RE ? val(R.ext.RE.min) : null],
    ['RE.max', 'Regard RE : ³H max', 'Bq/L', 0, R => R.ext.RE ? val(R.ext.RE.max) : null],
    ['RARE.moy', 'Regards RA et RE : ³H moyenne', 'Bq/L', 0, R => val(R.regards.moy)],
    ['PF.min', 'Puisards de drainage (puits à sable) : ³H min', 'Bq/L', 0, R => val(R.pf.min)],
    ['PF.max', 'Puisards de drainage (puits à sable) : ³H max', 'Bq/L', 0, R => val(R.pf.max)],
    ['PF.moy', 'Puisards de drainage (puits à sable) : ³H moyenne', 'Bq/L', 0, R => val(R.pf.moy)],
    ['F42.moy', 'Forage F42 : ³H moyenne', 'Bq/L', 0, R => val(R.f42.moy)],
    ['PLUIE.moy', 'Précipitations : ³H moyenne', 'Bq/L', 1, R => val(R.pluie.moy)]
  ].map(([id, l, u, f, get]) => ({ id, l, u, f, get }));
  function pt(R, c, k) { const p = R.isis.pts.find(x => x.code === c); return p ? val(p[k]) : null; }
  const SERIE = Object.fromEntries(SERIES.map(s => [s.id, s]));
  /* séries infra-annuelles (graphiques) : ISIS trimestriel, drain sous canal et capacités mensuels */
  const SERIES_P = {
    'ISIS.h3.T': { l: 'Global ISIS : ³H moyen trimestriel', u: 'Bq/L', per: 'T', get: (R, k) => val(R.isis.moyT[k - 1]) },
    'HDC.mois': { l: 'Drain sous canal (lundis) : activité volumique mensuelle', u: 'Bq/L', per: 'M', get: (R, k) => val(R.hdc.mois[k - 1].bql) },
    'CAP.mois': { l: 'Capacités : activité volumique mensuelle', u: 'Bq/L', per: 'M', get: (R, k) => val(R.cap.mois[k - 1].moy) },
    'CAP.T': { l: 'Capacités : activité volumique trimestrielle', u: 'Bq/L', per: 'T', get: (R, k) => val(R.cap.trim[k - 1]) },
    'BARB.NO.T': { l: 'Barbacanes zone Nord-Ouest : moyenne trimestrielle', u: 'Bq/L', per: 'T', get: (R, k) => val(R.barb.zones.NO.t[k - 1]) },
    'BARB.SO.T': { l: 'Barbacanes zone Sud-Ouest : moyenne trimestrielle', u: 'Bq/L', per: 'T', get: (R, k) => val(R.barb.zones.SO.t[k - 1]) },
    'BARB.SE.T': { l: 'Barbacanes zone Sud-Est : moyenne trimestrielle', u: 'Bq/L', per: 'T', get: (R, k) => val(R.barb.zones.SE.t[k - 1]) },
    'BARB.NE.T': { l: 'Barbacanes zone Nord-Est : moyenne trimestrielle', u: 'Bq/L', per: 'T', get: (R, k) => val(R.barb.zones.NE.t[k - 1]) }
  };
  const asVI = x => x === null || x === undefined ? null : typeof x === 'object' ? x : { v: x, inf: false };

  /* Historique : valeur d'une série pour une année.
     Priorité : 1) valeur corrigée à la main (« manuel ») ; 2) valeur publiée (reprise d'un rapport Word, ou valeurs de l'année
     figées par « Enregistrer dans l'historique ») ; 3) valeur calculée à partir des données de l'année ;
     4) valeur reprise d'un ancien classeur Excel (tableaux récapitulatifs). Renvoie { v, inf, src, source } ou null. */
  const estPublie = r => /\.docx$/i.test(String(r.source || '')) || /^historique /i.test(String(r.source || ''));
  function valeurSerie(id, annee, ctx, periode = '') {
    const rows = (ctx.recap || []).filter(x => !x.deleted && x.serie === id && +x.annee === +annee && (x.periode || '') === periode && x.valeur !== null && x.valeur !== '' && x.valeur !== undefined);
    const man = rows.find(x => x.manuel === true || x.manuel === 1), r = rows.find(x => !(x.manuel === true || x.manuel === 1)), ok = !!r;
    if (man) return { v: +man.valeur, inf: !!+man.inf || man.inf === true, src: 'manuel', source: man.source };
    if (ok && estPublie(r)) return { v: +r.valeur, inf: !!+r.inf || r.inf === true, src: 'publie', source: r.source };
    const R = ctx.calc ? ctx.calc(+annee) : null;
    if (R && R.aDonnees) {
      let x = null;
      if (periode) { const sp = SERIES_P[id]; if (sp) x = asVI(sp.get(R, +String(periode).slice(1))); }
      else if (SERIE[id]) x = asVI(SERIE[id].get(R));
      if (x && x.v !== null && isFinite(x.v)) return { v: x.v, inf: !!x.inf, src: 'calcul' };
    }
    if (ok) return { v: +r.valeur, inf: !!+r.inf || r.inf === true, src: 'repris', source: r.source };
    return periode ? null : derivee(id, annee, ctx);
  }
  /* valeurs déduites d'autres séries quand elles ne sont ni calculées ni reprises : totaux INB, statistiques des valeurs
     mensuelles (drain sous canal aux lundis, capacités) ou trimestrielles (global ISIS) des graphiques repris */
  function derivee(id, annee, ctx) {
    const S = (i, p) => valeurSerie(i, annee, ctx, p || '');
    // total INB 40 : uniquement si OSIRIS et ISIS sont connus tous les deux (sinon ce ne serait pas un total)
    if (id === 'TOTAL.vol' || id === 'TOTAL.bq') { const k = id.split('.')[1], a = S('OSIRIS.' + k), b = S('ISIS.' + k); return a && b ? { v: a.v + b.v, inf: false, src: a.src === 'calcul' && b.src === 'calcul' ? 'calcul' : 'derive' } : null; }
    const mens = (sp, n) => { const l = []; for (let k = 1; k <= n; k++) { const o = S(sp, n === 12 ? periodeM(k) : 'T' + k); if (o) l.push(o.v); } return l; };
    const st = (l, f) => l.length ? { v: f(l), inf: false, src: 'derive' } : null;
    if (/^HDC\.(min|max|moy)$/.test(id)) { const l = mens('HDC.mois', 12); return st(l, id.endsWith('min') ? x => Math.min(...x) : id.endsWith('max') ? x => Math.max(...x) : moy); }
    if (id === 'CAP.h3') return st(mens('CAP.mois', 12), moy);
    if (/^ISIS\.h3(min|max)?$/.test(id)) { const l = mens('ISIS.h3.T', 4); return st(l, id.endsWith('min') ? x => Math.min(...x) : id.endsWith('max') ? x => Math.max(...x) : moy); }
    return null;
  }

  /* valeurs calculées d'une année, à enregistrer dans l'historique (séries annuelles et infra-annuelles) */
  function valeursAFiger(R) {
    const out = [];
    for (const s of SERIES) { const x = asVI(s.get(R)); if (x && x.v !== null && isFinite(x.v)) out.push({ serie: s.id, annee: R.annee, periode: '', valeur: x.v, inf: !!x.inf }); }
    for (const [id, sp] of Object.entries(SERIES_P)) { const n = sp.per === 'T' ? 4 : 12; for (let k = 1; k <= n; k++) { const x = asVI(sp.get(R, k)); if (x && x.v !== null && isFinite(x.v)) out.push({ serie: id, annee: R.annee, periode: sp.per + (sp.per === 'M' ? pad(k) : k), valeur: x.v, inf: !!x.inf }); } }
    return out;
  }

  /* ---------- Mise en forme (comme le rapport) ---------- */
  const SUP = { 0: '⁰', 1: '¹', 2: '²', 3: '³', 4: '⁴', 5: '⁵', 6: '⁶', 7: '⁷', 8: '⁸', 9: '⁹', '-': '⁻' };
  /* notation du rapport : 1,86.10^6 (« ^ » suivi de l'exposant ; affiché en exposant à l'écran et dans Word) */
  function fmtSci(x, sig = 3) {
    if (x === null || x === undefined || !isFinite(x)) return '';
    if (x === 0) return '0';
    const e = Math.floor(Math.log10(Math.abs(x)));
    if (e >= -1 && e < 4) return fmtDec(x, Math.max(0, sig - 1 - e));
    let m = +(x / Math.pow(10, e)).toFixed(sig - 1), ee = e;
    if (Math.abs(m) >= 10) { m /= 10; ee++; }
    let ms = String(+m.toFixed(sig - 1)); if (!ms.includes('.')) ms += '.0';
    return ms.replace('.', ',') + '.10^' + ee;
  }
  function fmtDec(x, d, fixe) {
    if (x === null || x === undefined || !isFinite(x)) return '';
    return (Math.round(x * Math.pow(10, d)) / Math.pow(10, d)).toLocaleString('fr-FR', { minimumFractionDigits: fixe ? d : 0, maximumFractionDigits: d, useGrouping: false });
  }
  function fmtNb(x, f) {
    if (x === null || x === undefined || !isFinite(x)) return '';
    if (f === 'sci') return fmtSci(x);
    if (typeof f === 'string' && /^\d+f$/.test(f)) return fmtDec(x, parseInt(f, 10), true);
    if (Math.abs(x) >= 1e5) return fmtSci(x);
    if (x !== 0 && Math.abs(x) < Math.pow(10, -f) * 5 && f < 3) return fmtSci(x, 2);   // petites valeurs (α, β) : 2 chiffres significatifs
    return fmtDec(x, f);
  }
  const fmtVI = (o, f) => !o || o.v === null || o.v === undefined ? '' : (o.inf ? '< ' : '') + fmtNb(o.v, f);
  const fmtSerie = (id, o) => fmtVI(o, SERIE[id] ? SERIE[id].f : 2);
  const supTxt = s => String(s).replace(/\^(-?\d+)/g, (_, e) => [...e].map(c => SUP[c]).join(''));

  /* ---------- Rapport annuel : tableaux et graphiques ----------
     ctx = { annee, calc(an) → résultat de calculer() ou null, recap: [...] } ; renvoie les éléments repérés comme dans le rapport */
  function rapport(ctx) {
    const N = +ctx.annee, ANS = [N - 4, N - 3, N - 2, N - 1, N];
    const S = (id, an, per) => valeurSerie(id, an, ctx, per);
    const c = (id, an, per) => fmtSerie(id, S(id, an, per));
    const cel = (id, an, conv) => { const o = S(id, an); if (!o) return ''; const f = SERIE[id].f; return conv ? fmtVI({ v: conv(o.v), inf: o.inf }, typeof conv.f === 'undefined' ? f : conv.f) : fmtVI(o, f); };
    const R = ctx.calc(N) || calculer({ annee: N });
    const T = [], alertes = [];   // tableaux : { id, titre, entetes:[[..]], lignes:[[..]], notes:[] }
    const tab5 = (id, titre, lignes, notes, entete) => T.push({ id, titre, entetes: [[entete || '', ...ANS.map(String)]], lignes, notes: notes || [] });
    const ligne = (lib, sid, conv) => [lib, ...ANS.map(a => cel(sid, a, conv))];
    const fx = (fn, f) => { fn.f = f; return fn; };

    T.push({ id: 'C1', titre: 'Activité tritium dans les effluents liquides', entetes: [['Années', '', ...ANS.map(String)]], lignes: [
      ['Osiris (Vide annulaire)', 'm3', ...ANS.map(a => cel('OSIRIS.vol', a))], ['', 'Bq', ...ANS.map(a => cel('OSIRIS.bq', a))],
      ['Isis', 'm3', ...ANS.map(a => cel('ISIS.vol', a))], ['', 'Bq', ...ANS.map(a => cel('ISIS.bq', a))],
      ['Total', 'm3', ...ANS.map(a => cel('TOTAL.vol', a))], ['', 'Bq', ...ANS.map(a => cel('TOTAL.bq', a))]], notes: [], fusion: [[0, 1], [2, 3], [4, 5]] });
    for (const a of ANS) for (const [k, l] of [['vol', 'volume'], ['bq', 'activité']]) {
      const x = S('OSIRIS.' + k, a), y = S('ISIS.' + k, a);
      if (!!x !== !!y) alertes.push(`Total INB 40 ${a} (${l}) non calculé : ${x ? 'ISIS' : 'OSIRIS'} sans valeur.`);
    }
    T.push({ id: 'C2', titre: 'Activité tritium du drain sous canal et des capacités (Piscine Osiris)', entetes: [['Années', '', ...ANS.map(String)]], lignes: [
      ['Drain sous canal', 'Bq.m-3', ...ANS.map(a => cel('DC.h3', a, fx(v => v * 1000, 'sci')))], ['', 'm3', ...ANS.map(a => cel('DC.vol', a))], ['', 'Bq', ...ANS.map(a => cel('DC.bq', a))],
      ['Capacités', 'Bq.m-3', ...ANS.map(a => cel('CAP.h3', a, fx(v => v * 1000, 'sci')))],
      ['Rapport Drain sous canal / Capacités', '', ...ANS.map(a => { const o = S('CAP.ratio', a); return o ? fmtDec(o.v, 2, true) + ' %' : ''; })]], notes: [], fusion: [[0, 2]] });
    const wsAucune = code => ANS.every(a => { const C = ctx.calc(a); const p = C && C.aDonnees ? C.ws.find(x => x.code === code) : null; return !p || !p.volL; });
    T.push({ id: 'T1', titre: "Evolution sur les cinq dernières années des eaux recueillies dans l'enceinte du réacteur Osiris", entetes: [['Localisation', '', ...ANS.map(String)]], lignes: [
      ...[['SV', 'Salle de vidange (SV)'], ['SM', 'Salle des mécanismes (SM)'], ['MC', 'Fosse sous le monte-charge (MC)']].map(([code, lib]) => wsAucune(code) ? [lib, '', 'Aucune venue d’eau'] : [lib, 'Volume d’eau (L)', ...ANS.map(a => { const C = ctx.calc(a); const p = C && C.aDonnees ? C.ws.find(x => x.code === code) : null; return p && p.volL ? fmtNb(p.volL, 2) : ''; })]),
      ['Joint water-stop (WS)', 'Volume d’eau (L)', ...ANS.map(a => cel('WS.vol', a))],
      ['', 'Activité volumique moyenne en H-3 (kBq/L)', ...ANS.map(a => cel('WS.h3', a, fx(v => v / 1000, 2)))]], notes: [], fusion: [[3, 4]] });
    { const t1 = T[T.length - 1]; t1.spans = t1.lignes.map((l, i) => l.length === 3 ? [i, 2, 5] : null).filter(Boolean); }
    tab5('T2', 'Activités volumiques moyennes en Bq/L annuelles en α, β et γ du drain sous canal pour les cinq dernières années',
      [ligne('α', 'DC.a'), ligne('β', 'DC.b'), ligne('⁶⁰Co', 'DC.co60'), ligne('¹³⁷Cs', 'DC.cs137')], [], 'Activité volumique (Bq/L)');
    tab5('T3', "Evolution sur les cinq dernières années de l'activité volumique moyenne annuelle et totale en tritium sur les prélèvements trimestriels analysés par le LARP",
      [ligne('Activité volumique moyenne annuelle en H-3 (Bq/L)', 'DC.h3'), ligne('Activité totale en H-3 (Bq)', 'DC.bq')]);
    tab5('T4', "Evolution sur les cinq dernières années de l'activité volumique moyenne annuelle en tritium dans les eaux des capacités et le rapport d'activités du drain sous canal sur les capacités",
      [ligne('Activité volumique moyenne H-3 dans les eaux des capacités (Bq/L)', 'CAP.h3'), ligne("Rapport d'activités Drain sous canal / Capacités (%)", 'CAP.ratio')]);
    T.push({ id: 'T5', titre: `Evolution de l'activité volumique en tritium du drain sous canal et des capacités en ${N}`, entetes: [['Désignation', '1er trimestre', '2e trimestre', '3e trimestre', '4e trimestre']], lignes: [
      ['Volume trimestriel recueilli au drain sous canal (m3) (1)', ...R.dc.t.map(x => fmtNb(x.vol, 2))],
      ["Activité volumique moyenne en tritium de l'eau recueillie au drain sous canal (Bq/L)", ...R.dc.t.map(x => fmtNb(x.bql, 0))],
      ['Activité intégrée en tritium au drain sous canal (Bq) (2)', ...R.dc.t.map(x => fmtSci(x.bq))],
      ["Activité volumique moyenne en tritium de l'eau des capacités (Bq/L)", ...R.cap.trim.map(x => fmtSci(x))]], notes: ['(1) A partir du relevé trimestriel', "(2) Calcul sur la base de l'activité moyenne par trimestre"] });
    tab5('T6', 'Evolution sur les cinq dernières années des eaux recueillies aux puisards P1, P2 et P3', [ligne('Puisards P1, P2 et P3 (m3)', 'OSIRIS.vol')], [], 'Localisation');
    tab5('T7', "Evolution sur les cinq dernières années de l'activité volumique en H-3 au puisard P2", [ligne('Activité volumique H-3 min (Bq/L)', 'P2.min'), ligne('Activité volumique H-3 max (Bq/L)', 'P2.max'), ligne('Activité volumique H-3 moyenne (Bq/L)', 'P2.moy')], [], 'Puisard P2');
    tab5('T8', "Evolution sur les cinq dernières années de l'activité volumique en H-3 au puisard P3 et de l'activité volumique moyenne annuelle au vide annulaire",
      [ligne('Activité volumique H-3 min (Bq/L)', 'P3.min'), ligne('Activité volumique H-3 max (Bq/L)', 'P3.max'), ligne('Activité volumique H-3 moyenne (Bq/L)', 'P3.moy'), ligne('Activité volumique moyenne annuelle au vide annulaire', 'VA.h3')], [], 'Puisard P3');
    tab5('T9', 'Activités volumiques moyennes en Bq/L annuelles en α, β et γ du vide annulaire (P1+P2+P3) pour les cinq dernières années',
      [ligne('α', 'VA.a'), ligne('β', 'VA.b'), ligne('⁶⁰Co', 'VA.co60'), ligne('¹³⁷Cs', 'VA.cs137')], [], 'Activité volumique (Bq/L)');
    const zt = z => R.barb.zones[z] && R.barb.zones[z].t.some(x => x !== null) ? R.barb.zones[z].t.map(x => x === null ? '(1)' : fmtNb(x, 0)) : ['(1)', '(1)', '(1)', '(1)'];
    T.push({ id: 'T10', titre: 'Activités volumiques moyennes en Bq/L trimestrielles en 3H des eaux des barbacanes en Bq/L', entetes: [['BARBACANES', '1er trimestre (Bq/L)', '2e trimestre (Bq/L)', '3e trimestre (Bq/L)', '4e trimestre (Bq/L)']],
      lignes: [['Zone Sud-Est', ...zt('SE')], ['Zone Nord-Est', ...zt('NE')], ['Zone Nord-Ouest', ...zt('NO')], ['Zone Sud-Ouest', ...zt('SO')]], notes: ['(1) Pas de prélèvement effectué (de sec à humide).'] });
    tab5('T11', "Evolution sur les cinq dernières années de l'activité volumique en H-3 pour les barbacanes", [ligne('Activité volumique min (Bq/L)', 'BARB.min'), ligne('Activité volumique max (Bq/L)', 'BARB.max'), ligne('Activité volumique moyenne (Bq/L)', 'BARB.moy')], [], 'Barbacanes');
    tab5('T12', 'Activités volumiques moyennes en Bq/L annuelles en α, β et γ du global ISIS pour les cinq dernières années',
      [ligne('α', 'ISIS.a'), ligne('β', 'ISIS.b'), ligne('⁶⁰Co', 'ISIS.co60'), ligne('¹³⁷Cs', 'ISIS.cs137')], [], 'Activité volumique (Bq/L)');
    tab5('T13', "Evolution sur les cinq dernières années de l'activité volumique en H-3 et du volume total des eaux recueillies au point N2",
      [ligne('Activité volumique min (Bq/L)', 'N2.min'), ligne('Activité volumique max (Bq/L)', 'N2.max'), ligne('Activité volumique moyenne (Bq/L)', 'N2.moy'), ligne('Volume total des eaux recueillies (m3)', 'N2.vol')], [], 'Point N2');
    tab5('T14', "Evolution sur les cinq dernières années de l'activité volumique en H-3 et du volume total des eaux recueillies au point C3",
      [ligne('Activité volumique min (Bq/L)', 'N3.min'), ligne('Activité volumique max (Bq/L)', 'N3.max'), ligne('Activité volumique moyenne (Bq/L)', 'N3.moy'), ligne('Volume total des eaux recueillies (m3)', 'N3.vol')], [], 'Point C3');
    T.push({ id: 'T15', titre: "Evolution sur les cinq dernières années de l'activité volumique en H-3 des points RA et RE", entetes: [['', '', ...ANS.map(String)]], lignes: [
      ['Point RA', 'Activité volumique min (Bq/L)', ...ANS.map(a => cel('RA.min', a))], ['', 'Activité volumique max (Bq/L)', ...ANS.map(a => cel('RA.max', a))],
      ['Point RE', 'Activité volumique min (Bq/L)', ...ANS.map(a => cel('RE.min', a))], ['', 'Activité volumique max (Bq/L)', ...ANS.map(a => cel('RE.max', a))],
      ['Points RA et RE', 'Activité volumique moyenne (Bq/L)', ...ANS.map(a => cel('RARE.moy', a))]], notes: [], fusion: [[0, 1], [2, 3]] });
    tab5('T16', "Evolution sur les cinq dernières années de l'activité volumique en H-3 aux puisards de drainage", [ligne('Activité volumique min (Bq/L)', 'PF.min'), ligne('Activité volumique max (Bq/L)', 'PF.max'), ligne('Activité volumique moyenne (Bq/L)', 'PF.moy')], [], 'Puisards de drainage');
    tab5('T17', "Evolution sur les cinq dernières années de l'activité volumique moyenne annuelle en H-3 au forage F42", [ligne('Activité volumique moyenne (Bq/L)', 'F42.moy')], [], 'Forage F42');
    const mo = (src, k) => { const x = src.m[k - 1]; return MOIS[k - 1] + ' : ' + (x ? (x.inf ? '< ' : '') + fmtNb(x.v, 0) : '*'); };
    const tq = c => R.ext[c] ? R.ext[c].t.map(x => x ? (x.inf ? '< ' : '') + fmtNb(x.v, 0) : '*') : ['*', '*', '*', '*'];
    const L18 = [];
    for (let i = 0; i < 3; i++) L18.push([i ? '' : 'Précipitations à ORPHEE (1)', '', ...[0, 1, 2, 3].map(q => mo(R.pluie, q * 3 + i + 1))]);
    for (const c of ['RA', 'RB', 'RC', 'RD', 'RE']) L18.push([c === 'RA' ? 'Regards du drain à - 4 m (2)' : '', c, ...tq(c)]);
    R.pf.codes.forEach((c, i) => L18.push([i ? '' : 'Puisards de drainage vers les sables de Fontainebleau (3)', c.replace(/^PF/, 'PF '), ...tq(c)]));
    for (let i = 0; i < 3; i++) L18.push([i ? '' : 'Forage F42 (4)', '', ...[0, 1, 2, 3].map(q => mo(R.f42, q * 3 + i + 1))]);
    T.push({ id: 'T18', titre: `Activité volumique en tritium des précipitations, des eaux de drainage et des eaux souterraines pour l'année ${N} en Bq/L`, entetes: [['Désignation', '', '1er trimestre (Bq/L)', '2e trimestre (Bq/L)', '3e trimestre (Bq/L)', '4e trimestre (Bq/L)']], lignes: L18,
      notes: ['(*) Humide ou sec : pas de prélèvement effectué', "(1) Mesure sur l'échantillon moyen mensuel", '(2) Mesures sur les échantillons (RA, RB, RC, RD, RE) prélevés trimestriellement', '(3) Mesures sur les échantillons des puisards de drainage prélevés trimestriellement', '(4) Mesure sur un échantillon ponctuel prélevé mensuellement'] });
    const obs = (id, lib) => evolution(S(id, N), S(id, N - 1), SERIE[id], lib);
    T.push({ id: 'T19', titre: 'Prélèvements internes installation – Synthèse des résultats des activités volumiques en Bq/L', entetes: [['', '', 'H-3 (Bq/L)', 'α (Bq/L)', 'β (Bq/L)', 'Co-60 (Bq/L)', 'Cs-137 (Bq/L)', 'Observation']], lignes: [
      ['OSIRIS', 'Puisard P3', c('P3.moy', N), '/', '/', '/', '/', obs('P3.moy', 'H-3')],
      ['', 'Vide annulaire (P1, P2, P3)', c('VA.h3', N), c('VA.a', N), c('VA.b', N), c('VA.co60', N), c('VA.cs137', N), [obs('VA.a', 'α'), obs('VA.b', 'β')].join(' ')],
      ['', 'Barbacanes', c('BARB.moy', N), '/', '/', '/', '/', obs('BARB.moy', 'H-3')],
      ['', 'Drain sous canal', c('DC.h3', N), c('DC.a', N), c('DC.b', N), c('DC.co60', N), c('DC.cs137', N), obs('DC.h3', 'H-3')],
      ['', 'Capacités', c('CAP.h3', N), '/', '/', '/', '/', obs('CAP.h3', 'H-3')],
      ['ISIS', 'Global Isis (N1, N2, LE, C3)', c('ISIS.h3', N), c('ISIS.a', N), c('ISIS.b', N), c('ISIS.co60', N), c('ISIS.cs137', N), obs('ISIS.h3', 'H-3')]], notes: [], fusion: [[0, 4]] });
    T.push({ id: 'T20', titre: 'Prélèvements externes installation – Synthèse des résultats des activités volumiques en H-3 en Bq/L', entetes: [['', 'H-3 (Bq/L)', 'Observation']], lignes: [
      ['Eaux des précipitations', c('PLUIE.moy', N), obs('PLUIE.moy')], ['Eaux des regards du drain -4 m', c('RARE.moy', N), obs('RARE.moy')],
      ['Eaux des puisards de drainage vers les sables de Fontainebleau', c('PF.moy', N), obs('PF.moy')], ['Forage F42', c('F42.moy', N), obs('F42.moy')]], notes: [] });

    /* Graphiques (mêmes titres que le rapport) */
    const serie5 = id => ANS.map(a => { const o = S(id, a); return { x: String(a), y: o ? o.v : null }; });
    const G = [
      { id: 'G1', titre: `${N} - Activité volumique du tritium au niveau du drain sous canal (Bq/L)`, type: 'ligne', unite: 'Bq/L', points: MOIS.map((m, i) => { const o = S('HDC.mois', N, periodeM(i + 1)); return { x: m.slice(0, 4) + '.', y: o ? o.v : null }; }) },
      { id: 'G2', titre: `${N} - Activité volumique du tritium au niveau des capacités (Bq/L)`, type: 'ligne', unite: 'Bq/L', points: MOIS.map((m, i) => { const o = S('CAP.mois', N, periodeM(i + 1)); return { x: m.slice(0, 4) + '.', y: o ? o.v : null }; }) },
      { id: 'G3', titre: "Evolution de l'activité volumique tritium au global ISIS (Bq/L)", type: 'ligne', unite: 'Bq/L', points: [].concat(...ANS.map(a => TRIM.map(t => { const o = S('ISIS.h3.T', a, t); return { x: t + ' ' + a, y: o ? o.v : null }; }))) },
      { id: 'G4', titre: "Evolution de l'activité annuelle tritium en Bq du global ISIS sur les 5 dernières années", type: 'barres', unite: 'Bq', points: serie5('ISIS.bq') },
      { id: 'G5', titre: 'Activité totale H-3 recueillie annuellement au drain sous canal (Bq)', type: 'ligne', unite: 'Bq', points: serie5('DC.bq') },
      { id: 'G6', titre: 'Volumes recueillis annuellement au drain sous canal (m3)', type: 'ligne', unite: 'm3', points: serie5('DC.vol') },
      { id: 'G7', titre: 'Activité volumique moyenne H-3 du drain sous canal (Bq/L)', type: 'ligne', unite: 'Bq/L', points: serie5('DC.h3') },
      { id: 'G8', titre: 'Activité volumique moyenne H-3 dans les eaux des capacités (Bq/L)', type: 'ligne', unite: 'Bq/L', points: serie5('CAP.h3') },
      { id: 'G9', titre: "Rapport d'activités Drain sous canal / Capacités (%)", type: 'ligne', unite: '%', points: serie5('CAP.ratio') }
    ];
    return { annee: N, ans: ANS, tableaux: T, graphiques: G, textes: textes(ctx, S, R), alertes };
  }
  /* observation automatique (comme la colonne « Observation » des tableaux 19 et 20) */
  function evolution(o, p, serie, lib) {
    if (!o) return '';
    const u = serie ? serie.u : '', f = serie ? serie.f : 0;
    const pre = lib ? lib + ' : ' : '';
    if (!p) return pre + 'pas de valeur pour l’année précédente';
    if (o.inf && p.inf) return pre + 'inférieur aux seuils de décision, comme l’année précédente';
    const e = p.v ? (o.v - p.v) / p.v : 0;
    const prec = `(${p.inf ? '< ' : ''}${supTxt(fmtNb(p.v, f))} ${u} l’année précédente)`;
    if (estStable(e)) return `${pre}stable ${prec}`;
    return `${pre}${e > 0 ? 'en augmentation' : 'en diminution'} de ${Math.round(Math.abs(e) * 100)} % ${prec}`;
  }
  /* Phrases chiffrées du rapport (à reprendre dans le texte) */
  function textes(ctx, S, R) {
    const N = +ctx.annee, out = [];
    const v = (id, an = N) => S(id, an), f = (id, an = N) => { const o = v(id, an); return o ? supTxt(fmtSerie(id, o)) : '—'; };
    const comp = (id, lib, u) => { const a = v(id), b = v(id, N - 1); if (!a) return; const e = b && b.v ? (a.v - b.v) / b.v : null;
      out.push(`${lib} : ${f(id)} ${u}${b ? `, ${e === null || estStable(e) ? 'stable' : e > 0 ? `en augmentation de ${Math.round(e * 100)} %` : `en diminution de ${Math.round(-e * 100)} %`} par rapport à ${N - 1} (${f(id, N - 1)} ${u})` : ''}.`); };
    const vt = v('TOTAL.vol'), vtp = v('TOTAL.vol', N - 1), at = v('TOTAL.bq'), atp = v('TOTAL.bq', N - 1);
    if (vt) out.push(`Le volume des eaux recueillies sous l’INB 40 au cours de l’année ${N} est de ${fmtNb(vt.v, 1)} m3${vtp ? ` (${fmtNb(vtp.v, 1)} m3 l’année précédente)` : ''}.`);
    if (at) out.push(`L’activité totale rejetée en tritium est de ${supTxt(fmtSci(at.v))} Bq${atp ? ` (${supTxt(fmtSci(atp.v))} Bq l’année précédente)` : ''}.`);
    comp('WS.vol', `Volume d’eau recueilli au joint water-stop en ${N}`, 'L');
    comp('WS.h3', 'Activité volumique moyenne en tritium au joint water-stop', 'Bq/L');
    if (R.hdc.moy !== null) out.push(`Drain sous canal (prélèvements du lundi, SPRE) : activité volumique moyenne mensuelle entre ${fmtNb(R.hdc.min, 0)} et ${fmtNb(R.hdc.max, 0)} Bq/L, moyenne annuelle ${fmtNb(R.hdc.moy, 0)} Bq/L (moyenne pondérée par les volumes : ${fmtNb(R.hdc.bqlPond, 0)} Bq/L).`);
    comp('DC.h3', 'Activité volumique moyenne annuelle en tritium du drain sous canal (LARP)', 'Bq/L');
    comp('DC.bq', 'Activité totale en tritium au drain sous canal', 'Bq');
    comp('CAP.h3', 'Activité volumique moyenne en tritium des capacités', 'Bq/L');
    comp('CAP.ratio', 'Rapport des activités volumiques tritium drain sous canal / capacités', '%');
    comp('OSIRIS.vol', 'Volume total recueilli aux puisards P1, P2 et P3', 'm3');
    if (R.puisards.P2.moy !== null) out.push(`Puisard P2 : activité volumique en tritium entre ${fmtNb(R.puisards.P2.min, 0)} et ${fmtNb(R.puisards.P2.max, 0)} Bq/L, moyenne ${fmtNb(R.puisards.P2.moy, 0)} Bq/L.`);
    if (R.puisards.P3.moy !== null) out.push(`Puisard P3 : activité volumique en tritium entre ${fmtNb(R.puisards.P3.min, 0)} et ${fmtNb(R.puisards.P3.max, 0)} Bq/L, moyenne ${fmtNb(R.puisards.P3.moy, 0)} Bq/L.`);
    if (R.barb.moy !== null) out.push(`Barbacanes : activité volumique en tritium entre ${fmtNb(R.barb.min, 0)} et ${fmtNb(R.barb.max, 0)} Bq/L, moyenne ${fmtNb(R.barb.moy, 0)} Bq/L${v('BARB.moy', N - 1) ? ` (${f('BARB.moy', N - 1)} Bq/L l’année précédente)` : ''}.`);
    if (R.isis.moy !== null) out.push(`Global ISIS : activité volumique moyenne trimestrielle en tritium entre ${fmtNb(min(R.isis.moyT), 0)} et ${fmtNb(max(R.isis.moyT), 0)} Bq/L, moyenne annuelle ${fmtNb(R.isis.moy, 0)} Bq/L${v('ISIS.h3', N - 1) ? ` (${f('ISIS.h3', N - 1)} Bq/L en ${N - 1})` : ''}.`);
    comp('ISIS.vol', 'Volume total des eaux recueillies à ISIS (N1, N2, LE, C3)', 'm3');
    comp('ISIS.bq', 'Activité annuelle tritium du global ISIS', 'Bq');
    for (const [c, lib] of [['N2', 'Point N2'], ['N3', 'Point C3']]) { const p = R.isis.pts.find(x => x.code === c); if (p && p.moy !== null) out.push(`${lib} : ${p.vol !== null ? `volume ${fmtNb(p.vol, 1)} m3, ` : ''}activité volumique en tritium entre ${fmtNb(p.min, 0)} et ${fmtNb(p.max, 0)} Bq/L, moyenne ${fmtNb(p.moy, 0)} Bq/L.`); }
    if (R.regards.moy !== null) out.push(`Regards RA et RE : activité volumique en tritium entre ${fmtNb(R.regards.min, 0)} et ${fmtNb(R.regards.max, 0)} Bq/L, moyenne ${fmtNb(R.regards.moy, 0)} Bq/L${v('RARE.moy', N - 1) ? ` (${f('RARE.moy', N - 1)} Bq/L l’année précédente)` : ''}.`);
    if (R.pf.moy !== null) out.push(`Puisards de drainage : activité volumique en tritium entre ${fmtNb(R.pf.min, 0)} et ${fmtNb(R.pf.max, 0)} Bq/L, moyenne ${fmtNb(R.pf.moy, 0)} Bq/L${v('PF.moy', N - 1) ? ` (${f('PF.moy', N - 1)} Bq/L l’année précédente)` : ''}.`);
    if (R.pluie.moy !== null) out.push(`Précipitations : activité volumique moyenne en tritium ${fmtNb(R.pluie.moy, 1)} Bq/L (min ${fmtNb(R.pluie.min, 0)}, max ${fmtNb(R.pluie.max, 0)} Bq/L)${v('PLUIE.moy', N - 1) ? `, ${f('PLUIE.moy', N - 1)} Bq/L l’année précédente` : ''}.`);
    comp('F42.moy', 'Forage F42 : activité volumique moyenne annuelle en H-3', 'Bq/L');
    return out;
  }

  /* ======================================================================================
     IMPORTS
     ====================================================================================== */
  /* Accès à une feuille lue par SheetJS (tableau de lignes), indices 1-based comme dans les macros */
  function grille(rows) {
    const g = (r, c) => { const row = rows[r - 1]; return row ? (row[c - 1] === undefined ? null : row[c - 1]) : null; };
    g.nbLignes = rows.length; g.nbCol = Math.max(0, ...rows.map(r => r.length));
    return g;
  }
  const feuille = (sheets, nom) => { const s = sheets.find(x => x.name.toLowerCase() === nom.toLowerCase()); return s ? grille(s.rows) : null; };
  function trouver(g, motif, r1 = 1, r2 = 60, c1 = 1, c2 = 40) {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (normPt(g(r, c)).includes(motif)) return { r, c };
    return null;
  }
  function trouverExact(g, lib, r1, r2, c1, c2) {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (normPt(g(r, c)) === lib) return { r, c };
    return null;
  }
  const ligneLibelle = (g, lib, r1, r2) => { for (let r = r1; r <= r2; r++) if (normPt(g(r, 1)) === lib || normPt(g(r, 2)) === lib) return r; return 0; };
  const colEntete = (g, r, c1, c2, lib, lib2) => { for (let c = c1; c <= c2; c++) { const k = normPt(g(r, c)); if (k === lib || (lib2 && k === lib2)) return c; } return 0; };
  /* LireMesure : valeur numérique ; « < » si symbole £ / « < » dans la cellule de gauche, ou (testIncert) incertitude vide */
  function lireMesure(g, r, c, testIncert) {
    if (r <= 0 || c <= 1) return null;
    let v = g(r, c), inf = false;
    if (v === null || v === '') return null;
    if (typeof v === 'string') { let s = v.trim(); if (s[0] === '<') { inf = true; s = s.slice(1).trim(); } v = num(s); if (v === null) return null; }
    else if (typeof v !== 'number') return null;
    const dr = g(r, c - 1); if (dr !== null && /[£<]/.test(String(dr))) inf = true;
    if (testIncert) { const ic = g(r, c + 2); if (ic === null || String(ic).trim() === '') inf = true; }
    return { v, inf };
  }
  function lireSomme(g, r, cEF, cMES) {   // eau filtrée + MES ; « < » seulement si les deux fractions sont « < »
    const a = lireMesure(g, r, cEF, false), b = cMES > 0 ? lireMesure(g, r, cMES, false) : null;
    if (!a && !b) return null;
    const x = a || { v: 0, inf: true }, y = b || { v: 0, inf: true };
    return { v: x.v + y.v, inf: x.inf && y.inf };
  }
  function datePrelevement(g) {
    const cel = trouver(g, 'VEMENT'); if (!cel) return null;
    for (let c = cel.c + 1; c <= cel.c + 12; c++) { const d = dateIso(g(cel.r, c)); if (d) return d; }
    return null;
  }

  /* Fichier résultat LARP (macros TypeFichier, ImporterPuisards, ImporterTrimestriel).
     sheets = [{ name, rows }] ; points = référentiel (alias du feuillet 3H). Renvoie { type, date, annee, ... , mesures:[...], manquants:[] } ;
     les mesures sont en Bq/m3 dans le fichier : converties en Bq/L. */
  function lireLarp(sheets, nomFichier, points) {
    const nom = String(nomFichier || '');
    const tab = feuille(sheets, 'tableau'), f3h = feuille(sheets, '3H');
    const formatAncien = () => { if (!tab) return false; const ef = trouver(tab, 'EAUFILTR'); if (!ef) return false; return colEntete(tab, ef.r + 1, ef.c, ef.c + 12, 'PI', 'PUISARDISIS') > 0 && colEntete(tab, ef.r + 1, ef.c, ef.c + 12, 'PI') === 0; };
    let type = '';
    if (/puisard/i.test(nom)) type = /ancien/i.test(nom) || formatAncien() ? 'ANCIENS-PUISARDS' : 'PUISARDS';
    else if (/trimestr/i.test(nom)) type = 'TRIMESTRIEL';
    else if (f3h) type = 'TRIMESTRIEL';
    else if (tab && trouver(tab, 'VIDEANNULAIRE')) type = formatAncien() ? 'ANCIENS-PUISARDS' : 'PUISARDS';
    if (!type) return { type: '', erreur: 'format non reconnu (ni Puisards, ni Anciens-Puisards, ni Trimestriel)' };
    if (type === 'TRIMESTRIEL') return lireTrimestriel(tab, f3h, points);
    return lirePuisards(tab, type);
  }
  function lirePuisards(ws, type) {
    if (!ws) return { type, erreur: "feuille 'tableau' absente" };
    const date = datePrelevement(ws); if (!date) return { type, erreur: 'date de prélèvement illisible' };
    const ef = trouver(ws, 'EAUFILTR'); if (!ef) return { type, erreur: "bloc 'Eau filtrée' introuvable" };
    const hr = ef.r + 1, mes = trouver(ws, 'SUSPENSION', ef.r, ef.r), bac = trouver(ws, 'BILANDESACTIVIT', 1, 80, 1, 3);
    const rBac = bac ? bac.r : 80;
    const cEF = [colEntete(ws, hr, ef.c, ef.c + 12, 'PI', 'PUISARDISIS'), colEntete(ws, hr, ef.c, ef.c + 12, 'VA', 'VIDEANNULAIRE')];
    const cMES = mes ? [colEntete(ws, hr, mes.c, mes.c + 12, 'PI', 'PUISARDISIS'), colEntete(ws, hr, mes.c, mes.c + 12, 'VA', 'VIDEANNULAIRE')] : [0, 0];
    const cBAC = [0, 0];
    if (bac) { const a = trouver(ws, 'PUISARDISIS', rBac, rBac + 3); if (a) cBAC[0] = a.c; const b = trouver(ws, 'VIDEANNULAIRE', rBac, rBac + 3); if (b) cBAC[1] = b.c; }
    if (!cEF[0] || !cEF[1]) return { type, erreur: 'colonnes PI / VA introuvables' };
    const s = semaine(date), annee = +date.slice(0, 4), per = periodeS(s);
    const mesures = [], manquants = [];
    const libs = [['A', 'A'], ['B', 'B'], ['60CO', 'CO60'], ['137CS', 'CS137']];
    ['PI', 'VA'].forEach((site, k) => {
      const r = ligneLibelle(ws, '3H', hr, rBac - 1);
      const m = lireMesure(ws, r, cEF[k], true);
      if (m) mesures.push({ point: site, periode: per, nucl: 'H3', valeur: m.v / 1000, inf: m.inf, date }); else manquants.push(site + ' 3H');
      for (const [lib, n] of libs) {
        let x = null;
        if (cBAC[k] > 0) x = lireMesure(ws, ligneLibelle(ws, lib, rBac, rBac + 15), cBAC[k], false);
        if (!x) x = lireSomme(ws, ligneLibelle(ws, lib, hr, rBac - 1), cEF[k], cMES[k]);
        if (x) mesures.push({ point: site, periode: per, nucl: n, valeur: x.v / 1000, inf: x.inf, date }); else manquants.push(site + ' ' + NUCL_TXT[n]);
      }
    });
    return { type, date, annee, semaine: s, periode: per, mesures, manquants };
  }
  function lireTrimestriel(ws, w3, points) {
    if (!ws || !w3) return { type: 'TRIMESTRIEL', erreur: "feuilles 'tableau' et/ou '3H' absentes" };
    const date = datePrelevement(ws); if (!date) return { type: 'TRIMESTRIEL', erreur: 'date de prélèvement illisible' };
    const q = trimestre(date), per = periodeT(q.t);
    const ef = trouver(ws, 'EAUFILTR'); if (!ef) return { type: 'TRIMESTRIEL', erreur: "colonne 'Eau filtrée' introuvable" };
    const hr = ef.r, cEF = ef.c + 1, mes = trouver(ws, 'SUSPENSION', hr, hr), bac = trouver(ws, 'BILANDESACTIVIT', hr, hr);
    const cMES = mes ? mes.c + 1 : 0, cBAC = bac ? bac.c + 1 : 0;
    // feuillet 3H : nom du point (colonne A) → résultat (colonne à droite de l'en-tête « 3H », à défaut D)
    const h = trouverExact(w3, '3H', 1, 15, 2, 10), cVal = h ? h.c + 1 : 4, pts3 = new Map();
    for (let r = 1; r <= w3.nbLignes; r++) { const k = normPt(w3(r, 1)); if (k && !pts3.has(k)) { const m = lireMesure(w3, r, cVal, true); if (m) pts3.set(k, m); } }
    const mesures = [], manquants = [], add = (point, nucl, m) => mesures.push({ point, periode: per, nucl, valeur: m.v / 1000, inf: m.inf, date });
    let m = lireMesure(ws, ligneLibelle(ws, '3H', hr, hr + 30), cEF, true); if (m) add('DC', 'H3', m); else manquants.push('DC 3H');
    for (const [lib, n] of [['A', 'A'], ['B', 'B'], ['60CO', 'CO60'], ['137CS', 'CS137']]) {
      const r = ligneLibelle(ws, lib, hr, hr + 30);
      let x = cBAC > 0 ? lireMesure(ws, r, cBAC, false) : null; if (!x) x = lireSomme(ws, r, cEF, cMES);
      if (x) add('DC', n, x); else manquants.push('DC ' + NUCL_TXT[n]);
    }
    m = lireMesure(ws, ligneLibelle(ws, '14C', hr, hr + 30), cEF, true); if (m) add('DC', 'C14', m); else manquants.push('DC 14C');
    const P = (points && points.length ? points : POINTS).filter(p => p.freq === 'T' && p.actif !== false && (p.alias || []).length && (p.nucls || []).includes('H3'));
    for (const p of P) {
      const al = (Array.isArray(p.alias) ? p.alias : String(p.alias || '').split(/[,;]/)).map(normPt).filter(Boolean);
      const k = al.find(a => pts3.has(a));
      if (k) add(p.code, 'H3', pts3.get(k)); else if (p.signaler !== false && p.signaler !== 0) manquants.push(p.code);
    }
    return { type: 'TRIMESTRIEL', date, annee: q.annee, trimestre: q.t, periode: per, mesures, manquants, points3H: [...pts3.keys()] };
  }

  /* Fichier « Saisie_….csv » de l'ancienne interface HTML (HDC / CAP / VOL) */
  const VOL_CSV = ['DC', 'D1', 'D2', 'D3', 'P1', 'P2', 'P3', 'N1', 'N2', 'N3', 'LE', 'SV', 'SM', 'MC', 'WS'];
  function lireSaisieCsv(texte) {
    const L = String(texte || '').replace(/^\ufeff/, '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    if (!L.length || !/BILAN_DES_EAUX_SAISIE/i.test(L[0])) return { erreur: "fichier CSV non reconnu (pas un fichier de l'interface de saisie)" };
    const annee = +(L[0].split(';')[2] || 0) || null, hdc = [], mesures = [], volumes = [], rejets = [];
    const capCle = { OSIRIS: 'CAP_OSIRIS', C1: 'CAP_C1', C2: 'CAP_C2', C3: 'CAP_C3', ISIS: 'CAP_ISIS' };
    for (const l of L.slice(1)) {
      const t = l.split(';');
      if (t.length < 4) { rejets.push('ligne incomplète : ' + l); continue; }
      const k = t[0].toUpperCase();
      if (k === 'HDC') { const d = dateIso(t[1]); if (!d) { rejets.push('H - DC : date illisible (' + t[1] + ')'); continue; } hdc.push({ date: d, debit: num(t[2]), act: num(t[3]) }); }
      else if (k === 'CAP') { const m = /^(\d{4})-(\d{2})$/.exec(t[1].trim()), p = capCle[t[2].trim().toUpperCase()], v = num(t[3]); if (!m || !p || v === null) { rejets.push('capacités : ligne invalide (' + l + ')'); continue; } mesures.push({ annee: +m[1], point: p, periode: 'M' + m[2], nucl: 'H3', valeur: v * 1e6, inf: false }); }
      else if (k === 'VOL') { const tr = +t[2], v = num(t[3]), p = t[1].trim().toUpperCase(); if (!VOL_CSV.includes(p)) { rejets.push('volume : point inconnu (' + t[1] + ')'); continue; } if (!(tr >= 1 && tr <= 4) || v === null) { rejets.push('volume : ligne invalide (' + l + ')'); continue; } volumes.push({ point: p, trimestre: tr, volume: ['SV', 'SM', 'MC', 'WS'].includes(p) ? v / 1000 : v }); }
      else rejets.push('ligne inconnue : ' + l);
    }
    return { annee, hdc, mesures, volumes, rejets };
  }

  /* ---------- Reprise d'un ancien bilan Excel (bilan_des_eaux_AAAA.xlsm / .xlsx) ----------
     Lit les valeurs saisies ou importées (pas les formules) de chaque feuille, et les tableaux récapitulatifs (historiques). */
  function lireAncienBilan(sheets, nomFichier) {
    const out = { annee: null, mesures: [], volumes: [], hdc: [], recap: [], depart: null, feuilles: [], alertes: [] };
    const S = n => { const s = sheets.find(x => x.name.trim().toLowerCase() === n.toLowerCase()); return s ? (out.feuilles.push(s.name), grille(s.rows)) : null; };
    // année : Accueil!C5, sinon « … en 2026 » dans un titre, sinon le nom du fichier
    const acc = S('Accueil');
    if (acc && num(acc(5, 3)) >= 2000 && num(acc(5, 3)) <= 2100) out.annee = num(acc(5, 3));
    if (!out.annee) for (const s of sheets) { const t = String((s.rows[0] || [])[0] || ''); const m = /en (20\d\d)/.exec(t); if (m) { out.annee = +m[1]; break; } }
    if (!out.annee) { const m = /(?:^|[^\d])(20\d\d)(?:[^\d]|$)/.exec(String(nomFichier || '').split(/[\\/]/).pop()); if (m) out.annee = +m[1]; }
    if (!out.annee) { out.erreur = "année du bilan introuvable (Accueil!C5, titres « … en AAAA » ou nom du fichier)"; return out; }
    const N = out.annee;
    const M = (point, periode, nucl, g, r, c, cInf) => { const v = num(g(r, c)); if (v === null) return; const fl = cInf ? String(g(r, cInf) || '') : ''; out.mesures.push({ point, periode, nucl, valeur: v / 1000, inf: /[<£]/.test(fl) }); };
    const V = (point, t, v) => { v = num(v); if (v !== null) out.volumes.push({ point, trimestre: t, volume: v }); };
    // T - WS : volumes en L (B, E, H, K), Bq/m3 (C, F, I, L)
    const ws = S('T - WS');
    if (ws) [['SV', 5], ['SM', 6], ['MC', 7], ['WS', 8]].forEach(([p, r]) => [0, 1, 2, 3].forEach(i => { const v = num(ws(r, 2 + 3 * i)); if (v !== null) out.volumes.push({ point: p, trimestre: i + 1, volume: v / 1000 }); M(p, 'T' + (i + 1), 'H3', ws, r, 3 + 3 * i); }));
    // DC-Puisard (ou ancienne feuille « T - DC P1 P2 P3 »)
    const dc = S('DC-Puisard') || (() => { const s = sheets.find(x => /^T - DC/i.test(x.name)); return s ? (out.feuilles.push(s.name), grille(s.rows)) : null; })();
    if (dc) {
      const CV = [3, 9, 15, 21], CA = [5, 11, 17, 23];
      [['DC', 5], ['D1', 6], ['D2', 7], ['D3', 8], ['PTOT', 9], ['P1', 10]].forEach(([p, r]) => CV.forEach((c, i) => V(p, i + 1, dc(r, c))));
      [['DC', 5], ['P1', 10], ['P2', 11], ['P3', 12]].forEach(([p, r]) => CA.forEach((c, i) => M(p, 'T' + (i + 1), 'H3', dc, r, c, c - 1)));
      if (/^alpha|α|^a$/i.test(String(dc(14, 4) || '')) || normTxt(dc(14, 4)) === 'a' || String(dc(14, 4) || '').includes('α')) {
        // disposition DC-Puisard : une ligne par radionucléide (16 α, 19 β, 22 ⁶⁰Co, 25 ¹³⁷Cs, 28 ¹⁴C), une colonne par trimestre
        [['A', 16], ['B', 19], ['CO60', 22], ['CS137', 25], ['C14', 28]].forEach(([n, r]) => CA.forEach((c, i) => M('DC', 'T' + (i + 1), n, dc, r, c, c - 1)));
      } else {
        // ancienne disposition : une ligne par trimestre (17, 19, 21, 23), une colonne par radionucléide (E α, I β, M ⁶⁰Co, Q ¹³⁷Cs, U ¹⁴C)
        [17, 19, 21, 23].forEach((r, i) => [['A', 5], ['B', 9], ['CO60', 13], ['CS137', 17], ['C14', 21]].forEach(([n, c]) => M('DC', 'T' + (i + 1), n, dc, r, c, c - 1)));
      }
      const h = trouverLigne(dc, /historique annuel\s+3h drain sous canal/i);
      if (h) for (let r = h + 2; r <= h + 14; r++) { const a = num(dc(r, 1)); if (!a || a < 1990 || a > 2100) continue; recap(out, 'DC.bq', a, dc(r, 3)); recap(out, 'DC.vol', a, dc(r, 5)); recap(out, 'DC.h3', a, dc(r, 7)); }
    }
    // T - N1 N2 C3 LE : volumes (C, I, O, U), Bq/m3 (E, K, Q, W) ; historiques trimestriel (A18:C37) et annuel (A40:C44)
    const ns = S('T - N1 N2 C3 LE');
    if (ns) {
      [['N1', 5], ['N2', 6], ['N3', 7], ['LE', 8]].forEach(([p, r]) => [3, 9, 15, 21].forEach((c, i) => { V(p, i + 1, ns(r, c)); M(p, 'T' + (i + 1), 'H3', ns, r, c + 2, c + 1); }));
      const ht = trouverLigne(ns, /historique trimestriel/i);
      if (ht) for (let r = ht + 1; r <= ht + 24; r++) { const m = /^T([1-4])\s+(20\d\d)$/.exec(String(ns(r, 1) || '').trim()); if (m) recap(out, 'ISIS.h3.T', +m[2], ns(r, 3), 'T' + m[1]); }
      const ha = trouverLigne(ns, /historique annuel/i);
      if (ha) for (let r = ha + 1; r <= ha + 10; r++) { const a = num(ns(r, 1)); if (a >= 1990 && a <= 2100) recap(out, 'ISIS.bq', a, ns(r, 3)); }
    }
    // T - Barbacanes : points listés en colonne B (lignes 4-40), Bq/m3 en E, I, M, Q
    const bb = S('T - Barbacanes');
    if (bb) for (let r = 4; r <= 40; r++) { const lib = String(bb(r, 2) || '').trim(); if (!/^B\d/i.test(lib)) continue; const code = lib.toUpperCase().replace(/-/g, '.'); [5, 9, 13, 17].forEach((c, i) => M(code, 'T' + (i + 1), 'H3', bb, r, c, c - 1)); }
    // T - RA RB RC RD RE : Bq/m3 en D, I, N, S ; puits à sable lignes 11-12
    const ra = S('T - RA RB RC RD RE');
    if (ra) for (let r = 5; r <= 14; r++) {
      const lib = normPt(ra(r, 1)); const code = /^R[A-E]$/.test(lib) ? lib : /33-1/.test(lib) ? 'PF33-1' : /35-1/.test(lib) ? 'PF35-1' : /35-2|SABLE35$|35$/.test(lib) ? 'PF35-2' : null;
      if (code) [4, 9, 14, 19].forEach((c, i) => M(code, 'T' + (i + 1), 'H3', ra, r, c, c - 1));
    }
    // M - Capacités : mois en A5:A16, GBq/m3 en B:F ; historique annuel (année, activité moyenne Bq/L, rapport)
    const cp = S('M - Capacités');
    if (cp) {
      for (let r = 5; r <= 16; r++) {
        const d = dateIso(cp(r, 1)); if (!d) continue;
        const an = +d.slice(0, 4), mo = +d.slice(5, 7);
        ['CAP_OSIRIS', 'CAP_C1', 'CAP_C2', 'CAP_C3', 'CAP_ISIS'].forEach((p, i) => { const v = num(cp(r, 2 + i)); if (v !== null) out.mesures.push({ annee: an, point: p, periode: periodeM(mo), nucl: 'H3', valeur: v * 1e6, inf: false }); });
      }
      const h = trouverLigne(cp, /historique annuel/i);
      if (h) for (let r = h + 1; r <= h + 16; r++) { const a = num(cp(r, 1)); if (a >= 1990 && a <= 2100) { recap(out, 'CAP.h3', a, cp(r, 2)); const x = num(cp(r, 3)); if (x !== null) recap(out, 'CAP.ratio', a, x * 100); } }
    }
    // H - DC : date de départ (C4), dates (C), débit (D), activité (E) des lignes 5 à 64
    const hd = S('H - DC');
    if (hd) {
      out.depart = dateIso(hd(4, 3));
      for (let r = 5; r <= 70; r++) { const d = dateIso(hd(r, 3)); if (!d) continue; const deb = num(hd(r, 4)), act = num(hd(r, 5)); if (deb === null && act === null) continue; out.hdc.push({ date: d, debit: deb, act }); }
    }
    // H - VA PI : semaine (A), date (B), VA D..L, PI O..W (Bq/m3, « < » à gauche)
    const vp = S('H - VA PI');
    if (vp) for (let r = 6; r <= 60; r++) {
      const s = num(vp(r, 1)); if (!s || s < 1 || s > 53) continue;
      const d = dateIso(vp(r, 2));
      [['VA', [4, 6, 8, 10, 12]], ['PI', [15, 17, 19, 21, 23]]].forEach(([p, cols]) => ['H3', 'A', 'B', 'CO60', 'CS137'].forEach((n, i) => {
        const v = num(vp(r, cols[i])); if (v === null) return;
        out.mesures.push({ annee: d ? +d.slice(0, 4) : N, point: p, periode: periodeS(s), nucl: n, valeur: v / 1000, inf: /[<£]/.test(String(vp(r, cols[i] - 1) || '')), date: d });
      }));
    }
    for (const m of out.mesures) if (!m.annee) m.annee = N;
    if (!out.feuilles.length) out.erreur = "aucune feuille du bilan des eaux reconnue (T - WS, DC-Puisard, M - Capacités, H - DC…)";
    return out;
  }
  function trouverLigne(g, re) { for (let r = 1; r <= g.nbLignes; r++) for (let c = 1; c <= 3; c++) if (re.test(String(g(r, c) || ''))) return r; return 0; }
  function recap(out, serie, annee, v, periode = '') { const x = num(v); if (x === null || !annee) return; out.recap.push({ serie, annee: +annee, periode, valeur: x, inf: false }); }

  /* ---------- Lecture d'un rapport Word (.docx) ----------
     Mini-analyseur XML (suffisant pour document.xml et les graphiques) */
  function xmlParse(s) {
    const root = { n: '#root', a: {}, k: [] }, pile = [root];
    const re = /<(\/?)([A-Za-z_][\w:.-]*)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<!--[\s\S]*?-->/g;
    let m;
    while ((m = re.exec(s))) {
      if (m[5] !== undefined) { pile[pile.length - 1].k.push(ent(m[5])); continue; }
      if (m[6] !== undefined) { pile[pile.length - 1].k.push(m[6]); continue; }
      if (!m[2]) continue;
      if (m[1]) { while (pile.length > 1) { const x = pile.pop(); if (x.n === m[2]) break; } continue; }
      const a = {}; const ra = /([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g; let x;
      while ((x = ra.exec(m[3] || ''))) a[x[1]] = ent(x[2] !== undefined ? x[2] : x[3]);
      const el = { n: m[2], a, k: [] };
      pile[pile.length - 1].k.push(el);
      if (!m[4]) pile.push(el);
    }
    return root;
  }
  function ent(s) { return s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (_, e) => e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1)) : { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[e.toLowerCase()]); }
  const enfants = (el, n) => el.k.filter(x => typeof x === 'object' && x.n === n);
  const enfant = (el, n) => el.k.find(x => typeof x === 'object' && x.n === n);
  function tous(el, n, out = []) { for (const x of el.k) if (typeof x === 'object') { if (x.n === n) out.push(x); else tous(x, n, out); } return out; }
  const SYMBOL = { F061: 'α', F062: 'β', F067: 'γ', F06D: 'µ', F0A3: '≤', F0B3: '≥', F03C: '<', F03E: '>', F0B1: '±' };
  /* texte d'un élément Word : exposants notés « ^ » (3,6.10^7), symboles (police Symbol) convertis */
  function texteW(el) {
    let s = '';
    const run = r => {
      const rpr = enfant(r, 'w:rPr'), va = rpr && enfant(rpr, 'w:vertAlign'), sup = va && va.a['w:val'] === 'superscript';
      for (const x of r.k) {
        if (typeof x !== 'object') continue;
        if (x.n === 'w:t') { const t = x.k.filter(y => typeof y === 'string').join('').replace(/[\uF000-\uF0FF]/g, ch => SYMBOL['F0' + ch.charCodeAt(0).toString(16).slice(-2).toUpperCase()] || ''); s += sup && /^\s*-?\d+\s*$/.test(t) && /10\s*$/.test(s) ? '^' + t.trim() : t; }
        else if (x.n === 'w:sym') s += SYMBOL[String(x.a['w:char'] || '').toUpperCase()] || '';
        else if (x.n === 'w:tab') s += ' ';
        else if (x.n === 'w:br' || x.n === 'w:cr') s += ' / ';
      }
    };
    const walk = e => { for (const x of e.k) { if (typeof x !== 'object') continue; if (x.n === 'w:r') run(x); else if (x.n === 'w:p') { if (s && !/ \/ $/.test(s)) s += ' / '; walk(x); } else if (!/^(w:tbl|w:pPr|w:rPr|w:tcPr)$/.test(x.n)) walk(x); } };
    walk(el);
    return s.replace(/^ \/ /, '').replace(/\s+/g, ' ').replace(/( \/ )+$/, '').trim();
  }
  /* tableaux du document : lignes de cellules (cellules fusionnées verticalement : texte de la cellule du dessus) */
  function tableauxWord(docXml) {
    const doc = xmlParse(docXml), body = tous(doc, 'w:body')[0] || doc, out = [];
    let legende = '', precedent = '';
    for (const el of body.k) {
      if (typeof el !== 'object') continue;
      if (el.n === 'w:p') { const t = texteW(el); if (/^(Tableau|Graphique)\s+\d+\s*:/i.test(t)) legende = t; if (t) precedent = t; continue; }
      if (el.n !== 'w:tbl') continue;
      const lignes = [], dessus = [];
      for (const tr of enfants(el, 'w:tr')) {
        const row = []; let col = 0;
        for (const tc of enfants(tr, 'w:tc')) {
          const pr = enfant(tc, 'w:tcPr'), span = pr && enfant(pr, 'w:gridSpan') ? +enfant(pr, 'w:gridSpan').a['w:val'] || 1 : 1;
          const vm = pr && enfant(pr, 'w:vMerge');
          let t = texteW(tc);
          if (vm && vm.a['w:val'] !== 'restart') t = dessus[col] || '';
          for (let i = 0; i < span; i++) { row.push(t); dessus[col + i] = t; }
          col += span;
        }
        lignes.push(row);
      }
      out.push({ legende, lignes, precedent });
      legende = ''; precedent = '';
    }
    return out;
  }
  /* « 3,6.10^7 », « 7,01. 10^7 », « < 0,1 », « <2,81 », « 0,76 % », « 43.22 » → { v, inf } */
  function nombreRapport(s) {
    let t = String(s ?? '').replace(/[\s\u00a0\u202f]/g, '');
    if (!t || /^[(*/]|^-$|^—$/.test(t)) return null;
    let inf = false;
    if (/^[<≤]/.test(t)) { inf = true; t = t.slice(1); }
    t = t.replace(/%$/, '').replace(/\*+$|\(\d\)$/, '');
    let m = /^(\d+(?:[.,]\d+)?)[.,x×*]?10\^?(-?\d+)$/.exec(t);
    if (m && /\^|[.,x×*]10/.test(t)) return { v: +m[1].replace(',', '.') * Math.pow(10, +m[2]), inf };
    m = /^(\d+(?:[.,]\d+)?)(?:E|e)([-+]?\d+)$/.exec(t); if (m) return { v: +m[1].replace(',', '.') * Math.pow(10, +m[2]), inf };
    const v = num(t); return v === null ? null : { v, inf };
  }
  /* Repérage des tableaux du rapport et de leurs lignes → séries annuelles (récapitulatif) et données de l'année */
  function lireWord(docXml, charts, nomFichier) {
    const T = tableauxWord(docXml), out = { annee: null, recap: [], mesures: [], volumes: [], tableaux: 0, reconnus: [], ecarts: [], nonReconnus: [] };
    const plain = xmlParse(docXml); const tout = texteW(tous(plain, 'w:body')[0] || plain);
    let m = /Ann[ée]e\s+(20\d\d)/.exec(tout) || /de l[’']ann[ée]e\s+(20\d\d)/i.exec(tout);
    if (m) out.annee = +m[1];
    if (!out.annee) { m = /(20\d\d)/.exec(String(nomFichier || '').split(/[\\/]/).pop()); if (m) out.annee = +m[1]; }
    const vu = new Map();
    const put = (serie, annee, x, periode = '', conv) => {
      if (!x || !annee) return;
      const v = conv ? conv(x.v) : x.v, k = serie + '|' + annee + '|' + periode;
      if (vu.has(k)) { const p = vu.get(k); if (Math.abs(p.valeur - v) > Math.abs(v) * 0.02 + 1e-9) out.ecarts.push({ serie, annee, periode, garde: p.valeur, ecarte: v }); return; }
      const r = { serie, annee: +annee, periode, valeur: v, inf: x.inf }; vu.set(k, r); out.recap.push(r);
    };
    const ansDe = row => row.map(c => { const y = /^(20\d\d)$/.exec(String(c).trim()); return y ? +y[1] : null; });
    for (const tb of T) {
      out.tableaux++;
      const L = tb.lignes; if (!L.length) continue;
      // en-tête : deux premières lignes du tableau et paragraphe qui le précède (titre des tableaux de la lettre
      // dans un document produit par l'application)
      const leg = normTxt(tb.legende), entete = normTxt(L.map(r => r.join(' ')).slice(0, 2).join(' ') + ' ' + (tb.legende ? '' : tb.precedent || ''));
      let iAns = L.findIndex(r => ansDe(r).filter(Boolean).length >= 3), ans = iAns >= 0 ? ansDe(L[iAns]) : null;
      const lignesValeurs = (fn) => { if (!ans) return; for (let i = iAns + 1; i < L.length; i++) { const r = L[i]; const lib = normTxt(r.slice(0, ans.findIndex(Boolean)).join(' ')); r.forEach((c, j) => { if (ans[j]) fn(lib, ans[j], nombreRapport(c), i); }); } };
      const reconnu = nom => out.reconnus.push((tb.legende ? tb.legende.replace(/\s*:.*/, '') + ' — ' : '') + nom);
      if (/effluents liquides/.test(entete)) {
        reconnu('activité tritium dans les effluents liquides');
        lignesValeurs((lib, an, x) => { const k = /osiris|vide/.test(lib) ? 'OSIRIS' : /isis/.test(lib) ? 'ISIS' : null; if (!k) return; put(k + (/\bm3\b/.test(lib) ? '.vol' : '.bq'), an, x); });
      } else if (/drain sous canal et des capacites/.test(entete)) {
        reconnu('drain sous canal et capacités');
        lignesValeurs((lib, an, x) => {
          if (/^drain/.test(lib)) { if (/bq m 3/.test(lib)) put('DC.h3', an, x, '', v => v / 1000); else if (/\bm3\b/.test(lib)) put('DC.vol', an, x); else put('DC.bq', an, x); }
          else if (/^capacites/.test(lib)) put('CAP.h3', an, x, '', v => v / 1000);
          else if (/rapport/.test(lib)) put('CAP.ratio', an, x);
        });
      } else if (/^tableau 1\b/.test(leg) || /enceinte du reacteur/.test(leg)) {
        reconnu('enceinte du réacteur Osiris');
        lignesValeurs((lib, an, x) => { if (!/water stop|\bws\b/.test(lib)) return; if (/volume/.test(lib)) put('WS.vol', an, x); else if (/kbq/.test(lib)) put('WS.h3', an, x, '', v => v * 1000); else if (/bq/.test(lib)) put('WS.h3', an, x); });
      } else if (/(drain sous canal|vide annulaire|global isis)/.test(leg) && /annuelles en/.test(leg)) {
        const pre = /drain sous canal/.test(leg) ? 'DC' : /vide annulaire/.test(leg) ? 'VA' : 'ISIS';
        reconnu(pre + ' α, β, ⁶⁰Co, ¹³⁷Cs');
        lignesValeurs((lib, an, x, i) => { const raw = String(L[i][0] || ''); const n = /α/.test(raw) ? 'a' : /β/.test(raw) ? 'b' : /60/.test(raw) ? 'co60' : /137/.test(raw) ? 'cs137' : null; if (n) put(pre + '.' + n, an, x); });
      } else if (/prelevements trimestriels analyses par le larp/.test(leg)) {
        reconnu('drain sous canal ³H (LARP)');
        lignesValeurs((lib, an, x) => { if (/volumique/.test(lib)) put('DC.h3', an, x); else if (/totale/.test(lib)) put('DC.bq', an, x); });
      } else if (/eaux des capacites et le rapport/.test(leg)) {
        reconnu('capacités et rapport drain / capacités');
        lignesValeurs((lib, an, x) => { if (/rapport/.test(lib)) put('CAP.ratio', an, x); else if (/capacites/.test(lib)) put('CAP.h3', an, x); });
      } else if (/drain sous canal et des capacites en (20\d\d)/.test(leg)) {
        const an = +/en (20\d\d)/.exec(leg)[1]; reconnu('drain sous canal et capacités par trimestre ' + an);
        for (const r of L.slice(1)) {
          const lib = normTxt(r[0]), vals = r.slice(1, 5).map(nombreRapport);
          vals.forEach((x, i) => {
            if (!x) return;
            if (/^volume/.test(lib)) out.volumes.push({ annee: an, point: 'DC', trimestre: i + 1, volume: x.v });
            else if (/recueillie au drain/.test(lib) && /volumique/.test(lib)) out.mesures.push({ annee: an, point: 'DC', periode: 'T' + (i + 1), nucl: 'H3', valeur: x.v, inf: x.inf });
            else if (/capacites/.test(lib)) put('CAP.T', an, x, 'T' + (i + 1));
          });
        }
      } else if (/puisards p1 p2 et p3/.test(leg)) {
        reconnu('puisards P1, P2, P3 (volume)'); lignesValeurs((lib, an, x) => put('OSIRIS.vol', an, x));
      } else if (/au puisard p2/.test(leg) || /au puisard p3/.test(leg)) {
        const p = /p2/.test(leg) ? 'P2' : 'P3'; reconnu('puisard ' + p);
        lignesValeurs((lib, an, x) => { if (/vide annulaire/.test(lib)) put('VA.h3', an, x); else if (/min/.test(lib)) put(p + '.min', an, x); else if (/max/.test(lib)) put(p + '.max', an, x); else if (/moyenne/.test(lib)) put(p + '.moy', an, x); });
      } else if (/trimestrielles en 3h des eaux des barbacanes/.test(leg)) {
        const an = out.annee; reconnu('barbacanes par zone et par trimestre');
        for (const r of L.slice(1)) { const z = /sud est/.test(normTxt(r[0])) ? 'SE' : /nord est/.test(normTxt(r[0])) ? 'NE' : /nord ouest/.test(normTxt(r[0])) ? 'NO' : /sud ouest/.test(normTxt(r[0])) ? 'SO' : null; if (z) r.slice(1, 5).forEach((c, i) => put('BARB.' + z + '.T', an, nombreRapport(c), 'T' + (i + 1))); }
      } else if (/pour les barbacanes/.test(leg)) {
        reconnu('barbacanes min / max / moyenne'); lignesValeurs((lib, an, x) => put('BARB.' + (/min/.test(lib) ? 'min' : /max/.test(lib) ? 'max' : 'moy'), an, x));
      } else if (/au point (n2|c3)/.test(leg)) {
        const p = /point n2/.test(leg) ? 'N2' : 'N3'; reconnu('point ' + (p === 'N2' ? 'N2' : 'C3'));
        lignesValeurs((lib, an, x) => put(p + '.' + (/volume/.test(lib) ? 'vol' : /min/.test(lib) ? 'min' : /max/.test(lib) ? 'max' : 'moy'), an, x));
      } else if (/points ra et re/.test(leg)) {
        reconnu('regards RA et RE');
        lignesValeurs((lib, an, x) => { if (/ra et re/.test(lib)) put('RARE.moy', an, x); else { const p = /point ra/.test(lib) ? 'RA' : /point re/.test(lib) ? 'RE' : null; if (p) put(p + (/min/.test(lib) ? '.min' : '.max'), an, x); } });
      } else if (/puisards de drainage/.test(leg) && /cinq dernieres/.test(leg)) {
        reconnu('puisards de drainage'); lignesValeurs((lib, an, x) => put('PF.' + (/min/.test(lib) ? 'min' : /max/.test(lib) ? 'max' : 'moy'), an, x));
      } else if (/forage f42/.test(leg) && /cinq dernieres/.test(leg)) {
        reconnu('forage F42'); lignesValeurs((lib, an, x) => put('F42.moy', an, x));
      } else if (/precipitations des eaux de drainage/.test(leg)) {
        const mm2 = /annee (20\d\d)/.exec(leg), an = out.annee || (mm2 ? +mm2[1] : null); reconnu('précipitations, regards, puisards de drainage, F42 (' + an + ')');
        let bloc = '';
        for (const r of L.slice(1)) {
          const lib = normTxt(r[0]); if (lib) bloc = lib;
          if (/precipitations|forage/.test(bloc)) r.slice(2, 6).forEach(c => { const mo = /^\s*([^\s:]+)\s*:\s*(.*)$/.exec(c); if (!mo) return; const k = MOIS.findIndex(x => normTxt(x) === normTxt(mo[1])); const x = nombreRapport(mo[2]); if (k >= 0 && x) out.mesures.push({ annee: an, point: /forage/.test(bloc) ? 'F42' : 'PLUIE', periode: periodeM(k + 1), nucl: 'H3', valeur: x.v, inf: x.inf }); });
          else { const code = normPt(r[1]).replace(/^PF/, 'PF'); const p = /^R[A-E]$/.test(code) ? code : /^PF\d/.test(code) ? code : null; if (p) r.slice(2, 6).forEach((c, i) => { const x = nombreRapport(c); if (x) out.mesures.push({ annee: an, point: p, periode: 'T' + (i + 1), nucl: 'H3', valeur: x.v, inf: x.inf }); }); }
        }
      } else if (/prelevements internes/.test(leg)) {
        reconnu('synthèse interne'); const an = out.annee;
        for (const r of L.slice(1)) { const lib = normTxt(r[1]); if (/global isis/.test(lib)) put('ISIS.h3', an, nombreRapport(r[2])); }
      } else if (/prelevements externes/.test(leg)) {
        reconnu('synthèse externe'); const an = out.annee;
        for (const r of L.slice(1)) { const lib = normTxt(r[0]), x = nombreRapport(r[1]); if (/precipitations/.test(lib)) put('PLUIE.moy', an, x); else if (/regards/.test(lib)) put('RARE.moy', an, x); else if (/puisards de drainage/.test(lib)) put('PF.moy', an, x); else if (/f42/.test(lib)) put('F42.moy', an, x); }
      } else if (L.length > 1) out.nonReconnus.push(tb.legende || L[0].join(' | ').slice(0, 80));
    }
    // graphiques (données mises en cache dans le document) : complètent les tableaux
    for (const ch of charts || []) lireGraphiqueWord(ch, put, out);
    for (const x of out.mesures) x.source = nomFichier;
    return out;
  }
  function lireGraphiqueWord(xml, put, out) {
    const d = xmlParse(xml), titre = normTxt(tous(d, 'a:t').map(t => t.k.join('')).join(''));
    const series = tous(d, 'c:ser').map(s => {
      const cache = (n) => { const e = tous(s, n)[0]; if (!e) return []; return tous(e, 'c:pt').map(p => ({ i: +p.a.idx, v: (tous(p, 'c:v')[0] || { k: [''] }).k.join('') })); };
      const fc = tous(tous(s, 'c:val')[0] || tous(s, 'c:yVal')[0] || { k: [] }, 'c:formatCode')[0], pctFmt = !!fc && /%/.test(fc.k.join(''));
      const cat = cache('c:cat').length ? cache('c:cat') : cache('c:xVal'), vals = cache('c:val').length ? cache('c:val') : cache('c:yVal');
      const nom = normTxt((tous(s, 'c:tx')[0] ? tous(tous(s, 'c:tx')[0], 'c:v').map(v => v.k.join('')).join('') : ''));
      return { nom, cat, vals, pctFmt };
    });
    const paires = s => s.vals.map(v => { const c = s.cat.find(x => x.i === v.i); return { c: c ? c.v : '', v: num(v.v) }; }).filter(p => p.v !== null);
    const an = c => { const x = num(c); return x && x > 1990 && x < 2100 ? x : null; };
    const moisDe = c => { const x = num(c); if (!x || x < 20000) return null; const d = dateIso(x); return d ? { a: +d.slice(0, 4), m: +d.slice(5, 7) } : null; };
    const s0 = series[0]; if (!s0) return;
    let fait = '';
    if (/drain sous canal/.test(titre) && /niveau du drain/.test(titre)) { const s = series.find(x => /volumique/.test(x.nom)) || s0; paires(s).forEach(p => { const d = moisDe(p.c); if (d) put('HDC.mois', d.a, { v: p.v, inf: false }, periodeM(d.m)); }); fait = 'drain sous canal mensuel'; }
    else if (/niveau des capacites/.test(titre)) { paires(s0).forEach(p => { const d = moisDe(p.c); if (d) put('CAP.mois', d.a, { v: p.v, inf: false }, periodeM(d.m)); }); fait = 'capacités mensuel'; }
    else if (/eaux d isis/.test(titre) || (/global isis/.test(titre) && /volumique/.test(titre))) { paires(s0).forEach(p => { const m = /^T([1-4])\s*(20\d\d)$/.exec(String(p.c).trim()); if (m) put('ISIS.h3.T', +m[2], { v: p.v, inf: false }, 'T' + m[1]); }); fait = 'global ISIS trimestriel'; }
    else if (/activite annuelle tritium/.test(titre) && /isis/.test(titre)) { paires(s0).forEach(p => put('ISIS.bq', an(p.c), { v: p.v, inf: false })); fait = 'ISIS annuel (Bq)'; }
    else if (/activite totale/.test(titre) && /drain sous canal/.test(titre)) { paires(s0).forEach(p => put('DC.bq', an(p.c), { v: p.v, inf: false })); fait = 'drain sous canal annuel (Bq)'; }
    else if (/volumes recueillis/.test(titre) && /drain sous canal/.test(titre)) { paires(s0).forEach(p => put('DC.vol', an(p.c), { v: p.v, inf: false })); fait = 'drain sous canal annuel (m3)'; }
    else if (/activite volumique/.test(titre) && /annuelle du drain sous canal/.test(titre)) { paires(s0).forEach(p => put('DC.h3', an(p.c), { v: p.v, inf: false })); fait = 'drain sous canal annuel (Bq/L)'; }
    else if (/eaux des capacites/.test(titre) && /moyenne/.test(titre)) { paires(s0).forEach(p => put('CAP.h3', an(p.c), { v: p.v, inf: false })); fait = 'capacités annuel'; }
    else if (/rapport d activites/.test(titre)) { paires(s0).forEach(p => put('CAP.ratio', an(p.c), { v: s0.pctFmt || p.v < 0.05 ? p.v * 100 : p.v, inf: false })); fait = 'rapport drain / capacités'; }
    if (fait) out.reconnus.push('graphique — ' + fait);
  }

  /* ---------- Rapport d'analyses du LASE (capacités) : texte du PDF, valeurs ³H en GBq/m3 ---------- */
  function cleCap(nom) {
    const n = normTxt(nom);
    if (/piscine\s*osiris/.test(n)) return 'CAP_OSIRIS';
    if (/piscine\s*isis/.test(n)) return 'CAP_ISIS';
    const m = /canal\s*([123])/.exec(n); if (m) return 'CAP_C' + m[1];
    return null;
  }
  function nombreOCR(s) {   // confusions fréquentes de la conversion PDF / reconnaissance optique (S→5, O→0)
    const t = s.replace(/\s+/g, '').replace(/[Ss](?=[.,]\d)/, '5').replace(/[Oo](?=[\d.,])/g, '0').replace(/(\d)[Oo]/g, '$10').replace(',', '.').replace('−', '-');
    const x = Number(t); return isFinite(x) ? x : null;
  }
  function analyserLase(texte, source) {
    const rapport = (/RAPPORT D'ANALYSES N°\s*:\s*([A-Z0-9-]+(?:\s*V\s*-?\s*\d+)?)/i.exec(texte) || [])[1] || source || 'Rapport';
    texte = String(texte).replace(/³/g, '3').replace(/\u00a0/g, ' ');
    const vals = [];
    for (const m of texte.split(/[EÉ]chantillon\s*:/i).slice(1)) {
      const tete = /^\s*([^\n|]+?)\s+(\d{1,2})\/(\d{4})/.exec(m); if (!tete) continue;
      const cle = cleCap(tete[1]); if (!cle) continue;
      let v = null, inf = false;
      const r = /3\s*H\s*[=:]?\s*([0-9OoSs][0-9OoSs.,]*\s*E\s*[-+−]?\s*[0-9Oo]+)/i.exec(m) || /3\s*H\s*=\s*(\d+[.,]\d+)/i.exec(m);
      if (r) v = nombreOCR(r[1]);
      else { const r2 = /3\s*H\s*<\s*LD[^|]*?LD\s*=\s*([0-9OoSs][0-9OoSs.,]*\s*E\s*[-+−]?\s*[0-9Oo]+)/i.exec(m); if (r2) { v = nombreOCR(r2[1]); inf = true; } }
      if (v === null) continue;
      vals.push({ id: rapport + '|' + cle + '|' + tete[2] + '/' + tete[3], cle, nom: tete[1].trim(), mois: +tete[2], annee: +tete[3], gbq: v, inf });
    }
    return { rapport, vals };
  }

  /* ======================================================================================
     ANALYSES : comparaisons et calculs complémentaires (repris des commentaires du rapport Word)
     ====================================================================================== */
  const pctTxt = e => fmtDec(Math.abs(e) * 100, Math.abs(e) < 0.1 ? 1 : 0) + ' %';
  const sensTxt = e => e === null ? '' : estStable(e) ? 'stable' : e > 0 ? 'augmentation' : 'diminution';
  /* comparaison de toutes les séries entre l'année N et une année de référence */
  function comparer(ctx, N, ref = N - 1) {
    return SERIES.map(s => {
      const a = valeurSerie(s.id, N, ctx), b = valeurSerie(s.id, ref, ctx);
      const ecart = a && b ? a.v - b.v : null, pct = a && b && b.v ? (a.v - b.v) / Math.abs(b.v) : null, facteur = a && b && b.v ? a.v / b.v : null;
      const bothInf = a && b && a.inf && b.inf;
      return { id: s.id, l: s.l, u: s.u, f: s.f, a, b, ecart, pct, facteur, sens: bothInf ? 'inférieur aux seuils' : sensTxt(pct), texte: a ? evolution(a, b, s) : '' };
    });
  }
  /* plage d'une série sur les nb dernières années (« depuis 2021, l'activité varie entre 0,8 et 1,7 MBq ») */
  function plage(ctx, id, N, nb = 5) {
    const l = []; for (let a = N - nb + 1; a <= N; a++) { const o = valeurSerie(id, a, ctx); if (o) l.push({ annee: a, v: o.v, inf: o.inf }); }
    if (!l.length) return null;
    const mi = l.reduce((x, y) => y.v < x.v ? y : x), ma = l.reduce((x, y) => y.v > x.v ? y : x);
    return { min: mi, max: ma, moy: moy(l.map(x => x.v)), n: l.length, de: N - nb + 1, a: N, valeurs: l };
  }
  /* droite des moindres carrés y = a·x + b (x = rang), coefficient de détermination R² */
  function tendance(ys) {
    const p = ys.map((y, i) => ({ x: i, y })).filter(q => q.y !== null && q.y !== undefined && isFinite(q.y));
    if (p.length < 3) return null;
    const n = p.length, mx = p.reduce((a, q) => a + q.x, 0) / n, my = p.reduce((a, q) => a + q.y, 0) / n;
    const sxx = p.reduce((a, q) => a + (q.x - mx) ** 2, 0), sxy = p.reduce((a, q) => a + (q.x - mx) * (q.y - my), 0), syy = p.reduce((a, q) => a + (q.y - my) ** 2, 0);
    if (!sxx) return null;
    const pente = sxy / sxx, origine = my - pente * mx, r2 = syy ? (sxy * sxy) / (sxx * syy) : 1;
    return { pente, origine, r2, n, moyenne: my, debut: origine + pente * p[0].x, fin: origine + pente * p[n - 1].x, x0: p[0].x, x1: p[n - 1].x };
  }
  /* tendance mensuelle d'une série (capacités, drain sous canal) sur l'année N : pente par mois, variation sur 12 mois, linéarité */
  function tendanceMensuelle(ctx, id, N) {
    const ys = []; for (let k = 1; k <= 12; k++) { const o = valeurSerie(id, N, ctx, periodeM(k)); ys.push(o ? o.v : null); }
    const t = tendance(ys); if (!t) return null;
    const annuel = t.moyenne ? t.pente * 12 / t.moyenne : null;
    return Object.assign(t, { serie: id, annee: N, valeurs: ys, variationAnnuelle: annuel, lineaire: t.r2 >= 0.9 });
  }
  /* évolution de l'activité rejetée A = V × C entre N-1 et N : part due au volume et part due à l'activité volumique
     (décomposition symétrique, la somme des deux effets est exactement la variation de l'activité) */
  function effetVolume(ctx, N, cle = 'DC') {
    const ids = { DC: ['DC.vol', 'DC.h3', 'DC.bq'], OSIRIS: ['OSIRIS.vol', null, 'OSIRIS.bq'], ISIS: ['ISIS.vol', null, 'ISIS.bq'] }[cle];
    const g = (id, a) => { const o = id ? valeurSerie(id, a, ctx) : null; return o ? o.v : null; };
    const V1 = g(ids[0], N), V0 = g(ids[0], N - 1);
    let C1 = g(ids[1], N), C0 = g(ids[1], N - 1);
    const A1 = g(ids[2], N), A0 = g(ids[2], N - 1);
    // activité et volume connus : concentration moyenne = A / V, pour que la variation soit exactement A(N) − A(N-1)
    if (A1 !== null && V1) C1 = A1 / V1 / 1000;
    if (A0 !== null && V0) C0 = A0 / V0 / 1000;
    if ([V1, V0, C1, C0].some(x => x === null)) return null;
    const a1 = A1 !== null ? A1 : V1 * C1 * 1000, a0 = A0 !== null ? A0 : V0 * C0 * 1000;
    const eV = (V1 - V0) * (C0 + C1) / 2 * 1000, eC = (C1 - C0) * (V0 + V1) / 2 * 1000, dA = V1 * C1 * 1000 - V0 * C0 * 1000;
    return { cle, N, V0, V1, C0, C1, A0: a0, A1: a1, dA, effetVolume: eV, effetActivite: eC, partVolume: dA ? eV / dA : null, dominant: Math.abs(eV) >= Math.abs(eC) ? 'volume' : 'activité volumique' };
  }
  /* valeurs atypiques : écart d'un facteur ≥ 5 (par défaut) avec la médiane des autres valeurs du même point dans l'année
     (ex. P2 2023 : 15 Bq/L au T1 pour ~700 Bq/L habituellement) */
  function mediane(l) { const x = l.filter(v => v !== null && v !== undefined && isFinite(v)).sort((a, b) => a - b); if (!x.length) return null; const m = Math.floor(x.length / 2); return x.length % 2 ? x[m] : (x[m - 1] + x[m]) / 2; }
  function atypiques(R, facteur = 5) {
    const out = [];
    const test = (point, lib, vals, perLib, min = 3) => vals.forEach((v, i) => {
      if (!v || v.inf || !isFinite(v.v)) return;
      const autres = vals.filter((w, j) => j !== i && w && !w.inf).map(w => w.v);
      if (autres.length < min) return;
      const md = mediane(autres); if (!md || md <= 0 || v.v <= 0) return;
      const r = v.v / md;
      if (r >= facteur || r <= 1 / facteur) out.push({ point, libelle: lib, periode: perLib(i), v: v.v, mediane: md, ratio: r });
    });
    const tri = (c, lib, t) => test(c, lib, t, i => TRIM[i]);
    tri('DC', 'Drain sous canal', R.dc.t.map(x => x.m));
    for (const c of ['P1', 'P2', 'P3']) tri(c, 'Puisard ' + c, R.puisards[c].t.map(x => x.m));
    for (const p of R.isis.pts) tri(p.code, p.libelle, p.t.map(x => x.m));
    for (const p of R.barb.pts) tri(p.code, 'Barbacane ' + p.code, p.t);
    for (const [c, p] of Object.entries(R.ext)) tri(c, c, p.t);
    test('HDC', 'Drain sous canal (lundis)', R.hdc.mois.map(m => m.bql === null ? null : { v: m.bql, inf: false }), i => MOIS[i], 3);
    return out;
  }
  /* points sans prélèvement (secs) : trimestres sans résultat, « aucune venue d'eau » si aucun trimestre */
  function sansPrelevement(R, points) {
    // points dont l'absence n'est pas signalée (référentiel : « signaler » décoché, ex. RB, RC, RD, SV, SM, MC) : ignorés
    const pts = (points && points.length ? points : POINTS).filter(p => p.actif !== false && p.actif !== 0 && p.freq === 'T' && (p.nucls || []).includes('H3') && p.signaler !== false && p.signaler !== 0);
    const val = c => {
      if (c === 'DC') return R.dc.t.map(x => x.m);
      if (R.puisards[c]) return R.puisards[c].t.map(x => x.m);
      const i = R.isis.pts.find(x => x.code === c); if (i) return i.t.map(x => x.m);
      const b = R.barb.pts.find(x => x.code === c); if (b) return b.t;
      if (R.ext[c]) return R.ext[c].t;
      const w = R.ws.find(x => x.code === c); if (w) return w.t.map(x => x.m);
      return null;
    };
    const out = [], aDesDonnees = g => pts.some(p => p.groupe === g && (val(p.code) || []).some(Boolean));
    for (const p of pts) { if (!aDesDonnees(p.groupe)) continue; const v = val(p.code); if (!v) continue; const manq = TRIM.filter((t, i) => !v[i]); if (manq.length) out.push({ code: p.code, libelle: p.libelle, groupe: p.groupe, manquants: manq, sec: manq.length === 4 }); }
    return out;
  }
  /* comparaison point par point (moyenne annuelle ³H) entre N et N-1 */
  function comparerPoints(R, Rp) {
    const lst = (X) => {
      const m = new Map();
      if (!X) return m;
      const add = (code, groupe, v) => { if (v !== null && v !== undefined) m.set(code, { groupe, v }); };
      add('DC', 'VA', X.dc.bql); for (const c of ['P1', 'P2', 'P3']) add(c, 'VA', X.puisards[c].moy);
      for (const p of X.isis.pts) add(p.code, 'ISIS', p.moy);
      for (const p of X.barb.pts) add(p.code, 'BARB' + (p.zone ? ' ' + p.zone : ''), p.moy);
      for (const [c, p] of Object.entries(X.ext)) add(c, 'EXT', p.moy);
      for (const p of X.ws) add(p.code, 'WS', p.bql);
      return m;
    };
    const a = lst(R), b = lst(Rp), out = [];
    for (const [code, x] of a) { const y = b.get(code); out.push({ code, groupe: x.groupe, n: x.v, p: y ? y.v : null, pct: y && y.v ? (x.v - y.v) / y.v : null }); }
    for (const [code, y] of b) if (!a.has(code)) out.push({ code, groupe: y.groupe, n: null, p: y.v, pct: null });
    return out;
  }
  /* volumes du drain sous canal : relevés trimestriels (fiches n°437) et somme des volumes calculés aux lundis (H - DC) */
  function volumesDC(R, Rsuivant) {
    const lignes = (R.hdc.lignes || []).concat(Rsuivant ? Rsuivant.hdc.lignes || [] : []);
    return TRIM.map((t, i) => {
      const mois = i < 3 ? [4 + 3 * i, 5 + 3 * i, 6 + 3 * i] : [1, 2, 3], an = i < 3 ? R.annee : R.annee + 1;
      const L = lignes.filter(l => +l.date.slice(0, 4) === an && mois.includes(+l.date.slice(5, 7)));
      const lundis = L.length ? somme(L.map(l => l.vol)) : null, releve = R.dc.t[i].vol;
      return { t, releve, lundis, n: L.length, ecart: releve !== null && lundis !== null && releve ? (lundis - releve) / releve : null };
    });
  }
  /* série détaillée d'un point (graphiques personnalisés) : valeurs par trimestre, mois ou semaine sur plusieurs années.
     mesures(an) → résultats de l'année (Bq/L) */
  function serieDetail(mesures, { point, nucl = 'H3', de, a, per = 'T' }) {
    const pts = [];
    for (let an = +de; an <= +a; an++) {
      const M = new Map((mesures(an) || []).filter(m => m.point === point && m.nucl === nucl && !m.deleted).map(m => [m.periode, m]));
      const n = per === 'T' ? 4 : per === 'M' ? 12 : 53;
      for (let k = 1; k <= n; k++) {
        const pr = per === 'T' ? 'T' + k : per === 'M' ? periodeM(k) : periodeS(k), m = M.get(pr);
        if (per === 'S' && !m) continue;
        pts.push({ x: (per === 'T' ? 'T' + k : per === 'M' ? MOIS[k - 1].slice(0, 4) + '.' : 'S' + k) + ' ' + an, y: m ? +m.valeur : null, inf: m ? !!+m.inf : false });
      }
    }
    return pts;
  }
  /* commentaires d'évolution : une phrase par série (N comparé à N-1) et phrases des calculs complémentaires */
  function commentaires(ctx, R, Rp, points) {
    const N = +ctx.annee, out = [];
    for (const c of comparer(ctx, N)) if (c.a) out.push({ type: 'evolution', serie: c.id, groupe: c.id.split('.')[0], texte: `${c.l} : ${supTxt(fmtVI(c.a, c.f))} ${c.u} en ${N}, ${c.texte}${c.facteur !== null && !c.a.inf ? ` — facteur ${fmtDec(c.facteur, 2)}` : ''}.` });
    for (const id of ['ISIS.bq', 'DC.bq', 'DC.h3', 'CAP.h3', 'CAP.ratio', 'OSIRIS.vol', 'ISIS.vol']) {
      const p = plage(ctx, id, N); if (!p || p.n < 2) continue; const s = SERIE[id];
      out.push({ type: 'plage', serie: id, groupe: id.split('.')[0], texte: `${s.l} — de ${p.de} à ${p.a} : entre ${supTxt(fmtNb(p.min.v, s.f))} ${s.u} (${p.min.annee}) et ${supTxt(fmtNb(p.max.v, s.f))} ${s.u} (${p.max.annee}), moyenne ${supTxt(fmtNb(p.moy, s.f))} ${s.u}.` });
    }
    const tc = tendanceMensuelle(ctx, 'CAP.mois', N);
    if (tc) out.push({ type: 'tendance', serie: 'CAP.mois', groupe: 'CAP', texte: `Capacités ${N} : ${tc.pente < 0 ? 'baisse' : 'hausse'} de ${supTxt(fmtSci(Math.abs(tc.pente)))} Bq/L par mois (${tc.variationAnnuelle === null ? '' : pctTxt(tc.variationAnnuelle) + ' sur 12 mois'}), profil ${tc.lineaire ? 'linéaire' : 'non linéaire'} (R² = ${fmtDec(tc.r2, 3, true)}).` });
    const th = tendanceMensuelle(ctx, 'HDC.mois', N);
    if (th) out.push({ type: 'tendance', serie: 'HDC.mois', groupe: 'DC', texte: `Drain sous canal (lundis) ${N} : tendance de ${th.pente < 0 ? '−' : '+'}${fmtNb(Math.abs(th.pente), 1)} Bq/L par mois (R² = ${fmtDec(th.r2, 3, true)}).` });
    for (const k of ['DC', 'OSIRIS', 'ISIS']) {
      const e = effetVolume(ctx, N, k); if (!e || !e.dA) continue;
      const lib = { DC: 'au drain sous canal', OSIRIS: 'au vide annulaire (P1+P2+P3)', ISIS: 'à ISIS' }[k];
      out.push({ type: 'effet', serie: k, groupe: k, texte: `Activité ³H ${lib} : ${e.dA < 0 ? 'baisse' : 'hausse'} de ${supTxt(fmtSci(Math.abs(e.dA)))} Bq entre ${N - 1} et ${N}, dont ${supTxt(fmtSci(e.effetVolume))} Bq dus au volume (${fmtNb(e.V0, 1)} → ${fmtNb(e.V1, 1)} m3) et ${supTxt(fmtSci(e.effetActivite))} Bq dus à l'activité volumique (${fmtNb(e.C0, 0)} → ${fmtNb(e.C1, 0)} Bq/L) ; effet principal : ${e.dominant}.` });
    }
    if (R) {
      for (const a of atypiques(R)) out.push({ type: 'atypique', serie: a.point, groupe: a.point, texte: `Valeur atypique : ${a.libelle} ${a.periode} ${N} = ${fmtNb(a.v, a.v < 10 ? 1 : 0)} Bq/L, ${a.ratio > 1 ? fmtDec(a.ratio, 1) + ' fois plus' : fmtDec(1 / a.ratio, 1) + ' fois moins'} que la médiane des autres valeurs (${fmtNb(a.mediane, 0)} Bq/L) : à vérifier.` });
      const secs = sansPrelevement(R, points).filter(x => x.sec);
      if (secs.length) out.push({ type: 'secs', serie: '', groupe: 'EXT', texte: `Aucun prélèvement en ${N} (points secs) : ${secs.map(x => x.code).join(', ')}.` });
      if (Rp) { const cp = comparerPoints(R, Rp).filter(x => x.pct !== null && x.groupe.startsWith('BARB')); if (cp.length) { const m = moy(cp.map(x => x.pct)); out.push({ type: 'points', serie: 'BARB', groupe: 'BARB', texte: `Barbacanes : ${cp.filter(x => x.pct < 0 && !estStable(x.pct)).length} point(s) en baisse, ${cp.filter(x => x.pct > 0 && !estStable(x.pct)).length} en hausse, ${cp.filter(x => estStable(x.pct)).length} stable(s) par rapport à ${N - 1} (variation moyenne ${m < 0 ? '−' : '+'}${pctTxt(m)}).` }); } }
    }
    return out;
  }

  /* ---------- Balises du modèle Word : {{N}}, {{N-1}}, {{DC.h3}}, {{DC.h3|N-1}}, {{evol DC.h3}}, {{pct DC.h3}}, … ---------- */
  const BALISES = [
    ['{{N}}', "année du bilan (aussi {{N-1}} … {{N-4}}, {{N+1}})"],
    ['{{SERIE}}', "valeur de la série pour l'année N, ex. {{DC.h3}} → 465 ; {{SERIE|N-1}} pour une autre année"],
    ['{{SERIE|kBq/L}}, {{SERIE|N-1|MBq}}', 'valeur convertie : kBq/L, MBq, kBq, GBq/m3, Bq/m3'],
    ['{{evol SERIE}}', "« en diminution de 7 % (500 Bq/L l'année précédente) »"],
    ['{{evolpct SERIE}}', '« en diminution de 7 % », « en augmentation de 12 % » ou « stable »'],
    ['{{sens SERIE}}', '« augmentation », « diminution » ou « stable » (écart inférieur au seuil « stable », 5 % par défaut)'],
    ['{{pct SERIE}}', "écart relatif à N-1, en valeur absolue : « 7 % »"],
    ['{{facteur SERIE}}', 'rapport N / N-1 : « 0,93 »'],
    ['{{min5 SERIE}} {{max5 SERIE}}', 'minimum / maximum sur les 5 dernières années ({{an_min5 SERIE}}, {{an_max5 SERIE}} : années)'],
    ['{{moy5 SERIE}}', 'moyenne sur les 5 dernières années'],
    ['{{tendance CAP.mois}}', 'baisse ou hausse mensuelle des capacités (aussi HDC.mois), avec R²'],
    ['{{effet DC}}', 'part du volume et de l’activité volumique dans l’évolution de l’activité rejetée (aussi OSIRIS, ISIS)'],
    ['{{date}}', 'date du jour']
  ];
  function valeurBalise(tag, ctx) {
    const t = String(tag).trim(), N = +ctx.annee;
    let m = /^N([+-]\d)?$/.exec(t); if (m) return String(N + (m[1] ? +m[1] : 0));
    if (t === 'date') return new Date().toLocaleDateString('fr-FR');
    const an = x => { const q = /^N([+-]\d)?$/.exec(String(x || 'N').trim()); return q ? N + (q[1] ? +q[1] : 0) : +x || N; };
    m = /^([A-Z0-9]+\.[A-Za-z0-9]+(?:\.[A-Z]+)?)(?:\|(.+))?$/.exec(t);
    if (m && (SERIE[m[1]] || SERIES_P[m[1]])) {
      const parts = (m[2] || '').split('|').map(x => x.trim());
      const pa = parts.find(x => /^N([+-]\d)?$/.test(x) || /^\d{4}$/.test(x)), per = parts.find(x => /^[TM]\d+$/.test(x)) || '', u = parts.find(x => UNITES[x]);
      const o = valeurSerie(m[1], an(pa || 'N'), ctx, per); if (!o) return '—';
      if (u) return (o.inf ? '< ' : '') + fmtNb(o.v / UNITES[u].div, UNITES[u].f);
      return supTxtWord(fmtVI(o, SERIE[m[1]] ? SERIE[m[1]].f : 0));
    }
    m = /^(evol|evolpct|sens|pct|facteur|min5|max5|moy5|an_min5|an_max5|tendance|effet)\s+(\S+)$/.exec(t);
    if (!m) return null;
    const [, k, id] = m, s = SERIE[id];
    if (k === 'tendance') { const x = tendanceMensuelle(ctx, id, N); if (!x) return '—'; return `${x.pente < 0 ? 'une baisse' : 'une hausse'} de ${fmtSci(Math.abs(x.pente))} Bq/L par mois (R² = ${fmtDec(x.r2, 2, true)})`; }
    if (k === 'effet') { const e = effetVolume(ctx, N, id); if (!e) return '—'; return `${e.dA < 0 ? 'baisse' : 'hausse'} de ${fmtSci(Math.abs(e.dA))} Bq, dont ${fmtSci(e.effetVolume)} Bq dus au volume et ${fmtSci(e.effetActivite)} Bq dus à l’activité volumique`; }
    if (!s) return null;
    if (/5$/.test(k)) { const p = plage(ctx, id, N); if (!p) return '—'; return k === 'min5' ? fmtNb(p.min.v, s.f) : k === 'max5' ? fmtNb(p.max.v, s.f) : k === 'moy5' ? fmtNb(p.moy, s.f) : k === 'an_min5' ? String(p.min.annee) : String(p.max.annee); }
    const a = valeurSerie(id, N, ctx), b = valeurSerie(id, N - 1, ctx);
    if (!a) return '—';
    if (k === 'evol') return evolution(a, b, s).replace(/[⁰¹²³⁴⁵⁶⁷⁸⁹⁻]+/g, x => '^' + [...x].map(c => '⁰¹²³⁴⁵⁶⁷⁸⁹⁻'.indexOf(c) === 10 ? '-' : '⁰¹²³⁴⁵⁶⁷⁸⁹'.indexOf(c)).join(''));
    if (!b || !b.v) return '—';
    const e = (a.v - b.v) / Math.abs(b.v);
    if (k === 'evolpct') return estStable(e) ? 'stable' : `en ${e > 0 ? 'augmentation' : 'diminution'} de ${pctTxt(e)}`;
    if (k === 'sens') return sensTxt(e);
    if (k === 'pct') return pctTxt(e);
    if (k === 'facteur') return fmtDec(a.v / b.v, 2, true);
    return null;
  }
  const supTxtWord = s => s;
  const UNITES = { 'MBq': { div: 1e6, f: 1 }, 'kBq': { div: 1e3, f: 1 }, 'kBq/L': { div: 1e3, f: 2 }, 'GBq/m3': { div: 1e6, f: 4 }, 'Bq/m3': { div: 1e-3, f: 0 } };   // dans Word, « ^7 » devient un exposant à l'écriture
  function remplirBalises(texte, ctx, inconnues) {
    return String(texte).replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (all, tag) => { const v = valeurBalise(tag, ctx); if (v === null) { if (inconnues) inconnues.add(tag); return all; } return v; });
  }
  const balisesDe = texte => [...String(texte).matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)].map(m => m[1]);

  /* Repérage d'un tableau du rapport (modèle Word) : identifiant du tableau calculé correspondant */
  function identifierTableau(legende, precedent, lignes) {
    const leg = normTxt(legende), ent = normTxt((lignes || []).map(r => r.join(' ')).slice(0, 2).join(' ') + ' ' + (legende ? '' : precedent || ''));
    if (/effluents liquides/.test(ent)) return 'C1';
    if (/drain sous canal et des capacites/.test(ent) && !leg) return 'C2';
    if (/^tableau 1\b/.test(leg) || /enceinte du reacteur/.test(leg)) return 'T1';
    if (/annuelles en/.test(leg)) { if (/drain sous canal/.test(leg)) return 'T2'; if (/vide annulaire/.test(leg)) return 'T9'; if (/global isis/.test(leg)) return 'T12'; }
    if (/prelevements trimestriels analyses par le larp/.test(leg)) return 'T3';
    if (/eaux des capacites et le rapport/.test(leg)) return 'T4';
    if (/drain sous canal et des capacites en/.test(leg)) return 'T5';
    if (/puisards p1 p2 et p3/.test(leg)) return 'T6';
    if (/au puisard p2/.test(leg)) return 'T7';
    if (/au puisard p3/.test(leg)) return 'T8';
    if (/trimestrielles en 3h des eaux des barbacanes/.test(leg)) return 'T10';
    if (/pour les barbacanes/.test(leg)) return 'T11';
    if (/au point n2/.test(leg)) return 'T13';
    if (/au point c3/.test(leg)) return 'T14';
    if (/points ra et re/.test(leg)) return 'T15';
    if (/puisards de drainage/.test(leg) && /cinq dernieres/.test(leg)) return 'T16';
    if (/forage f42/.test(leg) && /cinq dernieres/.test(leg)) return 'T17';
    if (/precipitations des eaux de drainage/.test(leg)) return 'T18';
    if (/prelevements internes/.test(leg)) return 'T19';
    if (/prelevements externes/.test(leg)) return 'T20';
    return null;
  }
  /* Repérage d'un graphique du rapport par son titre */
  function identifierGraphique(titre) {
    const t = normTxt(titre);
    if (/drain sous canal/.test(t) && /niveau du drain/.test(t)) return 'G1';
    if (/niveau des capacites/.test(t)) return 'G2';
    if (/eaux d isis/.test(t) || (/global isis/.test(t) && /volumique/.test(t))) return 'G3';
    if (/activite annuelle tritium/.test(t) && /isis/.test(t)) return 'G4';
    if (/activite totale/.test(t) && /drain sous canal/.test(t)) return 'G5';
    if (/volumes recueillis/.test(t) && /drain sous canal/.test(t)) return 'G6';
    if (/activite volumique/.test(t) && /drain sous canal/.test(t)) return 'G7';
    if (/eaux des capacites/.test(t) && /moyenne/.test(t)) return 'G8';
    if (/rapport d activites/.test(t)) return 'G9';
    return null;
  }

  /* données à écrire dans les graphiques d'un modèle Word : catégories (dates Excel des mois, années, « T1 2021 ») et valeurs */
  function donneesGraphiquesWord(rap, R) {
    const N = rap.annee, serie = (a, m) => Date.UTC(a, m, 1) / 86400000 + 25569, g = {};
    for (const G of rap.graphiques) {
      const mens = G.id === 'G1' || G.id === 'G2', trim = G.id === 'G3';
      g[G.id] = { unite: G.unite, cats: mens ? MOIS.map((m, i) => serie(N, i)) : trim ? G.points.map(p => p.x) : G.points.map(p => +p.x), catsTxt: mens ? MOIS.map(m => m.slice(0, 4) + '.-' + String(N).slice(2)) : G.points.map(p => String(p.x)), series: { principal: G.points.map(p => p.y) } };
    }
    // G1 : comme dans le classeur, une valeur par mois (moyenne des lundis) sur un axe de dates
    if (R && R.hdc && g.G1) Object.assign(g.G1.series, { bql: g.G1.series.principal, vol: R.hdc.mois.map(m => m.vol), bq: R.hdc.mois.map(m => m.bq) });
    return g;
  }
  function valeursBalises(tags, ctx) { const o = {}; for (const t of tags) o[t] = valeurBalise(t, ctx); return o; }

  /* ---------- rapports LASE des capacités : dossier et début de nom génériques ----------
     {ANNEE} = année sur 4 chiffres, {AA} = sur 2 chiffres, avec un décalage éventuel : {ANNEE+1}, {AA-1}… */
  const LASE_DEFAUT = {
    chemin: "\\\\alba\\SPR\\PARTAGES\\SRP\\SPR-OSIRIS\\03 - CEP\\CEP-{ANNEE+1}\\01-Contrôle de l'activité volumique des capacités eau des piscines et canaux",
    prefixe: 'C-DA-{AA}', annee: 'auto'
  };
  function resoudreAnnee(txt, annee) {
    return String(txt || '').replace(/\{(ANNEE|AA)\s*(?:([+-])\s*(\d+))?\}/gi, (all, k, sg, d) => {
      const a = +annee + (sg ? (sg === '-' ? -1 : 1) * +d : 0);
      return /^AA$/i.test(k) ? String(a % 100).padStart(2, '0') : String(a);
    });
  }
  /* réglage LASE + année du bilan affiché → { annee, chemin, prefixe } (année du réglage si elle est choisie à la main) */
  function laseCible(reglage, anneeBilan) {
    const r = Object.assign({}, LASE_DEFAUT, reglage || {});
    const annee = r.annee !== 'auto' && /^\d{4}$/.test(String(r.annee)) ? +r.annee : +anneeBilan;
    return { annee, auto: r.annee === 'auto' || !/^\d{4}$/.test(String(r.annee)), chemin: resoudreAnnee(r.chemin, annee).trim(), prefixe: resoudreAnnee(r.prefixe, annee).trim() };
  }

  const Eaux = { MOIS, NUCL, NUCL_TXT, TRIM, LIB_TRIM, POINTS, GROUPES, ZONES, SERIES, SERIE, SERIES_P,
    num, pad, moy, somme, min, max, normPt, normTxt, dateIso, dateFr, semaine, trimestre, lundis, periodeT, periodeM, periodeS,
    calculer, valeurSerie, valeursAFiger, rapport, evolution, fmtSci, fmtDec, fmtNb, fmtVI, fmtSerie, supTxt,
    grille, lireLarp, lireSaisieCsv, lireAncienBilan, xmlParse, texteW, tableauxWord, nombreRapport, lireWord, analyserLase, cleCap,
    comparer, plage, tendance, tendanceMensuelle, effetVolume, atypiques, mediane, sansPrelevement, comparerPoints, volumesDC, serieDetail, commentaires,
    SEUIL, estStable, BALISES, UNITES, LASE_DEFAUT, resoudreAnnee, laseCible, valeurBalise, derivee, donneesGraphiquesWord, valeursBalises, remplirBalises, balisesDe, identifierTableau, identifierGraphique };
  if (typeof module !== 'undefined' && module.exports) module.exports = Eaux; else root.Eaux = Eaux;
})(typeof window !== 'undefined' ? window : globalThis);
