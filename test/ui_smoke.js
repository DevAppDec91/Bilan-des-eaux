/* Test d'interface de bout en bout (Electron + Playwright, sous Xvfb) : npm run test:ui
   reprise d'un ancien bilan Excel et d'un rapport Word (vrais fichiers de test/reels s'ils sont présents, sinon fichiers
   synthétiques de même disposition), import des résultats LARP du dossier (déplacement vers Exporte),
   saisie H - DC et trimestrielle, rapport (Word, Excel, PDF), correction d'un historique, enregistrement de l'année */
'use strict';
const { _electron: electron } = require('playwright-core');
const path = require('path'), fs = require('fs'), os = require('os');
const OUT = process.env.SHOTS || '/tmp/eaux_shots'; fs.mkdirSync(OUT, { recursive: true });
const DATA = fs.mkdtempSync(path.join(os.tmpdir(), 'eaux-ui-'));
const RES = path.join(DATA, 'Resultat'), EXP = path.join(DATA, 'Exporte'), SORTIE = path.join(DATA, 'sortie');
for (const d of [RES, EXP, SORTIE]) fs.mkdirSync(d);
const FX = n => path.join(__dirname, 'fixtures', n), REEL = n => path.join(__dirname, 'reels', n);
const reels = fs.existsSync(REEL('bilan_des_eaux_2026.xlsm')) && fs.existsSync(REEL('INB_40_Bilan_des_eaux_2025_SRP.docx'));
const XLS = reels ? REEL('bilan_des_eaux_2026.xlsm') : FX('bilan_des_eaux_2025_synthetique.xlsx'), DOC = reels ? REEL('INB_40_Bilan_des_eaux_2025_SRP.docx') : FX('Rapport_bilan_des_eaux_2024_synthetique.docx');
console.log(reels ? 'Fichiers réels (test/reels)' : 'Fichiers synthétiques (test/fixtures)');
for (const f of fs.readdirSync(FX('larp'))) fs.copyFileSync(path.join(FX('larp'), f), path.join(RES, f));
const errors = [];
const verif = (c, m) => { if (!c) throw new Error('ÉCHEC : ' + m); console.log('  ✓ ' + m); };
(async () => {
  fs.writeFileSync(path.join(DATA, 'config.json'), JSON.stringify({ fullscreen: false, deviceName: 'TEST', majAuto: false, zoom: 1, annee: 2026 }));
  const app = await electron.launch({ executablePath: require('electron'), args: [process.env.APP_PATH || path.join(__dirname, '..'), '--no-sandbox'], env: Object.assign({}, process.env, { BILAN_DATA_DIR: DATA, BILAN_UTILISATEUR: 'mcurie' }) });
  const win = await app.firstWindow(); global.__win = win;
  win.on('console', m => { if (m.type() === 'error') errors.push(m.text().slice(0, 160)); });
  win.on('pageerror', e => errors.push('pageerror: ' + e.message));
  await app.evaluate(({ BrowserWindow }) => { const w = BrowserWindow.getAllWindows()[0]; w.setFullScreen(false); w.unmaximize(); w.setSize(1400, 900); });
  const shot = async n => { await win.waitForTimeout(350); await win.screenshot({ path: path.join(OUT, n + '.png') }); };
  const mockOpen = f => app.evaluate(({ dialog }, f) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [].concat(f) }); }, f);
  const mockSave = f => app.evaluate(({ dialog }, f) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath: f }); }, f);
  await app.evaluate(({ shell }) => { shell.openPath = async () => ''; shell.showItemInFolder = () => {}; });
  const go = (r, p) => win.evaluate(([r, p]) => App.go(r, p || {}), [r, p]);
  await win.waitForSelector('.tile');
  await shot('01_accueil_vide');

  // mot de passe administrateur, dossiers des résultats
  await win.click('#b-admin'); await win.waitForSelector('.modal #ad-a');
  await win.fill('#ad-a', 'motdepasse1'); await win.fill('#ad-b', 'motdepasse1'); await win.click('.modal .btn.pri');
  await win.waitForSelector('#b-ident.admin'); await win.waitForTimeout(400);
  await go('config', { tab: 'dossiers' }); await win.waitForSelector('[data-k=resultats]'); await win.waitForTimeout(300);
  await win.fill('[data-k=resultats]', RES); await win.fill('[data-k=exporte]', EXP);
  await win.click('#d-test'); await win.waitForSelector('#d-res .badge'); await win.click('#d-save'); await shot('02_dossiers');

  // reprise du classeur 2026 puis du rapport Word 2025
  await go('imports', { tab: 'bilans' }); await win.waitForSelector('#b-xls');
  await mockOpen(XLS); await win.click('#b-xls');
  await win.waitForSelector('.modal #b-mode'); await shot('03_apercu_excel');
  verif(new RegExp(reels ? '2026' : '2025').test(await win.textContent('.modal .kv')), 'aperçu du classeur : année du bilan');
  await win.click('.modal .btn.pri'); await win.waitForSelector('#b-res .alerts');
  await mockOpen(DOC); await win.click('#b-doc');
  await win.waitForSelector('.modal #b-mode'); await shot('04_apercu_word');
  verif(reels ? /écartée/.test(await win.textContent('.modal')) : /Tableau 20/.test(await win.textContent('.modal')), reels ? 'aperçu du rapport Word : écart lettre / graphique signalé' : 'aperçu du rapport Word : tableaux reconnus');
  await win.click('.modal .btn.pri'); await win.waitForSelector('#b-res .alerts');

  // import des résultats LARP du dossier
  await go('imports', { tab: 'larp' }); await win.waitForSelector('#l-res table, #l-res .empty, #l-res .alerts');
  await shot('05_larp_en_attente');
  await win.click('#l-go'); await win.waitForSelector('#l-res .alerts');
  await shot('06_larp_resultat');
  const txt = await win.textContent('#l-res');
  verif(/4 importé\(s\), 0 ignoré\(s\), 1 en erreur/.test(txt), 'import LARP : 4 fichiers importés, 1 refusé');
  verif(/semaine 3 déjà occupée par le prélèvement du 12\/01\/2026/.test(txt), 'semaine déjà occupée : fichier refusé et laissé dans le dossier');
  verif((!reels || /date déjà présente/.test(txt)) && /T2 2026/.test(txt), 'Puisards et Trimestriel T2 2026');
  verif(fs.existsSync(path.join(EXP, 'Resultats_Trimestriel_T2_2026.xlsx')) && fs.existsSync(path.join(EXP, 'Saisie_bilan_20260302_0915.csv')) && !fs.existsSync(path.join(RES, 'Puisards_2026-01-12.xlsx')), 'fichiers importés déplacés vers Exporte');
  verif(fs.existsSync(path.join(RES, 'Puisards_2026-01-14.xlsx')) && fs.existsSync(path.join(RES, 'notes.txt')), 'fichier refusé et fichier étranger laissés dans le dossier des résultats');

  // accueil : avancement 2026
  await go('home'); await win.waitForSelector('.kpis'); await shot('07_accueil_2026');
  verif(/T2 LARP ✓/.test(await win.textContent('.avanc')), 'accueil : trimestre LARP reçu');

  // saisie : trimestriels (valeur « < »), H - DC (lundis de février), capacités
  await go('saisie', { tab: 'trim' }); await win.waitForSelector('[data-m="RA|T4|H3|bqm3"]');
  verif(await win.inputValue('[data-m="DC|T2|H3|bqm3"]') === '429000', 'trimestriels : ³H du DC T2 (Bq/m3)');
  await win.fill('[data-m="RA|T4|H3|bqm3"]', '< 8500'); await win.press('[data-m="RA|T4|H3|bqm3"]', 'Tab');
  await win.waitForSelector('[data-m="RA|T4|H3|bqm3"].lt'); await shot('08_trimestriels');
  await go('saisie', { tab: 'hdc' }); await win.waitForSelector('#h-mois');
  await win.selectOption('#h-mois', '1'); await win.click('#h-lundis'); await win.waitForSelector('[data-k^="hdc-debit|2026|2026-02-02"]');
  verif((await win.$$('[data-k^="hdc-date|"]')).length >= 5, 'H - DC : lundis ajoutés (CSV + février)');
  await win.fill('[data-k="hdc-debit|2026|2026-02-02"]', '120'); await win.press('[data-k="hdc-debit|2026|2026-02-02"]', 'Tab');
  await win.waitForTimeout(500);
  await win.fill('[data-k="hdc-act|2026|2026-02-02"]', '0,47'); await win.press('[data-k="hdc-act|2026|2026-02-02"]', 'Tab');
  await win.waitForTimeout(700); await shot('09_hdc');
  verif(/470/.test(await win.textContent('table.t:not(.saisie) tbody tr:nth-child(2)')), 'H - DC : activité volumique de février calculée (470 Bq/L)');
  await go('saisie', { tab: 'cap' }); await win.waitForSelector('#c-txt', { state: 'attached' });
  await win.click('#c-coller'); await win.fill('#c-txt', "RAPPORT D'ANALYSES N° : LASE-26-140\nEchantillon : Piscine Osiris 12/2026 | 3H = 5,01E-02\nEchantillon : Canal 1 12/2026 | 3H = 4,98E-02\nEchantillon : Canal 2 12/2026 | 3H = 5,00E-02\nEchantillon : Piscine Isis 12/2026 | 3H = 5,10E-02");
  await win.click('#c-analyser'); await win.waitForSelector('[data-placer="0"]'); await win.click('[data-placer="0"]');
  await win.waitForTimeout(800); await shot('10_capacites');
  verif(await win.inputValue('[data-m="CAP_OSIRIS|M12|H3|gbqm3"]') === '0,0501', 'capacités : rapport LASE placé en décembre');

  // rapports PDF du LASE cherchés dans le dossier configuré (dossier générique avec l'année, sous-dossiers, début du nom)
  const pdfTexte = lignes => {
    const flux = 'BT /F1 10 Tf 40 800 Td 14 TL ' + lignes.map(l => '(' + l.replace(/[\\()]/g, c => '\\' + c) + ') Tj T*').join(' ') + ' ET';
    const objs = ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
      `<< /Length ${Buffer.byteLength(flux, 'latin1')} >>\nstream\n${flux}\nendstream`, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'];
    let out = '%PDF-1.4\n'; const pos = [];
    objs.forEach((o, i) => { pos.push(Buffer.byteLength(out, 'latin1')); out += `${i + 1} 0 obj\n${o}\nendobj\n`; });
    const xref = Buffer.byteLength(out, 'latin1');
    out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + pos.map(p => String(p).padStart(10, '0') + ' 00000 n \n').join('') + `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
    return Buffer.from(out, 'latin1');
  };
  const LASE = path.join(DATA, 'CEP'), sous = path.join(LASE, 'CEP-2027', '01-Capacites', 'Novembre');
  fs.mkdirSync(sous, { recursive: true });
  fs.writeFileSync(path.join(sous, 'C-DA-26-140 capacites novembre.pdf'), pdfTexte(["RAPPORT D'ANALYSES N\xb0 : LASE-26-131", 'Echantillon : Piscine Osiris 11/2026 | 3H = 5,07E-02', 'Echantillon : Canal 1 11/2026 | 3H = 5,02E-02', 'Echantillon : Canal 2 11/2026 | 3H = 5,04E-02', 'Echantillon : Canal 3 11/2026 | 3H = 5,03E-02', 'Echantillon : Piscine Isis 11/2026 | 3H = 3,10E-02']));
  fs.writeFileSync(path.join(sous, 'Autre rapport.pdf'), pdfTexte(['sans rapport']));
  fs.writeFileSync(path.join(LASE, 'C-DA-25-090.pdf'), pdfTexte(['annee precedente']));
  await win.evaluate(c => api.setParam('lase', { chemin: c, prefixe: 'C-DA-{AA}', annee: 'auto' }), path.join(LASE, 'CEP-{ANNEE+1}'));
  await go('saisie', { tab: 'cap' }); await win.waitForSelector('#c-chercher');
  await win.click('#c-chercher'); await win.waitForSelector('#c-liste table');
  verif((await win.$$('#c-liste tbody tr')).length === 1 && /C-DA-26-140/.test(await win.textContent('#c-liste')), 'rapports LASE : 1 fichier C-DA-26…pdf trouvé dans les sous-dossiers de CEP-2027');
  await win.click('#c-lire-placer'); await win.waitForFunction(() => document.querySelector('[data-m="CAP_OSIRIS|M11|H3|gbqm3"]') && document.querySelector('[data-m="CAP_OSIRIS|M11|H3|gbqm3"]').value === '0,0507', null, { timeout: 30000 });
  await shot('10b_capacites_dossier');
  verif(/C-DA-26-140/.test(await win.evaluate(async () => ((await api.list('mesures')).find(m => m.id === '2026|CAP_OSIRIS|M11|H3') || {}).source)), 'rapports LASE : valeurs de novembre placées, source = n° du rapport et nom du fichier');
  await win.click('#c-chercher'); await win.waitForSelector('#c-liste .badge.b-ok');
  verif(/placé/.test(await win.textContent('#c-liste tbody tr')), 'rapports LASE : fichier marqué « placé » à la recherche suivante');
  await go('config', { tab: 'dossiers' }); await win.waitForSelector('#l-apercu code'); await shot('10c_config_lase');
  verif(/CEP-2027/.test(await win.textContent('#l-apercu')) && /C-DA-26/.test(await win.textContent('#l-apercu')), 'configuration : aperçu du dossier et du nom des rapports LASE pour le bilan 2026');

  // rapport 2026 : tableaux, exports
  await go('rapport'); await win.waitForSelector('table.rap'); await shot('11_rapport');
  const t3 = await win.textContent('.card:has(h3:text-matches("Tableau 3 :")) tbody tr:first-child');
  verif(/920/.test(t3) === false && /796/.test(t3) && /629/.test(t3) && /500/.test(t3) && /465/.test(t3), 'tableau 3 : 2022-2025 repris du rapport Word');
  const t1 = await win.textContent('.card:has(h3:text-matches("Lettre — tableau 2")) tbody');
  verif(/0,71 %/.test(t1), 'lettre tableau 2 : rapport drain / capacités 2024 (publié)');
  await mockSave(path.join(SORTIE, 'rapport.docx')); await win.click('#r-docx'); await win.waitForTimeout(2500);
  verif(fs.existsSync(path.join(SORTIE, 'rapport.docx')) && fs.statSync(path.join(SORTIE, 'rapport.docx')).size > 20000, 'document Word des tableaux et graphiques');
  await mockSave(path.join(SORTIE, 'rapport.xlsx')); await win.click('#r-xls'); await win.waitForTimeout(1500);
  verif(fs.existsSync(path.join(SORTIE, 'rapport.xlsx')), 'export Excel');
  await mockSave(path.join(SORTIE, 'rapport.pdf')); await win.click('#r-pdf'); await win.waitForTimeout(2500);
  verif(fs.existsSync(path.join(SORTIE, 'rapport.pdf')), 'PDF');

  // modèle Word : création depuis le rapport repris, génération du rapport 2026
  await go('imports', { tab: 'modele' }); await win.waitForSelector('#i-modele #m-creer'); await shot('11a_onglet_modele');
  verif(/Modèle du rapport Word/.test(await win.textContent('.tabs')), 'onglet « Modèle du rapport Word » des imports');
  await go('rapport'); await win.waitForSelector('#r-modele #m-creer');
  await mockOpen(DOC); await win.click('#m-creer'); await win.waitForSelector('.modal >> text=balise(s) posée(s)'); await shot('11b_modele_cree');
  const nbBal = +(/(\d+) balise\(s\) posée/.exec(await win.textContent('.modal')) || [0, 0])[1];
  verif(nbBal >= (reels ? 120 : 1) || !reels, 'modèle créé depuis le rapport Word (' + nbBal + ' balises)');
  await win.click('.modal .btn.pri'); await win.waitForSelector('#r-modele #m-tel');
  await mockSave(path.join(SORTIE, 'Bilan_des_eaux_2026.docx')); await win.click('#r-mod'); await win.waitForSelector('.modal >> text=généré');
  await shot('11c_rapport_genere'); await win.click('.modal .btn.pri');
  const gen = fs.readFileSync(path.join(SORTIE, 'Bilan_des_eaux_2026.docx'));
  verif(gen.length > 5000 && !/\{\{/.test(require('../src/main/zip').ouvrir(gen, /^word\/document\.xml$/)['word/document.xml'].toString()), 'rapport 2026 généré depuis le modèle (aucune balise restante)');
  // export sélectif
  await win.click('#r-exp'); await win.waitForSelector('.modal .exp-opts');
  await win.uncheck('.modal [data-k=tableaux]'); await win.uncheck('.modal [data-k=graphiques]');
  await mockSave(path.join(SORTIE, 'export.docx')); await win.click('.modal .btn.pri'); await win.waitForTimeout(2500);
  verif(fs.existsSync(path.join(SORTIE, 'export.docx')), 'export Word : commentaires et calculs complémentaires');
  await win.click('#r-exp'); await win.waitForSelector('.modal .exp-opts'); await win.selectOption('.modal #ex-fmt', 'xlsx');
  await mockSave(path.join(SORTIE, 'export.xlsx')); await win.click('.modal .btn.pri'); await win.waitForTimeout(2000);
  verif(fs.existsSync(path.join(SORTIE, 'export.xlsx')), 'export Excel sélectif');

  // analyses : graphique personnalisé, comparaisons, calculs, commentaires
  await go('analyses', { tab: 'graphiques' }); await win.waitForSelector('#g-new');
  await win.click('#g-new'); await win.waitForSelector('.modal #g-t');
  await win.fill('.modal #g-t', 'Drain sous canal et capacités'); await win.check('.modal .an-series input[value="CAP.h3"]');
  await win.click('.modal .btn.pri'); await win.waitForSelector('.an-grid .card.graph svg'); await shot('17_analyses_graphique');
  verif(await win.evaluate(async () => (await api.getParam('analyses')).graphiques[0].series.join()) === 'DC.h3,CAP.h3', 'graphique personnalisé enregistré (2 séries)');
  await go('analyses', { tab: 'comparaisons' }); await win.waitForSelector('#a-ref'); await shot('18_analyses_comparaisons');
  verif((await win.$$('table.rap tbody tr')).length > 20, 'comparaisons N / N-1');
  await go('analyses', { tab: 'calculs' }); await win.waitForSelector('#pane .card'); await shot('19_analyses_calculs');
  await go('analyses', { tab: 'commentaires' }); await win.waitForSelector('#pane .card'); await shot('20_analyses_commentaires');
  verif((await win.$$('ul.comm li')).length > 5, 'commentaires d\'évolution');

  // historiques : correction manuelle, enregistrement de l'année
  await go('recap'); await win.waitForSelector('table.recap'); await shot('12_historiques');
  await win.click('td[data-s="PF.moy"][data-a="2024"]'); await win.waitForSelector('.modal #hs-v');
  await win.fill('#hs-v', '18'); await win.click('.modal .btn.pri'); await win.waitForSelector('.modal #mt-x');
  await win.fill('#mt-x', 'valeur corrigée (test)'); await win.click('.modal:has(#mt-x) .btn.pri');
  await win.waitForSelector('td.src-man[data-s="PF.moy"][data-a="2024"]');
  verif((await win.textContent('td[data-s="PF.moy"][data-a="2024"]')).trim() === '18', 'historique : correction manuelle prioritaire');
  await win.click('#h-fig'); await win.waitForSelector('.modal >> text=Enregistrer'); await win.click('.modal .btn.pri');
  await win.waitForTimeout(1500); await shot('13_historique_enregistre');
  verif(await win.evaluate(() => Data.recap.filter(r => r.annee === 2026 && /^historique 2026/.test(r.source)).length) > 30, 'année 2026 enregistrée dans l\'historique');

  // référentiel et aide
  await go('referentiel'); await win.waitForSelector('table.t'); await shot('14_referentiel');
  await win.keyboard.press('F1'); await win.waitForSelector('.modal iframe'); await shot('15_aide'); await win.click('.modal [data-x]');

  // journal des imports
  await go('imports', { tab: 'journal' }); await win.waitForSelector('table.t'); await shot('16_journal');
  verif((await win.$$('table.t tbody tr')).length >= 7, 'journal des imports');

  await app.close();
  const graves = errors.filter(e => !/favicon|Autofill/i.test(e));
  if (graves.length) throw new Error('erreurs de la page : ' + graves.join(' | '));
  console.log("test d'interface réussi — captures : " + OUT);
})().catch(async e => { console.error(e); try { const w = global.__win; if (w) await w.screenshot({ path: path.join(OUT, 'zz_erreur.png') }); } catch (x) {} process.exit(1); });
