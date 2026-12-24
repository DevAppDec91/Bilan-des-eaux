'use strict';
/* Bilan des eaux — processus principal (Electron)
   Même architecture que SPRE Terrain : application portable, base SQLite locale + base réseau synchronisée,
   protocole app:// (pages servies depuis app.asar), API exposée par preload.js, mise à jour par app.asar signé.
   Remplace le classeur bilan_des_eaux_AAAA.xlsm (macros d'import LARP, nouvelle année, récapitulatifs) et l'interface
   Saisie_bilan_des_eaux.html ; reprend les anciens bilans Excel et les rapports Word. */
const { app, BrowserWindow, ipcMain, protocol, net, dialog, shell, Menu, screen, utilityProcess } = require('electron');
// une seule instance : la seconde s'arrête avant de toucher aux fichiers de données
if (!app.requestSingleInstanceLock()) { app.exit(0); process.exit(0); }
const path = require('path');
const fs = require('fs');
const os = require('os');
const crypto = require('crypto');
const { pathToFileURL } = require('url');
const { Store, uuid } = require('./db');
const seed = require('./seed');
const maj = require('./updater');

const ROOT = path.join(__dirname, '..');           // src/
const UI = path.join(ROOT, 'renderer');
const AIDE = path.join(ROOT, 'aide');
const SHARED = path.join(ROOT, 'shared');
const NOM = 'Bilan des eaux', EXE = 'Bilan_Eaux';
const Eaux = require('../shared/eaux');
const zip = require('./zip');
const docx = require('./docx');
const modele = require('./modele');

/* ---------- Dossier de données : à côté du programme (Bilan_Eaux.exe) s'il est accessible en écriture, sinon profil utilisateur ---------- */
function pickDataDir() {
  if (process.env.BILAN_DATA_DIR) return process.env.BILAN_DATA_DIR;
  if (app.isPackaged) {
    const d = path.join(path.dirname(process.execPath), 'Bilan_Eaux_donnees');
    try { fs.mkdirSync(d, { recursive: true }); const t = path.join(d, '.ecriture'); fs.writeFileSync(t, 'ok'); fs.unlinkSync(t); return d; } catch (e) { /* dossier protégé */ }
  }
  return path.join(app.getPath('userData'), 'donnees');
}
const DATA_DIR = pickDataDir();
fs.mkdirSync(DATA_DIR, { recursive: true });
const EXPORTS = path.join(DATA_DIR, 'exports');     // copie de chaque rapport produit
const CONFIG_FILE = path.join(DATA_DIR, 'config.json');
const LOG_FILE = path.join(DATA_DIR, 'journal.log');

const DEFAULT_CONFIG = {
  deviceName: os.hostname(),
  deviceId: null,
  netDbPath: '',                 // ex. \\serveur\partage\SPRE\bilan_eaux.sqlite
  syncIntervalSec: 60,
  vkbd: false,                   // clavier virtuel (tablette tactile)
  vkbdLayout: 'azerty',
  fullscreen: false,
  zoom: 'auto',
  annee: 0,                      // année du bilan affichée (0 : année en cours)
  majSource: 'github',
  majDossier: '',
  majAuto: true,
  pdfDir: ''
};
let CONFIG = Object.assign({}, DEFAULT_CONFIG);
try { Object.assign(CONFIG, JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8'))); } catch (e) { /* première ouverture */ }
if (!CONFIG.deviceId) CONFIG.deviceId = 'P-' + uuid().slice(0, 8);
function saveConfig() { fs.writeFileSync(CONFIG_FILE, JSON.stringify(CONFIG, null, 2)); }
saveConfig();

/* ---------- Journal ---------- */
const LOG = [];
function log(msg) {
  const line = new Date().toLocaleString('fr-FR') + ' · ' + msg;
  LOG.push(line); if (LOG.length > 300) LOG.shift();
  try {
    if (fs.existsSync(LOG_FILE) && fs.statSync(LOG_FILE).size > 2 * 1048576) fs.renameSync(LOG_FILE, LOG_FILE + '.1');
    fs.appendFileSync(LOG_FILE, line + os.EOL);
  } catch (e) {}
  send('log', line);
}

/* ---------- Protocole app:// ---------- */
protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } }]);
function inside(base, p) { const r = path.relative(base, p); return r && !r.startsWith('..') && !path.isAbsolute(r); }
/* fichiers produits par l'application (XML, PDF, Excel) : seuls fichiers que l'interface peut faire ouvrir */
const PRODUITS = new Set();
const EXECUTABLES = /\.(exe|com|bat|cmd|ps1|psm1|vbs|vbe|js|jse|wsf|wsh|msi|msp|scr|hta|cpl|lnk|url|jar|reg|pif|appref-ms)$/i;
function registerProtocol() {
  protocol.handle('app', async (req) => {
    const u = new URL(req.url);
    const rel = decodeURIComponent(u.pathname).replace(/^\/+/, '');
    const servir = (base, f, filtre) => (!inside(base, f) || (filtre && !filtre.test(f)) || !fs.existsSync(f)) ? new Response('Introuvable', { status: 404 }) : net.fetch(pathToFileURL(f).toString());
    if (u.host === 'ui') return servir(UI, path.join(UI, rel || 'index.html'));
    if (u.host === 'shared') return servir(SHARED, path.join(SHARED, rel));
    if (u.host === 'aide') return servir(AIDE, path.join(AIDE, rel || 'index.html'), /\.(html|css|png)$/);
    if (u.host === 'logo') { const f = path.join(DATA_DIR, 'logo.png'); return fs.existsSync(f) ? net.fetch(pathToFileURL(f).toString()) : new Response(null, { status: 204 }); }
    return new Response('', { status: 404 });
  });
}

/* ---------- Base de données ---------- */
let win = null;
function send(ch, payload) { if (win && !win.isDestroyed()) win.webContents.send(ch, payload); }
let lastDb = null;
const store = new Store({
  localPath: path.join(DATA_DIR, 'bilan_eaux_local.sqlite'),
  deviceId: CONFIG.deviceId,
  netPath: CONFIG.netDbPath,
  onStatus: s => { lastDb = s; send('status', { db: s }); },
  onData: () => send('data-changed', {}),
  log,
  auteur: () => auteurCourant()
});
let checkTimer = null, syncTimer = null;
function startLoops() {
  clearInterval(checkTimer); clearInterval(syncTimer);
  checkTimer = setInterval(() => store.check(), 10000);
  syncTimer = setInterval(() => { if (store.status.reachable) store.sync('périodique'); }, Math.max(15, +CONFIG.syncIntervalSec || 60) * 1000);
}

/* ---------- Fenêtre ---------- */
function facteurZoom() {
  const z = CONFIG.zoom;
  if (z !== 'auto' && z !== undefined && z !== null && +z > 0) return +z;
  if (!win || win.isDestroyed()) return 1;
  const [w, h] = win.getContentSize();
  return Math.round(Math.max(0.75, Math.min(1.6, Math.min(w / 1280, h / 800))) * 100) / 100;
}
function appliquerZoom() { if (win && !win.isDestroyed()) win.webContents.setZoomFactor(facteurZoom()); }
function createWindow() {
  const { width, height } = screen.getPrimaryDisplay().workAreaSize;
  win = new BrowserWindow({
    width: Math.min(1366, width), height: Math.min(900, height), minWidth: 800, minHeight: 560,
    title: NOM, backgroundColor: '#f3f4f6', show: false, autoHideMenuBar: true,
    fullscreen: !!CONFIG.fullscreen,
    icon: path.join(UI, 'img', 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true, spellcheck: false }
  });
  Menu.setApplicationMenu(null);
  win.once('ready-to-show', () => { win.show(); if (!CONFIG.fullscreen) win.maximize(); });
  win.webContents.on('did-finish-load', appliquerZoom);
  let tz = null; win.on('resize', () => { clearTimeout(tz); tz = setTimeout(appliquerZoom, 150); });
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:/.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('app://')) e.preventDefault(); });
  win.loadURL('app://ui/index.html');
}

/* ---------- IPC ---------- */
function h(ch, fn) { ipcMain.handle(ch, async (e, ...a) => { try { return await fn(...a); } catch (err) { log('Erreur ' + ch + ' : ' + err.message); throw err; } }); }

/* ---------- Opérateur et mode administrateur ----------
   Opérateur = compte Windows (tracé dans l'historique). La saisie, les imports de résultats et le rapport sont ouverts à tous ;
   le référentiel (points de prélèvement), les dossiers d'import et la mise à jour demandent le mode administrateur.
   Le mot de passe (au moins 6 caractères) est enregistré haché (PBKDF2) dans la base, donc partagé par la base réseau. */
const COMPTE = String(process.env.BILAN_UTILISATEUR || (() => { try { return os.userInfo().username; } catch (e) { return process.env.USERNAME || ''; } })()).trim();
let adminJusqua = 0, adminEchecs = 0, adminBloqueJusqua = 0;
const ADMIN_DUREE = 30 * 60 * 1000;
const adminActif = () => Date.now() < adminJusqua;
function auteurCourant() { return (COMPTE || '?') + (adminActif() ? ' (administrateur)' : ''); }
function identite() { return { compte: COMPTE, admin: adminActif(), adminJusqua, adminDefini: !!store.getParam('admin_mdp', null) }; }
function exiger(ok, quoi) {
  if (ok) { if (adminActif()) adminJusqua = Date.now() + ADMIN_DUREE; return; }
  log(`Action refusée (${quoi}) — compte ${COMPTE}.`);
  throw new Error(`Mode administrateur nécessaire pour ${quoi} (bouton 🔑).`);
}
const TABLES_LIBRES = new Set(['mesures', 'volumes', 'hdc', 'bilans', 'recap', 'imports']);
const PARAMS_LIBRES = new Set(['derniere_extraction', 'analyses']);
const exigerTable = (t) => exiger(TABLES_LIBRES.has(t) || adminActif(), 'modifier « ' + t + ' »');
let notifDroits = '';
function envoyerDroits() { const d = identite(); const k = JSON.stringify(d); if (k !== notifDroits) { notifDroits = k; send('droits', d); } }
setInterval(() => { if (adminJusqua && !adminActif()) { adminJusqua = 0; log('Mode administrateur terminé (inactivité).'); } envoyerDroits(); }, 15000);

const mdpHash = (mdp, sel) => crypto.pbkdf2Sync(String(mdp), 'bilan-eaux-admin:' + sel, 200000, 32, 'sha256').toString('hex');
h('droits:get', () => identite());
h('admin:connexion', (mdp) => {
  if (Date.now() < adminBloqueJusqua) throw new Error('Trop d\'essais : réessayez dans quelques secondes.');
  const enr = store.getParam('admin_mdp', null);
  if (!enr) throw new Error('Aucun mot de passe administrateur n\'est encore défini.');
  const ok = crypto.timingSafeEqual(Buffer.from(enr.hash, 'hex'), Buffer.from(mdpHash(mdp || '', enr.sel), 'hex'));
  if (!ok) { if (++adminEchecs >= 5) { adminBloqueJusqua = Date.now() + 30000; adminEchecs = 0; } log(`Mot de passe administrateur erroné (compte ${COMPTE}).`); return false; }
  adminEchecs = 0; adminJusqua = Date.now() + ADMIN_DUREE; log(`Mode administrateur ouvert (compte ${COMPTE}).`); envoyerDroits(); return true;
});
h('admin:deconnexion', () => { adminJusqua = 0; log('Mode administrateur fermé.'); envoyerDroits(); return true; });
h('admin:definir', (mdp) => {
  if (store.getParam('admin_mdp', null)) exiger(adminActif(), 'changer le mot de passe administrateur');
  if (String(mdp || '').length < 6) throw new Error('le mot de passe doit comporter au moins 6 caractères');
  const sel = crypto.randomBytes(16).toString('hex');
  store.save('params', { id: 'admin_mdp', valeur: { sel, hash: mdpHash(mdp, sel) } }, { motif: 'mot de passe administrateur défini' });
  adminJusqua = Date.now() + ADMIN_DUREE; log(`Mot de passe administrateur défini (compte ${COMPTE}).`); envoyerDroits(); return true;
});

const PARAM_INTERDIT = new Set(['admin_mdp']);
const filtre = (t, o) => t === 'params' && PARAM_INTERDIT.has(o.id) ? Object.assign({}, o, { valeur: null }) : o;
h('db:list', (t, o) => store.list(t, o).map(x => filtre(t, x)));
h('db:get', (t, id) => { const x = store.get(t, id); return x ? filtre(t, x) : x; });
h('db:save', (t, o, ctx) => { exigerTable(t); return store.save(t, o, ctx); });
h('db:saveMany', (t, l, ctx) => { exigerTable(t); return store.saveMany(t, l, ctx); });
h('db:remove', (t, id, ctx) => { exigerTable(t); return store.remove(t, id, ctx); });
h('db:historique', (o) => store.historique(o));
h('param:get', (k, d) => PARAM_INTERDIT.has(k) ? d : store.getParam(k, d));
h('param:set', (k, v) => { if (PARAM_INTERDIT.has(k)) throw new Error('paramètre protégé'); exiger(PARAMS_LIBRES.has(k) || adminActif(), 'modifier les paramètres'); return store.setParam(k, v); });
h('sync:now', () => store.status.reachable || CONFIG.netDbPath ? store.sync('manuelle') : { ok: false, msg: 'Aucun emplacement réseau configuré.' });
h('net:check', () => store.check());
h('status:get', () => ({ db: lastDb || store.status, config: CONFIG, dataDir: DATA_DIR, version: app.getVersion(), log: LOG.slice(-100) }));
h('config:get', () => CONFIG);
const CONFIG_MODIFIABLE = ['deviceName', 'netDbPath', 'syncIntervalSec', 'vkbd', 'vkbdLayout', 'fullscreen', 'zoom', 'annee', 'majSource', 'majDossier', 'majAuto'];
const CONFIG_LIBRE = new Set(['annee', 'vkbd', 'vkbdLayout', 'fullscreen', 'zoom']);
h('config:set', async (patch) => {
  const before = Object.assign({}, CONFIG);
  patch = Object.fromEntries(Object.entries(patch || {}).filter(([k]) => CONFIG_MODIFIABLE.includes(k)));
  if (Object.keys(patch).some(k => !CONFIG_LIBRE.has(k))) exiger(adminActif(), 'modifier la configuration du poste');
  Object.assign(CONFIG, patch); saveConfig();
  if (patch.netDbPath !== undefined && patch.netDbPath !== before.netDbPath) { log('Emplacement de la base réseau : ' + (CONFIG.netDbPath || '(aucun)')); await store.setNetPath(CONFIG.netDbPath); }
  if (patch.syncIntervalSec !== undefined) startLoops();
  if (patch.fullscreen !== undefined && win) win.setFullScreen(!!CONFIG.fullscreen);
  if (patch.zoom !== undefined) appliquerZoom();
  return CONFIG;
});
async function dossierAccessible(dir, ms = 6000) { return Promise.race([fs.promises.stat(dir).then(s => s.isDirectory()), new Promise(r => setTimeout(() => r(false), ms))]).catch(() => false); }
async function testerDossier(dir) {
  const t0 = Date.now(), ok = await dossierAccessible(dir);
  let writable = false;
  if (ok) { const probe = path.join(dir, '.eaux_test_' + CONFIG.deviceId); writable = await fs.promises.writeFile(probe, 'ok').then(() => fs.promises.unlink(probe)).then(() => true).catch(() => false); }
  return { ok, writable, ms: Date.now() - t0 };
}
h('net:test', async (p) => Object.assign(await testerDossier(path.dirname(p || '')), { exists: !!p && fs.existsSync(p) }));
h('dir:test', (d) => testerDossier(String(d || '')));

h('dialog:openDir', async (opts = {}) => {
  const r = await dialog.showOpenDialog(win, { title: opts.title || 'Choisir un dossier', defaultPath: opts.defaultPath, properties: ['openDirectory', 'createDirectory'] });
  return r.canceled ? null : r.filePaths[0];
});

/* Lecture / écriture Excel dans un processus isolé et limité dans le temps (SheetJS) */
function excelIsole(msg, delai = 60000) {
  return new Promise((resolve, reject) => {
    const child = utilityProcess.fork(path.join(__dirname, 'excel_worker.js'), [], { serviceName: NOM + ' - Excel' });
    const t = setTimeout(() => { child.kill(); reject(new Error('lecture du fichier Excel trop longue (arrêtée après ' + delai / 1000 + ' s)')); }, delai);
    child.once('message', m => { clearTimeout(t); child.kill(); m.ok ? resolve(m.data) : reject(new Error(m.error)); });
    child.once('exit', code => { clearTimeout(t); reject(new Error('le traitement du fichier Excel s\'est arrêté (code ' + code + ')')); });
    child.postMessage(msg);
  });
}
h('excel:read', async (opts = {}) => {
  const dernier = store.getParam('derniere_extraction', null);
  const r = await dialog.showOpenDialog(win, { title: opts.title || 'Ouvrir un fichier Excel', defaultPath: opts.extraction && dernier ? dernier : undefined, properties: ['openFile'], filters: [{ name: 'Excel', extensions: ['xlsx', 'xlsm', 'xls', 'csv'] }] });
  if (r.canceled) return null;
  const x = await excelIsole({ op: 'read', file: r.filePaths[0] });
  if (opts.extraction) store.setParam('derniere_extraction', path.dirname(r.filePaths[0]));
  if (x.tronque) log(`Lecture Excel ${x.name} : limitée aux ${x.maxLignes} premières lignes.`);
  return x;
});
h('excel:write', async (defaultName, sheets) => {
  const r = await dialog.showSaveDialog(win, { title: 'Exporter en Excel', defaultPath: path.join(app.getPath('documents'), path.basename(String(defaultName))), filters: [{ name: 'Excel', extensions: ['xlsx'] }] });
  if (r.canceled) return null;
  await excelIsole({ op: 'write', file: r.filePath, sheets });
  PRODUITS.add(path.resolve(r.filePath)); log('Export Excel : ' + r.filePath);
  return r.filePath;
});

/* ---------- Fichiers produits ---------- */
const nomSur = (n, ext) => { const b = path.basename(String(n || '')); if (!new RegExp('^[\\p{L}0-9_. -]+\\.' + ext + '$', 'u').test(b)) throw new Error('nom de fichier invalide : ' + b); return b; };
async function pdfBuffer(landscape) {
  return win.webContents.printToPDF({ pageSize: 'A4', landscape: !!landscape, printBackground: true, margins: { marginType: 'custom', top: 0.4, bottom: 0.4, left: 0.4, right: 0.4 } });
}
h('pdf:save', async (name, opts = {}) => {
  const r = await dialog.showSaveDialog(win, { title: 'Enregistrer en PDF', defaultPath: path.join(CONFIG.pdfDir || app.getPath('documents'), path.basename(String(name))), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
  if (r.canceled) return null;
  fs.writeFileSync(r.filePath, await pdfBuffer(opts.landscape)); PRODUITS.add(path.resolve(r.filePath));
  CONFIG.pdfDir = path.dirname(r.filePath); saveConfig();
  log('PDF enregistré : ' + r.filePath); shell.openPath(r.filePath);
  return r.filePath;
});
h('print', () => new Promise(res => win.webContents.print({ printBackground: true }, (ok) => res(ok))));
h('fichier:existe', (p) => !!p && fs.existsSync(String(p)));
h('shell:open', (p) => {
  // uniquement : fichiers produits par l'application (ou leur copie), dossier des données ; jamais un programme
  const f = path.resolve(String(p || ''));
  const ok = PRODUITS.has(f) || f === path.resolve(DATA_DIR) || f === path.resolve(EXPORTS) || inside(EXPORTS, f);
  if (!ok) throw new Error('ouverture non autorisée : ' + f);
  if (EXECUTABLES.test(f)) throw new Error('ouverture des programmes et scripts refusée : ' + path.basename(f));
  return shell.openPath(f);
});
h('shell:showItem', (p) => { const f = path.resolve(String(p || '')); if (!(PRODUITS.has(f) || inside(EXPORTS, f))) throw new Error('non autorisé'); shell.showItemInFolder(f); return true; });
h('db:exportCopy', async () => {
  const r = await dialog.showSaveDialog(win, { title: 'Copie de la base locale', defaultPath: path.join(app.getPath('documents'), 'bilan_eaux_' + new Date().toISOString().slice(0, 10) + '.sqlite'), filters: [{ name: 'SQLite', extensions: ['sqlite'] }] });
  if (r.canceled) return null;
  fs.writeFileSync(r.filePath, store.exportBuffer()); PRODUITS.add(path.resolve(r.filePath));
  return r.filePath;
});
h('db:importMerge', async () => {
  exiger(adminActif(), 'fusionner une autre base');
  const r = await dialog.showOpenDialog(win, { title: 'Fusionner une base SQLite', properties: ['openFile'], filters: [{ name: 'SQLite', extensions: ['sqlite', 'db'] }] });
  if (r.canceled) return null;
  const res = await store.importDatabase(r.filePaths[0]);
  log(`Fusion de ${path.basename(r.filePaths[0])} : ${res.toA} ligne(s) reçue(s).`);
  return res;
});
h('logo:set', async () => {
  exiger(adminActif(), 'changer le logo');
  const r = await dialog.showOpenDialog(win, { title: 'Logo des rapports (PNG)', properties: ['openFile'], filters: [{ name: 'Image PNG', extensions: ['png'] }] });
  if (r.canceled) return null;
  fs.copyFileSync(r.filePaths[0], path.join(DATA_DIR, 'logo.png'));
  return true;
});
h('app:quit', () => app.quit());
const MARQUEUR = path.join(DATA_DIR, 'demarrage_ok.txt');
h('app:pret', () => { try { fs.writeFileSync(MARQUEUR, app.getVersion() + ' ' + new Date().toISOString()); } catch (e) {} return true; });
h('app:shortcut', () => {
  if (process.platform !== 'win32') return { ok: false, msg: 'Disponible uniquement sous Windows.' };
  const dir = path.dirname(process.execPath), ico = path.join(dir, EXE + '.ico');
  const lnk = path.join(app.getPath('desktop'), NOM + '.lnk');
  const ok = shell.writeShortcutLink(lnk, 'create', { target: process.execPath, cwd: dir, description: NOM, icon: fs.existsSync(ico) ? ico : process.execPath, iconIndex: 0, appUserModelId: 'fr.spre.bilan-eaux' });
  log(ok ? 'Raccourci créé : ' + lnk : 'Création du raccourci impossible.');
  return { ok, path: lnk };
});
h('app:openDataDir', () => shell.openPath(DATA_DIR));
h('app:openExports', () => { fs.mkdirSync(EXPORTS, { recursive: true }); return shell.openPath(EXPORTS); });

/* ======================================================================================
   Données du bilan : écriture groupée (imports), résultats LARP, anciens bilans, rapport Word
   ====================================================================================== */
const idMesure = m => `${m.annee}|${m.point}|${m.periode}|${m.nucl}`;
const idVolume = v => `${v.annee}|${v.point}|T${v.trimestre}`;
const idHdc = h => `${h.annee}|${h.date}`;
const idRecap = r => `${r.serie}|${r.annee}|${r.periode || ''}`;
const egal = (a, b) => a !== null && b !== null && a !== undefined && b !== undefined && Math.abs(+a - +b) <= Math.abs(+b) * 1e-9 + 1e-12;
/* Écrit un lot de données (mode « completer » : n'écrase rien ; « remplacer » : remplace les valeurs différentes).
   Les corrections manuelles des historiques ne sont jamais remplacées. Renvoie les compteurs. */
function ecrireLot(lot, { mode = 'completer', source = '', motif = '' } = {}) {
  const c = { crees: 0, modifies: 0, identiques: 0, gardes: 0 };
  const ecrire = (table, id, o, champs) => {
    const cur = store.get(table, id);
    if (cur && !cur.deleted) {
      const same = champs.every(k => (typeof o[k] === 'number' || typeof cur[k] === 'number') ? egal(o[k], cur[k]) || (o[k] === null && cur[k] === null) : String(o[k] ?? '') === String(cur[k] ?? ''));
      if (same) {
        // valeur confirmée par un rapport publié (Word) : l'origine devient le rapport
        if (table === 'recap' && /\.docx$/i.test(source) && !/\.docx$/i.test(String(cur.source || ''))) store.save(table, { id, source }, { motif });
        c.identiques++; return;
      }
      if (mode !== 'remplacer' || (table === 'recap' && (cur.manuel === 1 || cur.manuel === true))) { c.gardes++; return; }
      store.save(table, Object.assign({ id }, o, { source }), { motif }); c.modifies++; return;
    }
    store.save(table, Object.assign({ id }, o, { source }), { motif }); c.crees++;
  };
  for (const m of lot.mesures || []) { const o = { annee: +m.annee, point: m.point, periode: m.periode, nucl: m.nucl, valeur: +m.valeur, inf: m.inf ? 1 : 0, date: m.date || null }; ecrire('mesures', idMesure(o), o, ['valeur', 'inf']); }
  for (const v of lot.volumes || []) { const o = { annee: +v.annee, point: v.point, trimestre: +v.trimestre, volume: +v.volume }; ecrire('volumes', idVolume(o), o, ['volume']); }
  for (const h of lot.hdc || []) { const o = { annee: +h.date.slice(0, 4), semaine: Eaux.semaine(h.date), date: h.date, debit: h.debit, act: h.act }; ecrire('hdc', idHdc(o), o, ['debit', 'act']); }
  for (const r of lot.recap || []) { const o = { serie: r.serie, annee: +r.annee, periode: r.periode || '', valeur: +r.valeur, inf: r.inf ? 1 : 0, manuel: 0 }; ecrire('recap', idRecap(o), o, ['valeur', 'inf']); }
  if (lot.depart && lot.annee) { const id = String(lot.annee), b = store.get('bilans', id); if (!b || b.deleted || !b.depart_hdc || mode === 'remplacer') { store.save('bilans', { id, annee: +lot.annee, depart_hdc: lot.depart }, { motif }); c.modifies++; } }
  return c;
}
h('lot:ecrire', (lot, opts) => ecrireLot(lot, opts));

/* ---------- Résultats LARP (macro ThisWorkbook.Importer) ----------
   Fichiers du dossier des résultats : « Puisards_… » / « Anciens-Puisards_… » → hebdomadaire VA / PI,
   « …Trimestriel… » → tous les points trimestriels, « Saisie_….csv » (ancienne interface HTML). Une fois les valeurs
   enregistrées dans la base, les fichiers importés sont déplacés vers le dossier « Exporte ». */
const dossiers = () => Object.assign({}, seed.DOSSIERS_DEFAUT, store.getParam('dossiers', {}) || {});
const RE_RESULTAT = /\.(xls|xlsx|xlsm)$/i, RE_SAISIE = /^Saisie.*\.csv$/i;
h('larp:scan', async () => {
  const d = dossiers();
  if (!d.resultats || !await dossierAccessible(d.resultats)) return { ok: false, dossier: d.resultats, msg: 'Dossier des résultats inaccessible : ' + (d.resultats || '(non configuré)') };
  const f = (await fs.promises.readdir(d.resultats)).filter(n => !n.startsWith('~$') && (RE_RESULTAT.test(n) || RE_SAISIE.test(n)));
  const fichiers = [];
  for (const n of f) { const st = await fs.promises.stat(path.join(d.resultats, n)).catch(() => null); if (st && st.isFile()) fichiers.push({ nom: n, taille: st.size, date: st.mtime.toISOString() }); }
  return { ok: true, dossier: d.resultats, exporte: d.exporte, fichiers: fichiers.sort((a, b) => a.nom.localeCompare(b.nom)) };
});
async function deplacer(src, dir) {
  const dest = path.join(dir, path.basename(src));
  try { if (fs.existsSync(dest)) { await fs.promises.chmod(dest, 0o666).catch(() => {}); await fs.promises.unlink(dest); } } catch (e) {}
  try { await fs.promises.rename(src, dest); return true; } catch (e) {
    try { await fs.promises.copyFile(src, dest); await fs.promises.unlink(src); return true; } catch (e2) { return false; }
  }
}
function pointsRef() { return store.list('points').filter(p => p.actif !== 0 && p.actif !== false); }
/* une mesure hebdomadaire (VA / PI) : la semaine ne doit pas être déjà occupée par un autre prélèvement */
function controleSemaine(res) {
  const ex = store.list('mesures', { where: { annee: res.annee } }).filter(m => (m.point === 'VA' || m.point === 'PI') && m.date);
  const autre = ex.find(m => m.periode === res.periode && m.date !== res.date);
  if (autre) return { erreur: `semaine ${res.semaine} déjà occupée par le prélèvement du ${Eaux.dateFr(autre.date)} : fichier du ${Eaux.dateFr(res.date)} non importé (à vérifier, fichier laissé dans le dossier)` };
  const deja = ex.some(m => m.periode === res.periode && m.date === res.date);
  const ailleurs = ex.find(m => m.periode !== res.periode && m.date === res.date);
  return { deja, ailleurs: ailleurs ? ailleurs.periode : null };
}
async function traiterFichier(chemin, nom) {
  const motif = 'import ' + nom;
  if (/\.csv$/i.test(nom)) {
    const r = Eaux.lireSaisieCsv(await fs.promises.readFile(chemin, 'utf8'));
    if (r.erreur) return { statut: 'ignore', message: r.erreur };
    const rej = r.rejets.slice(), hdc = [];
    for (const l of r.hdc) {
      const an = +l.date.slice(0, 4), sem = Eaux.semaine(l.date);
      if (r.annee && an !== r.annee) { rej.push(`H - DC ${Eaux.dateFr(l.date)} : année différente de ${r.annee}`); continue; }
      const occ = store.list('hdc', { where: { annee: an } }).find(x => +x.semaine === sem && x.date !== l.date);
      if (occ) { rej.push(`H - DC ${Eaux.dateFr(l.date)} : semaine ${sem} déjà occupée par le ${Eaux.dateFr(occ.date)}`); continue; }
      hdc.push(l);
    }
    const lot = { hdc, mesures: r.mesures, volumes: r.volumes.map(v => Object.assign({ annee: r.annee }, v)) };
    if (!r.annee && lot.volumes.length) { rej.push('volumes : année du bilan absente de l\'en-tête'); lot.volumes = []; }
    const c = ecrireLot(lot, { mode: 'remplacer', source: nom, motif });
    const msg = `[Saisie] H - DC : ${hdc.length} semaine(s), capacités : ${r.mesures.length} valeur(s), volumes : ${lot.volumes.length} valeur(s)` + (rej.length ? ' — non repris : ' + rej.join(' ; ') : '');
    return { statut: hdc.length + r.mesures.length + lot.volumes.length ? 'ok' : 'erreur', message: msg, annee: r.annee, compteurs: c };
  }
  const x = await excelIsole({ op: 'read', file: chemin });
  const r = Eaux.lireLarp(x.sheets, nom, pointsRef());
  if (!r.type) return { statut: 'ignore', message: r.erreur };
  if (r.erreur) return { statut: 'erreur', message: `[${r.type}] ${r.erreur}` };
  let msg = '';
  if (r.type === 'TRIMESTRIEL') msg = `T${r.trimestre} ${r.annee} (prélevé le ${Eaux.dateFr(r.date)})`;
  else {
    const k = controleSemaine(r);
    if (k.erreur) return { statut: 'erreur', message: `[${r.type === 'PUISARDS' ? 'Puisards' : 'Anciens-Puisards'}] ${k.erreur}` };
    msg = `[${r.type === 'PUISARDS' ? 'Puisards' : 'Anciens-Puisards'}] semaine ${r.semaine} ${r.annee} (prélevé le ${Eaux.dateFr(r.date)})${k.deja ? ' — date déjà présente : valeurs mises à jour' : ''}${k.ailleurs ? ` — ATTENTION : cette date figure aussi en semaine ${k.ailleurs.slice(1)}` : ''}`;
  }
  const c = ecrireLot({ mesures: r.mesures.map(m => Object.assign({ annee: r.annee }, m)) }, { mode: 'remplacer', source: nom, motif });
  if (r.manquants.length) msg += ' — absents du fichier : ' + r.manquants.join(', ');
  return { statut: 'ok', message: msg, annee: r.annee, compteurs: c, type: r.type };
}
async function importerResultats(liste, { deplacerFichiers }) {
  const d = dossiers(), rapport = [];
  for (const f of liste) {
    let r;
    try { r = await traiterFichier(f.chemin, f.nom); } catch (e) { r = { statut: 'erreur', message: e.message }; }
    rapport.push(Object.assign({ fichier: f.nom }, r));
  }
  store.flush();   // valeurs enregistrées AVANT le déplacement des fichiers
  for (const r of rapport) {
    if (r.statut === 'ok' && deplacerFichiers) {
      const f = liste.find(x => x.nom === r.fichier);
      if (!d.exporte || !await dossierAccessible(d.exporte)) r.deplace = false;
      else r.deplace = await deplacer(f.chemin, d.exporte);
      if (!r.deplace) r.message += ' — ATTENTION : importé mais non déplacé vers le dossier d\'export (à déplacer à la main)';
    }
    store.save('imports', { fichier: r.fichier, type: r.type || (/\.csv$/i.test(r.fichier) ? 'SAISIE' : ''), annee: r.annee || null, statut: r.statut, message: r.message, details: r.compteurs || null, operateur: COMPTE });
  }
  const n = s => rapport.filter(r => r.statut === s).length;
  log(`Import des résultats : ${n('ok')} importé(s), ${n('ignore')} ignoré(s), ${n('erreur')} en erreur.`);
  return rapport;
}
h('larp:importer', async (noms) => {
  const d = dossiers();
  if (!d.resultats || !await dossierAccessible(d.resultats)) throw new Error('dossier des résultats inaccessible : ' + (d.resultats || '(non configuré)'));
  const scan = (await fs.promises.readdir(d.resultats)).filter(n => !n.startsWith('~$') && (RE_RESULTAT.test(n) || RE_SAISIE.test(n)));
  const liste = scan.filter(n => !noms || noms.includes(n)).map(n => ({ nom: n, chemin: path.join(d.resultats, n) }));
  return importerResultats(liste, { deplacerFichiers: d.deplacer !== false });
});
/* ---------- Rapports PDF du LASE (capacités) : recherche dans tout le dossier configuré ----------
   Seuls les fichiers trouvés par la dernière recherche peuvent ensuite être lus par l'interface. */
const LASE_TROUVES = new Set();
async function chercherLase(dossier, prefixe, { profondeur = 8, delaiMs = 45000 } = {}) {
  const fin = Date.now() + delaiMs, out = [], pre = prefixe.toLowerCase();
  let tronque = false;
  const parcourir = async (d, niv) => {
    if (Date.now() > fin) { tronque = true; return; }
    let ents; try { ents = await fs.promises.readdir(d, { withFileTypes: true }); } catch (e) { return; }
    for (const e of ents) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) { if (niv < profondeur && !e.name.startsWith('.') && !e.name.startsWith('~$')) await parcourir(p, niv + 1); }
      else if (e.isFile() && /\.pdf$/i.test(e.name) && e.name.toLowerCase().startsWith(pre) && !e.name.startsWith('~$')) {
        const st = await fs.promises.stat(p).catch(() => null);
        out.push({ chemin: p, nom: e.name, dossier: path.relative(dossier, d) || '.', taille: st ? st.size : null, date: st ? st.mtime.toISOString() : null });
      }
    }
  };
  await parcourir(dossier, 0);
  out.sort((a, b) => a.nom.localeCompare(b.nom, 'fr', { numeric: true }));
  return { fichiers: out, tronque };
}
h('lase:chercher', async (anneeBilan) => {
  const cible = Eaux.laseCible(store.getParam('lase', {}), anneeBilan);
  if (!cible.chemin) throw new Error('dossier des rapports LASE non configuré (Configuration → Dossiers).');
  if (!cible.prefixe) throw new Error('début du nom des rapports LASE non configuré (Configuration → Dossiers).');
  if (!await dossierAccessible(cible.chemin, 8000)) return Object.assign({ accessible: false, fichiers: [] }, cible);
  const r = await chercherLase(cible.chemin, cible.prefixe);
  r.fichiers.forEach(f => LASE_TROUVES.add(path.resolve(f.chemin)));
  log(`Rapports LASE ${cible.annee} : ${r.fichiers.length} fichier(s) ${cible.prefixe}*.pdf dans ${cible.chemin}${r.tronque ? ' (recherche interrompue : délai dépassé)' : ''}`);
  return Object.assign({ accessible: true }, cible, r);
});
h('lase:lire', async (chemin) => {
  const p = path.resolve(String(chemin || ''));
  if (!LASE_TROUVES.has(p)) throw new Error('fichier non trouvé par la recherche des rapports LASE');
  const b = await fs.promises.readFile(p);
  if (b.length > 80 * 1024 * 1024) throw new Error('fichier trop volumineux');
  return b;
});

h('larp:fichiers', async () => {
  const r = await dialog.showOpenDialog(win, { title: 'Fichiers résultats LARP ou fichier de saisie (.csv)', properties: ['openFile', 'multiSelections'], filters: [{ name: 'Résultats', extensions: ['xls', 'xlsx', 'xlsm', 'csv'] }] });
  if (r.canceled) return null;
  return importerResultats(r.filePaths.map(f => ({ nom: path.basename(f), chemin: f })), { deplacerFichiers: false });
});

/* ---------- Reprise d'un ancien bilan Excel ou d'un rapport Word : lecture → aperçu → application ---------- */
const LECTURES = new Map();
function resumeLot(l) {
  const ex = { mesures: 0, volumes: 0, hdc: 0, recap: 0 };
  for (const m of l.mesures || []) { const c = store.get('mesures', idMesure(m)); if (c && !c.deleted && !egal(c.valeur, m.valeur)) ex.mesures++; }
  for (const v of l.volumes || []) { const c = store.get('volumes', idVolume(v)); if (c && !c.deleted && !egal(c.volume, v.volume)) ex.volumes++; }
  for (const x of l.hdc || []) { const c = store.get('hdc', idHdc({ annee: +x.date.slice(0, 4), date: x.date })); if (c && !c.deleted && !(egal(c.debit, x.debit) && egal(c.act, x.act))) ex.hdc++; }
  for (const r of l.recap || []) { const c = store.get('recap', idRecap(r)); if (c && !c.deleted && !egal(c.valeur, r.valeur)) ex.recap++; }
  const ans = [...new Set([...(l.mesures || []).map(m => +m.annee), ...(l.volumes || []).map(v => +v.annee), ...(l.hdc || []).map(h => +h.date.slice(0, 4))])].filter(Boolean).sort();
  return { mesures: (l.mesures || []).length, volumes: (l.volumes || []).length, hdc: (l.hdc || []).length, recap: (l.recap || []).length, differents: ex, annees: ans,
    series: [...new Set((l.recap || []).map(r => r.serie))].length, anneesRecap: [...new Set((l.recap || []).map(r => +r.annee))].sort() };
}
h('import:lire', async (type) => {
  const word = type === 'word';
  const r = await dialog.showOpenDialog(win, { title: word ? 'Rapport annuel du bilan des eaux (Word)' : 'Ancien bilan des eaux (Excel)', properties: ['openFile'],
    filters: [word ? { name: 'Document Word', extensions: ['docx'] } : { name: 'Classeur Excel', extensions: ['xlsm', 'xlsx', 'xls'] }] });
  if (r.canceled) return null;
  const f = r.filePaths[0], nom = path.basename(f);
  let lot;
  if (word) {
    const buf = await fs.promises.readFile(f);
    const z = zip.ouvrir(buf, /^word\/(document|charts\/chart\d+)\.xml$/);
    if (!z['word/document.xml']) throw new Error("ce fichier n'est pas un document Word (.docx)");
    const charts = Object.keys(z).filter(k => /charts\/chart/.test(k)).sort().map(k => z[k].toString('utf8'));
    lot = Eaux.lireWord(z['word/document.xml'].toString('utf8'), charts, nom);
    if (!lot.recap.length && !lot.mesures.length) throw new Error('aucun tableau du bilan des eaux reconnu dans ce document');
    for (const v of lot.volumes) v.annee = v.annee || lot.annee;
  } else {
    const x = await excelIsole({ op: 'read', file: f });
    lot = Eaux.lireAncienBilan(x.sheets, nom);
    if (lot.erreur) throw new Error(lot.erreur);
    for (const v of lot.volumes) v.annee = lot.annee;
  }
  const jeton = crypto.randomBytes(8).toString('hex');
  LECTURES.set(jeton, { lot, nom, type });
  return Object.assign({ jeton, nom, type, annee: lot.annee, reconnus: lot.reconnus || lot.feuilles, nonReconnus: lot.nonReconnus || [], ecarts: lot.ecarts || [], depart: lot.depart || null }, resumeLot(lot));
});
h('import:appliquer', (jeton, opts = {}) => {
  const L = LECTURES.get(jeton); if (!L) throw new Error('lecture expirée : relire le fichier');
  const c = ecrireLot(L.lot, { mode: opts.mode === 'remplacer' ? 'remplacer' : 'completer', source: L.nom, motif: (L.type === 'word' ? 'reprise du rapport ' : 'reprise du bilan ') + L.nom });
  store.save('imports', { fichier: L.nom, type: L.type === 'word' ? 'WORD' : 'BILAN EXCEL', annee: L.lot.annee || null, statut: 'ok', message: `${c.crees} valeur(s) créée(s), ${c.modifies} modifiée(s), ${c.identiques} identique(s), ${c.gardes} conservée(s)`, details: c, operateur: COMPTE });
  LECTURES.delete(jeton);
  log(`Reprise de ${L.nom} : ${c.crees} créée(s), ${c.modifies} modifiée(s), ${c.gardes} conservée(s).`);
  return c;
});
h('csv:lire', async () => {
  const r = await dialog.showOpenDialog(win, { title: 'Fichier CSV', properties: ['openFile'], filters: [{ name: 'CSV', extensions: ['csv', 'txt'] }] });
  if (r.canceled) return null;
  return { nom: path.basename(r.filePaths[0]), texte: await fs.promises.readFile(r.filePaths[0], 'utf8') };
});

/* ---------- Rapport : document Word des tableaux, graphiques et phrases chiffrées ---------- */
h('rapport:docx', async (nom, contenu) => {
  nom = nomSur(nom, 'docx');
  // avec un modèle du rapport : même mise en page que le rapport (marges, largeur du texte, en-têtes, pieds de page)
  const gabarit = contenu && contenu.miseEnPage === false ? null : await modeleLire().catch(() => null);
  const buf = docx.generer(contenu, { gabarit, balises: (contenu && contenu.balises) || {} });
  fs.mkdirSync(EXPORTS, { recursive: true });
  const copie = path.join(EXPORTS, nom); fs.writeFileSync(copie, buf); PRODUITS.add(path.resolve(copie));
  const r = await dialog.showSaveDialog(win, { title: 'Enregistrer le document Word', defaultPath: path.join(CONFIG.pdfDir || app.getPath('documents'), nom), filters: [{ name: 'Document Word', extensions: ['docx'] }] });
  if (r.canceled) return { ok: true, chemin: copie, copie };
  fs.writeFileSync(r.filePath, buf); PRODUITS.add(path.resolve(r.filePath));
  CONFIG.pdfDir = path.dirname(r.filePath); saveConfig();
  log('Document Word : ' + r.filePath);
  return { ok: true, chemin: r.filePath, copie };
});

/* ---------- Modèle Word du rapport annuel ----------
   Le rapport Word d'une année est transformé en modèle : les valeurs chiffrées et les années deviennent des balises
   {{SERIE}}, {{SERIE|N-1}}, {{evolpct SERIE}}… Le modèle est partagé à côté de la base réseau (sinon dans le dossier
   de données du poste). Création et remplacement : mode administrateur ; génération : tout le monde. */
const MODELE_NOM = 'Bilan_Eaux_modele_rapport.docx';
const MODELE_LOCAL = path.join(DATA_DIR, MODELE_NOM);
const delai = (p, ms) => Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error('délai dépassé')), ms))]);
/* accès au partage réseau toujours asynchrone et limité dans le temps : un partage qui ne répond pas ne fige pas la fenêtre */
async function modeleChemin() {
  if (CONFIG.netDbPath && await dossierAccessible(path.dirname(CONFIG.netDbPath), 4000)) return path.join(path.dirname(CONFIG.netDbPath), MODELE_NOM);
  return MODELE_LOCAL;
}
async function modeleLire() {
  const c = await modeleChemin();
  if (c !== MODELE_LOCAL) { const b = await delai(fs.promises.readFile(c), 15000).catch(() => null); if (b) { fs.promises.writeFile(MODELE_LOCAL, b).catch(() => {}); return b; } }
  return fs.promises.readFile(MODELE_LOCAL).catch(() => null);   // copie du poste (partage absent ou inaccessible)
}
async function modeleEcrire(buf, meta) {
  const c = await modeleChemin();
  if (c !== MODELE_LOCAL) {
    await delai(fs.promises.copyFile(c, c.replace(/\.docx$/, '.precedent.docx')), 15000).catch(() => {});
    await delai(fs.promises.writeFile(c, buf), 20000);
  } else await fs.promises.copyFile(c, c.replace(/\.docx$/, '.precedent.docx')).catch(() => {});
  await fs.promises.writeFile(MODELE_LOCAL, buf);
  store.setParam('modele', Object.assign({ date: new Date().toISOString(), auteur: auteurCourant(), balises: modele.balises(buf) }, meta));
  return c;
}
h('modele:etat', async () => {
  const buf = await modeleLire(), meta = store.getParam('modele', null);
  return { present: !!buf, chemin: buf ? await modeleChemin() : null, partage: !!CONFIG.netDbPath, meta, balises: buf ? modele.balises(buf) : [] };
});
async function choisirDocx(titre) {
  const r = await dialog.showOpenDialog(win, { title: titre, properties: ['openFile'], filters: [{ name: 'Document Word', extensions: ['docx'] }] });
  return r.canceled || !r.filePaths[0] ? null : r.filePaths[0];
}
h('modele:creer', async () => {
  exiger(adminActif(), 'créer le modèle du rapport');
  const chemin = await choisirDocx('Rapport Word d\'une année à transformer en modèle'); if (!chemin) return null;
  const r = modele.creer(await fs.promises.readFile(chemin), path.basename(chemin));
  const c = await modeleEcrire(r.buf, { origine: path.basename(chemin), annee: r.annee, type: 'créé' });
  log(`Modèle du rapport créé depuis ${path.basename(chemin)} : ${r.rapport.balises} balise(s), ${r.rapport.ambigus.length} valeur(s) à vérifier.`);
  return { chemin: c, rapport: r.rapport, annee: r.annee };
});
h('modele:remplacer', async () => {
  exiger(adminActif(), 'remplacer le modèle du rapport');
  const chemin = await choisirDocx('Modèle Word (avec balises {{…}}) corrigé'); if (!chemin) return null;
  const buf = await fs.promises.readFile(chemin), b = modele.balises(buf);
  if (!b.length) throw new Error('ce document ne contient aucune balise {{…}} : utilisez « Créer depuis un rapport Word ».');
  const c = await modeleEcrire(buf, { origine: path.basename(chemin), type: 'remplacé' });
  log(`Modèle du rapport remplacé par ${path.basename(chemin)} (${b.length} balise(s)).`);
  return { chemin: c, balises: b };
});
h('modele:telecharger', async () => {
  const buf = await modeleLire(); if (!buf) throw new Error('aucun modèle');
  const r = await dialog.showSaveDialog(win, { title: 'Enregistrer le modèle (à corriger dans Word puis « Remplacer »)', defaultPath: path.join(CONFIG.pdfDir || app.getPath('documents'), MODELE_NOM), filters: [{ name: 'Document Word', extensions: ['docx'] }] });
  if (r.canceled) return null; fs.writeFileSync(r.filePath, buf); PRODUITS.add(path.resolve(r.filePath)); return { chemin: r.filePath };
});
h('modele:generer', async (nom, donnees) => {
  const buf = await modeleLire(); if (!buf) throw new Error('aucun modèle : créez-le depuis un rapport Word (mode administrateur).');
  const r = modele.generer(buf, donnees);
  nom = nomSur(nom, 'docx'); fs.mkdirSync(EXPORTS, { recursive: true });
  const copie = path.join(EXPORTS, nom); fs.writeFileSync(copie, r.buf); PRODUITS.add(path.resolve(copie));
  const d = await dialog.showSaveDialog(win, { title: 'Enregistrer le rapport', defaultPath: path.join(CONFIG.pdfDir || app.getPath('documents'), nom), filters: [{ name: 'Document Word', extensions: ['docx'] }] });
  let chemin = copie;
  if (!d.canceled) { fs.writeFileSync(d.filePath, r.buf); PRODUITS.add(path.resolve(d.filePath)); CONFIG.pdfDir = path.dirname(d.filePath); saveConfig(); chemin = d.filePath; }
  log(`Rapport ${donnees.annee} généré depuis le modèle : ${chemin}`);
  return { ok: true, chemin, copie, rapport: r.rapport };
});

/* ---------- Mise à jour de l'application (même mécanisme que SPRE Terrain : app.asar signé, .exe inchangé) ---------- */
const MAJ_DIR = path.join(DATA_DIR, 'maj');
const ELECTRON_V = process.versions.electron;
let majPrete = null, majDispo = null;
const majCache = {};
function majInfoBase() {
  const res = process.resourcesPath, bak = path.join(res, 'app.asar.bak');
  let bakVersion = null;
  try { if (fs.existsSync(bak)) bakVersion = maj.asarPackage(fs.readFileSync(bak)).version; } catch (e) {}
  return { actuelle: app.getVersion(), electron: ELECTRON_V, installable: app.isPackaged && process.platform === 'win32',
    ecriture: app.isPackaged ? maj.canWrite(res) : false, dossierProgramme: path.dirname(process.execPath), precedente: bakVersion, prete: majPrete ? majPrete.version : null };
}
async function majCheck() {
  const base = majInfoBase();
  try {
    let dispo = null;
    if (CONFIG.majSource === 'dossier') {
      if (!CONFIG.majDossier) throw new Error('aucun dossier de mise à jour configuré');
      dispo = await Promise.race([maj.checkDir(CONFIG.majDossier), new Promise((_, r) => setTimeout(() => r(new Error('dossier inaccessible')), 8000))]);
    } else dispo = await maj.checkGithub(net.fetch, majCache);
    majDispo = dispo;
    return Object.assign(base, { dispo, nouvelle: !!dispo && maj.cmpVer(dispo.version, base.actuelle) > 0, source: CONFIG.majSource });
  } catch (e) { return Object.assign(base, { erreur: e.message, source: CONFIG.majSource }); }
}
h('maj:etat', () => majInfoBase());
h('maj:check', () => majCheck());
h('maj:telecharger', async () => {
  exiger(adminActif(), 'mettre à jour l\'application');
  const info = majDispo;
  if (!info) throw new Error("rechercher d'abord une mise à jour");
  await fs.promises.mkdir(MAJ_DIR, { recursive: true });
  const zip = path.join(MAJ_DIR, path.basename(info.nom));
  if (info.source === 'github') await maj.fetchTo(net.fetch, info.url, zip, (d, t) => send('maj-progress', { d, t }));
  else { send('maj-progress', { d: 0, t: info.taille }); await fs.promises.copyFile(info.chemin, zip); send('maj-progress', { d: info.taille, t: info.taille }); }
  const sha = await maj.shaOf(net.fetch, info);
  const r = await maj.prepare(zip, { current: app.getVersion(), electron: ELECTRON_V, expectedSha: sha, outDir: MAJ_DIR, signature: () => maj.sigOf(net.fetch, info) });
  fs.promises.unlink(zip).catch(() => {});
  majPrete = r; log(`Mise à jour ${r.version} téléchargée et contrôlée${sha ? ' (SHA-256 vérifié)' : ''}.`);
  return Object.assign({ sha: !!sha }, r);
});
h('maj:fichier', async () => {
  exiger(adminActif(), 'mettre à jour l\'application');
  const d = await dialog.showOpenDialog(win, { title: 'Zip de mise à jour Bilan des eaux', properties: ['openFile'], filters: [{ name: 'Zip', extensions: ['zip'] }] });
  if (d.canceled) return null;
  const f = d.filePaths[0];
  let sha = null; try { const t = fs.readFileSync(f + '.sha256', 'utf8'); const m = /([0-9a-f]{64})/i.exec(t); sha = m ? m[1] : null; } catch (e) {}
  const sigFichier = v => { for (const c of [path.join(path.dirname(f), maj.nomSig(v)), f + '.sig']) { try { return fs.readFileSync(c, 'utf8'); } catch (e) {} } return null; };
  const r = await maj.prepare(f, { current: app.getVersion(), electron: ELECTRON_V, expectedSha: sha, outDir: MAJ_DIR, signature: sigFichier });
  majPrete = r; log(`Mise à jour ${r.version} préparée depuis ${f}.`);
  return Object.assign({ sha: !!sha }, r);
});
function lancerScript(opts) {
  const base = majInfoBase();
  if (!base.installable) return { ok: false, msg: "Installation possible uniquement depuis l'application Windows (Bilan_Eaux.exe)." };
  if (!base.ecriture) return { ok: false, msg: `Le dossier du programme (${base.dossierProgramme}) n'est pas modifiable par cet utilisateur : copier app.asar à la main ou demander les droits.` };
  const script = path.join(app.getPath('temp'), 'bilan_eaux_maj_' + Date.now() + '.cmd');
  fs.writeFileSync(script, maj.installScript(Object.assign({ pid: process.pid, exe: process.execPath, resources: process.resourcesPath, marqueur: MARQUEUR }, opts)));
  const l = maj.lanceur(script);
  require('child_process').spawn(l.cmd, l.args, l.opts).unref();
  setTimeout(() => app.quit(), 300);
  return { ok: true };
}
h('maj:installer', () => {
  exiger(adminActif(), 'mettre à jour l\'application');
  if (!majPrete || !fs.existsSync(majPrete.file)) return { ok: false, msg: "Aucune mise à jour prête : la télécharger d'abord." };
  log(`Installation de la version ${majPrete.version} (redémarrage).`);
  return lancerScript({ newAsar: majPrete.file });
});
h('maj:retour', () => {
  exiger(adminActif(), 'revenir à la version précédente');
  if (!fs.existsSync(path.join(process.resourcesPath, 'app.asar.bak'))) return { ok: false, msg: 'Aucune version précédente conservée.' };
  log('Retour à la version précédente (redémarrage).');
  return lancerScript({ restore: true });
});
async function majAuto() {
  if (!CONFIG.majAuto) return;
  const r = await majCheck();
  if (r.nouvelle) { log(`Mise à jour disponible : version ${r.dispo.version}.`); send('maj-dispo', r); }
}

/* ---------- Démarrage ---------- */
app.commandLine.appendSwitch('touch-events', 'enabled');
app.commandLine.appendSwitch('lang', 'fr-FR');
app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
if (process.platform === 'win32') app.setAppUserModelId('fr.spre.bilan-eaux');
app.whenReady().then(async () => {
  registerProtocol();
  await store.open(s => seed.run(s));
  log(`Démarrage ${NOM} ${app.getVersion()} · poste ${CONFIG.deviceName} (${CONFIG.deviceId}) · compte ${COMPTE} · données : ${DATA_DIR}`);
  createWindow();
  store.check();
  startLoops();
  setTimeout(majAuto, 20000); setInterval(majAuto, 6 * 3600 * 1000);
  setTimeout(importAuto, 4000);
});
/* import automatique des résultats au démarrage (comme Workbook_Open), si activé dans Configuration → Dossiers */
async function importAuto() {
  const d = dossiers();
  if (!d.auto || !d.resultats || !await dossierAccessible(d.resultats)) return;
  const n = (await fs.promises.readdir(d.resultats).catch(() => [])).filter(x => !x.startsWith('~$') && (RE_RESULTAT.test(x) || RE_SAISIE.test(x)));
  if (!n.length) return;
  const rapport = await importerResultats(n.map(x => ({ nom: x, chemin: path.join(d.resultats, x) })), { deplacerFichiers: d.deplacer !== false });
  send('import-auto', rapport); send('data-changed', {});
}
let quitting = false;
app.on('before-quit', async (e) => {
  if (quitting) return;
  e.preventDefault(); quitting = true;
  clearInterval(checkTimer); clearInterval(syncTimer);
  try { store.flush(); if (store.status.reachable && store.status.pending) await Promise.race([store.sync('fermeture'), new Promise(r => setTimeout(r, 8000))]); } catch (err) {}
  store.flush();
  app.exit(0);
});
app.on('window-all-closed', () => app.quit());
