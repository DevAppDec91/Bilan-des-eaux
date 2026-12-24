'use strict';
const { contextBridge, ipcRenderer } = require('electron');
const inv = (ch) => (...a) => ipcRenderer.invoke(ch, ...a);
contextBridge.exposeInMainWorld('api', {
  list: inv('db:list'), get: inv('db:get'), save: inv('db:save'), saveMany: inv('db:saveMany'), remove: inv('db:remove'), historique: inv('db:historique'),
  getParam: inv('param:get'), setParam: inv('param:set'),
  droits: inv('droits:get'), adminConnexion: inv('admin:connexion'), adminDeconnexion: inv('admin:deconnexion'), adminDefinir: inv('admin:definir'),
  syncNow: inv('sync:now'), netCheck: inv('net:check'), netTest: inv('net:test'), dirTest: inv('dir:test'),
  status: inv('status:get'), getConfig: inv('config:get'), setConfig: inv('config:set'),
  openDir: inv('dialog:openDir'), readExcel: inv('excel:read'), writeExcel: inv('excel:write'),
  lotEcrire: inv('lot:ecrire'), larpScan: inv('larp:scan'), larpImporter: inv('larp:importer'), larpFichiers: inv('larp:fichiers'), laseChercher: inv('lase:chercher'), laseLire: inv('lase:lire'),
  importLire: inv('import:lire'), importAppliquer: inv('import:appliquer'), csvLire: inv('csv:lire'), rapportDocx: inv('rapport:docx'),
  modeleEtat: inv('modele:etat'), modeleCreer: inv('modele:creer'), modeleRemplacer: inv('modele:remplacer'), modeleTelecharger: inv('modele:telecharger'), modeleGenerer: inv('modele:generer'),
  savePdf: inv('pdf:save'), print: inv('print'), existe: inv('fichier:existe'),
  openPath: inv('shell:open'), showItem: inv('shell:showItem'),
  exportDb: inv('db:exportCopy'), importDb: inv('db:importMerge'), setLogo: inv('logo:set'),
  quit: inv('app:quit'), pret: inv('app:pret'), createShortcut: inv('app:shortcut'), openDataDir: inv('app:openDataDir'), openExports: inv('app:openExports'),
  majEtat: inv('maj:etat'), majCheck: inv('maj:check'), majTelecharger: inv('maj:telecharger'), majFichier: inv('maj:fichier'), majInstaller: inv('maj:installer'), majRetour: inv('maj:retour'),
  on: (ch, fn) => { const ok = ['status', 'data-changed', 'log', 'maj-progress', 'maj-dispo', 'droits', 'import-auto']; if (!ok.includes(ch)) return; ipcRenderer.on(ch, (e, p) => fn(p)); }
});
