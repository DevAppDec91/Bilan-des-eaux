# Bilan des eaux

Application Windows portable (moteur Electron), construite sur le même modèle que SPRE Terrain : base SQLite locale synchronisée avec une base réseau, mode administrateur, traçabilité, mise à jour par `app.asar` signé. Elle remplace :

- le classeur `bilan_des_eaux_AAAA.xlsm` (feuilles T - WS, DC-Puisard, T - N1 N2 C3 LE, T - Barbacanes, T - RA RB RC RD RE, M - Capacités, H - DC, H - VA PI ; macros d'import des résultats LARP, boutons « Nouvelle année » et « Mise à jour graphiques ») ;
- l'interface `Saisie_bilan_des_eaux.html` (H - DC, capacités du LASE avec lecture du PDF et reconnaissance optique, volumes).

Toutes les années sont dans la même base : plus de copie de classeur d'une année à l'autre. Le rapport annuel (« Bilan de la surveillance des venues d'eaux dans la zone d'OSIRIS ») est calculé directement : tableaux de la lettre, tableaux 1 à 20, graphiques 1 à 9, phrases chiffrées, avec les quatre années précédentes.

## Installation

1. Décompressez `Bilan_Eaux-x.y.z-windows-x64.zip` dans un dossier où vous pouvez écrire, par exemple `C:\Outils\Bilan_Eaux`. Si votre antivirus bloque les programmes non signés, excluez ce dossier **avant** de décompresser.
2. Lancez `Bilan_Eaux.exe`. Les données sont rangées dans `Bilan_Eaux_donnees`, à côté du programme : base locale, `config.json`, journal, dossier `exports` (copie des documents produits).
3. `Bilan_Eaux.exe` est le programme Electron officiel, sans aucune modification. Il est identique d'une version à l'autre : seul `resources\app.asar` change.

## Première utilisation

1. Bouton 🔑 : choisissez le mot de passe administrateur (au moins 6 caractères, enregistré chiffré, partagé par la base réseau).
2. **Configuration → Dossiers** : dossier des fichiers résultats et dossier d'export (anciennes cellules C9 et C10 de la feuille Accueil ; valeurs par défaut reprises des macros).
3. **Imports → Anciens bilans** : reprenez les classeurs `bilan_des_eaux_AAAA.xlsm` des années passées, puis les rapports Word. Un aperçu indique les valeurs reconnues et celles qui diffèrent de la base ; « Compléter » n'écrase rien, « Remplacer » met à jour.
4. *(Facultatif)* **Configuration → Base de données** : fichier `.sqlite` sur un partage réseau pour travailler à plusieurs postes.

## Écrans

| Écran | Remplace | Contenu |
|---|---|---|
| Saisie → H - DC (lundis) | feuille H - DC, onglet H - DC du HTML | date, débit, activité ; volume = jours × 24 × 60 × débit × 10⁻⁶, activité = MBq/m3 × volume × 10⁶ ; bilan mensuel et graphique |
| Saisie → Capacités | M - Capacités, onglet Capacités du HTML | PDF du LASE glissé (pdf.js, reconnaissance optique tesseract hors ligne), placement par mois, moyennes mensuelles et trimestrielles, rapport drain / capacités |
| Saisie → Volumes | colonnes m3 / L des feuilles trimestrielles, onglet Volumes du HTML | fiches d'essais n°437 ; P2 = DC, P3 = total − DC − P1 |
| Saisie → Trimestriels | T - WS, DC-Puisard, T - N1 N2 C3 LE, T - Barbacanes, T - RA… | résultats LARP en Bq/m3 (« < » saisi « < 96,02 »), moyennes, activités, global ISIS |
| Saisie → VA / PI hebdo | H - VA PI | ³H, α, β, ⁶⁰Co, ¹³⁷Cs par semaine, moyennes annuelles |
| Saisie → Pluie & F42 | tableau 18 du rapport (n'existait pas dans le classeur) | résultats mensuels des précipitations et du forage F42 |
| Imports → Résultats LARP | macro ThisWorkbook.ImporterResultats | fichiers Puisards / Anciens-Puisards / Trimestriel / Saisie_….csv, déplacement vers Exporte |
| Imports → Anciens bilans | — | classeurs Excel et rapports Word des années passées |
| Rapport | rédaction manuelle du rapport | tableaux, graphiques, phrases ; **rapport Word complet produit depuis le modèle** ; export sélectif Word / Excel, PDF ; « Enregistrer dans l'historique » (= Mise à jour graphiques) |
| Analyses | — | graphiques personnalisés (séries annuelles ou résultats d'un point, partagés), comparaisons N / année de référence et point par point, volumes DC relevés / lundis, plages sur 5 ans, tendances, effet volume / activité, valeurs atypiques, points secs, commentaires d'évolution |
| Historiques sur 5 ans | tableaux récapitulatifs du classeur | séries annuelles et leur origine, corrections manuelles tracées |
| Points de prélèvement | libellés et adresses de cellules des macros | points, zones des barbacanes, noms reconnus dans le feuillet 3H du LARP |

## Modèle du rapport Word

Le rapport Word publié d'une année est transformé en modèle (mode administrateur, écran Rapport) : ses valeurs et ses années deviennent des balises (`{{DC.h3}}`, `{{DC.h3|N-1}}`, `{{evolpct DC.h3}}`, `{{N}}`…), reconnues par leur valeur et par le point cité dans la phrase. Le bouton « Rapport Word N » remplace les balises, remplit les tableaux 1 à 20, la lettre et les données des graphiques 1 à 9 (liens vers l'ancien classeur Excel retirés), avec la mise en page d'origine. Le modèle est enregistré à côté de la base réseau (`Bilan_Eaux_modele_rapport.docx`) et peut être corrigé dans Word. Liste des balises : Aide › Modèle et balises. Quand un modèle existe, les exports Word (tableaux, graphiques, commentaires) reprennent la mise en page du rapport : format, marges, largeur du texte, en-têtes et pieds de page.

## Origine des valeurs des historiques

Pour chaque série et chaque année, la valeur retenue est, par ordre de priorité : la **correction manuelle** ; la **valeur publiée** (rapport Word repris, ou année enregistrée dans l'historique) ; la **valeur calculée** à partir des données de l'année ; la valeur **reprise d'un ancien classeur** (tableaux récapitulatifs) ; enfin la valeur **déduite** d'autres séries (total INB 40 = OSIRIS + ISIS, min / max / moyenne à partir des mois ou des trimestres).

## Contrôles ajoutés par rapport au classeur

- Une semaine déjà occupée par un autre prélèvement n'est jamais écrasée (fichier laissé dans le dossier) ; une date présente sur deux semaines est signalée.
- L'année et le trimestre d'un fichier Trimestriel sont déduits de la date de prélèvement (plus de fichier « hors période » à rouvrir dans un autre classeur).
- Une date de départ H - DC postérieure au premier prélèvement est ignorée et signalée (au lieu de volumes négatifs).
- Les écarts entre tableaux et graphiques d'un même rapport Word sont signalés à la reprise.
- Moyenne α / β / γ du drain sous canal pondérée par le volume total de l'année (la formule AC16 du classeur divisait par le seul volume du T1).

## Mise à jour

**Configuration → Mise à jour**, comme SPRE Terrain : releases GitHub `eaux-v…` du dépôt `DevAppDec91/bilan-des-eaux`, ou dossier réseau contenant `Bilan_Eaux-x.y.z-mise-a-jour.zip`. Avant installation : empreinte SHA-256, signature Ed25519 (même clé que SPRE Terrain, secret `SPRE_SIGN_KEY`), version du moteur Electron. Seul `app.asar` est remplacé ; l'ancien est gardé en `app.asar.bak` (retour à la version précédente possible).

## Développement

```
npm ci
npm start              # lancer l'application
npm run fixtures       # fichiers LARP, ancien bilan et rapport Word synthétiques (test/fixtures)
npm test               # calculs, reprises, fichiers LARP / CSV / LASE, mises à jour
npm run test:ui        # interface sous Xvfb (Linux)
npm run lint
npm run build:win      # dossier dist/win-unpacked
```

Les vrais classeurs et rapports ne sont pas versionnés. Placés dans `test/reels/` (`bilan_des_eaux_2026.xlsm`, `INB_40_Bilan_des_eaux_2025_SRP.docx`), ils sont utilisés en plus par `npm test` (recalcul comparé aux résultats des formules enregistrés par Excel, tableaux du rapport 2025 retrouvés à l'identique) et par `npm run test:ui`.
