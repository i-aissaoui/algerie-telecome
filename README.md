# Guide complet — Générateur de fiches Algérie Télécom

Application locale en **français** qui transforme un seul fichier Excel de mouvements en fiches **Canevas 2** Excel et PDF. Elle fonctionne dans le navigateur et dans une application de bureau **Electron**. Elle conserve l’historique des générations, permet de modifier les fiches, et imprime par catégorie, par mois ou par sélection.

---

## 1. Lancer l’application

### Linux

```bash
cd "/home/ismail/Desktop/alg telecome/facture_app"
./run.sh
```

Ouvrir ensuite :

```text
http://127.0.0.1:5000
```

### Windows — installateur Electron hors ligne

1. Copier uniquement `Fiches Alg Telecom Setup.exe` sur un PC Windows (clé USB, réseau local, e-mail, …).
2. Le lancer : l’installateur NSIS installe l’application Electron, le moteur Python, MiKTeX/LuaLaTeX, les modèles et le logo Algérie Télécom.
3. Aucune connexion Internet n’est nécessaire, ni pendant l’installation, ni pendant l’utilisation.
4. Un raccourci `Fiches Alg Telecom` est créé sur le Bureau et dans le menu Démarrer.
5. Les fichiers générés sont enregistrés dans `Bureau\Fiches Alg Telecom\` (et non dans `%APPDATA%`) : `generated\`, `historique\` et `derniere_generation.txt` sont créés automatiquement à cet emplacement. Les fichiers réellement créés sont classés par dossier de stockage puis par mois, par exemple `generated\PartB_PDF\ODN\2026_01\` ou `generated\PartB_PDF\SECTION_INTERNE\2026_01\`.

L’installateur est généré par `offline_build\build_offline_setup.ps1` sur une machine de compilation connectée une seule fois à Internet. Le fichier résultant contient tout le paysage logiciel (Electron, backend PyInstaller, MiKTeX portable avec ses paquets préchargés, polices, modèles Excel, CSV et logo).

Pour vérifier l’installateur avant transfert, exécuter `powershell -ExecutionPolicy Bypass -File offline_build\verify_offline_setup.ps1` : le script installe silencieusement l’EXE dans `C:\ATSetupTest`, lance l’application et contrôle l’interface. La génération de PDF est volontairement à la demande ; le script peut demander un aperçu pour la vérifier.

L’ancien `Fiches_Alg_Telecom.exe` (SFX avec téléchargements au premier lancement) reste disponible pour les environnements connectés. La version hors ligne à utiliser est `Fiches Alg Telecom Setup.exe`.

---

## 2. Utilisation

1. Ouvrir la page d’accueil.
2. Choisir un fichier Excel de mouvements, ou laisser vide pour utiliser le fichier fourni.
3. Cliquer sur **Générer les PDF** : l’application indexe les fiches puis crée uniquement le PDF de chacune. Cochez **Générer aussi les fichiers Excel** si vous voulez également les classeurs.
4. Suivre la progression exacte : lecture, indexation, puis « Création des PDF 120 / 1222 ». La génération utilise tous les cœurs disponibles ; les aperçus et enregistrements faits dans l’éditeur restent prioritaires.
5. Sur la page de résultats :
   - rechercher et filtrer par catégorie, mois ou ETP ;
   - utiliser **Aperçu**/**Imprimer**/**Enregistrer aperçu** pour voir un PDF temporaire, sans fichier enregistré ;
   - utiliser **Générer la fiche** pour recréer un Excel et un PDF supprimés par erreur ;
   - modifier un Excel puis régénérer son PDF ;
   - envoyer plusieurs PDF dans la file d’attente d’impression ;
   - imprimer une fiche ou un lot entier ;
   - télécharger les fichiers individuellement ;
   - télécharger un pack ZIP organisé par dossier de stockage et par mois ;
   - consulter le contrôle, la synthèse mensuelle et les anomalies ;
   - ouvrir **Analyse des entreprises** pour auditer les ETP sous forme de cartes détaillées, rechercher/filtrer/trier, et ouvrir une page détaillée par ETP avec ses projets, mois et mouvements ;
   - imprimer depuis cette page le **rapport annuel d’un ETP** ou le **rapport annuel de tous les ETP** (année au choix ou toutes les années), avec toutes les lignes et l’en-tête Algérie Télécom ;
   - le référentiel local est mis à jour automatiquement avec toutes les entreprises détectées. Le CSV peut être exporté et le modèle rétabli.

Aucun paramètre et aucun modèle ne sont à fournir : le Canevas 2 est intégré.

---

## 3. Fonctionnalités de l’interface

### Bibliothèque

La bibliothèque liste toutes les fiches générées. Elle permet de filtrer par catégorie (`ODN`, `RACCORDEMENT_ABONNE`, `CMP`, `SECTION_INTERNE`), par mois, par disponibilité du PDF et par texte libre. Chaque ligne donne accès à l’aperçu temporaire, à l’impression, à la régénération de la fiche et au téléchargement des fichiers existants.

### Aperçu et édition

- **Aperçu PDF** : le PDF s’ouvre directement dans un onglet du navigateur. Si le PDF n’existe pas encore, il est rendu dans un fichier temporaire puis supprimé.
- **Modifier** : le classeur s’ouvre dans un éditeur intégré avec les métadonnées et les 16 colonnes du tableau. Le PDF de l’éditeur se rafraîchit automatiquement après une courte pause de saisie.
- **Enregistrer et régénérer le PDF** : les modifications Excel sont sauvegardées sur place, puis le PDF est reconstruit avec le Canevas 2.
- **Enregistrer puis imprimer** : même opération, suivie de l’ouverture de la vue d’impression.
- **Enregistrer dans un dossier…** : copie les fichiers demandés dans le chemin indiqué.
- **Export** : « Tout exporter » copie les Excel et les PDF de la génération courante. Décochez **Inclure les Excel** pour n’exporter que les PDF. Les fichiers sont organisés en quatre dossiers de catégorie (`ODN`, `RACCORDEMENT_ABONNE`, `CMP`, `SECTION_INTERNE`), puis par mois.

### Impression

- **Imprimer** sur une ligne ouvre la vue d’impression de la fiche.
- **Imprimer la sélection** et **File d’attente d’impression** permettent de cocher plusieurs PDF et de les imprimer en une seule opération.
- La **File d’attente d’impression** possède des filtres **Catégorie**, **Mois** et **Année** : après filtrage, **Tout sélectionner** puis **Ouvrir l’impression groupée** impriment uniquement le lot désiré.
- Le **rapport des anomalies** est une ligne permanente de la file d’attente : **Tout sélectionner** l’inclut avec les fiches. Le bouton **Ajouter le rapport anomalies à l’impression** de la page Contrôle le génère ou l’actualise avant l’impression.
- Les barres du tableau de bord sont aussi cliquables pour imprimer directement une catégorie ou un mois.
- La vue d’impression affiche un bouton **Imprimer** et masque automatiquement la navigation.

### Contrôle

La page **Contrôle et synthèse** affiche :

- une synthèse mensuelle par catégorie : nombre de fiches, nombre de mouvements et montant HT ;
- une seule alerte : un montant strictement supérieur à `100 000 000`. Aucun ETP inconnu, aucun champ de référence manquant et aucune suggestion de nom similaire n’est affiché ;
- un bouton **Forget** : l’alerte est mémorisée dans `regles_controle.json` et ne réapparaît plus dans le contrôle ni les fiches ;
- les lignes sans ETP dont la description indique un service interne sont classées automatiquement **SECTION INTERNE** ;
- **SECTION INTERNE** n’est jamais signalé pour « description projet vide » : ces fiches sont regroupées par mois et n’ont pas besoin de projet dans la source.

Règles appliquées :

- toutes les entreprises détectées sont acceptées automatiquement dans le référentiel local, sans alerte « nouvel ETP » et sans calcul de similarité ;
- titre projet : `Intitulé Projet` du référentiel → colonne C `Description Bs` nettoyée → colonne B `Référence Bs` nettoyée → `SECTION INTERNE - <type de mouvement>`. Aucun titre vide ni générique n’est affiché ;
- clé de regroupement stable : ODN à 7 chiffres trouvé dans la colonne C, puis colonne C normalisée, puis colonne B normalisée, puis type de mouvement ;
- le `N° Bon de Sortie` est un numéro de document, jamais une identité de projet : les projets sont séparés même quand il est renseigné ;
- réintégrations : celles qui ont une catégorie métier suivent l’ETP détecté ; celles qui tombent en `SECTION INTERNE` rejoignent la fiche mensuelle commune ;
- regroupement normal : même ETP, même projet, même mois et même catégorie ; toute différence crée une fiche séparée ;
- `SECTION INTERNE` est l’exception : toutes les lignes de cette catégorie sont regroupées en une seule fiche par mois, tous ETP et projets confondus (`JANVIER 2026`, `FEVRIER 2026`, …) ;
- alerte montant : uniquement dans **Contrôle**, jamais dans le rapport PDF des anomalies, oubliable avec **Forget**.

### Suivi des traitements et actions globales

- Pendant qu’une tâche est en cours, **Reprendre**, **Supprimer** et **Tout supprimer** sont désactivés dans le suivi et refusés côté serveur. Seuls **Pause** et **Annuler** restent disponibles sur la tâche active.
- Changer de page ou ouvrir une autre fenêtre n’attend pas la fin d’un chargement précédent : les requêtes en cours sont annulées à la navigation et l’overlay de progression ne bloque plus les clics.
- **Régénérer les fichiers manquants** : reconstruit les Excel et PDF absents, avec une progression fiche par fiche.
- **Télécharger le pack ZIP** : exporte tous les Excel et PDF de la génération courante dans une arborescence `catégorie / mois / fichiers`. Ce n’est pas une étape obligatoire de la génération.

### Historique

- **Historique des générations** conserve chaque génération réussie avec ses Excel, ses PDF éventuels et ses mouvements sources.
- Une génération archivée peut être ouverte en lecture seule, imprimée, téléchargée fichier par fichier, téléchargée en pack ZIP ou supprimée. La suppression efface tous ses fichiers, y compris la copie de travail si elle est courante.
- **Supprimer toutes les générations** vide l’historique, la génération courante et tous les journaux : les statistiques reviennent à zéro.
- Une nouvelle génération n’écrase que la copie de travail `generated/` ; les archives restent intactes.
- La désinstallation de l’application supprime aussi `Bureau\Fiches Alg Telecom\` et les données Electron associées.

---

## 4. Génération des fiches

Le bouton **Générer les PDF** produit, pour chaque combinaison **catégorie + projet + mois + ETP**, une fiche indexée puis crée son PDF. La case **Générer aussi les fichiers Excel** est facultative et décochée par défaut ; les Excel déjà présents ne sont pas supprimés. La catégorie `SECTION INTERNE` est regroupée uniquement par mois. Les fichiers créés sont classés par catégorie puis par mois sous `Bureau\Fiches Alg Telecom\generated\`. Si un fichier manque, **Générer la fiche** (bibliothèque ou impression) ou **Régénérer les fichiers manquants** le recrée sans relancer toute la génération. Les tâches PDF/Excel sont réparties sur un worker par cœur disponible ; un verrou prioritaire réserve immédiatement un créneau aux aperçus et enregistrements de l’éditeur.

**Mise à jour incrémentale (activée par défaut)** : la case est cochée dans le tableau de bord. Réinsérer le même classeur n’ajoute aucun doublon et ne régénère aucune fiche. Ajouter un nouveau mois à un classeur qui contient déjà les mois précédents crée seulement les fiches du nouveau mois. Une quantité, un prix ou une désignation corrigé met à jour la ligne existante et reconstruit uniquement sa fiche. Les fichiers orphelins laissés par un ancien découpage sont retirés, sans toucher aux fiches inchangées. Décochez la case pour reconstruire intégralement la génération courante et archiver l’ancienne.

L’identité d’une ligne est calculée avec `N° Bon de Sortie + Référence Bs + Description Bs + N° Mvnt + Type + Date + Date de création + Article`. La quantité, le prix et la désignation sont donc des valeurs modifiables, pas des identifiants.

### Catégories

Priorité déterministe :

1. `RACCORDEMENT_ABONNE` si la description ou la référence contient `RACCORDEMENT`, `RACCORDE`, `RACORDE` ou `ABONNE` ;
2. `ODN` si le texte contient `ODN` ;
3. `CMP` si la description de la colonne C commence par `CMP` ;
4. `SECTION_INTERNE` sinon.

### Noms de fichiers

```text
ODN__<AAAA_MM>__<LOT>__<ETP>.xlsx/pdf
RACCORDEMENT_ABONNE__<AAAA_MM>__<LOT>__<ETP>.xlsx/pdf
CMP_SECTION_INTERNE__SECTION_<LOT>__<AAAA_MM>.xlsx/pdf
SECTION_INTERNE__<AAAA_MM>.xlsx/pdf
```

### Dossiers de sortie

```text
Bureau\Fiches Alg Telecom\
├── derniere_generation.txt        identifiant de la dernière génération
├── generated/                     génération en cours
│   ├── catalog.json               index des fiches avec état des fichiers
│   ├── movements.json             mouvements sources
│   ├── PartB_Excel/               fichiers .xlsx créés pendant la génération
│   │   └── <DOSSIER>/<AAAA_MM>/
│   └── PartB_PDF/                 fichiers .pdf créés pendant la génération
│       └── <DOSSIER>/<AAAA_MM>/
└── historique/                    générations conservées
    └── <id_de_generation>/
        ├── manifest.json          métadonnées et liste des fiches
        ├── catalog.json           index des fiches
        ├── movements.json         mouvements sources pour le contrôle
        ├── PartB_Excel/           copie des .xlsx de cette génération
        │   └── <DOSSIER>/<AAAA_MM>/
        └── PartB_PDF/             copie des .pdf de cette génération
            └── <DOSSIER>/<AAAA_MM>/
```

`<DOSSIER>` vaut `ODN`, `RACCORDEMENT_ABONNE`, `CMP` ou `SECTION_INTERNE`. `SECTION_INTERNE` est une catégorie à part entière utilisée dans les filtres, les statistiques, la synthèse, l’export et les noms de fichiers. Les anciens fichiers de l’ancienne catégorie restent lisibles et sont convertis automatiquement à l’affichage. La page **Règles & détails** de l’application explique chaque condition, chaque cas traité et chaque opération.

Les aperçus sont rendus dans un fichier temporaire puis envoyés au navigateur : aucun PDF n’est enregistré dans `PartB_PDF` lorsque vous cliquez simplement sur **Aperçu**. L’éditeur utilise le même aperçu temporaire et le met à jour automatiquement pendant la saisie. **Imprimer** ou **Enregistrer le PDF groupé** fusionne les fiches sélectionnées en un seul PDF temporaire, en réutilisant les PDF déjà générés quand ils existent. Chaque génération réussie est copiée dans `historique/<id>/`. Le menu **Historique des générations** permet d’ouvrir, prévisualiser, télécharger ou supprimer une ancienne génération ; la suppression vide aussi la génération courante. Les modifications enregistrées dans l’éditeur mettent aussi à jour l’archive de la génération actuelle.

Si un PDF échoue, le détail est écrit dans `pdf_errors.log` dans le dossier `Bureau\Fiches Alg Telecom\` et dans un fichier `.pdf.error.txt` à côté du PDF manquant.

### Contenu

Chaque fiche contient :

- le logo Algérie Télécom ;
- l’en-tête procédure avec référence, version et date ;
- le titre `Annexe n°2` et `Canevas 2 : Etat des mouvements de stocks (par projet)` ;
- les champs `DOT`, `PERIODE` au format `MM/AAAA`, `N°`, `Intitulé du projet`, `Code action projet` et `Date lancement du projet` ;
- un tableau à 16 colonnes avec les sorties, réintégrations et ajustements réels ;
- une fusion verticale du code, de la désignation et du montant global lorsqu’un article a plusieurs bons ;
- des bons de réintégration courts, par exemple `R034/2026` ;
- la note `(*)` ;
- les blocs de signature une seule fois sur la dernière page ;
- des numéros de page dynamiques : `Page &P sur &N` dans Excel et `Page X sur Y` dans le PDF.

Les pages sans signature contiennent jusqu’à 10 lignes de tableau ; la page finale avec signature est limitée à 6 lignes, afin que le tableau et la note restent dans le cadre.

---

## 5. Colonnes source attendues

```text
Num Bs, Référence Bs, Description Bs, N° Mvnt, Type Mouvement, Date,
Article, Désignation, Unité, Quantité, Valeur, Date de Création
```

Le nom exact de l’onglet n’a pas d’importance. La détection ignore les accents, la casse et les espaces insécables.

---

## 6. Fichiers principaux

```text
facture_app/
├── app.py                     routes Flask, interface et actions
├── invoice_engine.py          lecture, classification et regroupement
├── fiche_generator.py         agrégation des mouvements par article
├── partb_generator.py         classeurs Excel Canevas 2
├── latex_generator.py         PDF Canevas 2 avec LuaLaTeX
├── file_tools.py              aperçu, édition, contrôle, export, régénération PDF
├── templates/                 interface française
├── static/algerie_telecom.png logo
├── Fournisseurs_Ref.csv       référentiel ETP local modifiable (nom / BC / projet ; contrat, ODS et annexe indicatifs)
├── requirements.txt           dépendances Python
├── build_sfx_exe.py           construit l’EXE SFX à copier
├── Fiches_Alg_Telecom.exe     ancien EXE SFX (téléchargements au 1er lancement)
├── Fiches Alg Telecom Setup.exe installateur Electron 100 % hors ligne à transférer
├── offline_build\             scripts et outils de compilation hors ligne
├── BUILD_SINGLE_EXE.bat       construit la version PyInstaller hors ligne
├── SETUP_WINDOWS.bat          préparation Windows et lancement
├── SETUP_ELECTRON.exe         installateur Electron intermédiaire
├── BUILD_ELECTRON_SETUP.bat   construit SETUP_ELECTRON.exe
├── setup_windows.ps1          prépare Python/MiKTeX et compile le backend
├── setup_electron.ps1         prépare Node.js et compile Electron
├── setup_exe.py               logiciel unique Extract + Start de l’EXE
├── setup_exe.spec             configuration PyInstaller de l’EXE unique
├── electron/                  application de bureau Electron
├── build_windows.bat          compilation Windows seule
├── run_windows.bat            lancement Windows
├── facture_app.spec           configuration PyInstaller
└── run.sh                     lancement Linux
```

---

## 7. Dépendances

- Flask
- openpyxl
- num2words
- Pillow
- PyInstaller pour Windows
- Electron + electron-builder pour l’application de bureau et l’installeur
- Node.js portable pour construire l’installeur Electron
- LuaLaTeX / MiKTeX pour les PDF

---

## 8. Dépannage

| Symptôme | Solution |
|---|---|
| `Could not find the 12 expected columns` | Vérifier les 12 colonnes source. |
| PDF non généré sur Windows | Relancer la génération, puis utiliser **Générer la fiche** ou **Régénérer les fichiers manquants** si besoin. Si cela échoue, relancer `SETUP_WINDOWS.bat` pour réparer le MiKTeX portable, puis utiliser `SETUP_ELECTRON.exe` ou `run_windows.bat`. |
| Port 5000 occupé | Arrêter l’autre instance ou changer le port dans `app.py`. |
| Anomalies sur un ETP | Les nouvelles entreprises sont acceptées automatiquement et ne génèrent ni alerte ni suggestion de similarité. Seule l’alerte montant `> 100 000 000` reste dans **Contrôle**, avec **Forget**. Si un ETP est renommé vers un nom déjà existant, le doublon est supprimé et ses mouvements sont ajoutés à l’ETP retenu, sans perte de ligne. |
| Ancienne version à récupérer | Utiliser **Historique des versions** dans l’éditeur Excel. |
