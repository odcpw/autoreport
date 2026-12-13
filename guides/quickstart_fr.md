# AutoBericht Guide Rapide (FR)

## Autoévaluation v2

Choisissez le français lors de la création du projet. Les 125 questions figurent sur une seule page. Répondez directement dans le navigateur ou utilisez **Importer le questionnaire Excel** pour reprendre les réponses de l’entreprise. Une nouvelle importation utilise les numéros de question pour retrouver les réponses.

- **Entreprise** choisit Oui, Non ou N/A. **Suva** évalue la mise en œuvre de 0 % à 100 % par paliers de 25 %, ou indique N/A. Les réponses ouvertes et non applicables sont exclues des moyennes. La question sur les systèmes ISO est descriptive.
- Ouvrez **Notes et correspondances** pour consulter les pièces, la piste de discussion, la catégorie CFST, l’indice FK et la culture de prévention. Dans PhotoSorter, choisissez un ou plusieurs des dix chapitres en haut à droite. La formation et les observations restent séparées.
- **Ajuster les profils par chapitre** permet de préciser la valeur Suva et de motiver l’ajustement. Les deux radars couvrent les chapitres 1 à 11 et 1 à 13.
- Rédigez la synthèse de direction au chapitre 0. Les chapitres 1 à 10 reprennent les questions de l’autoévaluation. Cochez **Include** et **Done** pour les textes à publier. Les notes internes restent dans le projet. Les **Observations** se trouvent au chapitre 4.
- Saisissez les mesures convenues dans le **Plan d’action** avec leur priorité, leur responsable, leur échéance et le contrôle de leur efficacité.
- La vue du projet génère le rapport Word, la présentation PowerPoint et le plan d’action Excel dans `outputs/`. Les réponses, les notes et les attributions de photos sont sauvegardées dans le fichier local `project_sidecar.json`.

Dans **Project**, choisissez le format commun sous **Word Export** ou **PowerPoint Export**. **A** présente chaque constat, la solution proposée et sa priorité dans un tableau. Les questions restent dans l’éditeur. **B** regroupe les textes validés en trois parties (constats positifs, potentiel d’amélioration et solutions). Dans **B – Texte du chapitre**, vous pouvez reprendre les points validés et rédiger une synthèse. Cochez **Include** et **Done** pour publier ces deux textes dans B. Les points de A restent intacts. L’aperçu suit votre choix. Les fichiers se terminent par `-A.docx` et `-B.docx`.

Les deux formats conservent le modèle Word du dossier `templates/`, les échelles à dix niveaux et le tableau **Observations** au chapitre 4. [Repères du modèle Word](../templates/README.md)

La présentation conserve les diapositives du modèle V01 avant et après `EXPORT$$`. A présente les constats numérotés. B reprend les constats positifs et le potentiel d’amélioration de chaque chapitre. Les propositions restent dans le rapport Word. La première image de PhotoSorter figure à côté de l’observation. Les autres images suivent sous le même numéro. **Report IDMS** exclut les images du projet.

Les sections suivantes présentent les commandes en anglais des outils de projet et de l’ancienne vue par chapitre.

## 1) Préparer le repo et le dossier projet
1. Crée un dossier repo, par ex. `C:\AutoBericht`.
2. Crée un dossier projet vide, par ex. `C:\Projet_X`.
3. Copie le repo complet dans `C:\AutoBericht`.
4. Lance `start-autobericht.cmd` à la racine du repo.

## 2) Choisir le dossier projet
- Dans la fenêtre initiale, cliquer sur **Open Project Folder**.

![Dialogue de démarrage](screenshots/annotated/01-first-run-modal.png)

## 3) Initialiser le projet (langue/métadonnées)
1. Ouvrir **Project** à gauche.
2. Dans **Language**, choisir la langue du rapport (`DE`, `FR`, `IT`).
3. Renseigner modérateur et entreprise.

Cercles rouges: Language, Import Self-Assessment, Word/PPT Export.

![Page Project](screenshots/annotated/02-project-page-overview.png)

## 4) Préparer le flux photo
1. Mettre les photos et vidéos originales dans `photos/raw/pm1`, `photos/raw/pm2`, `photos/raw/pm3`.
2. Passer à **PhotoSorter**.
3. En haut: **Import / Export Photos**.

Cercles rouges: Import/Export, Edit tags, Save sidecar, Show Unsorted, Clear Filters, `U`.

![Vue PhotoSorter](screenshots/annotated/06-photosorter-main.png)

## 5) Importer/exporter les photos
- **Import photos**: les copies des images sont redimensionnées dans `photos/resized` (côté long max. 1920 px); les vidéos sont copiées dans `photos/videos`. Les originaux dans `photos/raw` restent intacts.
- **Rescan photos**: relecture simple.
- **Export tagged folders**: export dans `photos/export` par tags/catégories.

![Dialogue Import/Export](screenshots/annotated/08-photosorter-import-export-modal.png)

## 6) Utiliser filtres et unsorted
- **Show Unsorted**: affiche uniquement les photos non taguées.
- Icône filtre en bas à droite de l'image: efface les filtres actifs.

![Filtre actif](screenshots/annotated/07-photosorter-filter-active.png)

## 7) Gérer les tags d'observation
- Ouvrir **Edit tags**.
- Ajouter/supprimer des tags si nécessaire.
- **Save debug log** pour le support.

![Edit Tags](screenshots/annotated/09-photosorter-edit-tags-modal.png)

## 8) Éditer le rapport dans AutoBericht
1. Choisir un chapitre à gauche.
2. Modifier **Finding** / **Recommendation**.
3. Utiliser **Include**, **Done**, priorité et filtres latéraux.
4. Pour chaque ligne, régler **Library Off / Append / Replace**:
   - **Off**: ne pas écrire dans la library.
   - **Append**: ajouter le texte courant à l'entrée library existante.
   - **Replace**: remplacer entièrement l'entrée library existante.

![Édition chapitre 4.8](screenshots/annotated/04-chapter-48-editing.png)

## 9) Organiser le chapitre 4.8
- Dans 4.8, cliquer **Organize 4.8**.
- Vérifier ordre/filtre puis **Apply**.

![Organize 4.8](screenshots/annotated/05-organize-48-modal.png)

## 10) Exports Word, PowerPoint et Library
- Sur la page **Project**:
  - **Word Export**
  - **PowerPoint Export (Report)** / **PowerPoint Export (Training)**
  - **Generate / Update Library**
  - **Export Library Excel**

## 11) Logique des données (important)
- `project_sidecar.json`: état du projet (réponses, choix, ordre, tags photo, textes édités et action library choisie pour chaque ligne).
- `library_*.json`: contenu réutilisable (textes/tags) pour les projets suivants.
- `Append`/`Replace` est appliqué uniquement après **Generate / Update Library**.
