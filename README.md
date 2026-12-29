# Mini-projet VBA : gestion des étudiants (ENSAM)

![Le classeur, le formulaire des étudiants, la saisie des notes et l'export en PDF](media/plate.webp)

Un classeur Excel qui gère les étudiants, leurs notes et leurs moyennes, avec des formulaires en VBA.

Sujet : `Mini_projet_VBA_Gestion_Etudiants_ENSAM.pdf` (document de l'école, pas publié ici).
Groupe : Yassine El Aidous, Anas Kirm, Mohamed Mehlabi.
Code source : https://github.com/nonee01/mini-projet-vba-ensam

© 2026 Yassine El Aidous (nonee01). Tous droits réservés.

## À rendre

Tout est dans `livrable/` :
- `MiniProjet_VBA_ELAIDOUS_KIRM_MEHLABI.xlsm` : le classeur.
- `Rapport_MiniProjet_VBA_ELAIDOUS_KIRM_MEHLABI.pdf` : le rapport, 6 pages.
- `Code_VBA_commente.txt` : le code VBA commenté, module par module.

## Autres dossiers

- `media/` : les captures de chaque étape, indexées dans `media/README.md`.
- `rapport/` : source du rapport (`rapport_final.tex`) et ses images.
- `src/` : scripts qui fabriquent le classeur et les images.
- `Reçu/` : le classeur original reçu sur WhatsApp le 18 déc., en lecture seule.
- `archive/` : anciennes versions (première version construite sous Linux, ancien rapport, ancien code).

## Refaire les fichiers

Depuis ce dossier. L'étape 1 a besoin du classeur reçu dans `Reçu/`, qui n'est pas publié ici (c'est le travail d'un camarade) :
1. Classeur : `python3 -I src/ameliorer_classeur_recu.py --force`. Il part de `Reçu/`, ne touche pas au VBA et écrit dans `livrable/`.
2. Images du rapport : `uv run --with pillow --with openpyxl python -I src/captures_formulaires.py`. Elles sont écrites dans `rapport/captures/`.
3. Rapport : `cd rapport && latexmk -g -pdf rapport_final.tex`, puis recopier le PDF dans `livrable/`.

Le classeur reçu garde ses formulaires et son VBA tels quels.
La disposition du formulaire frmNotes (procédure `MiseEnPage`), le style des formulaires (`Planche`) et le logo de l'école en haut des formulaires (`LogoFormulaire`) sont dans `Code_VBA_commente.txt` : ce texte est à coller dans les modules d'Excel.
Les images des formulaires sont des dessins faits d'après cette disposition, pas des captures Excel.
