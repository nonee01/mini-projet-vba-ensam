# Captures du mini-projet VBA

Parcours dans l'ordre, avec un nouvel étudiant E013. Ce sont les images de la partie 4 du rapport.

| Fichier | Étape |
|---|---|
| 01-accueil.png | À l'ouverture : feuille Accueil, boutons, statistiques, graphique, mode d'emploi |
| 02-etape2.png | « Gérer les étudiants » ouvre frmEtudiants, 12 étudiants listés |
| 03-erreur.png | E013 avec un email sans « @ » : refusé, rien n'est écrit |
| 04-etape4.png | Email corrigé, Ajouter : E013 arrive en bas de la liste |
| 05-etape5.png | « Saisir les notes », code E013 : « pas encore de notes » |
| 06-etape6.png | Enregistrer 12,5 et 8 : moyenne 10,25, Admis |
| 07-etape7.png | Retour sur Accueil : 13 inscrits, 9 admis, export PDF confirmé |
| 08-etape8.png | Notes.pdf ouvert : logo ENSAM en en-tête, noms et date en pied |
| 09-frmEtudiants.png | Formulaire frmEtudiants seul |
| 10-frmNotes.png | Formulaire frmNotes seul |
| 11-feuille-etudiants.png | Feuille Etudiants |
| 12-feuille-notes.png | Feuille Notes |
| 13-apercu-classeur.png | Aperçu du classeur dans le style planche |
| 14-apercu-notes-pdf.png | Aperçu de l'en-tête du PDF des notes |

Origine : 01, 11, 12 et les étapes 7 et 8 sont des rendus LibreOffice du classeur. 02 à 06, 09 et 10 sont des dessins Pillow faits d'après la disposition réelle des formulaires (LibreOffice ne sait pas les lancer). Ce ne sont pas des captures Excel.

Régénérer : `uv run --with pillow --with openpyxl python -I src/captures_formulaires.py` (écrit dans `rapport/captures/`), puis recopier ici.

`Notes.pdf` : la feuille Notes exportée en PDF, comme le fait le bouton « Exporter les notes en PDF ».
Rendu LibreOffice d'une copie où seule la feuille Notes est visible, puis `src/bandeau_notes.png` (logo et titre) posé dans l'en-tête par `src/tamponner_bandeau.py`, car LibreOffice ignore l'image d'en-tête (`&G`).
Excel produit le même en-tête tout seul.

`plate.webp` est le tour animé en tête du README, fait avec 01, 09, 10 et 07 par `scripts/github/plate.py` du dépôt Portfolio.
