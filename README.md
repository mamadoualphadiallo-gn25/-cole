# IBRASY Gestion

Application Windows locale de gestion des inscriptions et des notes scolaires.

## Technologies
- Python 3.12
- PySide6 pour l'interface Windows
- SQLite pour la base locale hors connexion
- openpyxl pour l'import et l'export Excel
- PyInstaller pour produire le fichier EXE

## Fonctionnalités présentes
- Inscriptions avec stockage SQLite et sans plafond fixe défini dans le programme.
- Gestion de plusieurs classes.
- Ajout de matières et coefficients par classe.
- Ajout dynamique de périodes de notes.
- Saisie de notes sur 20.
- Moyennes pondérées par coefficient.
- Classement de la classe par période.
- Import Excel des inscriptions et export Excel des inscriptions/résultats.
- Sauvegarde manuelle de la base de données.

## Lancer depuis Windows avec Python
\`\`\`powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
\`\`\`

## Télécharger le EXE compilé
Après la réussite du workflow GitHub Actions :
1. Ouvrir l'onglet **Actions** du dépôt.
2. Ouvrir la dernière exécution **Build Windows EXE**.
3. Télécharger l'artefact **IBRASY-Gestion-Windows**.

Le fichier généré est \`IBRASY_Gestion.exe\`. Les données sont enregistrées dans \`%APPDATA%\\IBRASY-Gestion\\ibrasy.db\`.

## Important
Cette première version constitue une base applicative fonctionnelle. Elle ne reproduit pas encore toutes les formules et tous les modèles de bulletins du classeur Excel fourni. Les règles de calcul exactes, les bulletins imprimables, la fiche individuelle et le classement officiel devront être vérifiés avant un usage scolaire officiel.
