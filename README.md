# ExcelFlow Dashboard

Application web Python pour automatiser des traitements sur des fichiers Excel (`.xlsx`) avec une interface interactive.

## Nom du projet

Nom recommande: **ExcelFlow Dashboard**

Pourquoi ce nom:
- `ExcelFlow`: met en avant le flux de traitement Excel.
- `Dashboard`: indique clairement l'interface web de pilotage.

## Fonctionnalites

- Upload d'un fichier Excel (`.xlsx`)
- Apercu des donnees chargees
- Selection de colonne dans la sidebar
- Actions disponibles:
  - Tri par domaine mail
  - Formatage telephonique avec prefixe personnalise
  - Regroupement par categorie
- Affichage des resultats:
  - En mode domaine mail: un tableau par domaine
  - Compteurs d'emails detectes et valides sur la base source
- Export du resultat au format Excel

## Stack technique

- Python
- Streamlit
- Pandas
- Openpyxl

## Installation

```bash
pip install -r requirements.txt
```

## Lancement

### Option 1 (recommandee Windows): script `.bat`

Double-clique sur:

`run_dashboard.bat`

Ce script:
1. verifie Python,
2. installe/met a jour les dependances,
3. lance l'application Streamlit.

### Option 2 (commande manuelle)

```bash
python -m streamlit run app.py
```

## Structure du projet

```text
.
├── app.py
├── requirements.txt
├── run_dashboard.bat
└── README.md
```

## Cas d'usage

- Nettoyage de bases de prospects
- Regroupement de contacts par domaine email
- Normalisation de numeros de telephone
- Tri de donnees metier par categorie

## Licence

Ce projet est sous licence MIT. Voir [LICENSE](./LICENSE).
