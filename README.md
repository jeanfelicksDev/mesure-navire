# 📋 Mesure Navire — Mise à jour automatique depuis Outlook

Ce projet permet de **récupérer automatiquement les dates d'envoi des mails Outlook**
et de les renseigner dans le fichier Excel `MESURE MOIS`.

---

## 📁 Structure du dossier

```
mesure_navire/
├── outlook_to_excel.py        ← Script principal
├── LANCER_SCRIPT.bat          ← Double-cliquer pour lancer
├── requirements.txt           ← Dépendances Python
├── README.md                  ← Ce fichier
└── MESURE MOIS FEVRIER 2026.xlsx  ← Fichier Excel à mettre à jour
```

---

## ▶️ Comment utiliser

### Méthode simple : Double-clic
Double-cliquez sur **`LANCER_SCRIPT.bat`**

### Méthode ligne de commande
```
py -3 outlook_to_excel.py
```

---

## 📧 Format des objets de mails reconnus

Le script reconnaît les mails dont l'objet suit ce format :

```
{TYPE} {DIRECTION} {NAVIRE} {VOY} ETA: {DATE}
```

**Exemples :**
- `TOP IMPORT EA CETUS 012E ETA: 12-02-2026`
- `ZIP IMPORT NORDMAAS 220N ETA: 06-02-2026`
- `RECAP EXPORT ONE PRESENCE 029E ETA: 13-02-2026`

---

## 📊 Colonnes mises à jour dans Excel (feuille "MESURE")

| Type      | Direction | Colonne Excel |
|-----------|-----------|---------------|
| TOP       | IMPORT    | E             |
| ZIP       | IMPORT    | F             |
| RECAP     | IMPORT    | G             |
| TOP       | EXPORT    | H             |
| ZIP       | EXPORT    | I             |
| RECAP     | EXPORT    | J             |

---

## ⚙️ Installation (première fois uniquement)

```bash
py -3 -m pip install -r requirements.txt
```

---

## 🔍 Comment fonctionne le script

1. Ouvre la connexion à **Outlook Desktop** (doit être ouvert)
2. Parcourt **tous les dossiers** de la messagerie
3. Filtre les mails dont l'objet correspond au format attendu
4. Extrait le **nom du navire**, le **voyage**, le **type** (TOP/ZIP/RECAP) et la **direction** (IMPORT/EXPORT)
5. Cherche la ligne correspondante dans le fichier Excel
6. Renseigne la **date d'envoi du mail** dans la bonne cellule
7. Sauvegarde le fichier Excel

---

## ⚠️ Prérequis

- **Outlook Desktop** doit être ouvert avant de lancer le script
- Python 3.x installé
- Librairies `openpyxl` et `pywin32` installées
