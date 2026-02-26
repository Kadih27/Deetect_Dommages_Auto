# 🚗 SONAS - Système de Détection de Dommages Automobiles
### Guide d'installation et d'utilisation — Version 2.0

---

## 📁 Structure du projet

```
sonas_detection/
├── app.py              ← Script principal (à lancer)
├── .env                ← Configuration des chemins et paramètres
├── requirements.txt    ← Dépendances Python
└── INSTRUCTIONS.md     ← Ce fichier
```

---

## ✅ Prérequis

- **Python 3.9 ou supérieur**
  Vérifiez avec : `python --version`
- **pip** à jour :
  ```bash
  python -m pip install --upgrade pip
  ```

---

## 🔧 Installation

### 1. Création des fichiers du projet

Créez les 3 fichiers (`app.py`, `.env`, `requirements.txt`) dans un même dossier.


### 2. (Recommandé) Créer un environnement virtuel

```bash
# Créer l'environnement
python -m venv .env

# L'activer (Windows)
.venv\Scripts\activate

# L'activer (Linux / macOS)
source .env/bin/activate
```

### 3. Installer les dépendances

```bash
pip install -r requirements.txt
```

> ⏳ L'installation d'`ultralytics` peut prendre quelques minutes.

---

## ⚙️ Configuration (fichier `.env`)

Ouvrez le fichier `.env` et adaptez les valeurs à votre environnement :

```env
# Dossier où les analyses seront sauvegardées
ARCHIVE_BASE_DIR=D:\.venv\archives_analyses

# Chemin vers le fichier de poids YOLO entraîné (.pt)
MODEL_PATH=C:\Users\...\weights\best.pt

# Paramètres de détection (vous pouvez aussi les ajuster dans l'interface)
DEFAULT_CONF=0.25
DEFAULT_IOU=0.45

# Taux de TVA (0.16 = 16%)
TAUX_TVA=0.16

# Serveur web
SERVER_PORT=7860
SHARE=False
DEBUG=True
```

> ⚠️ **N'utilisez pas de guillemets** autour des valeurs dans le fichier `.env`.
> ⚠️ **Ne partagez jamais** votre fichier `.env` (il contient des chemins locaux sensibles).

---

## 🚀 Lancement

```bash
python app.py
```

Le terminal affichera :
```
✅ Fichier .env chargé
✅ Modèle YOLO chargé : C:\...\best.pt
🚀 Démarrage du serveur SONAS...
   → Port : 7860
```

Puis ouvrez votre navigateur à l'adresse :
```
http://localhost:7860
```

---

## 🖥️ Utilisation de l'interface

| Étape | Action |
|-------|--------|
| 1️⃣ Chargement | Cliquez sur la zone d'upload et sélectionnez une ou plusieurs photos du véhicule (JPG, PNG, WEBP) |
| 2️⃣ Paramètres | Optionnel : ajustez le seuil de confiance et l'IoU dans "Paramètres avancés" |
| 3️⃣ Analyse | Cliquez sur **"LANCER L'ANALYSE COMPLÈTE"** |
| 4️⃣ Résultats | Consultez l'image annotée, la galerie et le résumé financier |

---

## 📂 Fichiers générés automatiquement

Après chaque analyse, le système crée :

```
archives_analyses/
├── 20260102_143025/            ← Dossier horodaté de l'analyse
│   ├── visible_1.jpg           ← Image annotée n°1
│   ├── visible_2.jpg           ← Image annotée n°2
│   └── ...
└── rapports_excel/
    └── 20260102_143025_RAPPORT_PROFESSIONNEL.xlsx
```

Le rapport Excel contient :
- **Onglet 1** : Rapport Exécutif (KPI, tableaux de dommages, totaux HT/TTC, justifications)
- **Onglet 2** : Graphiques (camembert dommages + barres des coûts)

---

## 🔎 Logique de détection des dommages cachés

Le système applique **9 règles expertes** automatiques :

| # | Condition | Dommage caché estimé |
|---|-----------|----------------------|
| 1 | ≥ 5 dommages visibles | Châssis / structure |
| 2 | Dommage grave détecté | Airbags + électronique + cadre |
| 3 | ≥ 3 bosses | Suspension + alignement roues |
| 4 | ≥ 1 bosse + confiance < 50% | Moteur |
| 5 | ≥ 2 vitres cassées | Électronique |
| 6 | ≥ 4 rayures | Corrosion cachée |
| 7 | ≥ 2 bosses + dommage grave | Freinage |
| 8 | Confiance < 40% + > 3 détections | Fuites internes |
| 9 | ≥ 8 dommages visibles | Déformation du cadre |

---

## ❗ Dépannage

| Problème | Solution |
|----------|----------|
| `❌ Modèle introuvable` | Vérifiez `MODEL_PATH` dans `.env` — le fichier `.pt` doit exister |
| `❌ ultralytics non installé` | Lancez `pip install ultralytics` |
| `❌ openpyxl non installé` | Lancez `pip install openpyxl` |
| Port déjà utilisé | Changez `SERVER_PORT` dans `.env` (ex: `7861`) |
| Permission refusée sur l'archive | Vérifiez que le dossier `ARCHIVE_BASE_DIR` est accessible en écriture |
| Interface lente au 1er lancement | Normal — YOLO charge le modèle en mémoire une seule fois |

---

## ⚠️ Avertissement légal

> Les estimations de dommages cachés générées par ce système sont basées sur des règles expertes et **ne remplacent pas** une inspection physique complète réalisée par un expert automobile certifié.
> SONAS recommande une expertise terrain avant toute décision d'indemnisation.

---

*🎓 Projet académique — Cours de Reconnaissance de Formes — SONAS 2026*
*👥 KADIDIATOU BERTHE & KUTUKA Xavier*