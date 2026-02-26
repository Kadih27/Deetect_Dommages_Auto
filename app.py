# ============================================================
# SONAS - Système de Détection de Dommages Automobiles
# ============================================================
# Auteurs  : KADIDIATOU BERTHE & KUTUKA Xavier  
# Projet   : Cours de Reconnaissance de Formes - 2026
# Version  : 2.0 (restructurée)
#
# Description :
#   Ce script lance une interface web Gradio permettant de :
#     1. Charger des photos d'un véhicule endommagé
#     2. Détecter automatiquement les dommages visibles via YOLO
#     3. Estimer les dommages potentiellement cachés via des règles logiques
#     4. Générer un rapport Excel professionnel avec graphiques
#     5. Archiver chaque analyse avec un identifiant horodaté unique
# ============================================================

import os
import sys
import traceback
from pathlib import Path
from datetime import datetime

import cv2
import numpy as np
from PIL import Image

# --- Chargement de la configuration depuis le fichier .env ---
# Le fichier .env doit se trouver dans le même dossier que ce script.
try:
    from dotenv import load_dotenv
    load_dotenv()
    print("✅ Fichier .env chargé")
except ImportError:
    print("⚠️  python-dotenv non installé. Les variables d'environnement système seront utilisées.")

# ============================================================
# CONFIGURATION (lue depuis .env ou valeurs par défaut)
# ============================================================

# Dossier d'archivage des analyses (images annotées + Excel)
ARCHIVE_BASE_DIR = os.getenv("ARCHIVE_BASE_DIR", r"D:\.venv\archives_analyses")

# Chemin vers le fichier de poids du modèle YOLO entraîné
MODEL_PATH = os.getenv(
    "MODEL_PATH",
    r"C:\Users\hi\OneDrive\Desktop\PROJET_Reconnaissance\yolov11_car_damage\train_20260102_122048\weights\best.pt"
)

# Paramètres de détection par défaut
DEFAULT_CONF = float(os.getenv("DEFAULT_CONF", 0.25))
DEFAULT_IOU  = float(os.getenv("DEFAULT_IOU",  0.45))

# Taux de TVA (ex: 0.16 pour 16%)
TAUX_TVA = float(os.getenv("TAUX_TVA", 0.16))

# Paramètres du serveur Gradio
SERVER_PORT = int(os.getenv("SERVER_PORT", 7860))
SHARE       = os.getenv("SHARE", "False").lower() == "true"
DEBUG       = os.getenv("DEBUG", "True").lower()  == "true"

# ============================================================
# CHARGEMENT DES BIBLIOTHÈQUES OPTIONNELLES
# ============================================================

# --- YOLO ---
try:
    from ultralytics import YOLO
    YOLO_DISPONIBLE = True
except ImportError:
    YOLO = None
    YOLO_DISPONIBLE = False
    print("❌ ultralytics non installé. Lancez : pip install ultralytics")

# --- OpenPyXL (rapports Excel) ---
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.utils import get_column_letter
    EXCEL_DISPONIBLE = True
except ImportError:
    Workbook = None
    EXCEL_DISPONIBLE = False
    print("❌ openpyxl non installé. Lancez : pip install openpyxl")

# --- Gradio ---
try:
    import gradio as gr
except ImportError:
    print("❌ gradio non installé. Lancez : pip install gradio")
    sys.exit(1)

# ============================================================
# CHARGEMENT DU MODÈLE YOLO
# ============================================================

model = None

if YOLO_DISPONIBLE:
    if not os.path.isfile(MODEL_PATH):
        print(f"❌ Modèle introuvable : {MODEL_PATH}")
        print("   → Vérifiez la variable MODEL_PATH dans votre fichier .env")
    else:
        try:
            model = YOLO(MODEL_PATH)
            print(f"✅ Modèle YOLO chargé : {MODEL_PATH}")
        except Exception as e:
            print(f"❌ Impossible de charger le modèle YOLO : {e}")

# ============================================================
# RÉFÉRENTIELS MÉTIER
# ============================================================

# Classes détectées par le modèle (index → nom)
CLASS_NAMES = {
    0: "Vitre cassée",
    1: "Bosse",
    2: "Rayure",
    3: "Véhicule gravement endommagé"
}

# Couleurs BGR des boîtes de détection par classe
CLASS_COLORS = {
    0: (0,   0,   255),   # Rouge   → Vitre cassée
    1: (0,   165, 255),   # Orange  → Bosse
    2: (0,   255, 0),     # Vert    → Rayure
    3: (255, 0,   255),   # Magenta → Grave
}

# Coûts unitaires en USD pour les dommages visibles
COUTS_VISIBLES = {
    "Vitre cassée":                    280,
    "Bosse":                           150,
    "Rayure":                           80,
    "Véhicule gravement endommagé":  2500,
}

# Coûts unitaires en USD pour les dommages potentiellement cachés
COUTS_CACHES = {
    "Châssis / structure potentiellement touchée": 1200,
    "Airbag(s) déclenché(s) possible":              800,
    "Fuite interne / fluides":                      500,
    "Corrosion cachée":                             400,
    "Suspension / géométrie altérée":               600,
    "Dommages électroniques internes":              700,
    "Déformation du cadre":                        1500,
    "Problèmes de moteur potentiels":              1000,
    "Système de freinage compromis":                800,
    "Alignement roues affecté":                     350,
}

# ============================================================
# ANALYSE DES DOMMAGES CACHÉS (règles expertes)
# ============================================================

def analyser_dommages_caches(stats_visibles: dict, score_conf_moyen: float,
                              nb_detections: int, positions_dommages: list) -> tuple:
    """
    Estime les dommages potentiellement cachés à partir des dommages visibles
    détectés par le modèle YOLO, en appliquant 9 règles logiques expertes.

    Paramètres :
        stats_visibles   -- dict {nom_classe: quantité}
        score_conf_moyen -- moyenne des scores de confiance YOLO (0.0 → 1.0)
        nb_detections    -- nombre total de boîtes détectées
        positions_dommages -- liste de tuples (x1, y1, x2, y2, nom_classe)

    Retourne :
        dommages_caches  -- dict {type_caché: quantité}
        risque_score     -- entier représentant le niveau de risque global
        explications     -- liste de chaînes expliquant chaque risque détecté
        total_caches     -- coût total estimé des dommages cachés (USD)
    """
    dommages_caches = {}
    risque_score    = 0
    explications    = []

    # Raccourcis pour simplifier les conditions
    total_visibles = sum(stats_visibles.values())
    nb_bosses      = stats_visibles.get("Bosse", 0)
    nb_rayures     = stats_visibles.get("Rayure", 0)
    nb_vitres      = stats_visibles.get("Vitre cassée", 0)
    nb_graves      = stats_visibles.get("Véhicule gravement endommagé", 0)

    # RÈGLE 1 : Dommages multiples → risque structurel
    if total_visibles >= 5:
        dommages_caches["Châssis / structure potentiellement touchée"] = 1
        risque_score += 3
        explications.append(f"⚠️ {total_visibles} dommages détectés → risque structurel élevé")

    # RÈGLE 2 : Dommages graves → airbags, électronique, cadre
    if nb_graves > 0:
        dommages_caches["Airbag(s) déclenché(s) possible"]    = 1
        dommages_caches["Dommages électroniques internes"]    = 1
        dommages_caches["Déformation du cadre"]               = 1
        risque_score += 4
        explications.append("🔴 Dommages graves → airbags, électronique et cadre à risque")

    # RÈGLE 3 : Nombreuses bosses → suspension et alignement
    if nb_bosses >= 3:
        dommages_caches["Suspension / géométrie altérée"] = 1
        dommages_caches["Alignement roues affecté"]       = 1
        risque_score += 2
        explications.append(f"⚙️ {nb_bosses} bosses → suspension et alignement probablement affectés")

    # RÈGLE 4 : Bosses avec faible confiance → risque mécanique interne
    if nb_bosses >= 1 and score_conf_moyen < 0.5:
        dommages_caches["Problèmes de moteur potentiels"] = 1
        risque_score += 2
        explications.append("🔧 Bosses avec déformations → risque mécanique interne")

    # RÈGLE 5 : Multiples vitres cassées → système électrique
    if nb_vitres >= 2:
        dommages_caches["Dommages électroniques internes"] = max(
            dommages_caches.get("Dommages électroniques internes", 0), 1
        )
        risque_score += 1
        explications.append(f"🪟 {nb_vitres} vitres cassées → système électrique à vérifier")

    # RÈGLE 6 : Nombreuses rayures → risque de corrosion future
    if nb_rayures >= 4:
        dommages_caches["Corrosion cachée"] = 1
        risque_score += 1
        explications.append(f"🦠 {nb_rayures} rayures → risque de corrosion future")

    # RÈGLE 7 : Bosses + dommages graves → freinage à risque
    if nb_bosses >= 2 and nb_graves >= 1:
        dommages_caches["Système de freinage compromis"] = 1
        risque_score += 2
        explications.append("🛑 Combinaison bosses + dommages graves → freinage à inspecter")

    # RÈGLE 8 : Faible confiance globale + détections nombreuses → fuites possibles
    if score_conf_moyen < 0.4 and nb_detections > 3:
        dommages_caches["Fuite interne / fluides"] = 1
        risque_score += 1
        explications.append("💧 Détections floues → possibles fuites internes")

    # RÈGLE 9 : Dommages très étendus → déformation du cadre
    if total_visibles >= 8:
        dommages_caches["Déformation du cadre"] = max(
            dommages_caches.get("Déformation du cadre", 0), 1
        )
        risque_score += 2
        explications.append("📐 Dommages étendus → déformation du cadre probable")

    # Calcul du coût total des dommages cachés estimés
    total_caches = sum(
        COUTS_CACHES.get(typ, 0) * qte
        for typ, qte in dommages_caches.items()
    )

    return dommages_caches, risque_score, explications, total_caches

# ============================================================
# DÉTECTION YOLO + ESTIMATION DES DOMMAGES
# ============================================================

def detecter_et_estimer(fichiers, conf=DEFAULT_CONF, iou=DEFAULT_IOU,
                         labels=True, confs=True):
    """
    Fonction principale appelée par l'interface Gradio.
    Analyse une ou plusieurs images de véhicule et retourne :
      - L'image principale annotée
      - La galerie de toutes les images annotées
      - Le résumé textuel Markdown (dommages + estimations + totaux)
      - Le statut de l'analyse (succès / erreurs)

    Paramètres :
        fichiers -- liste de chemins vers les images uploadées
        conf     -- seuil de confiance YOLO (float, 0.1 → 0.9)
        iou      -- seuil IoU pour NMS (float, 0.1 → 0.9)
        labels   -- afficher le nom du dommage sur l'image (bool)
        confs    -- afficher le score de confiance sur l'image (bool)
    """

    # --- Vérification : modèle disponible ---
    if not model:
        return None, None, "**❌ Modèle YOLO non chargé**\n\nVérifiez MODEL_PATH dans votre `.env`.", "**Analyse impossible**"

    # --- Vérification : fichiers fournis ---
    if not fichiers:
        return None, None, "**❌ Aucune image fournie.**", "Rien à analyser"

    # Normaliser en liste si un seul fichier
    if not isinstance(fichiers, list):
        fichiers = [fichiers]

    # --- Initialisation des accumulateurs ---
    annotees          = []                                          # Images annotées (format RGB numpy)
    stats_visibles    = {n: 0 for n in CLASS_NAMES.values()}       # Compteurs par classe
    positions_dommages = []                                         # Positions des boîtes détectées
    erreurs           = []                                          # Erreurs par image
    conf_sum          = 0.0                                         # Somme des scores de confiance
    nb_detections     = 0                                           # Nombre total de détections

    # --- Boucle sur chaque image ---
    for idx, chemin in enumerate(fichiers):
        try:
            # Ouverture et conversion en BGR pour OpenCV
            img    = Image.open(chemin).convert("RGB")
            cv_img = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)

            # Inférence YOLO
            resultats = model.predict(cv_img, conf=conf, iou=iou, verbose=False)
            res       = resultats[0]

            out = cv_img.copy()  # Copie sur laquelle on dessine les annotations

            for box in res.boxes:
                x1, y1, x2, y2 = map(int, box.xyxy[0])
                score           = float(box.conf[0])
                cls             = int(box.cls[0])
                nom             = CLASS_NAMES.get(cls, "Inconnu")
                couleur         = CLASS_COLORS.get(cls, (200, 200, 200))

                # Dessin de la boîte de détection
                cv2.rectangle(out, (x1, y1), (x2, y2), couleur, 2)

                # Construction du texte d'annotation
                texte = ""
                if labels:
                    texte = nom
                if confs:
                    texte += f" {int(score * 100)}%" if texte else f"{int(score * 100)}%"

                if texte:
                    # Ombre blanche pour la lisibilité
                    cv2.putText(out, texte, (x1, y1 - 10),
                                cv2.FONT_HERSHEY_SIMPLEX, 0.6, (255, 255, 255), 2)
                    # Texte coloré au premier plan
                    cv2.putText(out, texte, (x1, y1 - 10),
                                cv2.FONT_HERSHEY_SIMPLEX, 0.6, couleur, 1)

                # Mise à jour des accumulateurs
                stats_visibles[nom] += 1
                positions_dommages.append((x1, y1, x2, y2, nom))
                conf_sum      += score
                nb_detections += 1

            # Conversion BGR → RGB pour l'affichage dans Gradio
            annotees.append(cv2.cvtColor(out, cv2.COLOR_BGR2RGB))

        except FileNotFoundError:
            erreurs.append(f"❌ Image {idx + 1} : fichier introuvable ({chemin})")
        except Exception as e:
            erreurs.append(f"❌ Image {idx + 1} : {str(e)}")
            if DEBUG:
                traceback.print_exc()

    # --- Vérification : au moins une image valide ---
    if not annotees:
        msg = "**❌ Aucune image valide n'a pu être analysée.**\n\n" + "\n".join(erreurs)
        return None, None, msg, "**Échec total de l'analyse**"

    # Score de confiance moyen (éviter division par zéro)
    score_conf_moyen = conf_sum / nb_detections if nb_detections > 0 else 0.0

    # ---- Construction du résumé Markdown : DOMMAGES VISIBLES ----
    total_visibles      = sum(stats_visibles.values())
    cout_total_visibles = 0
    resume_visibles     = f"### 🔍 DOMMAGES VISIBLES DÉTECTÉS : {total_visibles}\n\n"

    for typ, qte in stats_visibles.items():
        if qte > 0:
            cout = COUTS_VISIBLES.get(typ, 0) * qte
            cout_total_visibles += cout
            resume_visibles += f"• **{typ}** : {qte} × {COUTS_VISIBLES.get(typ, 0)} $ = **{cout} $**\n"

    resume_visibles += f"\n**💰 Sous-total visible : {cout_total_visibles} $**\n"

    # ---- Analyse des dommages cachés ----
    dommages_caches, risque_score, explications, total_caches = analyser_dommages_caches(
        stats_visibles, score_conf_moyen, nb_detections, positions_dommages
    )

    # ---- Construction du résumé Markdown : DOMMAGES CACHÉS ----
    resume_caches  = f"\n### 🔎 DOMMAGES POTENTIELLEMENT CACHÉS\n\n"
    resume_caches += f"**📊 Score de risque : {risque_score}/10**\n\n"

    if dommages_caches:
        resume_caches += "**Estimations basées sur l'analyse des règles expertes :**\n\n"
        for typ, qte in dommages_caches.items():
            cout = COUTS_CACHES.get(typ, 0) * qte
            resume_caches += f"• **{typ}** : {qte}× → **{cout} $**\n"
        resume_caches += f"\n**💰 Sous-total caché estimé : {total_caches} $**\n"
        resume_caches += "\n**📋 Justifications :**\n"
        for exp in explications:
            resume_caches += f"{exp}\n"
    else:
        resume_caches += "✅ Aucun dommage caché détecté selon l'analyse\n"

    # ---- Construction du résumé Markdown : TOTAUX ----
    total_general  = cout_total_visibles + total_caches
    tva            = total_general * TAUX_TVA
    ttc            = total_general + tva

    resume_total   = f"\n### 💵 ESTIMATION FINANCIÈRE TOTALE\n"
    resume_total  += f"• Dommages visibles    : **{cout_total_visibles} $**\n"
    resume_total  += f"• Dommages cachés      : **{total_caches} $**\n"
    resume_total  += f"• **TOTAL HT            : {total_general} $**\n"
    resume_total  += f"• TVA ({int(TAUX_TVA * 100)}%)          : **{tva:.2f} $**\n"
    resume_total  += f"• **TOTAL TTC           : {ttc:.2f} $**\n"

    resume = resume_visibles + resume_caches + resume_total

    if erreurs:
        resume += "\n\n**⚠️ Erreurs rencontrées :**\n" + "\n".join(erreurs)

    # ---- Archivage des images annotées ----
    id_analyse = datetime.now().strftime("%Y%m%d_%H%M%S")
    dossier    = Path(ARCHIVE_BASE_DIR) / id_analyse

    try:
        dossier.mkdir(parents=True, exist_ok=True)
        for i, img in enumerate(annotees):
            chemin_sortie = str(dossier / f"visible_{i + 1}.jpg")
            cv2.imwrite(chemin_sortie, cv2.cvtColor(img, cv2.COLOR_RGB2BGR))
    except PermissionError:
        resume += f"\n\n⚠️ Impossible de créer le dossier d'archive : {dossier}\n(Droits insuffisants)"
    except Exception as e:
        resume += f"\n\n⚠️ Erreur d'archivage : {e}"

    # ---- Génération du rapport Excel ----
    chemin_excel, msg_excel = generer_excel_ultra_pro(
        id_analyse, len(fichiers), total_visibles, len(dommages_caches),
        stats_visibles, dommages_caches, risque_score, explications
    )

    # ---- Préparation de la galerie Gradio ----
    galerie = [(img, f"Image {i + 1}") for i, img in enumerate(annotees)]
    statut  = (
        f"✅ {msg_excel}\n"
        f"📁 Dossier archive : {dossier.name}\n"
        f"⚠️ Score de risque interne : {risque_score}/10"
    )

    return annotees[0] if annotees else None, galerie, resume, statut

# ============================================================
# GÉNÉRATION DU RAPPORT EXCEL PROFESSIONNEL
# ============================================================

def generer_excel_ultra_pro(id_analyse: str, nb_images: int, total_visibles: int,
                             total_caches: int, stats_visibles: dict,
                             dommages_caches: dict, risque_score: int,
                             explications: list) -> tuple:
    """
    Génère un fichier Excel professionnel avec :
      - Onglet 1 : Rapport Exécutif (KPI, tableaux dommages, totaux, disclaimer)
      - Onglet 2 : Graphiques (camembert + barres)

    Retourne :
        (chemin_fichier, message_statut)
    """

    if not EXCEL_DISPONIBLE:
        return None, "**❌ openpyxl non installé** — rapport Excel non généré"

    try:
        wb  = Workbook()

        # ============================================================
        # STYLES RÉUTILISABLES
        # ============================================================

        def make_font(size=11, bold=False, italic=False, color="000000"):
            return Font(name="Calibri", size=size, bold=bold, italic=italic, color=color)

        def make_fill(color_hex):
            return PatternFill("solid", fgColor=color_hex)

        def make_border(style="thin", color="000000"):
            s = Side(style, color=color)
            return Border(left=s, right=s, top=s, bottom=s)

        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
        align_right  = Alignment(horizontal="right",  vertical="center")

        # Palette de couleurs
        C_BLEU_FONCE  = "1E3C72"
        C_BLEU_MOYEN  = "2C5F8D"
        C_BLEU_CLAIR  = "DDEBF7"
        C_VERT_FONCE  = "00B050"
        C_VERT_CLAIR  = "E2F0D9"
        C_ORANGE      = "FFC000"
        C_ROUGE_CLAIR = "FFE6E6"
        C_ROUGE_FONCE = "C00000"
        C_GRIS_CLAIR  = "F2F2F2"
        C_JAUNE       = "FFF2CC"

        b_fin     = make_border("thin",   "000000")
        b_epais   = make_border("medium", C_BLEU_FONCE)

        # ============================================================
        # ONGLET 1 : RAPPORT EXÉCUTIF
        # ============================================================

        ws1 = wb.active
        ws1.title = "📊 Rapport Exécutif"

        def cellule(ws, row, col, valeur, font=None, fill=None,
                    alignment=None, border=None, number_format=None):
            """Raccourci pour écrire et styliser une cellule."""
            c = ws.cell(row, col, valeur)
            if font:          c.font          = font
            if fill:          c.fill          = fill
            if alignment:     c.alignment     = alignment
            if border:        c.border        = border
            if number_format: c.number_format = number_format
            return c

        def fusionner_style(ws, plage, valeur, font=None, fill=None,
                            alignment=None, border=None):
            """Fusionne des cellules et applique le style sur la première."""
            ws.merge_cells(plage)
            ref = plage.split(":")[0]
            c = ws[ref]
            c.value = valeur
            if font:      c.font      = font
            if fill:      c.fill      = fill
            if alignment: c.alignment = alignment
            if border:    c.border    = border
            return c

        # --- EN-TÊTE PRINCIPAL ---
        fusionner_style(ws1, "A1:H2",
                        "🚗 SONAS - RAPPORT D'ÉVALUATION AUTOMOBILE",
                        font=make_font(24, bold=True, color="FFFFFF"),
                        fill=make_fill(C_BLEU_FONCE),
                        alignment=align_center)
        ws1.row_dimensions[1].height = 50
        ws1.row_dimensions[2].height = 50

        fusionner_style(ws1, "A3:H3",
                        "SOCIÉTÉ NATIONALE D'ASSURANCES - KINSHASA, RDC",
                        font=make_font(14, italic=True, color="FFFFFF"),
                        fill=make_fill(C_BLEU_MOYEN),
                        alignment=align_center)
        ws1.row_dimensions[3].height = 30

        fusionner_style(ws1, "A4:H4",
                        f"ID Analyse : {id_analyse} | Date : {datetime.now():%d/%m/%Y à %H:%M}",
                        font=make_font(10, italic=True, color="666666"),
                        alignment=align_center)
        ws1.row_dimensions[4].height = 20

        # --- KPI ---
        row = 6
        fusionner_style(ws1, f"A{row}:H{row}",
                        "📈 INDICATEURS CLÉS DE PERFORMANCE (KPI)",
                        font=make_font(14, bold=True, color=C_BLEU_FONCE),
                        fill=make_fill(C_BLEU_CLAIR),
                        alignment=align_center)
        ws1.row_dimensions[row].height = 25

        row += 1
        kpi_couleur_risque = C_ROUGE_FONCE if risque_score >= 7 else (C_ORANGE if risque_score >= 4 else C_VERT_FONCE)
        kpis = [
            ("📸 Images analysées", nb_images,             C_BLEU_CLAIR),
            ("✅ Dommages visibles", total_visibles,        C_VERT_CLAIR),
            ("⚠️ Dommages cachés",  total_caches,          C_ORANGE),
            ("🎯 Score de risque",  f"{risque_score}/10",  kpi_couleur_risque),
        ]

        col_kpi = 1
        for titre, valeur, couleur_hex in kpis:
            c1 = get_column_letter(col_kpi)
            c2 = get_column_letter(col_kpi + 1)
            # Titre KPI
            fusionner_style(ws1, f"{c1}{row}:{c2}{row}", titre,
                            font=make_font(12, bold=True, color=C_BLEU_MOYEN),
                            fill=make_fill(couleur_hex),
                            alignment=align_center, border=b_epais)
            # Valeur KPI
            font_val_color = "FFFFFF" if couleur_hex == C_ROUGE_FONCE else "000000"
            fusionner_style(ws1, f"{c1}{row+1}:{c2}{row+1}", valeur,
                            font=make_font(20, bold=True, color=font_val_color),
                            fill=make_fill(couleur_hex),
                            alignment=align_center, border=b_epais)
            col_kpi += 2

        ws1.row_dimensions[row].height   = 30
        ws1.row_dimensions[row+1].height = 40
        row += 3

        # --- HELPER : insérer un tableau de dommages ---
        def inserer_tableau_dommages(ws, row_start, titre, couleur_titre, couleur_header,
                                     couleur_sous_total, donnees, couts_ref):
            """
            Insère un tableau de dommages (visibles ou cachés) dans la feuille.
            Retourne la prochaine ligne disponible et le coût total calculé.
            """
            fusionner_style(ws, f"A{row_start}:H{row_start}", titre,
                            font=make_font(14, bold=True, color=C_BLEU_FONCE),
                            fill=make_fill(couleur_titre),
                            alignment=align_left, border=b_epais)
            ws.row_dimensions[row_start].height = 25
            row_start += 1

            # En-têtes de colonnes
            for col_idx, en_tete in enumerate(["Type de dommage", "Quantité",
                                                "Coût unitaire (USD)", "Coût total (USD)"], 1):
                cellule(ws, row_start, col_idx, en_tete,
                        font=make_font(11, bold=True, color="FFFFFF"),
                        fill=make_fill(couleur_header),
                        alignment=align_center, border=b_fin)
            row_start += 1

            total_cout = 0.0
            lignes_ajoutees = 0

            for typ, qte in donnees.items():
                if qte == 0:
                    continue
                cu = couts_ref.get(typ, 0)
                ct = qte * cu
                total_cout += ct
                remplissage = make_fill(C_GRIS_CLAIR) if row_start % 2 == 0 else None

                cellule(ws, row_start, 1, typ,  font=make_font(11), fill=remplissage,
                        alignment=align_left,  border=b_fin)
                cellule(ws, row_start, 2, qte,  font=make_font(11, bold=True), fill=remplissage,
                        alignment=align_center, border=b_fin)
                cellule(ws, row_start, 3, cu,   font=make_font(11), fill=remplissage,
                        alignment=align_right, border=b_fin, number_format='#,##0" $"')
                cellule(ws, row_start, 4, ct,   font=make_font(11, bold=True), fill=remplissage,
                        alignment=align_right, border=b_fin, number_format='#,##0" $"')
                row_start += 1
                lignes_ajoutees += 1

            # Si aucune ligne n'a été ajoutée (ex: pas de dommages cachés)
            if lignes_ajoutees == 0:
                fusionner_style(ws, f"A{row_start}:D{row_start}",
                                "✅ Aucun dommage détecté pour cette catégorie",
                                font=make_font(11, italic=True, color="006100"),
                                fill=make_fill(C_VERT_CLAIR), alignment=align_center, border=b_fin)
                row_start += 1

            # Ligne de sous-total
            ws.merge_cells(f"A{row_start}:C{row_start}")
            cellule(ws, row_start, 1, "SOUS-TOTAL",
                    font=make_font(11, bold=True), fill=make_fill(couleur_sous_total),
                    alignment=align_right, border=b_epais)
            cellule(ws, row_start, 4, total_cout,
                    font=make_font(11, bold=True), fill=make_fill(couleur_sous_total),
                    alignment=align_right, border=b_epais, number_format='#,##0" $"')

            return row_start + 2, total_cout

        # Tableau dommages visibles
        row, cout_visibles = inserer_tableau_dommages(
            ws1, row,
            titre="🔍 SECTION 1 : DOMMAGES VISIBLES DÉTECTÉS",
            couleur_titre=C_BLEU_CLAIR, couleur_header=C_BLEU_FONCE,
            couleur_sous_total=C_VERT_CLAIR,
            donnees=stats_visibles, couts_ref=COUTS_VISIBLES
        )

        # Tableau dommages cachés
        row, cout_caches = inserer_tableau_dommages(
            ws1, row,
            titre="⚠️ SECTION 2 : DOMMAGES POTENTIELLEMENT CACHÉS (ESTIMATION IA)",
            couleur_titre=C_ROUGE_CLAIR, couleur_header=C_ROUGE_FONCE,
            couleur_sous_total=C_ROUGE_CLAIR,
            donnees=dommages_caches if dommages_caches else {},
            couts_ref=COUTS_CACHES
        )

        # --- RÉCAPITULATIF FINANCIER ---
        fusionner_style(ws1, f"A{row}:H{row}",
                        "💰 RÉCAPITULATIF FINANCIER",
                        font=make_font(14, bold=True, color=C_BLEU_FONCE),
                        fill=make_fill(C_JAUNE),
                        alignment=align_center, border=b_epais)
        ws1.row_dimensions[row].height = 25
        row += 1

        total_ht = cout_visibles + cout_caches
        tva_montant = total_ht * TAUX_TVA
        ttc         = total_ht + tva_montant

        for libelle, valeur, fmt, couleur_bg in [
            ("TOTAL HORS TAXES (HT)",        total_ht,      '#,##0" $"',    C_JAUNE),
            (f"TVA ({int(TAUX_TVA*100)}%)",  tva_montant,   '#,##0.00" $"', None),
            ("💵 MONTANT TOTAL TTC",          ttc,           '#,##0.00" $"', C_VERT_FONCE),
        ]:
            ws1.merge_cells(f"A{row}:C{row}")
            cellule(ws1, row, 1, libelle,
                    font=make_font(12 if "TTC" in libelle else 11, bold=True,
                                   color="FFFFFF" if "TTC" in libelle else "000000"),
                    fill=make_fill(couleur_bg) if couleur_bg else None,
                    alignment=align_right, border=b_fin if "TVA" in libelle else b_epais)
            cellule(ws1, row, 4, valeur,
                    font=make_font(12 if "TTC" in libelle else 11, bold=True,
                                   color="FFFFFF" if "TTC" in libelle else "000000"),
                    fill=make_fill(couleur_bg) if couleur_bg else None,
                    alignment=align_right, border=b_fin if "TVA" in libelle else b_epais,
                    number_format=fmt)
            if "TTC" in libelle:
                ws1.row_dimensions[row].height = 35
            row += 1

        row += 1

        # --- EXPLICATIONS DES DOMMAGES CACHÉS ---
        if explications:
            fusionner_style(ws1, f"A{row}:H{row}",
                            "📋 ANALYSE DÉTAILLÉE - JUSTIFICATION DES DOMMAGES CACHÉS",
                            font=make_font(14, bold=True, color=C_BLEU_FONCE),
                            fill=make_fill(C_BLEU_CLAIR), alignment=align_left)
            ws1.row_dimensions[row].height = 25
            row += 1

            for idx_e, expl in enumerate(explications, 1):
                fusionner_style(ws1, f"A{row}:H{row}", f"{idx_e}. {expl}",
                                font=make_font(10),
                                fill=make_fill(C_GRIS_CLAIR) if idx_e % 2 == 0 else None,
                                alignment=align_left)
                ws1.row_dimensions[row].height = 22
                row += 1

            row += 1

        # --- DISCLAIMER LÉGAL ---
        disclaimer = (
            "⚠️ AVERTISSEMENT LÉGAL : Les dommages cachés mentionnés dans ce rapport sont des "
            "estimations générées par intelligence artificielle basées sur l'analyse des dommages "
            "visibles. Ces estimations ne remplacent PAS une expertise physique complète effectuée "
            "par un expert automobile certifié. SONAS recommande fortement une inspection détaillée "
            "du véhicule avant toute décision d'indemnisation."
        )
        fusionner_style(ws1, f"A{row}:H{row+1}", disclaimer,
                        font=make_font(9, bold=True, italic=True, color="CC0000"),
                        fill=make_fill("FFF3CD"),
                        alignment=Alignment(horizontal="left", vertical="center", wrap_text=True),
                        border=b_epais)
        ws1.row_dimensions[row].height   = 60
        ws1.row_dimensions[row+1].height = 20

        ws1.freeze_panes = "A7"

        # ============================================================
        # ONGLET 2 : GRAPHIQUES
        # ============================================================

        ws2 = wb.create_sheet("📊 Graphiques")

        fusionner_style(ws2, "A1:H1",
                        "📊 VISUALISATION DES DONNÉES",
                        font=make_font(18, bold=True, color="FFFFFF"),
                        fill=make_fill(C_BLEU_FONCE),
                        alignment=align_center)
        ws2.row_dimensions[1].height = 40

        # Graphique 1 : Camembert des dommages visibles
        if sum(stats_visibles.values()) > 0:
            rg = 3
            fusionner_style(ws2, f"A{rg}:D{rg}", "Répartition des dommages visibles",
                            font=make_font(12, bold=True, color=C_BLEU_MOYEN))
            rg += 1
            for en_tete, col_l in [("Type", "A"), ("Quantité", "B")]:
                c = ws2[f"{col_l}{rg}"]
                c.value = en_tete
                c.font  = make_font(11, bold=True)
                c.fill  = make_fill(C_BLEU_CLAIR)

            rg += 1
            debut_donnees = rg
            for typ, qte in stats_visibles.items():
                if qte > 0:
                    ws2[f"A{rg}"] = typ
                    ws2[f"B{rg}"] = qte
                    rg += 1

            pie = PieChart()
            labels_ref = Reference(ws2, min_col=1, min_row=debut_donnees, max_row=rg - 1)
            data_ref   = Reference(ws2, min_col=2, min_row=debut_donnees - 1, max_row=rg - 1)
            pie.add_data(data_ref, titles_from_data=True)
            pie.set_categories(labels_ref)
            pie.title  = "Dommages visibles"
            pie.height = 10
            pie.width  = 15
            ws2.add_chart(pie, f"A{rg + 1}")

        # Graphique 2 : Barres des coûts
        rg2 = 3
        fusionner_style(ws2, f"F{rg2}:I{rg2}", "Comparaison des coûts",
                        font=make_font(12, bold=True, color=C_BLEU_MOYEN))
        rg2 += 1
        for en_tete, col_l in [("Catégorie", "F"), ("Montant (USD)", "G")]:
            c = ws2[f"{col_l}{rg2}"]
            c.value = en_tete
            c.font  = make_font(11, bold=True)
            c.fill  = make_fill(C_BLEU_CLAIR)

        rg2 += 1
        donnees_bar = [
            ("Dommages visibles", cout_visibles),
            ("Dommages cachés",   cout_caches),
            ("TVA",               tva_montant),
        ]
        for libelle, montant in donnees_bar:
            ws2[f"F{rg2}"] = libelle
            ws2[f"G{rg2}"] = montant
            rg2 += 1

        bar = BarChart()
        bar.type  = "col"
        bar.title = "Répartition des coûts"
        data_bar  = Reference(ws2, min_col=7, min_row=5, max_row=rg2 - 1)
        cats_bar  = Reference(ws2, min_col=6, min_row=6, max_row=rg2 - 1)
        bar.add_data(data_bar, titles_from_data=True)
        bar.set_categories(cats_bar)
        bar.height = 10
        bar.width  = 15
        ws2.add_chart(bar, f"F{rg2 + 2}")

        # --- Ajustement des largeurs de colonnes ---
        largeurs = {"A": 42, "B": 12, "C": 20, "D": 20,
                    "E": 25, "F": 25, "G": 20, "H": 20}
        for ws in [ws1, ws2]:
            for col_l, width in largeurs.items():
                ws.column_dimensions[col_l].width = width

        # --- Sauvegarde du fichier Excel ---
        dossier_excel = Path(ARCHIVE_BASE_DIR) / "rapports_excel"
        dossier_excel.mkdir(parents=True, exist_ok=True)
        fichier_excel = dossier_excel / f"{id_analyse}_RAPPORT_PROFESSIONNEL.xlsx"
        wb.save(fichier_excel)

        return str(fichier_excel), f"📊 Rapport Excel généré : {fichier_excel.name}"

    except PermissionError as e:
        return None, f"❌ Permission refusée lors de la création du fichier Excel : {e}"
    except Exception as e:
        if DEBUG:
            traceback.print_exc()
        return None, f"❌ Erreur lors de la génération Excel : {e}"

# ============================================================
# INTERFACE GRADIO
# ============================================================

with gr.Blocks(title="SONAS - Détection Dommages", theme=gr.themes.Soft()) as demo:

    gr.HTML("""
    <div style="background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
                padding: 2.5rem; border-radius: 15px; text-align: center;
                color: white; margin-bottom: 2rem; box-shadow: 0 8px 16px rgba(0,0,0,0.2);">
        <h1 style="margin: 0; font-size: 2.8rem; text-shadow: 3px 3px 6px rgba(0,0,0,0.4);">
            🚗 SYSTÈME DE DÉTECTION DE DOMMAGES AUTOMOBILES
        </h1>
        <h2 style="margin: 0.8rem 0 0 0; font-size: 1.6rem; font-weight: 300;">
            SONAS "SOCIÉTÉ NATIONALE D'ASSURANCES KINSHASA"
        </h2>
        <div style="background: rgba(255,255,255,0.2); border-radius: 12px;
                    padding: 1.2rem; margin-top: 1.5rem;">
            <p style="margin: 0.4rem; font-size: 1.1rem;">
                <strong>📚 Projet :</strong> Cours de Reconnaissance de Formes
            </p>
            <p style="margin: 0.4rem; font-size: 1.1rem;">
                <strong>👥 Équipe :</strong> KUTUKA Xavier & KADIDIATOU BERTHE
            </p>
            <div style="margin-top: 1rem; display: flex; justify-content: center; gap: 2rem; flex-wrap: wrap;">
                <span style="background: #90EE90; color: #000; padding: 0.5rem 1.5rem;
                             border-radius: 20px; font-weight: bold;">✅ Archivage Auto</span>
                <span style="background: #FFD700; color: #000; padding: 0.5rem 1.5rem;
                             border-radius: 20px; font-weight: bold;">🔎 Détection Cachés IA</span>
                <span style="background: #87CEEB; color: #000; padding: 0.5rem 1.5rem;
                             border-radius: 20px; font-weight: bold;">📊 Rapports Excel Pro</span>
            </div>
        </div>
    </div>
    """)

    with gr.Row():
        with gr.Column(scale=1):
            gr.Markdown("### 📤 CHARGEMENT & CONFIGURATION")
            fichiers_input = gr.File(
                file_count="multiple",
                file_types=["image"],
                label="📸 Images du véhicule SONAS",
                height=200
            )

            with gr.Accordion("⚙️ Paramètres avancés de détection", open=False):
                conf_slider  = gr.Slider(0.1, 0.9, DEFAULT_CONF, step=0.05,
                                         label="🎯 Seuil de confiance minimum")
                iou_slider   = gr.Slider(0.1, 0.9, DEFAULT_IOU,  step=0.05,
                                         label="📊 IoU (Intersection over Union)")
                show_labels  = gr.Checkbox(True, label="🏷️ Afficher les étiquettes")
                show_confs   = gr.Checkbox(True, label="📈 Afficher les scores de confiance")

            btn = gr.Button("🔍 LANCER L'ANALYSE COMPLÈTE",
                            variant="primary", size="lg", scale=2)

            gr.Markdown("""
            <div style="background: #E3F2FD; padding: 1rem; border-radius: 8px;
                        border-left: 4px solid #2196F3; margin-top: 1rem;">
                <strong style="color: #1976D2;">💡 Astuce :</strong>
                <p style="margin: 0.5rem 0 0 0; font-size: 0.9rem;">
                    Le rapport Excel généré contient des graphiques interactifs et
                    une mise en forme professionnelle.
                </p>
            </div>
            """)

        with gr.Column(scale=1):
            gr.Markdown("### 🎯 RÉSULTATS DE L'ANALYSE")
            img_princ = gr.Image(label="🖼️ Image Principale Annotée", height=350)
            galerie   = gr.Gallery(
                label="📸 Galerie complète des images analysées",
                columns=2, height=300, object_fit="contain"
            )

    with gr.Row():
        resume = gr.Markdown("### ⏳ En attente de l'analyse...", height=400)

    with gr.Row():
        statut = gr.Markdown("**📊 Statut :** Prêt à analyser")

    gr.Markdown("""
    ---
    ### 📖 Guide d'utilisation
    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
                gap: 1.5rem; margin-top: 1rem;">
        <div style="background:#E8F5E9; padding:1.5rem; border-radius:10px; border-left:5px solid #4CAF50;">
            <h4 style="margin:0 0 .5rem 0; color:#2E7D32;">1️⃣ Chargement</h4>
            <p style="margin:0; font-size:.9rem;">Téléchargez une ou plusieurs images du véhicule (JPG, PNG, WEBP)</p>
        </div>
        <div style="background:#E3F2FD; padding:1.5rem; border-radius:10px; border-left:5px solid #2196F3;">
            <h4 style="margin:0 0 .5rem 0; color:#1565C0;">2️⃣ Configuration</h4>
            <p style="margin:0; font-size:.9rem;">Ajustez les paramètres si nécessaire (valeurs par défaut optimales)</p>
        </div>
        <div style="background:#FFF3E0; padding:1.5rem; border-radius:10px; border-left:5px solid #FF9800;">
            <h4 style="margin:0 0 .5rem 0; color:#E65100;">3️⃣ Analyse</h4>
            <p style="margin:0; font-size:.9rem;">Cliquez sur "LANCER L'ANALYSE" et attendez quelques secondes</p>
        </div>
        <div style="background:#F3E5F5; padding:1.5rem; border-radius:10px; border-left:5px solid #9C27B0;">
            <h4 style="margin:0 0 .5rem 0; color:#6A1B9A;">4️⃣ Résultats</h4>
            <p style="margin:0; font-size:.9rem;">Consultez le rapport et téléchargez le fichier Excel généré</p>
        </div>
    </div>
    <div style="background:#FFEBEE; padding:1.5rem; border-radius:10px;
                border:2px solid #EF5350; margin-top:1.5rem;">
        <h4 style="margin:0 0 1rem 0; color:#C62828;">⚠️ Notes importantes</h4>
        <ul style="margin:0; padding-left:1.5rem;">
            <li>Les dommages cachés sont des <strong>estimations IA</strong> basées sur 9 règles expertes</li>
            <li>Une <strong>inspection physique certifiée</strong> reste indispensable avant toute indemnisation</li>
            <li>Le fichier Excel contient 2 onglets : Rapport Exécutif + Graphiques</li>
            <li>Toutes les analyses sont archivées avec un <strong>identifiant horodaté unique</strong></li>
        </ul>
    </div>
    <div style="text-align:center; margin-top:2rem; padding:1rem;
                background:linear-gradient(135deg,#667eea 0%,#764ba2 100%);
                border-radius:10px; color:white;">
        <p style="margin:0; font-size:1.1rem;">
            🎓 <strong>Projet académique</strong> - Reconnaissance de Formes - SONAS 2026
        </p>
    </div>
    """)

    # Connexion bouton → fonction d'analyse
    btn.click(
        fn=detecter_et_estimer,
        inputs=[fichiers_input, conf_slider, iou_slider, show_labels, show_confs],
        outputs=[img_princ, galerie, resume, statut]
    )

# ============================================================
# POINT D'ENTRÉE
# ============================================================

if __name__ == "__main__":
    print("🚀 Démarrage du serveur SONAS...")
    print(f"   → Archive  : {ARCHIVE_BASE_DIR}")
    print(f"   → Modèle   : {MODEL_PATH}")
    print(f"   → Port     : {SERVER_PORT}")
    print(f"   → Partage  : {SHARE}")
    print(f"   → Debug    : {DEBUG}")
    print(f"   → YOLO     : {'✅ chargé' if model else '❌ non disponible'}")
    print(f"   → Excel    : {'✅ disponible' if EXCEL_DISPONIBLE else '❌ non disponible'}")

    demo.launch(
        debug=DEBUG,
        share=SHARE,
        server_port=SERVER_PORT
    )