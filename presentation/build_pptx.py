#!/usr/bin/env python3
"""
Génère la présentation PowerPoint (thème jaune) du projet
"Adaptive Recipe Recommendation AI Culinary Copilot".

Usage :
    python presentation/build_pptx.py
"""

from pathlib import Path
import csv

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR


# ============================================================
# 1. COULEURS ET CONSTANTES (thème JAUNE)
# ============================================================

YELLOW = RGBColor(0xF5, 0xB3, 0x01)        # jaune principal
YELLOW_MID = RGBColor(0xFF, 0xD6, 0x66)    # jaune clair
YELLOW_PALE = RGBColor(0xFF, 0xF8, 0xE6)   # fond carte
YELLOW_SOFT = RGBColor(0xFF, 0xFB, 0xF0)   # fond carte alterné
BROWN = RGBColor(0x8A, 0x5A, 0x00)         # ambre foncé (texte accent)
DARK = RGBColor(0x22, 0x22, 0x22)          # texte principal
GRAY = RGBColor(0x59, 0x59, 0x59)          # texte secondaire
LIGHT_GRAY = RGBColor(0x8A, 0x8A, 0x8A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "Calibri"

SW = 13.333   # largeur diapositive (16:9)
SH = 7.5      # hauteur diapositive
ML = 0.65     # marge gauche
CW = 12.03    # largeur du contenu

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "Presentation_Adaptive_Recipe_Copilot.pptx"

NBSP = "\u00A0"   # espace insécable pour les milliers


# ============================================================
# 2. DONNÉES (issues des notebooks / CSV du dépôt)
# ============================================================

RATINGS = {0: 76248, 1: 16559, 2: 17597, 3: 50279, 4: 229217, 5: 1012082}
MISSING_RECIPES = [
    ("RecipeYield", 66.6),
    ("AggregatedRating", 48.5),
    ("ReviewCount", 47.4),
    ("RecipeServings", 35.0),
    ("CookTime", 15.8),
    ("Keywords", 3.3),
    ("RecipeCategory", 0.1),
]


def fmt(n):
    """Format français : 522 517"""
    return f"{n:,}".replace(",", NBSP)


def load_cold_start_stats():
    """Moyennes réelles des expériences cold-start présentes dans le dépôt."""
    stats = {"users": 0, "hits": 0, "p": 0.0, "r": 0.0, "f1": 0.0}
    path = ROOT.parent / "cold_start_results.csv"
    if not path.exists():
        return stats
    with open(path, newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    if not rows:
        return stats
    stats["users"] = len(rows)
    stats["hits"] = sum(int(r["Hits"]) for r in rows)
    stats["p"] = sum(float(r["Precision@10"]) for r in rows) / len(rows)
    stats["r"] = sum(float(r["Recall@10"]) for r in rows) / len(rows)
    stats["f1"] = sum(float(r["F1@10"]) for r in rows) / len(rows)
    return stats


COLD = load_cold_start_stats()


# ============================================================
# 3. GRAPHIQUES
# ============================================================

def make_charts():
    ASSETS.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.family"] = "DejaVu Sans"

    # --- Diagramme circulaire : répartition des notes ---
    total = sum(RATINGS.values())
    pos = RATINGS[4] + RATINGS[5]
    neu = RATINGS[3]
    neg = RATINGS[0] + RATINGS[1] + RATINGS[2]

    fig, ax = plt.subplots(figsize=(5.7, 3.55), dpi=200)
    colors = ["#F5B301", "#FFE7A3", "#8A8A8A"]
    values = [pos, neu, neg]
    labels = [
        f"Notes 4–5\n{fmt(pos)} ({pos / total * 100:.1f} %)",
        f"Note 3\n{fmt(neu)} ({neu / total * 100:.1f} %)",
        f"Notes 0–2\n{fmt(neg)} ({neg / total * 100:.1f} %)",
    ]
    wedges, _ = ax.pie(
        values, colors=colors, startangle=90, counterclock=False,
        wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2),
    )
    ax.text(0, 0.08, fmt(total), ha="center", va="center",
            fontsize=13, fontweight="bold", color="#222222")
    ax.text(0, -0.16, "avis", ha="center", va="center",
            fontsize=10, color="#595959")
    ax.legend(wedges, labels, loc="center left", bbox_to_anchor=(1.0, 0.5),
              frameon=False, fontsize=8.5, handlelength=1.1)
    ax.set_title("Répartition des notes (reviews_clean)",
                 fontsize=11, fontweight="bold", color="#222222", pad=8)
    fig.tight_layout()
    fig.savefig(ASSETS / "chart_notes.png", facecolor="white",
                bbox_inches="tight", pad_inches=0.08)
    plt.close(fig)

    # --- Diagramme en barres : valeurs manquantes ---
    names = [n for n, _ in MISSING_RECIPES][::-1]
    pcts = [p for _, p in MISSING_RECIPES][::-1]

    fig, ax = plt.subplots(figsize=(5.95, 3.55), dpi=200)
    bars = ax.barh(names, pcts, color="#F5B301", height=0.62)
    for bar, p in zip(bars, pcts):
        ax.text(bar.get_width() + 1.2, bar.get_y() + bar.get_height() / 2,
                f"{p} %", va="center", fontsize=9, color="#222222",
                fontweight="bold")
    ax.set_xlim(0, 80)
    ax.set_xlabel("% de valeurs manquantes", fontsize=9, color="#595959")
    ax.set_title("Valeurs manquantes — recettes (522" + NBSP + "517 lignes)",
                 fontsize=11, fontweight="bold", color="#222222", pad=8)
    ax.tick_params(axis="y", labelsize=9, colors="#222222")
    ax.tick_params(axis="x", labelsize=8, colors="#595959")
    ax.spines[["top", "right"]].set_visible(False)
    ax.spines[["left", "bottom"]].set_color("#CCCCCC")
    ax.xaxis.grid(True, color="#EEEEEE", linewidth=0.8)
    ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(ASSETS / "chart_missing.png", facecolor="white",
                bbox_inches="tight", pad_inches=0.08)
    plt.close(fig)


# ============================================================
# 4. HELPERS DE MISE EN PAGE
# ============================================================

def _no_shadow(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=1.0,
             rounded=False, radius=0.10):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    if rounded:
        try:
            shape.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_w)
    _no_shadow(shape)
    shape.text_frame.word_wrap = True
    return shape


def style_run(run, size, bold=False, color=DARK, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = FONT


def add_text(slide, x, y, w, h, text, size=14, bold=False, color=DARK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False,
             line_spacing=1.0, space_after=0):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = line
        style_run(run, size, bold, color, italic)
    return box


def add_bullets(slide, x, y, w, h, items, size=13, color=DARK,
                bullet_color=BROWN, bold_lead=True, space_after=7,
                line_spacing=1.05, bullet="▪"):
    """items : str ou (partie_grasse, reste)"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r0 = p.add_run()
        r0.text = bullet + " "
        style_run(r0, size, True, bullet_color)
        if isinstance(item, tuple):
            r1 = p.add_run()
            r1.text = item[0]
            style_run(r1, size, bold_lead, DARK)
            r2 = p.add_run()
            r2.text = item[1]
            style_run(r2, size, False, color)
        else:
            r1 = p.add_run()
            r1.text = item
            style_run(r1, size, False, color)
    return box


def add_card(slide, x, y, w, h, title=None, items=None, size=12.5,
             fill=YELLOW_PALE, line=YELLOW, title_size=14,
             title_color=BROWN, bullet="▪", space_after=6,
             title_upper=False):
    card = add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=1.25,
                    rounded=True, radius=0.06)
    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.16)
    tf.margin_top = Inches(0.12)
    tf.margin_bottom = Inches(0.10)
    first = True
    if title:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(7)
        run = p.add_run()
        run.text = title.upper() if title_upper else title
        style_run(run, title_size, True, title_color)
        first = False
    if items:
        for item in items:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.alignment = PP_ALIGN.LEFT
            p.space_after = Pt(space_after)
            p.line_spacing = 1.05
            r0 = p.add_run()
            r0.text = bullet + " "
            style_run(r0, size, True, BROWN)
            if isinstance(item, tuple):
                r1 = p.add_run()
                r1.text = item[0]
                style_run(r1, size, True, DARK)
                r2 = p.add_run()
                r2.text = item[1]
                style_run(r2, size, False, DARK)
            else:
                r1 = p.add_run()
                r1.text = item
                style_run(r1, size, False, DARK)
    return card


def add_table(slide, x, y, col_widths, rows_data, font_size=12.5,
              header_size=13, row_h=0.5, header_h=0.5):
    n_rows = len(rows_data)
    n_cols = len(col_widths)
    total_w = sum(col_widths)
    table_shape = slide.shapes.add_table(
        n_rows, n_cols, Inches(x), Inches(y),
        Inches(total_w), Inches(header_h + (n_rows - 1) * row_h),
    )
    table = table_shape.table
    table.first_row = False
    table.horz_banding = False
    for i, cw in enumerate(col_widths):
        table.columns[i].width = Inches(cw)
    for r, row in enumerate(rows_data):
        is_header = r == 0
        table.rows[r].height = Inches(header_h if is_header else row_h)
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.margin_left = Inches(0.12)
            cell.margin_right = Inches(0.10)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if is_header:
                cell.fill.fore_color.rgb = YELLOW
                color, bold, size = DARK, True, header_size
            else:
                cell.fill.fore_color.rgb = (
                    WHITE if r % 2 == 1 else YELLOW_SOFT
                )
                color, bold, size = DARK, False, font_size
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = str(val)
            style_run(run, size, bold, color)
    return table


def new_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def add_header(slide, title, page=None, subtitle=None):
    """Bandeau jaune + titre + accent + pied de page."""
    add_rect(slide, 0, 0, SW, 0.16, fill=YELLOW)
    add_text(slide, ML, 0.34, 11.6, 0.75, title, size=27, bold=True,
             color=DARK, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, ML + 0.02, 1.13, 0.9, 0.07, fill=YELLOW)
    if subtitle:
        add_text(slide, ML, 1.24, 11.6, 0.32, subtitle, size=13,
                 color=GRAY, italic=True)
    # pied de page
    add_rect(slide, ML, 6.98, CW, 0.015, fill=RGBColor(0xE8, 0xE8, 0xE8))
    add_text(slide, ML, 7.04, 9.5, 0.32,
             "Adaptive Recipe Recommendation AI Culinary Copilot — "
             "Projet Big Data & Deep Learning",
             size=9.5, color=LIGHT_GRAY)
    if page is not None:
        add_text(slide, 11.5, 7.04, 1.18, 0.32, str(page), size=10.5,
                 bold=True, color=BROWN, align=PP_ALIGN.RIGHT)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ============================================================
# 5. DIPOSITIVES
# ============================================================

def slide_title(prs):
    s = new_slide(prs)
    add_rect(s, 0, 0, SW, 4.35, fill=YELLOW)
    add_text(s, 0.85, 0.62, 11.6, 0.4,
             "PROJET BIG DATA & DEEP LEARNING — SESSION DE VALIDATION",
             size=14.5, bold=True, color=RGBColor(0x6B, 0x4E, 0x00))
    add_text(s, 0.85, 1.15, 11.7, 1.75,
             "Adaptive Recipe Recommendation\nAI Culinary Copilot",
             size=40, bold=True, color=DARK, line_spacing=1.05)
    add_text(s, 0.85, 3.05, 11.7, 1.0,
             "Système adaptatif de recommandation personnalisée de recettes "
             "et copilote culinaire\nFood.com — Recommandation, prédiction de "
             "préférences et RAG",
             size=17, color=RGBColor(0x44, 0x44, 0x44), line_spacing=1.15)

    names = ["Iheb Benjeddy", "Chaima Bejaoui", "Mariem Dardouri"]
    x = 0.85
    for name in names:
        chip = add_rect(s, x, 4.95, 3.6, 0.78, fill=WHITE, line=YELLOW,
                        line_w=1.75, rounded=True, radius=0.28)
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = name
        style_run(run, 16, True, DARK)
        x += 3.95

    add_text(s, 0.85, 6.1, 11.7, 0.4,
             "Séance finale de validation · Décembre 2026",
             size=14, color=GRAY, align=PP_ALIGN.CENTER)
    add_rect(s, 0, 7.34, SW, 0.16, fill=YELLOW)

    add_notes(s, "Présentation du projet 'Adaptive Recipe Recommendation AI "
                 "Culinary Copilot' par Iheb Benjeddy, Chaima Bejaoui et "
                 "Mariem Dardouri. Le projet combine recommandation "
                 "personnalisée, prédiction de préférences et copilote "
                 "culinaire basé sur le RAG, appliqué au dataset Food.com.")


def slide_plan(prs, page):
    s = new_slide(prs)
    add_header(s, "Plan de la présentation", page)
    items = [
        ("01", "Contexte & objectifs",
         "Problématique du projet et buts recherchés"),
        ("02", "Données & exploration",
         "Dataset Food.com, qualité et EDA"),
        ("03", "Architecture & pipeline",
         "Les 3 composantes et la chaîne globale"),
        ("04", "Modèles choisis",
         "Content-Based, SVD, hybride, préférence, RAG"),
        ("05", "Métriques & évaluation",
         "Les métriques retenues et le protocole"),
        ("06", "Résultats, défis & MLOps",
         "Cold-start, outils et perspective d'équipe"),
    ]
    positions = [
        (0.85, 1.65), (6.95, 1.65),
        (0.85, 3.35), (6.95, 3.35),
        (0.85, 5.05), (6.95, 5.05),
    ]
    for (num, title, desc), (x, y) in zip(items, positions):
        circ = add_rect(s, x, y, 0.72, 0.72, fill=YELLOW, rounded=True,
                        radius=0.5)
        tf = circ.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = num
        style_run(run, 17, True, DARK)
        add_text(s, x + 0.95, y - 0.05, 4.6, 0.45, title, size=16.5,
                 bold=True, color=DARK)
        add_text(s, x + 0.95, y + 0.38, 4.7, 0.5, desc, size=11.5,
                 color=GRAY)

    add_notes(s, "6 parties : contexte, données, architecture, modèles, "
                 "métriques d'évaluation, puis résultats et outillage MLOps.")


def slide_contexte(prs, page):
    s = new_slide(prs)
    add_header(s, "Contexte & problématique", page)
    add_bullets(s, ML, 1.55, 7.0, 4.8, [
        ("Les plateformes culinaires ", "proposent des milliers de "
         "recettes, mais les recommandations classiques restent génériques."),
        ("Peu de personnalisation : ", "le profil de l'utilisateur, son "
         "historique et ses contraintes du moment sont mal exploités."),
        ("Sources d'information multiples : ", "caractéristiques, "
         "ingrédients, tags, nutrition, temps de préparation, notes et "
         "préférences exprimées."),
        ("But : ", "construire puis adapter progressivement le profil de "
         "chaque utilisateur, du classement Top-K jusqu'à un copilote "
         "culinaire qui répond en langage naturel."),
        ("Défis du domaine : ", "sparsité des interactions, cold-start des "
         "nouveaux utilisateurs, qualité des données."),
    ], size=13.5, space_after=12)

    card = add_rect(s, 8.1, 1.75, 4.58, 3.6, fill=YELLOW_PALE, line=YELLOW,
                    line_w=1.25, rounded=True, radius=0.06)
    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.20)
    tf.margin_top = Inches(0.20)
    p0 = tf.paragraphs[0]
    r = p0.add_run()
    r.text = "«"
    style_run(r, 30, True, YELLOW)
    p1 = tf.add_paragraph()
    p1.space_before = Pt(0)
    r1 = p1.add_run()
    r1.text = ("Comment passer d'une recommandation générique à un "
               "assistant culinaire qui comprend l'utilisateur, respecte "
               "ses contraintes et lui répond en langage naturel ?")
    style_run(r1, 15.5, False, DARK, italic=True)
    p2 = tf.add_paragraph()
    p2.space_before = Pt(10)
    r2 = p2.add_run()
    r2.text = "— Problématique du projet"
    style_run(r2, 12, True, BROWN)

    add_notes(s, "Les systèmes de recommandation culinaires existants "
                 "proposent des similarités générales. Notre objectif : une "
                 "chaîne complète qui personnalise le classement selon le "
                 "profil et les contraintes, puis assiste l'utilisateur "
                 "avec un copilote RAG.")


def slide_objectifs(prs, page):
    s = new_slide(prs)
    add_header(s, "Objectifs du projet", page)
    add_text(s, ML, 1.4, CW, 0.4,
             "Le système doit permettre de :", size=14, color=GRAY,
             italic=True)
    left = [
        ("Construire un profil utilisateur ", "à partir de ses "
         "interactions et préférences."),
        ("Générer des recommandations ", "avec plusieurs stratégies de "
         "Machine Learning."),
        ("Combiner Content-Based et Collaborative Filtering ", "dans un "
         "système hybride."),
        ("Prédire la probabilité ", "qu'un utilisateur apprécie une "
         "recette donnée."),
    ]
    right = [
        ("Adapter le classement ", "aux préférences et contraintes "
         "actuelles de l'utilisateur."),
        ("Gérer le cold-start ", "des nouveaux utilisateurs."),
        ("Exploiter les recettes ", "comme base documentaire pour un "
         "copilote culinaire RAG."),
        ("Comparer expérimentalement ", "les approches et analyser leurs "
         "limites."),
    ]
    add_card(s, ML, 1.9, 5.85, 4.7, title="Profil & recommandation",
             items=left, size=13, title_upper=True, space_after=13)
    add_card(s, 6.83, 1.9, 5.85, 4.7, title="Personnalisation & évaluation",
             items=right, size=13, title_upper=True, space_after=13)

    add_notes(s, "8 objectifs : profil utilisateur, plusieurs stratégies "
                 "d'apprentissage, hybride, prédiction de préférence, "
                 "classement adaptatif, cold-start, copilote RAG et "
                 "comparaison expérimentale.")


def slide_donnees(prs, page):
    s = new_slide(prs)
    add_header(s, "Les données : le dataset Food.com", page)
    kpis = [
        (fmt(522517), "recettes\n28 colonnes"),
        (fmt(1401982), "avis utilisateurs\n8 colonnes"),
        (fmt(271907), "utilisateurs\nuniques"),
        ("99,998" + NBSP + "%", "de sparsité\ndans la matrice"),
    ]
    x = ML
    for value, label in kpis:
        card = add_rect(s, x, 1.5, 2.75, 1.55, fill=YELLOW_PALE,
                        line=YELLOW, line_w=1.25, rounded=True, radius=0.10)
        tf = card.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = value
        style_run(r, 24, True, BROWN)
        for line in label.split("\n"):
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = line
            style_run(r2, 11.5, False, GRAY)
        x += 3.09

    add_card(s, ML, 3.35, 5.85, 2.35, title="Recettes (recipes.csv — 671 Mo)",
             items=[
                 "Identifiant, nom, catégorie, tags, description",
                 "Ingrédients (quantités + parties) et étapes de préparation",
                 "Temps de préparation / cuisson, nutrition (10 variables)",
                 "Notes agrégées et nombre d'avis",
             ], size=12.5, space_after=7)
    add_card(s, 6.83, 3.35, 5.85, 2.35, title="Interactions (reviews.csv)",
             items=[
                 "Identifiant utilisateur et recette",
                 "Note attribuée (0 à 5) et texte de l'avis",
                 "Dates de soumission et de modification",
                 "1 401 982 interactions → profils et évaluations",
             ], size=12.5, space_after=7)

    strip = add_rect(s, ML, 5.95, CW, 0.8, fill=YELLOW, rounded=True,
                     radius=0.14)
    tf = strip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.22)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("Versionnage des données avec DVC (remote Google Drive) — "
              "recettes, avis et jeux de données nettoyés reproductibles")
    style_run(r, 13.5, True, DARK)

    add_notes(s, "Dataset public Food.com : 522 517 recettes et 1 401 982 "
                 "avis pour 271 907 utilisateurs. La matrice "
                 "utilisateur-recette est vide à 99,998 % : c'est la "
                 "sparsité qui motive nos choix de modèles. Les CSV sont "
                 "versionnés avec DVC.")


def slide_eda(prs, page):
    s = new_slide(prs)
    add_header(s, "Exploration & qualité des données (EDA)", page)
    s.shapes.add_picture(str(ASSETS / "chart_notes.png"),
                         Inches(0.65), Inches(1.5), Inches(5.7),
                         Inches(3.55))
    s.shapes.add_picture(str(ASSETS / "chart_missing.png"),
                         Inches(6.75), Inches(1.5), Inches(5.95),
                         Inches(3.55))

    add_bullets(s, ML, 5.18, 5.85, 1.5, [
        ("Fort biais positif : ", "88,5 % des notes sont à 4 ou 5."),
        ("76" + NBSP + "248 avis sans note (0) ", "à traiter au "
         "nettoyage (note hors bornes)."),
        ("Médiane de 1 avis / utilisateur : ", "profils très "
         "hétérogènes (max 8" + NBSP + "842)."),
    ], size=11.5, space_after=4)
    add_bullets(s, 6.75, 5.18, 5.9, 1.5, [
        ("Outliers nutritionnels : ", "2" + NBSP + "845 recettes "
         "(0,54 %), calories jusqu'à 612" + NBSP + "855."),
        ("Manques importants : ", "RecipeYield 66,6 %, AggregatedRating "
         "48,5 %."),
        ("Sain autrement : ", "0 identifiant dupliqué, noms et "
         "ingrédients toujours renseignés."),
    ], size=11.5, space_after=4)

    add_text(s, ML, 6.72, 11.0, 0.28,
             "Source : notebooks/01_eda_recipes.ipynb et "
             "02_eda_reviews.ipynb (nettoyage : src/data/preprocess_*.py)",
             size=9, color=LIGHT_GRAY, italic=True)

    add_notes(s, "EDA sur les deux fichiers : biais positif marqué des "
                 "notes (88,5 % de notes 4-5), valeurs manquantes "
                 "importantes sur les métadonnées de recettes, outliers "
                 "nutritionnels et très forte hétérogénéité du nombre "
                 "d'avis par utilisateur.")


def slide_architecture(prs, page):
    s = new_slide(prs)
    add_header(s, "Architecture fonctionnelle — 3 composantes",
               page)
    comps = [
        ("Composant 1", "Système de recommandation hybride",
         ["Content-Based : similarité entre profils et recettes",
          "Collaborative Filtering : SVD sur les interactions",
          "Génération de candidats puis classement Top-K",
          "Contraintes : ingrédients, temps, catégorie, nutrition"]),
        ("Composant 2", "Préférence & ranking adaptatif",
         ["Formulation en classification utilisateur–recette",
          "Modèles supervisés : LR, RF, XGBoost, LightGBM",
          "Score de préférence → re-ranking du Top-K",
          "Cold-start par questionnaire + profil évolutif"]),
        ("Composant 3", "Copilote culinaire RAG",
         ["Base documentaire construite à partir des recettes",
          "Embeddings Sentence-Transformers + index FAISS/Chroma",
          "Pipeline RAG : retrieval puis génération",
          "Petit modèle de langage (SLM) pour les réponses"]),
    ]
    x = ML
    for tag, title, pts in comps:
        head = add_rect(s, x, 1.5, 3.85, 0.5, fill=YELLOW)
        tf = head.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.14)
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = tag + "  ·  " + title
        style_run(r, 12.5, True, DARK)
        add_card(s, x, 2.0, 3.85, 3.3, items=pts, size=12,
                 fill=YELLOW_SOFT, line=RGBColor(0xE8, 0xD8, 0xA8),
                 space_after=9)
        x += 4.09

    strip = add_rect(s, ML, 5.6, CW, 1.1, fill=YELLOW_PALE, line=YELLOW,
                     line_w=1.25, rounded=True, radius=0.10)
    tf = strip.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.22)
    tf.margin_top = Inches(0.10)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(4)
    r = p.add_run()
    r.text = "Une même chaîne de données pour les trois composantes"
    style_run(r, 13.5, True, BROWN)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Profil utilisateur → génération de candidats → "
               "recommandation hybride → prédiction de préférence → "
               "re-ranking → Top-K personnalisé   |   "
               "Requête → embedding → recherche vectorielle → SLM → "
               "réponse")
    style_run(r2, 12, False, DARK)

    add_notes(s, "Le système s'organise autour de 3 composantes qui "
                 "partagent la même chaîne de données : la recommandation "
                 "hybride génère les candidats, le modèle de préférence "
                 "re-classe, et le copilote RAG interroge la base de "
                 "recettes en langage naturel.")


def slide_pipeline(prs, page):
    s = new_slide(prs)
    add_header(s, "Pipeline global", page)

    def chevron_row(y, h, labels, font_size=10):
        n = len(labels)
        step = CW / n
        w = step + 0.16
        for i, lab in enumerate(labels):
            x = ML + i * step
            kind = (MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
            shape = s.shapes.add_shape(kind, Inches(x), Inches(y),
                                       Inches(w), Inches(h))
            t = i / max(n - 1, 1)
            r_c = int(0xF5 + (0xFF - 0xF5) * t)
            g_c = int(0xB3 + (0xE9 - 0xB3) * t)
            b_c = int(0x01 + (0xA8 - 0x01) * t)
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(r_c, g_c, b_c)
            shape.line.color.rgb = WHITE
            shape.line.width = Pt(1.5)
            _no_shadow(shape)
            tf = shape.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.08)
            tf.margin_right = Inches(0.16)
            tf.margin_top = Inches(0.02)
            tf.margin_bottom = Inches(0.02)
            for j, line in enumerate(lab.split("\n")):
                p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                p.space_after = Pt(0)
                p.line_spacing = 0.95
                run = p.add_run()
                run.text = line
                style_run(run, font_size, True, DARK)

    add_text(s, ML, 1.45, CW, 0.35,
             "Chaîne principale — recommandation & classement",
             size=13.5, bold=True, color=BROWN)
    chevron_row(1.85, 1.1, [
        "Données\nFood.com", "Prétraitement", "Profil\nutilisateur",
        "Génération\nde candidats", "Recommandation\nhybride",
        "Prédiction\nde préférence", "Re-ranking", "Top-K\npersonnalisé",
    ])

    add_text(s, ML, 3.35, CW, 0.35,
             "Branche parallèle — copilote culinaire RAG",
             size=13.5, bold=True, color=BROWN)
    chevron_row(3.75, 1.0, [
        "Requête\nutilisateur", "Embedding\n(ST)", "Recherche\nvectorielle",
        "Contexte\n pertinent", "Petit modèle\n(SLM)", "Réponse\ncontextualisée",
    ], font_size=10.5)

    add_card(s, ML, 5.15, 5.85, 1.55, title="Recommandation contraint-aware",
             items=[
                 "Ingrédients disponibles, temps maximal",
                 "Catégorie et critères nutritionnels",
                 "Classement Top-K personnalisé en sortie",
             ], size=12, space_after=5)
    add_card(s, 6.83, 5.15, 5.85, 1.55, title="Copilote fondé sur les données",
             items=[
                 "Réponses issues du contexte récupéré (grounding)",
                 "Moins de réponses non supportées par les recettes",
                 "Questions en langage naturel, réponses contextualisées",
             ], size=12, space_after=5)

    add_notes(s, "Deux chaînes : la chaîne principale va des données "
                 "jusqu'au Top-K personnalisé en passant par les candidats, "
                 "l'hybride et le re-ranking ; la branche RAG traite la "
                 "requête utilisateur par embedding, recherche vectorielle "
                 "et génération par un petit modèle de langage.")


def slide_modeles_overview(prs, page):
    s = new_slide(prs)
    add_header(s, "Les modèles choisis — vue d'ensemble", page,
               subtitle="Un modèle par composante, plus l'adaptation "
                        "utilisateur")
    rows = [
        ["Composante", "Modèles choisis", "Objectif"],
        ["Recommandation",
         "Content-Based (TF-IDF + similarité cosinus) · "
         "Collaborative Filtering (SVD) · Système hybride",
         "Générer puis classer les recettes candidates"],
        ["Prédiction de préférence",
         "Logistic Regression · Random Forest · XGBoost · LightGBM",
         "Estimer la compatibilité utilisateur–recette et "
         "améliorer le ranking"],
        ["Copilote RAG",
         "Sentence-Transformers + FAISS/Chroma + SLM "
         "(Phi-3.5-mini / Gemma-2-2B)",
         "Répondre en langage naturel à partir des recettes "
         "disponibles"],
        ["Adaptation utilisateur",
         "Profil initial (questionnaire) + historique d'interactions + "
         "mise à jour progressive",
         "Gérer le cold-start et l'évolution des préférences"],
    ]
    add_table(s, ML, 1.9, [2.5, 5.6, 3.93], rows, font_size=12,
              header_size=13, row_h=0.95, header_h=0.5)

    add_card(s, ML, 6.28, CW, 0.62, fill=YELLOW, line=None,
             items=["Trois familles complémentaires : contenu, "
                    "collaboratif et supervisé — évaluées avec des "
                    "métriques communes."],
             size=13, bullet="", space_after=0)
    add_notes(s, "Vue d'ensemble : côté recommandation nous comparons "
                 "Content-Based, SVD et un hybride ; côté préférence, 4 "
                 "classifieurs supervisés ; côté RAG, une pile "
                 "embeddings + index vectoriel + petit modèle de langage.")


def slide_content_based(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 1 — Content-Based (TF-IDF)", page)
    add_bullets(s, ML, 1.6, 7.1, 4.9, [
        ("Représentation textuelle : ", "nom + catégorie + tags + "
         "description + ingrédients de chaque recette."),
        ("Vecteur TF-IDF ", "par recette (mots et bi-grammes, stop-words "
         "anglais)."),
        ("Profil utilisateur ", "= moyenne des vecteurs des recettes "
         "aimées."),
        ("Score ", "= similarité cosinus (produit scalaire) entre le "
         "profil et toutes les recettes."),
        ("Exclusion ", "des recettes déjà aimées, puis Top-K."),
        ("Atout : ", "fonctionne sans historique de notes → première "
         "ligne de défense contre le cold-start."),
        ("Évaluation dédiée : ", "200 requêtes de test, pertinence "
         "approximée par la catégorie (Precision@10, Recall@10, MAP@10, "
         "NDCG@10)."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 1.6, 4.6, 4.9, title="Paramètres clés", items=[
        "max_features = 100" + NBSP + "000",
        "n-grammes = (1, 2)",
        "stop-words anglais, min_df = 1",
        "sublinear_tf = True (float32)",
        "Profil = moyenne des vecteurs aimés",
        "Similarité cosinus → scores de pertinence",
        "Catalogue : 522" + NBSP + "517 recettes indexées",
    ], size=12.5, title_upper=True, space_after=10)

    add_notes(s, "Premier modèle : du contenu. Chaque recette devient un "
                 "vecteur TF-IDF sur 100 000 features (mots et "
                 "bi-grammes). Le profil utilisateur est la moyenne des "
                 "vecteurs de ses recettes aimées ; on calcule la "
                 "similarité cosinus avec tout le catalogue. Le modèle "
                 "fonctionne même sans notes historiques.")


def slide_svd(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 2 — Collaborative Filtering (SVD)", page)
    add_bullets(s, ML, 1.6, 7.1, 4.9, [
        ("Matrice creuse ", "utilisateurs × recettes construite à partir "
         "des notes (train uniquement)."),
        ("Notes centrées ", "sur la moyenne globale pour isoler les "
         "écarts de préférence."),
        ("Décomposition : ", "TruncatedSVD avec 50 composantes latentes "
         "(facteurs cachés utilisateurs/recettes)."),
        ("Profil utilisateur ", "= moyenne pondérée des facteurs des "
         "recettes aimées (poids = note − moyenne globale)."),
        ("Score ", "= produit scalaire entre le profil inféré et les "
         "facteurs de chaque recette."),
        ("Atout : ", "capte les goûts d'utilisateurs similaires — "
         "recommandations basées sur le comportement d'autrui."),
        ("Limite connue : ", "ne recommande que les recettes vues à "
         "l'entraînement → catalogue commun imposé pour l'évaluation."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 1.6, 4.6, 4.9, title="Paramètres clés", items=[
        "n_components = 50 composantes",
        "n_iter = 7, random_state = 42",
        "Agrégation des doublons (note moyenne)",
        "Moyenne globale = centre de la matrice",
        "Matrice creuse CSR (économe en mémoire)",
        "Inférence de profil pour un nouvel utilisateur",
        "Exclusion des recettes déjà connues",
    ], size=12.5, title_upper=True, space_after=10)

    add_notes(s, "Deuxième modèle : le collaboratif. On factorise la "
                 "matrice creuse utilisateur-recette avec un TruncatedSVD "
                 "à 50 composantes. Les notes sont centrées sur la "
                 "moyenne globale. Le profil d'un utilisateur est inféré "
                 "par moyenne pondérée des facteurs de ses recettes "
                 "aimées.")


def slide_hybride(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 3 — Système hybride (TF-IDF + SVD)", page)
    add_bullets(s, ML, 1.55, 7.1, 3.4, [
        ("Génération de candidats : ", "top 500 du Content-Based ∪ "
         "top 500 du SVD."),
        ("Normalisation ", "min-max des scores de chaque modèle (scores "
         "comparables)."),
        ("Fusion pondérée : ", "score final = 0,5 × contenu + 0,5 × "
         "SVD."),
        ("Exclusion ", "des recettes déjà aimées → classement Top-K "
         "final."),
        ("Intérêt : ", "pertinence de contenu + signal collaboratif, "
         "base du re-ranking par le modèle de préférence."),
    ], size=13, space_after=9)

    add_card(s, 8.08, 1.55, 4.6, 3.4, title="Configuration", items=[
        "content_weight = 0,5 (svd_weight = 0,5)",
        "candidate_pool = 500 par modèle",
        "Normalisation min-max par modèle",
        "Union des candidats, puis tri descendant",
        "Exclusion stricte des recettes aimées",
    ], size=12.5, title_upper=True, space_after=9)

    # mini schéma de fusion
    b1 = add_rect(s, ML, 5.25, 3.1, 0.62, fill=YELLOW_MID, rounded=True,
                  radius=0.18)
    _set_centered(b1, "Content-Based → top 500", 12)
    b2 = add_rect(s, ML, 6.0, 3.1, 0.62, fill=YELLOW_MID, rounded=True,
                  radius=0.18)
    _set_centered(b2, "SVD → top 500", 12)
    arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.0),
                               Inches(5.6), Inches(0.85), Inches(0.7))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = YELLOW
    arrow.line.fill.background()
    _no_shadow(arrow)
    b3 = add_rect(s, 5.1, 5.4, 4.3, 1.05, fill=YELLOW_PALE, line=YELLOW,
                  line_w=1.25, rounded=True, radius=0.10)
    _set_centered(b3, "Normalisation min-max\n+ fusion pondérée (0,5 / 0,5)",
                  12)
    arrow2 = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(9.6),
                                Inches(5.6), Inches(0.85), Inches(0.7))
    arrow2.fill.solid()
    arrow2.fill.fore_color.rgb = YELLOW
    arrow2.line.fill.background()
    _no_shadow(arrow2)
    b4 = add_rect(s, 10.7, 5.4, 1.98, 1.05, fill=YELLOW, rounded=True,
                  radius=0.10)
    _set_centered(b4, "Top-10\npersonnalisé", 12.5)

    add_notes(s, "Le modèle hybride combine les deux précédents : 500 "
                 "candidats par modèle, normalisation min-max puis fusion "
                 "pondérée 50/50. C'est ce classement qui sert de base au "
                 "re-ranking par le modèle de préférence.")


def _set_centered(shape, text, size):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(0)
        p.line_spacing = 1.0
        run = p.add_run()
        run.text = line
        style_run(run, size, True, DARK)


def slide_preference(prs, page):
    s = new_slide(prs)
    add_header(s, "Composant 2 — Préférence & ranking adaptatif", page)
    add_bullets(s, ML, 1.6, 7.1, 4.9, [
        ("Formulation : ", "tâche de classification — « l'utilisateur "
         "va-t-il apprécier cette recette ? » (note ≥ 4)."),
        ("Features utilisateur–recette : ", "caractéristiques de la "
         "recette, historique d'interactions, statistiques de notes, "
         "fréquence d'interaction."),
        ("Similarité : ", "recettes précédemment appréciées + "
         "caractéristiques communes profil/recette."),
        ("4 modèles comparés : ", "Logistic Regression, Random Forest, "
         "XGBoost, LightGBM."),
        ("Sortie : ", "score de préférence par paire → étape de "
         "re-ranking du classement hybride."),
        ("Cold-start : ", "questionnaire de préférences initiales → "
         "premier profil exploitable."),
        ("Adaptation progressive : ", "les nouvelles interactions et "
         "évaluations font évoluer le profil."),
    ], size=13, space_after=9)

    add_card(s, 8.08, 1.6, 4.6, 4.9, title="Modèles supervisés étudiés",
             items=[
                 ("Logistic Regression ", "— baseline linéaire, "
                  "interprétable"),
                 ("Random Forest ", "— robuste aux features hétérogènes"),
                 ("XGBoost ", "— gradient boosting performant"),
                 ("LightGBM ", "— rapide sur grands volumes"),
                 "Évaluation : Accuracy, Precision, Recall, F1, ROC-AUC",
                 "Analyse des erreurs par type d'utilisateur",
             ], size=12.5, title_upper=True, space_after=11)

    add_notes(s, "Le composant 2 transforme la recommandation en "
                 "classification supervisée : pour chaque paire "
                 "utilisateur-recette, on construit des features (notes "
                 "passées, fréquence, similarité) et on compare 4 "
                 "classifieurs. Le score obtenu sert au re-ranking et le "
                 "questionnaire de départ traite le cold-start.")


def slide_rag(prs, page):
    s = new_slide(prs)
    add_header(s, "Composant 3 — Copilote culinaire basé sur le RAG", page)

    def mini_row(y, labels):
        n = len(labels)
        step = CW / n
        w = step + 0.16
        for i, lab in enumerate(labels):
            x = ML + i * step
            kind = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
            shape = s.shapes.add_shape(kind, Inches(x), Inches(y),
                                       Inches(w), Inches(0.9))
            t = i / max(n - 1, 1)
            r_c = int(0xF5 + (0xFF - 0xF5) * t)
            g_c = int(0xB3 + (0xE9 - 0xB3) * t)
            b_c = int(0x01 + (0xA8 - 0x01) * t)
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(r_c, g_c, b_c)
            shape.line.color.rgb = WHITE
            shape.line.width = Pt(1.5)
            _no_shadow(shape)
            tf = shape.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.08)
            tf.margin_right = Inches(0.16)
            for j, line in enumerate(lab.split("\n")):
                p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                p.space_after = Pt(0)
                run = p.add_run()
                run.text = line
                style_run(run, 10.5, True, DARK)

    mini_row(1.5, [
        "Requête\nutilisateur", "Embedding\nSentence-T.", "Index FAISS\n/ Chroma",
        "Contexte\npertinent", "SLM\nPhi-3.5 / Gemma", "Réponse\nfondée",
    ])

    add_bullets(s, ML, 2.7, 7.1, 3.9, [
        ("Base documentaire : ", "recettes → nom, ingrédients, "
         "description, instructions, tags, nutrition."),
        ("Embeddings : ", "Sentence-Transformers sur chaque document."),
        ("Index vectorielle : ", "FAISS ou Chroma pour la recherche par "
         "similarité."),
        ("Pipeline RAG : ", "compréhension de la requête → recherche → "
         "récupération → génération."),
        ("SLM : ", "Phi-3.5-mini ou Gemma-2-2B selon les ressources ; "
         "adaptation légère LoRA/QLoRA possible."),
        ("Grounding : ", "les réponses s'appuient sur le contexte "
         "récupéré pour limiter les affirmations non supportées."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 2.7, 4.6, 3.9, title="Exemples de requêtes", items=[
        "« Que puis-je préparer avec ces ingrédients ? »",
        "« Quelles recettes correspondent à mes préférences ? »",
        "« Quelle recette prend moins de 30 minutes ? »",
        "« Comment adapter cette recette pour deux personnes ? »",
        "« Pourquoi cette recette m'a-t-elle été recommandée ? »",
    ], size=12.5, title_upper=True, space_after=12)

    add_notes(s, "Le copilote RAG : on indexe les recettes en vecteurs "
                 "(Sentence-Transformers + FAISS/Chroma), on récupère le "
                 "contexte pertinent pour la requête, puis un petit "
                 "modèle de langage génère la réponse. Les réponses "
                 "doivent rester fondées sur les recettes récupérées.")


def slide_metriques(prs, page):
    s = new_slide(prs)
    add_header(s, "Métriques retenues — évaluation", page,
               subtitle="Le point central : mesurer chaque composante "
                        "avec des métriques adaptées")
    rows = [
        ["Composante", "Métriques retenues", "Ce qu'elles mesurent"],
        ["Recommandation\nTop-K",
         "Precision@K · Recall@K · MAP@K · NDCG@K · MRR",
         "Pertinence et qualité de l'ordre du classement (K = 10)"],
        ["Prédiction de\npréférence",
         "Accuracy · Precision · Recall · F1-score · ROC-AUC",
         "Qualité de la classification « apprécie / n'apprécie pas » "
         "et discrimination du score"],
        ["Copilote RAG",
         "Pertinence des documents · qualité du contexte · fidélité "
         "de la réponse · taux de réponses non supportées",
         "Fiabilité des réponses générées à partir de la base de "
         "recettes"],
    ]
    add_table(s, ML, 1.95, [2.3, 4.9, 4.83], rows, font_size=12,
              header_size=13, row_h=1.0, header_h=0.5)

    add_card(s, ML, 5.55, 5.85, 1.3, title="Rappel des formules (Top-K)",
             items=[
                 "Precision@K = hits / K    ·    Recall@K = hits / "
                 "nb total de pertinents",
                 "F1 = 2·P·R / (P+R)    ·    NDCG@K = DCG / IDCG    ·    "
                 "MRR = 1 / rang du 1er pertinent",
             ], size=11.5, space_after=5)
    add_card(s, 6.83, 5.55, 5.85, 1.3, title="Rappel des formules "
             "(préférence)",
             items=[
                 "Accuracy = bien classés / total    ·    F1 = moyenne "
                 "harmonique Precision/Recall",
                 "ROC-AUC = capacité à discriminer les paires "
                 "utilisateur–recette",
             ], size=11.5, space_after=5)

    add_notes(s, "Point central de la matière : chaque composante a ses "
                 "métriques. Côté recommandation, des métriques de "
                 "classement à K (Precision, Recall, MAP, NDCG, MRR). "
                 "Côté préférence, des métriques de classification "
                 "(Accuracy, F1, ROC-AUC). Côté RAG, la pertinence des "
                 "documents, la fidélité et le taux de réponses non "
                 "supportées.")


def slide_protocole(prs, page):
    s = new_slide(prs)
    add_header(s, "Protocole d'évaluation (recommandation)", page)
    steps = [
        ("Prétraitement", "recipes_clean.csv & reviews_clean.csv "
         "(nettoyage, notes vérifiées 0–5)."),
        ("Split par utilisateur", "utilisateurs avec ≥ 6 notes "
         "positives : 5 recettes aimées → train, le reste → test "
         "(random_state = 42)."),
        ("Utilisateurs évalués", "exactement 5 likes connus "
         "(note ≥ 4) ET des recettes pertinentes en test → échantillon "
         "de 500 utilisateurs."),
        ("Catalogue commun", "mêmes recettes candidates pour les 3 "
         "modèles (celles vues par le SVD) → comparaison équitable."),
        ("Top-10", "recommandations par utilisateur, exclusion des "
         "recettes déjà aimées."),
        ("Agrégation", "moyenne des métriques sur les 500 "
         "utilisateurs → results/evaluation/model_comparison.csv."),
    ]
    y = 1.55
    for i, (title, desc) in enumerate(steps):
        num = add_rect(s, ML, y, 0.5, 0.5, fill=YELLOW, rounded=True,
                       radius=0.5)
        tf = num.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(i + 1)
        style_run(r, 13, True, DARK)
        add_text(s, ML + 0.68, y - 0.04, 2.0, 0.55, title, size=13,
                 bold=True, color=DARK, anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, 3.45, y - 0.04, 6.0, 0.6, desc, size=11.5,
                 color=GRAY, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
        y += 0.87

    add_card(s, 9.7, 1.55, 2.98, 4.6, title="Outils", items=[
        "train_models.py : 3 modèles",
        "evaluate_all_models.py : métriques",
        "test_recommendations.py : contrôle",
        "create_train_test_split.py : split",
        "seed 42 partout → reproductible",
        "MLflow : suivi des expériences",
    ], size=11.5, title_upper=True, space_after=10)

    add_notes(s, "Protocole : split par utilisateur (5 likes en train, le "
                 "reste en test), échantillon de 500 utilisateurs "
                 "éligibles, catalogue commun pour que la comparaison soit "
                 "équitable, Top-10 avec exclusion des likes connus, puis "
                 "moyenne des métriques. Tout est reproductible avec le "
                 "seed 42.")


def slide_resultats(prs, page):
    s = new_slide(prs)
    add_header(s, "Résultats — étude du cold-start", page,
               subtitle="Scénario extrême : un nouvel utilisateur "
                        "n'offre que quelques recettes connues")

    add_text(s, ML, 1.84, 5.85, 0.5,
             "Expérience 1 · Transfert de préférences (3 likes → 3 "
             "cachées)", size=12, bold=True, color=BROWN)
    rows1 = [
        ["Métrique (Top-10)", "Valeur moyenne"],
        ["Precision@10", f"{COLD['p']:.3f}"],
        ["Recall@10", f"{COLD['r']:.3f}"],
        ["F1@10", f"{COLD['f1']:.3f}"],
        ["Utilisateurs avec ≥ 1 hit", f"{COLD['hits']} / {COLD['users']}"],
    ]
    add_table(s, ML, 2.42, [3.6, 2.25], rows1, font_size=12,
              header_size=12.5, row_h=0.42, header_h=0.45)

    add_text(s, 6.83, 1.84, 5.85, 0.5,
             "Expérience 2 · Content-Based vs Hybride (50 users, K = 10)",
             size=12, bold=True, color=BROWN)
    rows2 = [
        ["Scénario", "Content-Based", "Hybride"],
        ["3 likes → 3 cachées", "0,000", "0,000"],
        ["5 likes → 5 cachées", "0,000", "0,000"],
        ["8 likes → 5 cachées", "0,000", "0,000"],
        ["Hits cumulés / NDCG@10", "0", "0"],
    ]
    add_table(s, 6.83, 2.42, [2.7, 1.65, 1.5], rows2, font_size=12,
              header_size=12.5, row_h=0.42, header_h=0.45)

    add_card(s, ML, 4.7, CW, 2.0, title="Analyse & enseignements",
             items=[
                 ("Ordre de grandeur attendu : ", "3 recettes cachées "
                  "parmi ~60" + NBSP + "000 candidats → un tirage au "
                  "hasard donnerait P@10 ≈ 0,0005 : nos mesures sont du "
                  "même ordre."),
                 ("Le cold-start reste le défi principal : ", "avec si "
                  "peu d'interactions, le classement ne se différencie "
                  "pas — le contenu seul ne suffit pas."),
                 ("Pistes : ", "profil déclaratif (questionnaire), plus "
                  "de likes connus, re-ranking par le modèle de "
                  "préférence, hybride contenu + collaboratif."),
                 ("Cadre validé : ", "le protocole principal (500 "
                  "utilisateurs, 5 likes) est prêt dans "
                  "evaluate_all_models.py pour la comparaison finale."),
             ], size=12, title_upper=True, space_after=6)

    add_text(s, ML, 6.78, 11.0, 0.28,
             "Source : cold_start_results.csv, cold_start_svd_summary.csv "
             "(scénarios 3/5/8 likes connus)",
             size=9, color=LIGHT_GRAY, italic=True)

    add_notes(s, "Nous présentons honnêtement les résultats cold-start : "
                 "avec seulement 3 recettes connues sur un catalogue de "
                 "60 000, les métriques restent proches du hasard — c'est "
                 "constaté et documenté. Ces chiffres motivent le "
                 "questionnaire de démarrage et le re-ranking par le "
                 "modèle de préférence.")


def slide_defis_mlops(prs, page):
    s = new_slide(prs)
    add_header(s, "Défis techniques & MLOps", page)
    add_card(s, ML, 1.55, 5.85, 3.85, title="Défis techniques", items=[
        "Sparsité : 99,998 % de la matrice est vide",
        "Cold-start des nouveaux utilisateurs",
        "Qualité des données : manques, textes hétérogènes",
        "Biais et déséquilibre des interactions",
        "Temporalité : éviter la fuite d'information au split",
        "Personnalisation dynamique du profil",
        "Re-ranking : combiner plusieurs scores",
        "Grounding du RAG : limiter les réponses non supportées",
    ], size=12, title_upper=True, space_after=7)

    add_card(s, 6.83, 1.55, 5.85, 3.85, title="MLOps & reproductibilité",
             items=[
                 "DVC : versionnement des données et des étapes "
                 "(remote Google Drive)",
                 "MLflow : expériences, hyperparamètres, métriques, "
                 "modèles",
                 "Git / GitHub : collaboration et historique du code",
                 "API FastAPI / Flask : exposition des modèles",
                 "Interface web : préférences, recommandations, copilote",
                 "Pipelines structurés (src/data, src/models, "
                 "src/recommendation) + seed 42",
             ], size=12, title_upper=True, space_after=8)

    strip = add_rect(s, ML, 5.6, CW, 1.1, fill=YELLOW, rounded=True,
                     radius=0.12)
    tf = strip.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(3)
    r = p.add_run()
    r.text = "Stack technologique"
    style_run(r, 12.5, True, RGBColor(0x6B, 0x4E, 0x00))
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Python · Pandas · NumPy · Scikit-learn · XGBoost · "
               "LightGBM · Sentence-Transformers · FAISS/Chroma · "
               "LangChain · MLflow · DVC · FastAPI · Docker")
    style_run(r2, 12.5, True, DARK)

    add_notes(s, "Les défis classiques du projet : sparsité, cold-start, "
                 "qualité des données, temporalité, re-ranking et "
                 "grounding. Côté MLOps : DVC pour les données, MLflow "
                 "pour le suivi des expériences, Git pour la "
                 "collaboration, et une API + interface pour "
                 "l'exploitation.")


def slide_equipe(prs, page):
    s = new_slide(prs)
    add_header(s, "Équipe & répartition du travail", page)

    names = ["Iheb Benjeddy", "Chaima Bejaoui", "Mariem Dardouri"]
    x = ML
    for name in names:
        chip = add_rect(s, x, 1.5, 3.85, 0.7, fill=WHITE, line=YELLOW,
                        line_w=1.75, rounded=True, radius=0.3)
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = name
        style_run(r, 15.5, True, DARK)
        x += 4.09

    axes = [
        ("Axe 1 — Recommandation", [
            "Prétraitement des interactions",
            "Content-Based, Collaborative Filtering, hybride",
            "Génération de candidats",
            "Évaluation Top-K (métriques @K)",
        ]),
        ("Axe 2 — Préférence & ranking", [
            "Feature engineering utilisateur–recette",
            "Modèles supervisés (LR, RF, XGBoost, LightGBM)",
            "Cold-start et score de préférence",
            "Re-ranking et analyse des erreurs",
        ]),
        ("Axe 3 — Copilote RAG", [
            "Base documentaire et embeddings",
            "Index FAISS / Chroma",
            "Pipeline RAG et SLM",
            "Évaluation du grounding, intégration API",
        ]),
    ]
    x = ML
    for title, pts in axes:
        add_card(s, x, 2.45, 3.85, 3.35, title=title, items=pts, size=12,
                 title_upper=True, space_after=10)
        x += 4.09

    strip = add_rect(s, ML, 6.0, CW, 0.75, fill=YELLOW_PALE, line=YELLOW,
                     line_w=1.25, rounded=True, radius=0.14)
    tf = strip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("Travail commun : API · interface web · DVC · MLflow · "
              "Git · intégration · tests")
    style_run(r, 13.5, True, BROWN)

    add_notes(s, "Trois axes techniques parallèles : recommandation "
                 "(Iheb, Chaima, Mariem), préférence/ranking et copilote "
                 "RAG, avec un socle commun : API, interface, DVC, "
                 "MLflow, Git, intégration et tests.")


def slide_conclusion(prs, page):
    s = new_slide(prs)
    add_header(s, "Conclusion & perspectives", page)
    add_card(s, ML, 1.55, 5.85, 3.5, title="Résultat obtenu", items=[
        "Prototype complet : recommandation personnalisée + prédiction "
        "de préférences + adaptation dynamique + contraintes + copilote "
        "RAG + MLOps",
        "Benchmark des 3 stratégies de recommandation (Content, SVD, "
        "Hybride) avec métriques Top-K",
        "Étude dédiée du cold-start et de ses limites",
        "Intégration de Data Science, ML, NLP et GenAI dans un même "
        "système",
    ], size=12.5, title_upper=True, space_after=9)

    add_card(s, 6.83, 1.55, 5.85, 3.5, title="Perspectives", items=[
        "API + interface web finalisées (FastAPI / React)",
        "Déploiement Docker du prototype",
        "Adaptation LoRA/QLoRA du modèle de langage",
        "Renforcement du cold-start (questionnaire + re-ranking)",
        "Campagnes d'expériences suivies dans MLflow",
    ], size=12.5, title_upper=True, space_after=9)

    band = add_rect(s, ML, 5.4, CW, 1.3, fill=YELLOW, rounded=True,
                    radius=0.12)
    tf = band.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = "Merci de votre attention — Questions ?"
    style_run(r, 26, True, DARK)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Iheb Benjeddy · Chaima Bejaoui · Mariem Dardouri — "
               "Adaptive Recipe Recommendation AI Culinary Copilot")
    style_run(r2, 12.5, False, RGBColor(0x6B, 0x4E, 0x00))

    add_notes(s, "Bilan : un prototype complet qui combine les "
                 "techniques du module — recommandation, apprentissage "
                 "supervisé, NLP et GenAI — avec une évaluation "
                 "expérimentale. Perspectives : interface, Docker, "
                 "LoRA/QLoRA et renforcement du cold-start. Nous "
                 "remercions l'enseignant et répondons volontiers à vos "
                 "questions.")


# ============================================================
# 6. GÉNÉRATION
# ============================================================

def main():
    print("Génération des graphiques...")
    make_charts()

    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)

    prs.core_properties.title = (
        "Adaptive Recipe Recommendation AI Culinary Copilot"
    )
    prs.core_properties.subject = (
        "Projet Big Data & Deep Learning — séance de validation"
    )
    prs.core_properties.author = (
        "Iheb Benjeddy, Chaima Bejaoui, Mariem Dardouri"
    )
    prs.core_properties.comments = (
        "Présentation du projet : recommandation de recettes, "
        "prédiction de préférences et copilote RAG sur Food.com"
    )

    print("Construction des diapositives...")
    slide_title(prs)
    slide_plan(prs, 2)
    slide_contexte(prs, 3)
    slide_objectifs(prs, 4)
    slide_donnees(prs, 5)
    slide_eda(prs, 6)
    slide_architecture(prs, 7)
    slide_pipeline(prs, 8)
    slide_modeles_overview(prs, 9)
    slide_content_based(prs, 10)
    slide_svd(prs, 11)
    slide_hybride(prs, 12)
    slide_preference(prs, 13)
    slide_rag(prs, 14)
    slide_metriques(prs, 15)
    slide_protocole(prs, 16)
    slide_resultats(prs, 17)
    slide_defis_mlops(prs, 18)
    slide_equipe(prs, 19)
    slide_conclusion(prs, 20)

    prs.save(str(OUTPUT))
    print(f"Présentation créée : {OUTPUT}")


if __name__ == "__main__":
    main()
