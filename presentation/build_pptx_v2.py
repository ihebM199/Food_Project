#!/usr/bin/env python3
"""
Génère la version 2 de la présentation PowerPoint du projet
"Adaptive Recipe Recommendation AI Culinary Copilot".

- Palette : bleu nuit #16324F + ambre #F59E0B (remplace le jaune)
- Contenu aligné sur le code et les CSV (prompt de mission)
- Sortie : presentation/Presentation_Adaptive_Recipe_Copilot_v2.pptx

Usage :
    python presentation/build_pptx_v2.py
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR


# ============================================================
# 1. PALETTE (thème BLEU NUIT + AMBRE)
# ============================================================

NAVY = RGBColor(0x16, 0x32, 0x4F)          # bleu nuit — structure
NAVY_LT = RGBColor(0x4A, 0x7B, 0xA7)       # dégradé chevrons
AMBER = RGBColor(0xF5, 0x9E, 0x0B)         # ambre — accents
AMBER_DK = RGBColor(0xB4, 0x53, 0x09)      # ambre foncé — textes d'accent
AMBER_TINT = RGBColor(0xFF, 0xF4, 0xE3)    # carte surlignée
PALE = RGBColor(0xEE, 0xF3, 0xF8)          # fond de carte
BORDER = RGBColor(0xC7, 0xD7, 0xE8)        # bordure de carte
SOFT = RGBColor(0xF7, 0xFA, 0xFC)          # ligne de tableau alternée
DARK = RGBColor(0x22, 0x22, 0x22)          # texte principal
GRAY = RGBColor(0x59, 0x59, 0x59)          # texte secondaire
LIGHT_GRAY = RGBColor(0x8A, 0x8A, 0x8A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CREAM_TEXT = RGBColor(0xD9, 0xE4, 0xEF)    # sous-titre sur bleu

FONT = "Calibri"

SW = 13.333
SH = 7.5
ML = 0.65
CW = 12.03

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"
OUTPUT = ROOT / "Presentation_Adaptive_Recipe_Copilot_v2.pptx"

NBSP = "\u00A0"


# ============================================================
# 2. DONNÉES VÉRIFIÉES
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

# Métriques des deux protocoles (prompt de mission)
STRICT_P, STRICT_R = "0,013", "0,114"       # five_models_comparison.csv
OPTIM_P, OPTIM_R = "0,262", "0,672"         # metrics_comparison.csv


def fmt(n):
    return f"{n:,}".replace(",", NBSP)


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
    colors = ["#16324F", "#93B4CE", "#8A95A3"]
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
            fontsize=13, fontweight="bold", color="#16324F")
    ax.text(0, -0.16, "avis", ha="center", va="center",
            fontsize=10, color="#595959")
    ax.legend(wedges, labels, loc="center left", bbox_to_anchor=(1.0, 0.5),
              frameon=False, fontsize=8.5, handlelength=1.1)
    ax.set_title("Répartition des notes (reviews_clean)",
                 fontsize=11, fontweight="bold", color="#16324F", pad=8)
    fig.tight_layout()
    fig.savefig(ASSETS / "chart_notes_v2.png", facecolor="white",
                bbox_inches="tight", pad_inches=0.08)
    plt.close(fig)

    # --- Diagramme en barres : valeurs manquantes ---
    names = [n for n, _ in MISSING_RECIPES][::-1]
    pcts = [p for _, p in MISSING_RECIPES][::-1]

    fig, ax = plt.subplots(figsize=(5.95, 3.55), dpi=200)
    bars = ax.barh(names, pcts, color="#F59E0B", height=0.62)
    for bar, p in zip(bars, pcts):
        ax.text(bar.get_width() + 1.2, bar.get_y() + bar.get_height() / 2,
                f"{p} %", va="center", fontsize=9, color="#16324F",
                fontweight="bold")
    ax.set_xlim(0, 80)
    ax.set_xlabel("% de valeurs manquantes", fontsize=9, color="#595959")
    ax.set_title("Valeurs manquantes — recettes (522" + NBSP + "517 lignes)",
                 fontsize=11, fontweight="bold", color="#16324F", pad=8)
    ax.tick_params(axis="y", labelsize=9, colors="#222222")
    ax.tick_params(axis="x", labelsize=8, colors="#595959")
    ax.spines[["top", "right"]].set_visible(False)
    ax.spines[["left", "bottom"]].set_color("#CCCCCC")
    ax.xaxis.grid(True, color="#EEEEEE", linewidth=0.8)
    ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(ASSETS / "chart_missing_v2.png", facecolor="white",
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
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = line
        style_run(run, size, bold, color, italic)
    return box


def add_bullets(slide, x, y, w, h, items, size=13, color=DARK,
                bullet_color=AMBER_DK, space_after=7, line_spacing=1.05,
                bullet="▪"):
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
            style_run(r1, size, True, DARK)
            r2 = p.add_run()
            r2.text = item[1]
            style_run(r2, size, False, color)
        else:
            r1 = p.add_run()
            r1.text = item
            style_run(r1, size, False, color)
    return box


def add_card(slide, x, y, w, h, title=None, items=None, size=12.5,
             fill=PALE, line=BORDER, title_size=14, title_color=NAVY,
             bullet_color=AMBER_DK, bullet="▪", space_after=6,
             title_upper=False, body_color=DARK):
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
            style_run(r0, size, True, bullet_color)
            if isinstance(item, tuple):
                r1 = p.add_run()
                r1.text = item[0]
                style_run(r1, size, True, DARK)
                r2 = p.add_run()
                r2.text = item[1]
                style_run(r2, size, False, body_color)
            else:
                r1 = p.add_run()
                r1.text = item
                style_run(r1, size, False, body_color)
    return card


def add_table(slide, x, y, col_widths, rows_data, font_size=12.5,
              header_size=13, row_h=0.5, header_h=0.5,
              header_fill=NAVY, header_color=WHITE):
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
                cell.fill.fore_color.rgb = header_fill
                color, bold, size = header_color, True, header_size
            else:
                cell.fill.fore_color.rgb = WHITE if r % 2 == 1 else SOFT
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
    add_rect(slide, 0, 0, SW, 0.16, fill=NAVY)
    add_text(slide, ML, 0.34, 11.6, 0.75, title, size=27, bold=True,
             color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, ML + 0.02, 1.13, 0.9, 0.07, fill=AMBER)
    if subtitle:
        add_text(slide, ML, 1.24, 11.6, 0.32, subtitle, size=13,
                 color=GRAY, italic=True)
    add_rect(slide, ML, 6.98, CW, 0.015, fill=RGBColor(0xDD, 0xE4, 0xEB))
    add_text(slide, ML, 7.04, 9.5, 0.32,
             "Adaptive Recipe Recommendation AI Culinary Copilot — "
             "Projet Big Data & Deep Learning",
             size=9.5, color=LIGHT_GRAY)
    if page is not None:
        add_text(slide, 11.5, 7.04, 1.18, 0.32, str(page), size=10.5,
                 bold=True, color=NAVY, align=PP_ALIGN.RIGHT)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def _set_centered(shape, text, size, color=DARK):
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
        style_run(run, size, True, color)


def chevron_row(slide, y, h, labels, font_size=10, x0=ML, total_w=CW,
                final_amber=True):
    """Rangée de chevrons : dégradé bleu nuit → bleu clair, dernier ambre."""
    n = len(labels)
    step = total_w / n
    w = step + 0.16
    for i, lab in enumerate(labels):
        x = x0 + i * step
        kind = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        shape = slide.shapes.add_shape(kind, Inches(x), Inches(y),
                                       Inches(w), Inches(h))
        if final_amber and i == n - 1:
            fill = AMBER
            txt_color = DARK
        else:
            t = i / max(n - 2, 1) if n > 1 else 0
            t = min(t, 1.0)
            r_c = int(0x16 + (0x4A - 0x16) * t)
            g_c = int(0x32 + (0x7B - 0x32) * t)
            b_c = int(0x4F + (0xA7 - 0x4F) * t)
            fill = RGBColor(r_c, g_c, b_c)
            txt_color = WHITE
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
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
            style_run(run, font_size, True, txt_color)


# ============================================================
# 5. DIPOSITIVES
# ============================================================

def slide_title(prs):
    s = new_slide(prs)
    add_rect(s, 0, 0, SW, 4.35, fill=NAVY)
    add_text(s, 0.85, 0.62, 11.6, 0.4,
             "PROJET BIG DATA & DEEP LEARNING — SESSION DE VALIDATION",
             size=14.5, bold=True, color=AMBER)
    add_text(s, 0.85, 1.15, 11.7, 1.75,
             "Adaptive Recipe Recommendation\nAI Culinary Copilot",
             size=40, bold=True, color=WHITE, line_spacing=1.05)
    add_text(s, 0.85, 3.05, 11.7, 1.0,
             "Système adaptatif de recommandation personnalisée de recettes "
             "et copilote culinaire outillé\nFood.com — Recommandation, "
             "scores de préférence et assistant conversationnel",
             size=17, color=CREAM_TEXT, line_spacing=1.15)

    names = ["Iheb Benjeddy", "Chaima Bejaoui", "Mariem Dardouri"]
    x = 0.85
    for name in names:
        chip = add_rect(s, x, 4.95, 3.6, 0.78, fill=WHITE, line=AMBER,
                        line_w=1.75, rounded=True, radius=0.28)
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = name
        style_run(run, 16, True, NAVY)
        x += 3.95

    add_text(s, 0.85, 6.1, 11.7, 0.4,
             "Séance finale de validation · Décembre 2026",
             size=14, color=GRAY, align=PP_ALIGN.CENTER)
    add_rect(s, 0, 7.34, SW, 0.16, fill=AMBER)

    add_notes(s, "Présentation du projet 'Adaptive Recipe Recommendation AI "
                 "Culinary Copilot' par Iheb Benjeddy, Chaima Bejaoui et "
                 "Mariem Dardouri. Le système combine recommandation "
                 "personnalisée, scores de préférence et un copilote "
                 "culinaire outillé appliqué au dataset Food.com.")


def slide_plan(prs, page):
    s = new_slide(prs)
    add_header(s, "Plan de la présentation", page)
    items = [
        ("01", "Contexte & objectifs",
         "Problématique du projet et buts recherchés"),
        ("02", "Données & exploration",
         "Dataset Food.com, qualité et analyse exploratoire"),
        ("03", "Architecture & pipeline",
         "Les 3 composantes et la chaîne globale"),
        ("04", "Modèles choisis",
         "Content-Based, SVD, hybride, clustering, copilote"),
        ("05", "Métriques & protocoles",
         "Mesures retenues et les deux protocoles d'évaluation"),
        ("06", "Résultats & perspectives",
         "Écarts entre protocoles, outillage et suites"),
    ]
    positions = [
        (0.85, 1.65), (6.95, 1.65),
        (0.85, 3.35), (6.95, 3.35),
        (0.85, 5.05), (6.95, 5.05),
    ]
    for (num, title, desc), (x, y) in zip(items, positions):
        circ = add_rect(s, x, y, 0.72, 0.72, fill=AMBER, rounded=True,
                        radius=0.5)
        _set_centered(circ, num, 17, color=NAVY)
        add_text(s, x + 0.95, y - 0.05, 4.6, 0.45, title, size=16.5,
                 bold=True, color=NAVY)
        add_text(s, x + 0.95, y + 0.38, 4.7, 0.5, desc, size=11.5,
                 color=GRAY)

    add_notes(s, "Six parties : contexte et objectifs, données et "
                 "exploration, architecture, modèles choisis, métriques "
                 "avec les deux protocoles d'évaluation, puis résultats "
                 "et perspectives.")


def slide_contexte(prs, page):
    s = new_slide(prs)
    add_header(s, "Contexte & problématique", page)
    add_bullets(s, ML, 1.55, 7.0, 4.8, [
        ("Des recommandations génériques : ", "les plateformes "
         "culinaires proposent des milliers de recettes mais exploitent "
         "peu le profil de chaque utilisateur."),
        ("Des sources multiples : ", "caractéristiques, ingrédients, "
         "tags, nutrition, temps de préparation, notes et contraintes "
         "du moment."),
        ("Un copilote outillé : ", "l'utilisateur interroge la base de "
         "recettes en langage naturel et le modèle appelle des outils "
         "pour répondre à partir des données réelles."),
        ("Les défis : ", "sparsité de 99,998 %, cold-start, qualité des "
         "données et fuite d'information à l'évaluation."),
        ("Le but : ", "une chaîne complète — candidats, classement "
         "personnalisé, score de préférence — plus un assistant "
         "conversationnel."),
    ], size=13.5, space_after=12)

    card = add_rect(s, 8.1, 1.75, 4.58, 3.6, fill=AMBER_TINT, line=AMBER,
                    line_w=1.25, rounded=True, radius=0.06)
    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.20)
    tf.margin_top = Inches(0.20)
    p0 = tf.paragraphs[0]
    r = p0.add_run()
    r.text = "«"
    style_run(r, 30, True, AMBER)
    p1 = tf.add_paragraph()
    r1 = p1.add_run()
    r1.text = ("Comment personnaliser réellement un classement culinaire "
               "et offrir un assistant qui répond à partir des données "
               "du site, sans s'inventer de réponses ?")
    style_run(r1, 15.5, False, DARK, italic=True)
    p2 = tf.add_paragraph()
    p2.space_before = Pt(10)
    r2 = p2.add_run()
    r2.text = "— Problématique du projet"
    style_run(r2, 12, True, AMBER_DK)

    add_notes(s, "Les systèmes existants proposent des similarités "
                 "génériques. Notre objectif : une chaîne qui "
                 "personnalise le classement selon le profil et les "
                 "contraintes, complétée par un copilote outillé qui "
                 "répond en langage naturel à partir des données de "
                 "recettes.")


def slide_objectifs(prs, page):
    s = new_slide(prs)
    add_header(s, "Objectifs du projet", page)
    add_text(s, ML, 1.4, CW, 0.4,
             "Le système doit permettre de :", size=14, color=GRAY,
             italic=True)
    left = [
        ("Construire un profil utilisateur ", "à partir de ses "
         "interactions et préférences."),
        ("Générer des recommandations ", "avec plusieurs stratégies : "
         "similarité, factorisation, clustering."),
        ("Combiner Content-Based et Collaborative Filtering ", "dans un "
         "système hybride."),
        ("Estimer un score de compatibilité ", "utilisateur–recette "
         "(Preference Clustering)."),
    ]
    right = [
        ("Adapter le classement ", "aux préférences et contraintes "
         "actuelles de l'utilisateur."),
        ("Gérer le cold-start ", "des nouveaux utilisateurs."),
        ("Exploiter les recettes ", "comme base documentaire du "
         "copilote culinaire outillé."),
        ("Comparer expérimentalement ", "les approches et analyser leurs "
         "limites, fuite d'information comprise."),
    ]
    add_card(s, ML, 1.9, 5.85, 4.7, title="Profil & recommandation",
             items=left, size=13, title_upper=True, space_after=13)
    add_card(s, 6.83, 1.9, 5.85, 4.7, title="Personnalisation & évaluation",
             items=right, size=13, title_upper=True, space_after=13)

    add_notes(s, "Huit objectifs : profil utilisateur, plusieurs "
                 "stratégies d'apprentissage, système hybride, score de "
                 "préférence basé sur le clustering, classement "
                 "adaptatif, cold-start, copilote outillé et comparaison "
                 "expérimentale des approches.")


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
        card = add_rect(s, x, 1.5, 2.75, 1.55, fill=PALE,
                        line=BORDER, line_w=1.25, rounded=True, radius=0.10)
        tf = card.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = value
        style_run(r, 24, True, NAVY)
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

    strip = add_rect(s, ML, 5.95, CW, 0.8, fill=NAVY, rounded=True,
                     radius=0.14)
    tf = strip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.22)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("Versionnage des données avec DVC (remote Google Drive) — "
              "recettes, avis et jeux de données nettoyés reproductibles")
    style_run(r, 13.5, True, WHITE)

    add_notes(s, "Dataset public Food.com : 522 517 recettes et 1 401 982 "
                 "avis pour 271 907 utilisateurs. La matrice "
                 "utilisateur-recette est vide à 99,998 % : c'est la "
                 "sparsité qui motive nos choix de modèles. Les CSV sont "
                 "versionnés avec DVC.")


def slide_eda(prs, page):
    s = new_slide(prs)
    add_header(s, "Exploration & qualité des données (EDA)", page)
    s.shapes.add_picture(str(ASSETS / "chart_notes_v2.png"),
                         Inches(0.65), Inches(1.5), Inches(5.7),
                         Inches(3.55))
    s.shapes.add_picture(str(ASSETS / "chart_missing_v2.png"),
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

    add_notes(s, "Analyse exploratoire : biais positif marqué des notes "
                 "(88,5 % de notes 4 ou 5), valeurs manquantes "
                 "importantes sur les métadonnées, outliers "
                 "nutritionnels et forte hétérogénéité du nombre d'avis "
                 "par utilisateur.")


def slide_architecture(prs, page):
    s = new_slide(prs)
    add_header(s, "Architecture fonctionnelle — 3 composantes", page)
    comps = [
        ("Composant 1", "Recommandation", [
            "Content-Based : TF-IDF + similarité",
            "Collaborative Filtering : SVD sur les interactions",
            "Hybride benchmarké : 0,5 / 0,5",
            "API de production : RRF (K = 60, shortlist 800)",
        ]),
        ("Composant 2", "Preference Clustering", [
            "Score de préférence sans classifieur supervisé",
            "Similarité item-item + clustering KMeans",
            "30 clusters, 50 voisins, 4 termes pondérés",
            "Sortie : re-ranking du classement Top-K",
        ]),
        ("Composant 3", "Copilote outillé", [
            "Modèle Groq openai/gpt-oss-20b",
            "Function calling avec 5 outils de données",
            "4 itérations max, température 0,3, 700 tokens",
            "Réponses fondées sur les données retournées",
        ]),
    ]
    x = ML
    for tag, title, pts in comps:
        head = add_rect(s, x, 1.5, 3.85, 0.5, fill=NAVY)
        tf = head.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.14)
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = tag + "  ·  " + title
        style_run(r, 12.5, True, WHITE)
        add_card(s, x, 2.0, 3.85, 3.3, items=pts, size=12,
                 fill=PALE, line=BORDER, space_after=9)
        x += 4.09

    strip = add_rect(s, ML, 5.6, CW, 1.1, fill=AMBER_TINT, line=AMBER,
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
    style_run(r, 13.5, True, AMBER_DK)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Profil utilisateur → candidats → classement (hybride au "
               "benchmark, RRF en production) → score de préférence → "
               "re-ranking → Top-K ; le copilote outillé interroge la "
               "même base de recettes par appels d'outils.")
    style_run(r2, 12, False, DARK)

    add_notes(s, "Le système s'organise en trois composantes : la "
                 "recommandation génère et classe les candidats, le "
                 "Preference Clustering produit un score de "
                 "compatibilité pour le re-ranking, et le copilote "
                 "outillé répond en langage naturel en appelant cinq "
                 "outils d'accès aux données.")


def slide_pipeline(prs, page):
    s = new_slide(prs)
    add_header(s, "Pipeline global", page)

    add_text(s, ML, 1.45, CW, 0.35,
             "Chaîne principale — recommandation & classement (7 nœuds)",
             size=13.5, bold=True, color=NAVY)
    chevron_row(s, 1.85, 1.1, [
        "Données\nFood.com", "Prétraitement", "Profil\nutilisateur",
        "Génération\nde candidats", "Classement\nhybride / RRF",
        "Preference\nClustering", "Top-K\npersonnalisé",
    ])

    add_text(s, ML, 3.35, CW, 0.35,
             "Branche parallèle — copilote outillé",
             size=13.5, bold=True, color=NAVY)
    chevron_row(s, 3.75, 1.0, [
        "Requête\nutilisateur", "Function\ncalling", "5 outils\nde données",
        "Modèle Groq\n(gpt-oss-20b)", "Réponse\nfondée",
    ], font_size=10.5)

    add_card(s, ML, 5.15, 5.85, 1.55, title="Deux modes de classement",
             items=[
                 "Benchmark : hybride 0,5 / 0,5 (top 500 ∪ top 500)",
                 "Production : RRF (K = 60) sur shortlist de 800",
                 "Les deux évaluations ne se mélangent pas",
             ], size=12, space_after=5)
    add_card(s, 6.83, 5.15, 5.85, 1.55, title="Copilote sous contrôle",
             items=[
                 "4 itérations max, température 0,3, 700 tokens",
                 "5 outils exposés au modèle via function calling",
                 "Réponses limitées aux données retournées",
             ], size=12, space_after=5)

    add_notes(s, "Deux chaînes : la chaîne principale en sept nœuds va "
                 "des données jusqu'au Top-K personnalisé ; la branche "
                 "copilote fait appel au modèle Groq avec function "
                 "calling, cinq outils et un plafond de quatre "
                 "itérations pour rester sur des réponses fondées.")


def slide_modeles_overview(prs, page):
    s = new_slide(prs)
    add_header(s, "Les modèles choisis — vue d'ensemble", page,
               subtitle="Un modèle par composante, plus l'adaptation "
                        "utilisateur")
    rows = [
        ["Composante", "Modèles choisis", "Objectif"],
        ["Recommandation",
         "Content-Based (TF-IDF 50 000) · SVD (50 composantes) · "
         "Hybride 0,5/0,5 (benchmark) · RRF K = 60 (production)",
         "Générer puis classer les recettes candidates"],
        ["Score de préférence",
         "Preference Clustering : similarité item-item + KMeans "
         "(30 clusters, 50 voisins)",
         "Estimer la compatibilité utilisateur–recette et "
         "améliorer le ranking"],
        ["Copilote outillé",
         "Groq openai/gpt-oss-20b + function calling (5 outils, "
         "4 itérations max)",
         "Répondre en langage naturel à partir des recettes "
         "disponibles"],
        ["Adaptation utilisateur",
         "Profil initial + historique d'interactions + 5 graines "
         "implicites d'évaluation",
         "Gérer le cold-start et garantir la reproductibilité"],
    ]
    add_table(s, ML, 1.9, [2.5, 5.6, 3.93], rows, font_size=12,
              header_size=13, row_h=0.95, header_h=0.5)

    add_card(s, ML, 6.28, CW, 0.62, fill=NAVY, line=None,
             items=["Aucun classifieur supervisé : similarité, "
                    "factorisation et clustering au service de la "
                    "personnalisation."],
             size=13, bullet="", space_after=0, body_color=WHITE,
             bullet_color=WHITE)
    add_notes(s, "Vue d'ensemble : côté recommandation, le Content-Based "
                 "et le SVD sont combinés en hybride pour le benchmark "
                 "et en RRF pour la production ; le score de préférence "
                 "vient du Preference Clustering ; le copilote repose sur "
                 "un modèle Groq avec function calling.")


def slide_content_based(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 1 — Content-Based (TF-IDF)", page)
    add_bullets(s, ML, 1.6, 7.1, 4.9, [
        ("Représentation textuelle : ", "nom + catégorie + tags + "
         "description + ingrédients de chaque recette."),
        ("Vecteur TF-IDF : ", "50" + NBSP + "000 features, bi-grammes, "
         "stop-words anglais."),
        ("Profil utilisateur ", "= moyenne des vecteurs des recettes "
         "aimées."),
        ("Score final ", "= 0,8 × similarité cosinus + 0,2 × couverture "
         "du profil."),
        ("Benchmark : ", "30 requêtes évaluées avec les métriques "
         "Top-K (K = 10)."),
        ("Atout : ", "fonctionne sans historique de notes → première "
         "ligne de défense contre le cold-start."),
        ("Limite : ", "ne connaît pas les goûts observés chez les "
         "autres utilisateurs."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 1.6, 4.6, 4.9, title="Paramètres clés", items=[
        "max_features = 50" + NBSP + "000",
        "min_df = 2, max_df = 0,95",
        "n-grammes = (1, 2)",
        "stop-words anglais",
        "Score = 0,8 × cosinus + 0,2 × couverture",
        "Benchmark : 30 requêtes, K = 10",
        "Catalogue : 522" + NBSP + "517 recettes indexées",
    ], size=12.5, title_upper=True, space_after=10)

    add_notes(s, "Premier modèle : du contenu. Chaque recette devient un "
                 "vecteur TF-IDF de 50 000 features avec bi-grammes, "
                 "min_df 2 et max_df 0,95. Le score combine la similarité "
                 "cosinus (0,8) et la couverture du profil (0,2). Le "
                 "benchmark utilise 30 requêtes et les métriques Top-K.")


def slide_svd(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 2 — Collaborative Filtering (SVD)", page)
    add_bullets(s, ML, 1.6, 7.1, 4.9, [
        ("Matrice creuse ", "utilisateurs × recettes construite à partir "
         "des notes (train uniquement)."),
        ("Notes centrées ", "sur la moyenne globale pour isoler les "
         "écarts de préférence."),
        ("Décomposition : ", "TruncatedSVD — 50 composantes latentes, "
         "n_iter = 7, seed 42."),
        ("Profil utilisateur ", "= moyenne pondérée des facteurs des "
         "recettes aimées."),
        ("Score ", "= produit scalaire entre le profil inféré et les "
         "facteurs de chaque recette."),
        ("Force : ", "capte les comportements similaires entre "
         "utilisateurs — recommandation par les pairs."),
        ("Limites : ", "catalogue limité à l'entraînement et rien pour "
         "les nouveaux utilisateurs → catalogue commun imposé à "
         "l'évaluation."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 1.6, 4.6, 4.9, title="Paramètres clés", items=[
        "n_components = 50",
        "n_iter = 7, seed = 42",
        "Agrégation des doublons (note moyenne)",
        "Moyenne globale = centre de la matrice",
        "Matrice creuse CSR (économe en mémoire)",
        "Inférence de profil pour un nouvel utilisateur",
        "Catalogue commun imposé pour comparer",
    ], size=12.5, title_upper=True, space_after=10)

    add_notes(s, "Deuxième modèle : le collaboratif. On factorise la "
                 "matrice creuse utilisateur-recette avec un "
                 "TruncatedSVD à 50 composantes (n_iter 7, seed 42), "
                 "notes centrées sur la moyenne globale. Force : le "
                 "comportement des pairs ; limite : rien pour les "
                 "nouveaux utilisateurs.")


def slide_hybride(prs, page):
    s = new_slide(prs)
    add_header(s, "Modèle 3 — Système hybride (TF-IDF + SVD)", page)
    add_bullets(s, ML, 1.55, 7.1, 3.4, [
        ("Benchmark : ", "top 500 du Content-Based ∪ top 500 du SVD."),
        ("Normalisation ", "min-max des scores de chaque modèle puis "
         "fusion pondérée 0,5 / 0,5."),
        ("Sortie : ", "Top-10 du benchmark, exclusion des recettes "
         "déjà aimées."),
        ("Usage : ", "ce classement sert aux mesures, il n'est pas servi "
         "par l'API."),
        ("Production : ", "RRF (K = 60) sur une shortlist de 800 "
         "candidats pour le classement réel."),
    ], size=13, space_after=9)

    add_card(s, 8.08, 1.55, 4.6, 3.4, title="Configuration", items=[
        "content_weight = 0,5 (svd_weight = 0,5)",
        "candidate_pool = 500 par modèle",
        "Normalisation min-max, union des candidats",
        "Exclusion des recettes aimées",
        "API : RRF K = 60, shortlist 800",
    ], size=12.5, title_upper=True, space_after=9)

    b1 = add_rect(s, ML, 5.25, 3.1, 0.62, fill=PALE, line=BORDER,
                  rounded=True, radius=0.18)
    _set_centered(b1, "Content-Based → top 500", 12, color=NAVY)
    b2 = add_rect(s, ML, 6.0, 3.1, 0.62, fill=PALE, line=BORDER,
                  rounded=True, radius=0.18)
    _set_centered(b2, "SVD → top 500", 12, color=NAVY)
    arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.0),
                               Inches(5.6), Inches(0.85), Inches(0.7))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = AMBER
    arrow.line.fill.background()
    _no_shadow(arrow)
    b3 = add_rect(s, 5.1, 5.4, 4.3, 1.05, fill=PALE, line=BORDER,
                  line_w=1.25, rounded=True, radius=0.10)
    _set_centered(b3, "Normalisation min-max\n+ fusion pondérée (0,5 / 0,5)",
                  12, color=NAVY)
    arrow2 = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(9.6),
                                Inches(5.6), Inches(0.85), Inches(0.7))
    arrow2.fill.solid()
    arrow2.fill.fore_color.rgb = AMBER
    arrow2.line.fill.background()
    _no_shadow(arrow2)
    b4 = add_rect(s, 10.7, 5.4, 1.98, 1.05, fill=AMBER, rounded=True,
                  radius=0.10)
    _set_centered(b4, "Top-10\nbenchmark", 12.5, color=DARK)

    add_notes(s, "Le modèle hybride sert uniquement au benchmark : 500 "
                 "candidats par modèle, normalisation min-max puis "
                 "fusion 0,5 / 0,5. En production, l'API utilise le RRF "
                 "(K = 60) sur une shortlist de 800 candidats — deux "
                 "choses qu'il ne faut jamais confondre.")


def slide_preference(prs, page):
    s = new_slide(prs)
    add_header(s, "Composant 2 — Preference Clustering", page,
               subtitle="Le score de préférence remplace les modèles "
                        "supervisés")
    add_bullets(s, ML, 1.7, 7.1, 4.8, [
        ("Principe : ", "estimer la compatibilité utilisateur–recette "
         "sans classifieur supervisé."),
        ("Similarité item-item : ", "recettes proches par co-usage et "
         "co-notation dans les interactions."),
        ("Clustering KMeans : ", "30 clusters regroupant les profils "
         "de préférences."),
        ("Score : ", "moyenne pondérée sur les 50 voisins les plus "
         "proches."),
        ("4 termes pondérés : ", "0,55 · 0,25 · 0,20 · −0,50 "
         "(le négatif pénalise une composante)."),
        ("Sortie : ", "score par paire utilisateur–recette → "
         "re-ranking du Top-K."),
        ("Évaluation : ", "dans les deux protocoles — référence stricte "
         "et borne optimiste (slide 17)."),
    ], size=13, space_after=9)

    add_card(s, 8.08, 1.7, 4.6, 4.8, title="Réglages", items=[
        "Algorithme : item-item + KMeans",
        "30 clusters de préférences",
        "50 voisins par score",
        "Pondérations : 0,55 / 0,25 / 0,20 / −0,50",
        "Re-ranking du classement hybride",
        "Aucun entraînement supervisé lourd",
        "Écrit dans les 2 fichiers de résultats",
    ], size=12.5, title_upper=True, space_after=10)

    add_notes(s, "Le Preference Clustering remplace les classifieurs "
                 "supervisés : une similarité item-item, un KMeans à 30 "
                 "clusters et un score moyenné sur 50 voisins, avec "
                 "quatre termes pondérés 0,55, 0,25, 0,20 et −0,50. Le "
                 "score sert au re-ranking du Top-K.")


def slide_copilote(prs, page):
    s = new_slide(prs)
    add_header(s, "Composant 3 — Copilote culinaire outillé", page)

    chevron_row(s, 1.5, 0.9, [
        "Requête\nutilisateur", "Function\ncalling", "5 outils\nde données",
        "Modèle Groq\n(gpt-oss-20b)", "Réponse\nfondée",
    ], font_size=10.5, final_amber=True)

    add_bullets(s, ML, 2.7, 7.1, 3.9, [
        ("Modèle : ", "Groq openai/gpt-oss-20b dialogue avec les "
         "données via le function calling."),
        ("5 outils : ", "le modèle choisit lui-même les outils "
         "d'interrogation des recettes."),
        ("Garde-fous : ", "4 itérations maximum, température 0,3, "
         "700 tokens par réponse."),
        ("Fondation : ", "les réponses s'appuient sur les données "
         "retournées par les outils, pas sur la mémoire du modèle."),
        ("Récupération : ", "classement RRF (K = 60) sur une shortlist "
         "de 800 candidats."),
        ("Reproductibilité : ", "5 graines implicites utilisées pour "
         "les évaluations."),
    ], size=13, space_after=10)

    add_card(s, 8.08, 2.7, 4.6, 3.9, title="Exemples de requêtes", items=[
        "« Que puis-je préparer avec ces ingrédients ? »",
        "« Quelles recettes correspondent à mes préférences ? »",
        "« Quelle recette prend moins de 30 minutes ? »",
        "« Comment adapter cette recette pour deux personnes ? »",
        "« Pourquoi cette recette m'a-t-elle été recommandée ? »",
    ], size=12.5, title_upper=True, space_after=12)

    add_notes(s, "Le copilote est un modèle Groq openai/gpt-oss-20b "
                 "équipé de function calling : cinq outils donnent "
                 "accès aux données de recettes, avec quatre itérations "
                 "maximum, température 0,3 et 700 tokens. Les réponses "
                 "restent fondées sur les données retournées.")


def slide_metriques(prs, page):
    s = new_slide(prs)
    add_header(s, "Métriques retenues — évaluation", page,
               subtitle="Chaque composante est mesurée avec des métriques "
                        "adaptées, sans métrique de classification")
    rows = [
        ["Composante", "Métriques retenues", "Ce qu'elles mesurent"],
        ["Recommandation\nTop-K",
         "Precision@K · Recall@K · MAP@K · NDCG@K · MRR",
         "Pertinence et qualité de l'ordre du classement (K = 10)"],
        ["Copilote outillé",
         "Pertinence des réponses · fidélité aux données retournées · "
         "taux de réponses non fondées",
         "Fiabilité de l'assistant et honnêteté des réponses"],
        ["Comparaison des\nprotocoles",
         "Écart entre évaluation stricte et borne optimiste",
         "Détecter la fuite d'information dans les mesures"],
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
    add_card(s, 6.83, 5.55, 5.85, 1.3, title="Mesures du copilote",
             items=[
                 "Pertinence des réponses et respect des appels d'outils",
                 "Taux de réponses non fondées sur les données",
                 "Régularité observée sur les 5 graines implicites",
             ], size=11.5, space_after=5)

    add_notes(s, "Point central : les métriques de classement à K "
                 "(Precision, Recall, MAP, NDCG, MRR) pour la "
                 "recommandation, des mesures de pertinence et de "
                 "fondation pour le copilote, et la comparaison des deux "
                 "protocoles pour détecter la fuite. Plus aucune "
                 "métrique de classification : il n'y a pas de "
                 "classifieur.")


def slide_protocole(prs, page):
    s = new_slide(prs)
    add_header(s, "Protocole d'évaluation — deux variantes", page,
               subtitle="Même nombre de likes, deux ground truths : les "
                        "colonnes ne se mélangent jamais")

    add_card(s, ML, 1.9, 5.85, 3.6, title="Évaluation stricte — référence",
             items=[
                 ("Fichier : ", "five_models_comparison.csv"),
                 ("Données : ", "5 likes connus par utilisateur, "
                  "catalogue commun aux modèles."),
                 ("Point clé : ", "le Preference Clustering est "
                  "ré-entraîné sur le train uniquement."),
                 ("Ground truth : ", "strictement séparée du test."),
                 ("Statut : ", "la référence officielle des résultats."),
             ], size=13, title_color=NAVY, space_after=11)

    add_card(s, 6.83, 1.9, 5.85, 3.6,
             title="Borne optimiste — fuite potentielle",
             items=[
                 ("Fichier : ", "metrics_comparison.csv"),
                 ("Données : ", "5 likes connus, ground truth plus "
                  "large."),
                 ("Point clé : ", "le modèle est pré-entraîné sur "
                  "toutes les reviews, test compris."),
                 ("Ground truth : ", "mélange train et test → score "
                  "gonflé."),
                 ("Statut : ", "borne haute indicative, jamais une "
                  "référence."),
             ], size=13, title_color=AMBER_DK, fill=AMBER_TINT,
             line=AMBER, space_after=11)

    strip = add_rect(s, ML, 5.75, CW, 0.95, fill=NAVY, rounded=True,
                     radius=0.12)
    tf = strip.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.25)
    tf.margin_right = Inches(0.25)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(3)
    r = p.add_run()
    r.text = "Règle d'or : ne jamais comparer ni mélanger les colonnes " \
             "des deux tableaux"
    style_run(r, 14, True, AMBER)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Deux ground truths différentes — un écart mesuré entre "
               "elles reflète la contamination du test, pas la "
               "performance réelle du modèle.")
    style_run(r2, 12, False, WHITE)

    add_notes(s, "Deux protocoles coexistent : l'évaluation stricte, "
                 "référence, où le Preference Clustering est ré-entraîné "
                 "sur le train ; et la borne optimiste, où le modèle est "
                 "pré-entraîné sur toutes les reviews, test compris, ce "
                 "qui gonfle les scores. Leurs colonnes ne doivent "
                 "jamais être mélangées.")


def slide_resultats(prs, page):
    s = new_slide(prs)
    add_header(s, "Résultats — les deux protocoles", page,
               subtitle="Preference Clustering · 5 likes connus · "
                        "mesures distinctes par protocole")

    add_text(s, ML, 1.86, 5.85, 0.44,
             "Évaluation stricte · five_models_comparison.csv (référence)",
             size=12, bold=True, color=NAVY)
    rows1 = [
        ["Métrique", "Valeur"],
        ["Precision@10", STRICT_P],
        ["Recall@10", STRICT_R],
        ["Condition", "PC ré-entraîné sur le train"],
    ]
    add_table(s, ML, 2.42, [3.6, 2.25], rows1, font_size=12,
              header_size=12.5, row_h=0.5, header_h=0.45)

    add_text(s, 6.83, 1.86, 5.85, 0.44,
             "Borne optimiste · metrics_comparison.csv (fuite potentielle)",
             size=12, bold=True, color=AMBER_DK)
    rows2 = [
        ["Métrique", "Valeur"],
        ["Precision@10", OPTIM_P],
        ["Recall@10", OPTIM_R],
        ["Condition", "PC pré-entraîné sur toutes les reviews"],
    ]
    add_table(s, 6.83, 2.42, [2.7, 3.15], rows2, font_size=12,
              header_size=12.5, row_h=0.5, header_h=0.45,
              header_fill=AMBER_DK, header_color=WHITE)

    add_card(s, ML, 4.85, CW, 1.9, title="Analyse & enseignements",
             items=[
                 ("Référence : ", "l'évaluation stricte donne "
                  "Precision@10 = " + STRICT_P + " et Recall@10 = "
                  + STRICT_R + " — c'est ce tableau qui fait foi."),
                 ("Borne optimiste : ", "0,262 / 0,672 provient d'un "
                  "modèle pré-entraîné sur toutes les reviews, donc "
                  "potentiellement sur le test → fuite d'information."),
                 ("Lecture de l'écart : ", "un facteur d'environ 20 "
                  "entre les deux mesures chiffre la contamination, "
                  "pas le gain de performance."),
                 ("Méthode : ", "toujours annoncer le protocole avec "
                  "les chiffres et ne jamais croiser les colonnes."),
             ], size=12, title_upper=True, space_after=6)

    add_text(s, ML, 6.8, 11.0, 0.28,
             "Source : five_models_comparison.csv · "
             "metrics_comparison.csv",
             size=9, color=LIGHT_GRAY, italic=True)

    add_notes(s, "Deux tableaux, jamais croisés. La référence stricte "
                 "donne 0,013 de Precision@10 et 0,114 de Recall@10 "
                 "lorsque le Preference Clustering est ré-entraîné sur "
                 "le train. La borne optimiste affiche 0,262 et 0,672 "
                 "avec un modèle pré-entraîné sur toutes les reviews : "
                 "l'écart mesure la fuite, pas la performance.")


def slide_defis_mlops(prs, page):
    s = new_slide(prs)
    add_header(s, "Défis techniques & MLOps", page)
    add_card(s, ML, 1.55, 5.85, 3.85, title="Défis techniques", items=[
        "Sparsité : 99,998 % de la matrice est vide",
        "Cold-start des nouveaux utilisateurs",
        "Qualité des données : manques, textes hétérogènes",
        "Biais et déséquilibre des interactions",
        "Fuite d'information : deux protocoles pour la mesurer",
        "Personnalisation dynamique du profil",
        "Combinaison des scores : hybride vs RRF",
        "Fondation des réponses du copilote",
    ], size=12, title_upper=True, space_after=7)

    add_card(s, 6.83, 1.55, 5.85, 3.85, title="Stack réelle du produit",
             items=[
                 "API FastAPI + authentification JWT HS256 (pwdlib)",
                 "Persistance SQLAlchemy",
                 "Front React 19 + Vite + TypeScript",
                 "Suivi des expériences MLflow",
                 "Données versionnées avec DVC, code avec Git",
                 "Copilote branché sur l'API Groq",
             ], size=12, title_upper=True, space_after=8)

    strip = add_rect(s, ML, 5.6, CW, 1.1, fill=NAVY, rounded=True,
                     radius=0.12)
    tf = strip.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(3)
    r = p.add_run()
    r.text = "Stack technologique"
    style_run(r, 12.5, True, AMBER)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Python · Pandas · NumPy · Scikit-learn · FastAPI · "
               "SQLAlchemy · React 19 · Vite · TypeScript · MLflow · "
               "DVC · Git · API Groq")
    style_run(r2, 12.5, True, WHITE)

    add_notes(s, "Les défis : sparsité, cold-start, qualité des "
                 "données, fuite d'information mesurée par les deux "
                 "protocoles, combinaison des scores et fondation des "
                 "réponses. Côté produit : FastAPI avec JWT, SQLAlchemy, "
                 "React 19 en TypeScript, MLflow, DVC et l'API Groq.")


def slide_equipe(prs, page):
    s = new_slide(prs)
    add_header(s, "Équipe & livrables", page)

    names = ["Iheb Benjeddy", "Chaima Bejaoui", "Mariem Dardouri"]
    x = ML
    for name in names:
        chip = add_rect(s, x, 1.5, 3.85, 0.7, fill=WHITE, line=AMBER,
                        line_w=1.75, rounded=True, radius=0.3)
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = name
        style_run(r, 15.5, True, NAVY)
        x += 4.09

    add_card(s, ML, 2.45, 5.85, 3.4, title="Livrables du projet", items=[
        "Pipeline de données nettoyé et versionné (DVC)",
        "Benchmark Content-Based / SVD / hybride (30 requêtes)",
        "Preference Clustering et re-ranking du Top-K",
        "Deux protocoles d'évaluation documentés",
    ], size=12.5, title_upper=True, space_after=10)
    add_card(s, 6.83, 2.45, 5.85, 3.4, title="Produit & suivi", items=[
        "Copilote culinaire outillé (Groq, 5 outils)",
        "API FastAPI + interface React 19",
        "Expériences et métriques suivies dans MLflow",
        "Rapport d'analyse : écarts, limites et perspectives",
    ], size=12.5, title_upper=True, space_after=10)

    strip = add_rect(s, ML, 6.0, CW, 0.75, fill=AMBER_TINT, line=AMBER,
                     line_w=1.25, rounded=True, radius=0.14)
    tf = strip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("Projet réalisé collectivement par les trois membres — "
              "API · interface · DVC · MLflow · Git · intégration · tests")
    style_run(r, 13.5, True, AMBER_DK)

    add_notes(s, "Projet porté par Iheb Benjeddy, Chaima Bejaoui et "
                 "Mariem Dardouri. Les livrables : pipeline versionné, "
                 "benchmark des trois stratégies, Preference Clustering "
                 "avec re-ranking, deux protocoles d'évaluation, "
                 "copilote outillé, API et interface, suivi MLflow et "
                 "rapport d'analyse.")


def slide_conclusion(prs, page):
    s = new_slide(prs)
    add_header(s, "Conclusion & perspectives", page)
    add_card(s, ML, 1.55, 5.85, 3.5, title="Résultat obtenu", items=[
        "Prototype complet : recommandation personnalisée + score de "
        "préférence + copilote outillé + MLOps",
        "Benchmark des trois stratégies (contenu, SVD, hybride) sur "
        "30 requêtes",
        "Deux protocoles d'évaluation qui rendent la fuite visible",
        "Analyse honnête des écarts : la référence reste l'évaluation "
        "stricte",
    ], size=12.5, title_upper=True, space_after=9)

    add_card(s, 6.83, 1.55, 5.85, 3.5, title="Perspectives", items=[
        "Déploiement Docker (aucun Dockerfile pour l'instant)",
        "Élargir le benchmark au-delà de 30 requêtes",
        "Enrichir les outils du copilote et les contraintes gérées",
        "Renforcer la lutte contre le cold-start",
        "Campagnes d'expériences élargies dans MLflow",
    ], size=12.5, title_upper=True, space_after=9)

    band = add_rect(s, ML, 5.4, CW, 1.3, fill=NAVY, rounded=True,
                    radius=0.12)
    tf = band.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = "Merci de votre attention — Questions ?"
    style_run(r, 26, True, WHITE)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = ("Iheb Benjeddy · Chaima Bejaoui · Mariem Dardouri — "
               "Adaptive Recipe Recommendation AI Culinary Copilot")
    style_run(r2, 12.5, False, AMBER)

    add_notes(s, "Bilan : un prototype complet qui réunit "
                 "recommandation, score de préférence, copilote outillé "
                 "et MLOps, avec une évaluation en deux protocoles qui "
                 "rend visible le risque de fuite. Perspectives : "
                 "Docker, benchmark élargi, outils enrichis et "
                 "cold-start renforcé. Merci de votre attention, nous "
                 "répondons volontiers à vos questions.")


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
        "Adaptive Recipe Recommendation AI Culinary Copilot — v2"
    )
    prs.core_properties.subject = (
        "Projet Big Data & Deep Learning — séance de validation"
    )
    prs.core_properties.author = (
        "Iheb Benjeddy, Chaima Bejaoui, Mariem Dardouri"
    )
    prs.core_properties.comments = (
        "Version 2 : palette bleu nuit + ambre, contenu aligné sur le "
        "code et les CSV du projet"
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
    slide_copilote(prs, 14)
    slide_metriques(prs, 15)
    slide_protocole(prs, 16)
    slide_resultats(prs, 17)
    slide_defis_mlops(prs, 18)
    slide_equipe(prs, 19)
    slide_conclusion(prs, 20)

    prs.save(str(OUTPUT))
    print(f"Présentation v2 créée : {OUTPUT}")


if __name__ == "__main__":
    main()
