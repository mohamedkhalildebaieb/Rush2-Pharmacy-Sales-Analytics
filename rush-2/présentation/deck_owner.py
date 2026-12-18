"""
Deck 3 — Owner : « Que changer dans la gestion ? »
Génération du fichier 03_Deck_Owner.pptx.

Dépendance : pip install python-pptx openpyxl pandas numpy
"""

import numpy as np
import pandas as pd
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ---------- Chemins ----------
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data" / "processed"
OUT_DIR  = Path(__file__).resolve().parent

# ---------- Palette ----------
NAVY         = "0F2A43"
PAPER        = "F5F3EE"
INK          = "14232F"
TEAL         = "0E7C86"
AMBER        = "B5651D"
ICE          = "7FD1D8"
BLANC        = "FFFFFF"
CARTE_SOMBRE = "1B3D5C"
ROUGE        = "B71C1C"
VERT         = "2E7D32"
JAUNE        = "F9A825"
POLICE       = "Calibri"

MOIS_COURT = ["janv.", "févr.", "mars", "avr.", "mai", "juin",
              "juil.", "août", "sept.", "oct.", "nov.", "déc."]


# ---------- Formatage ----------
def nb(v, dec=0):
    return f"{v:,.{dec}f}".replace(",", "\u00a0").replace(".", ",")

def pct(v, dec=1):
    return nb(v, dec) + "\u00a0%"


# ---------- Outils graphiques ----------
def _rgb(h): return RGBColor.from_string(h)

def _slide(prs, fond):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = _rgb(fond)
    return s

def _texte(s, lignes, x, y, w, h, taille, couleur, gras=False, espace=6, align=PP_ALIGN.LEFT):
    b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = b.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if not isinstance(lignes, list):
        lignes = [lignes]
    for i, ligne in enumerate(lignes):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if i > 0:
            p.space_before = Pt(espace)
        r = p.add_run()
        r.text = ligne
        r.font.size  = Pt(taille)
        r.font.bold  = gras
        r.font.name  = POLICE
        r.font.color.rgb = _rgb(couleur)
    return b

def _rect(s, x, y, w, h, fond, barre=False, barre_col=AMBER, rayon=True):
    shape = MSO_SHAPE.ROUNDED_RECTANGLE if rayon else MSO_SHAPE.RECTANGLE
    c = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if rayon:
        c.adjustments[0] = 0.05
    c.fill.solid()
    c.fill.fore_color.rgb = _rgb(fond)
    c.line.fill.background()
    c.shadow.inherit = False
    if barre:
        b2 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                 Inches(x), Inches(y+0.15),
                                 Inches(0.09), Inches(h-0.3))
        b2.fill.solid()
        b2.fill.fore_color.rgb = _rgb(barre_col)
        b2.line.fill.background()
        b2.shadow.inherit = False

def _entete(s, titre, sombre):
    _texte(s, "DECK 3 · OWNER", 0.7, 0.5, 8, 0.3, 13,
           ICE if sombre else TEAL, gras=True)
    _texte(s, titre, 0.7, 0.9, 11.9, 1.0, 32,
           PAPER if sombre else INK, gras=True)


# ---------- Slides ----------

def slide_pareto_owner(prs, kpi):
    """Slide 1 : 80 % du volume vient de 3 groupes."""
    s = _slide(prs, NAVY)
    _entete(s, "80\u00a0% du volume vient de 3 groupes", True)

    kpi_s = kpi.sort_values("contribution_pct", ascending=False).reset_index(drop=True)
    total  = kpi_s["quantite_totale"].sum()

    # Graphique en bâtons horizontal simulé
    barre_max_w = 9.5
    x0, y0 = 2.5, 2.1
    h_barre = 0.52
    ecart   = 0.15

    for i, (_, row) in enumerate(kpi_s.iterrows()):
        y     = y0 + i * (h_barre + ecart)
        w_b   = barre_max_w * row["contribution_pct"] / kpi_s["contribution_pct"].max()
        fond  = TEAL if i < 3 else CARTE_SOMBRE
        tc    = BLANC

        # Barre
        _rect(s, x0, y, max(w_b, 0.15), h_barre, fond, rayon=False)
        # Label code
        _texte(s, row["code_atc"], 0.7, y+0.1, 1.7, h_barre, 14, PAPER, gras=(i<3))
        # Valeur %
        _texte(s, pct(row["contribution_pct"]), x0 + w_b + 0.1, y+0.1,
               1.5, h_barre, 14, ICE if i < 3 else PAPER, gras=(i<3))
        # Cumulé
        if i == 2:
            _texte(s, f"← cumulé {pct(row['contribution_cumulee_pct'])}",
                   x0 + w_b + 1.2, y+0.1, 2.5, h_barre, 12, AMBER)

    cum3 = kpi_s.iloc[2]["contribution_cumulee_pct"]
    _rect(s, 0.7, 6.3, 11.933, 0.9, TEAL)
    _texte(s,
           f"3 groupes sur 8 = {pct(cum3)} des commandes. "
           "Concentrer l'effort de gestion sur N02BE, N05B et R03 couvre l'essentiel du risque.",
           1.0, 6.45, 11.3, 0.65, 16, BLANC, gras=True)
    s.notes_slide.notes_text_frame.text = "Source : KPI_GROUPES — période 2014–sept. 2019."


def slide_rgpd(prs, kpi):
    """Slide 2 : N05B/N05C — risque RGPD si partage avec le labo."""
    s = _slide(prs, PAPER)
    _entete(s, "N05B / N05C — risque RGPD si partage avec le labo", False)

    # Volumes N05B et N05C
    n05b = kpi[kpi["code_atc"] == "N05B"].iloc[0] if "N05B" in kpi["code_atc"].values else None
    n05c = kpi[kpi["code_atc"] == "N05C"].iloc[0] if "N05C" in kpi["code_atc"].values else None

    ecart = 0.4
    cartes = []
    if n05b is not None:
        cartes.append(("N05B", "Anxiolytiques\n(Benzodiazépines)",
                       nb(n05b["quantite_totale"],0), pct(n05b["contribution_pct"])))
    if n05c is not None:
        cartes.append(("N05C", "Hypnotiques & sédatifs\n(Zopiclone, Mélatonine)",
                       nb(n05c["quantite_totale"],0), pct(n05c["contribution_pct"])))

    w = 4.5
    x_start = 0.7
    for i, (code, label, vol, part) in enumerate(cartes):
        x = x_start + i * (w + ecart)
        _rect(s, x, 2.1, w, 3.5, ROUGE)
        _texte(s, code,  x+0.3, 2.3,  w-0.5, 0.7, 36, BLANC, gras=True)
        _texte(s, label, x+0.3, 3.1,  w-0.5, 0.7, 16, BLANC)
        _texte(s, vol + " unités", x+0.3, 3.9, w-0.5, 0.5, 20, ICE, gras=True)
        _texte(s, part + " du total",  x+0.3, 4.4, w-0.5, 0.4, 14, BLANC)

    # Colonne droite : explication RGPD
    x_rgpd = x_start + len(cartes) * (w + ecart) + 0.2
    w_rgpd = 11.933 - x_rgpd + 0.7 - 0.7
    _rect(s, x_rgpd, 2.1, w_rgpd, 3.5, CARTE_SOMBRE)
    _texte(s, "Pourquoi c'est sensible ?",
           x_rgpd+0.3, 2.3, w_rgpd-0.5, 0.5, 16, ICE, gras=True)
    _texte(s,
           ["• Données de santé mentale = catégorie sensible (art. 9 RGPD)",
            "• Partager les volumes avec un laboratoire = transfert de données agrégées sur patients",
            "• Même anonymisées, des données de petite pharmacie peuvent être ré-identifiables",
            "• Risque : amende CNIL + perte de confiance patients"],
           x_rgpd+0.3, 2.9, w_rgpd-0.5, 2.5, 13, PAPER, espace=10)

    _rect(s, 0.7, 5.8, 11.933, 1.3, AMBER, rayon=True)
    _texte(s, "Décision concrète :",
           1.0, 5.95, 11.3, 0.3, 15, BLANC, gras=True)
    _texte(s,
           "Avant tout partage de données N05B/N05C avec un laboratoire, consulter le DPO "
           "(ou un juriste RGPD). Partager uniquement des agrégats annuels, jamais les données hebdo/quotidiennes.",
           1.0, 6.3, 11.3, 0.7, 13, BLANC)
    s.notes_slide.notes_text_frame.text = (
        "RGPD art. 9 : données de santé = traitement interdit sauf exceptions légales. "
        "Une pharmacie est un responsable de traitement.")


def slide_saisonnalite_owner(prs, analyse):
    """Slide 3 : Variation saisonnière = risque de rupture ou surstock."""
    s = _slide(prs, NAVY)
    _entete(s, "Variation saisonnière = risque de rupture ou surstock", True)

    fin = pd.Timestamp("2019-10-01")
    a   = analyse[analyse["date"] < fin].copy()
    a["mois_num"] = a["date"].dt.month

    # Pour chaque groupe : mois max vs mois min
    groupes = ["N02BE","N05B","R03","M01AB","R06","N02BA"]
    groupes = [g for g in groupes if g in a["code_atc"].unique()]

    pivot_moy = (a.groupby(["code_atc","mois_num"])["quantite"]
                  .mean().unstack(fill_value=0))

    ecart = 0.25
    n = len(groupes)
    w = (11.933 - ecart*(n-1)) / n

    for i, groupe in enumerate(groupes):
        x    = 0.7 + i*(w+ecart)
        moy  = pivot_moy.loc[groupe] if groupe in pivot_moy.index else pd.Series([0]*12)
        ratio = moy.max() / moy.min() if moy.min() > 0 else 99
        mois_max = moy.idxmax()
        mois_min = moy.idxmin()

        # Risque : ratio > 3 = fort, 2–3 = moyen, < 2 = faible
        if ratio >= 3:
            fond, col_ratio, label_risque, col_risque = ROUGE, BLANC, "Risque FORT", BLANC
        elif ratio >= 2:
            fond, col_ratio, label_risque, col_risque = AMBER, BLANC, "Risque MOYEN", BLANC
        else:
            fond, col_ratio, label_risque, col_risque = CARTE_SOMBRE, ICE, "Risque FAIBLE", ICE

        _rect(s, x, 2.1, w, 3.8, fond)
        _texte(s, groupe,  x+0.15, 2.25, w-0.3, 0.5, 16, BLANC, gras=True)
        _texte(s, f"×{nb(ratio,1)}", x+0.15, 2.8, w-0.3, 0.7, 28, col_ratio, gras=True)
        _texte(s, "pic vs creux", x+0.15, 3.45, w-0.3, 0.3, 11, BLANC)
        _texte(s, label_risque, x+0.15, 3.85, w-0.3, 0.35, 12, col_risque, gras=True)
        _texte(s,
               f"↑ {MOIS_COURT[mois_max-1]}  ↓ {MOIS_COURT[mois_min-1]}",
               x+0.15, 4.25, w-0.3, 0.4, 12, BLANC)

    _rect(s, 0.7, 6.1, 11.933, 1.0, TEAL)
    _texte(s,
           "Un ratio ×3 ou plus signifie qu'une commande standard en creux couvre 3× moins qu'en pic : "
           "rupture quasi certaine sans ajustement saisonnier.",
           1.0, 6.25, 11.3, 0.7, 15, BLANC, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "Ratio = moyenne mensuelle maximale / moyenne mensuelle minimale (sur 5 ans, oct. 2019 exclu).")


def slide_excel_owner(prs, kpi):
    """Slide 4 : L'outil Excel — ce que le pharmacien peut faire seul."""
    s = _slide(prs, PAPER)
    _entete(s, "L'outil Excel — ce que le pharmacien peut faire seul", False)

    feuilles = [
        ("ANALYSE_MENSUELLE",
         "Volumes mensuels par groupe ATC avec variations M/M-1 et M/M-12.",
         "Lire les tendances\net comparer les années."),
        ("KPI_GROUPES",
         "Classement des 8 groupes par volume total et contribution cumulée.",
         "Identifier d'un coup d'œil\nles groupes à surveiller."),
        ("DASHBOARD_VENTES\n(graphiques)",
         "Évolution temporelle, classement ATC, saisonnalité sur 5 ans.",
         "Visualiser sans calcul\nni expertise."),
        ("ANALYSE_METEO",
         "Corrélation température / ventes par groupe ATC.",
         "Anticiper\nles pics hivernaux."),
        ("DONNEES_PREVISIONS",
         "Résultats du backtesting et MAPE par groupe et méthode.",
         "Évaluer la fiabilité\ndes prévisions."),
    ]

    ecart = 0.22
    n = len(feuilles)
    w = (11.933 - ecart*(n-1)) / n

    for i, (nom, description, usage) in enumerate(feuilles):
        x = 0.7 + i*(w+ecart)
        _rect(s, x, 2.1, w, 4.0, BLANC, barre=True, barre_col=TEAL)
        _texte(s, nom, x+0.25, 2.25, w-0.4, 0.7, 13, TEAL, gras=True)
        _texte(s, description, x+0.25, 2.95, w-0.4, 1.3, 12, INK, espace=5)
        _rect(s, x+0.1, 4.2, w-0.2, 1.65, PAPER, rayon=True)
        _texte(s, "→ Usage :", x+0.25, 4.3, w-0.4, 0.3, 11, AMBER, gras=True)
        _texte(s, usage, x+0.25, 4.65, w-0.4, 1.0, 12, INK, espace=6)

    _rect(s, 0.7, 6.3, 11.933, 0.9, NAVY)
    _texte(s,
           "Le classeur est opérationnel sans installation. Mise à jour mensuelle : coller les données, "
           "les formules et graphiques se recalculent automatiquement.",
           1.0, 6.45, 11.3, 0.65, 14, PAPER)
    s.notes_slide.notes_text_frame.text = (
        "Classeur : Modele_Decisionnel_Pharma.xlsx — généré par main.py.")


def slide_decisions(prs, kpi, analyse):
    """Slide 5 : 3 décisions concrètes à prendre."""
    s = _slide(prs, NAVY)
    _entete(s, "3 décisions concrètes à prendre", True)

    # Quelques chiffres clés pour ancrer les décisions
    fin = pd.Timestamp("2019-10-01")
    a   = analyse[analyse["date"] < fin].copy()
    a["mois_num"] = a["date"].dt.month

    n02be_row = kpi[kpi["code_atc"] == "N02BE"]
    n02be_pct = pct(n02be_row["contribution_pct"].iloc[0]) if len(n02be_row) else "~50 %"

    n05b_row  = kpi[kpi["code_atc"] == "N05B"]
    n05b_pct  = pct(n05b_row["contribution_pct"].iloc[0]) if len(n05b_row) else "~14 %"

    decisions = [
        (
            "1",
            "Mettre en place\nun suivi mensuel",
            [f"• N02BE seul = {n02be_pct} des volumes",
             "• Une rupture en hiver = impact immédiat",
             "• Outil Excel prêt à l'emploi",
             "• 1 h/mois pour le pharmacien référent",
             "→ Décision : désigner un référent dès ce mois"],
            TEAL,
            False,
        ),
        (
            "2",
            "Encadrer le partage\nde données N05B/N05C",
            [f"• N05B = {n05b_pct} du volume (anxiolytiques)",
             "• Données de santé mentale = sensibles (RGPD)",
             "• Partage avec labo sans avis juridique = risque",
             "• Vérifier contrats et DPA existants",
             "→ Décision : consulter DPO avant tout partage"],
            AMBER,
            True,
        ),
        (
            "3",
            "Lancer la mission\nde suivi externe",
            ["• Prévisions fiables sur N02BE, R03, M01AB/M01AE",
             "• La météo explique une partie — le reste est à modéliser",
             "• Pilote 3 mois pour valider l'approche",
             "• ROI : réduction ruptures + surstock estimé 5–10 %",
             "→ Décision : valider le budget du pilote"],
            ICE,
            False,
        ),
    ]

    ecart = 0.3
    n = len(decisions)
    w = (11.933 - ecart*(n-1)) / n

    for i, (num, titre, points, couleur, urgent) in enumerate(decisions):
        x = 0.7 + i*(w+ecart)
        _rect(s, x, 2.0, w, 4.5, CARTE_SOMBRE, barre=urgent, barre_col=AMBER)

        # Numéro
        badge = s.shapes.add_shape(MSO_SHAPE.OVAL,
                                   Inches(x+0.2), Inches(2.1),
                                   Inches(0.6), Inches(0.6))
        badge.fill.solid()
        badge.fill.fore_color.rgb = _rgb(couleur)
        badge.line.fill.background()
        _texte(s, num, x+0.33, 2.17, 0.35, 0.4, 20, BLANC, gras=True)

        _texte(s, titre,  x+0.9, 2.1,  w-1.0, 0.8, 16, PAPER, gras=True)
        _texte(s, points, x+0.25, 3.0, w-0.4, 3.2, 13, PAPER, espace=9)

    _rect(s, 0.7, 6.65, 11.933, 0.65, TEAL)
    _texte(s,
           "Ces 3 décisions sont indépendantes. La première peut être prise aujourd'hui, sans budget supplémentaire.",
           1.0, 6.75, 11.3, 0.45, 15, BLANC, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "Slide de clôture pour l'owner. Objectif : sortir avec 3 actions concrètes.")


# ---------- Entrée ----------
def generer():
    kpi     = pd.read_csv(DATA_DIR / "KPI_GROUPES.csv")
    analyse = pd.read_csv(DATA_DIR / "ANALYSE_MENSUELLE.csv", parse_dates=["date"])

    prs = Presentation()
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    slide_pareto_owner(prs, kpi)
    slide_rgpd(prs, kpi)
    slide_saisonnalite_owner(prs, analyse)
    slide_excel_owner(prs, kpi)
    slide_decisions(prs, kpi, analyse)

    out = OUT_DIR / "03_Deck_Owner.pptx"
    prs.save(str(out))
    print(f"✓  Deck 3 généré : {out}")


if __name__ == "__main__":
    generer()
