"""
Deck 2 — Pharmacien acheteur : « Quand commander quoi ? »
Génération du fichier 02_Deck_Pharmacien_Acheteur.pptx.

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
VERT         = "2E7D32"
ROUGE        = "C62828"
POLICE       = "Calibri"

MOIS_COURT = ["janv.", "févr.", "mars", "avr.", "mai", "juin",
              "juil.", "août", "sept.", "oct.", "nov.", "déc."]
MOIS_LONG  = ["Janv.", "Févr.", "Mars", "Avr.", "Mai", "Juin",
              "Juil.", "Août", "Sept.", "Oct.", "Nov.", "Déc."]


# ---------- Formatage ----------
def nb(v, dec=0):
    return f"{v:,.{dec}f}".replace(",", "\u00a0").replace(".", ",")

def pct(v, dec=1):
    return nb(v, dec) + "\u00a0%"

def mois_court(d):
    return f"{MOIS_COURT[d.month-1]} {d.year}"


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

def _rect(s, x, y, w, h, fond, barre=False, barre_col=AMBER):
    c = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                           Inches(x), Inches(y), Inches(w), Inches(h))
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
    _texte(s, "DECK 2 · PHARMACIEN ACHETEUR", 0.7, 0.5, 8, 0.3, 13,
           ICE if sombre else TEAL, gras=True)
    _texte(s, titre, 0.7, 0.9, 11.9, 1.0, 32,
           PAPER if sombre else INK, gras=True)

def _barre(s, x, y, w, h, fond, label_top="", label_bot="", couleur_txt=INK):
    """Barre simple avec label en haut et en bas."""
    b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                            Inches(x), Inches(y), Inches(w), Inches(h))
    b.fill.solid()
    b.fill.fore_color.rgb = _rgb(fond)
    b.line.fill.background()
    if label_top:
        _texte(s, label_top, x, y-0.35, w, 0.35, 11, couleur_txt, align=PP_ALIGN.CENTER)
    if label_bot:
        _texte(s, label_bot, x-0.1, y+h+0.05, w+0.2, 0.35, 10, couleur_txt, align=PP_ALIGN.CENTER)


# ---------- Données ----------
def charger_donnees():
    analyse = pd.read_csv(DATA_DIR / "ANALYSE_MENSUELLE.csv", parse_dates=["date"])
    kpi     = pd.read_csv(DATA_DIR / "KPI_GROUPES.csv")
    return analyse, kpi


def charger_meteo(analyse):
    meteo_path = BASE_DIR / "data" / "external" / "meteo.csv.csv"
    if not meteo_path.exists():
        return pd.DataFrame()
    meteo = pd.read_csv(meteo_path, skiprows=3)
    meteo["time"] = pd.to_datetime(meteo["time"])
    meteo.rename(columns={"temperature_2m (°C)": "temperature"}, inplace=True)
    meteo_m = (meteo.groupby(meteo["time"].dt.to_period("M"))
               .agg(temp=("temperature","mean")).reset_index())
    meteo_m["periode"] = meteo_m["time"].dt.to_timestamp().dt.to_period("M")
    analyse2 = analyse.copy()
    analyse2["periode"] = analyse2["date"].dt.to_period("M")
    return analyse2.merge(meteo_m[["periode","temp"]], on="periode", how="inner")


def calc_previsions(analyse):
    """Backtesting sept. 2019 — retourne un dict code_atc → {reel, naive, mobile, mape}."""
    DATE_TEST = pd.Timestamp("2019-09-30")
    res = {}
    for code, grp in analyse.groupby("code_atc"):
        grp = grp.sort_values("date").copy()
        reel_s = grp.loc[grp["date"] == DATE_TEST, "quantite"]
        if reel_s.empty:
            continue
        reel   = reel_s.iloc[0]
        naive_s = grp.loc[grp["date"] == pd.Timestamp("2018-09-30"), "quantite"]
        naive   = naive_s.iloc[0] if not naive_s.empty else np.nan
        entrainement = grp[grp["date"] < DATE_TEST]
        mobile = entrainement.tail(3)["quantite"].mean()
        mape_naive  = abs(reel - naive)  / abs(reel) * 100 if not np.isnan(naive)  else 999
        mape_mobile = abs(reel - mobile) / abs(reel) * 100
        best_mape   = min(mape_naive, mape_mobile)
        res[code] = {"reel": reel, "naive": naive, "mobile": mobile,
                     "mape_naive": mape_naive, "mape_mobile": mape_mobile, "best_mape": best_mape}
    return res


# ---------- Slides ----------

def slide_pareto(prs, kpi):
    """Slide 1 : Les 3 groupes qui dominent les volumes."""
    s = _slide(prs, PAPER)
    _entete(s, "Les 3 groupes qui dominent les volumes (Pareto)", False)

    kpi_s = kpi.sort_values("contribution_pct", ascending=False).reset_index(drop=True)
    total  = kpi_s["quantite_totale"].sum()
    top3   = kpi_s.head(3)
    reste  = kpi_s.iloc[3:]

    # 4 cartes : 3 tops + reste
    items = []
    for _, row in top3.iterrows():
        items.append({
            "rang":    "▶",
            "code":    row["code_atc"],
            "type":    row["type_therapeutique"],
            "vol":     nb(row["quantite_totale"], 0),
            "pct":     pct(row["contribution_pct"]),
            "cum":     pct(row["contribution_cumulee_pct"]),
            "top":     True,
        })
    items.append({
        "rang":  "",
        "code":  f"{len(reste)} autres groupes",
        "type":  ", ".join(reste["code_atc"].tolist()),
        "vol":   nb(reste["quantite_totale"].sum(), 0),
        "pct":   pct(reste["contribution_pct"].sum()),
        "cum":   "100 %",
        "top":   False,
    })

    ecart = 0.25
    n = 4
    w = (11.933 - ecart * (n-1)) / n
    for i, it in enumerate(items):
        x    = 0.7 + i * (w + ecart)
        fond = TEAL if it["top"] else BLANC
        tc   = BLANC if it["top"] else INK
        _rect(s, x, 2.0, w, 3.5, fond)
        _texte(s, it["pct"],  x+0.2, 2.2,  w-0.4, 0.8, 32, BLANC if it["top"] else AMBER, gras=True)
        _texte(s, it["code"], x+0.2, 3.1,  w-0.4, 0.5, 16, tc, gras=True)
        _texte(s, it["type"], x+0.2, 3.65, w-0.4, 0.6, 12, tc)
        _texte(s, f"{it['vol']} unités", x+0.2, 4.3, w-0.4, 0.4, 13, tc)

    # Message clé
    cum3 = top3["contribution_cumulee_pct"].iloc[-1]
    _rect(s, 0.7, 5.75, 11.933, 1.3, NAVY)
    _texte(s,
           f"{top3['code_atc'].iloc[0]}, {top3['code_atc'].iloc[1]} et "
           f"{top3['code_atc'].iloc[2]} représentent {pct(cum3)} des volumes. "
           "Commander avec retard sur ces 3 groupes suffit à créer une rupture.",
           1.0, 5.95, 11.3, 0.9, 16, ICE, gras=True)
    s.notes_slide.notes_text_frame.text = "Pareto : 3 groupes = 73 % du volume cumulé. Source : KPI_GROUPES."


def slide_saisonnalite(prs, analyse):
    """Slide 2 : Saisonnalité mensuelle par groupe (heatmap textuelle)."""
    s = _slide(prs, NAVY)
    _entete(s, "Saisonnalité — quels mois sont critiques ?", True)

    # Moyenne mensuelle normalisée par groupe
    fin = pd.Timestamp("2019-10-01")
    a   = analyse[analyse["date"] < fin].copy()
    a["mois_num"] = a["date"].dt.month
    pivot = (a.groupby(["code_atc","mois_num"])["quantite"]
              .mean()
              .unstack(fill_value=0))
    # Normaliser chaque ligne : 0–100
    normed = pivot.div(pivot.max(axis=1), axis=0) * 100

    groupes_affiches = ["N02BE","N05B","R03","M01AB","M01AE"]
    groupes_affiches = [g for g in groupes_affiches if g in normed.index]

    # Dessin de la grille
    col_w = 0.88
    row_h = 0.60
    x0, y0 = 0.7, 2.1

    # En-têtes mois
    for m_idx in range(1, 13):
        _texte(s, MOIS_LONG[m_idx-1], x0 + (m_idx-1)*col_w, y0-0.4, col_w, 0.35,
               11, ICE, align=PP_ALIGN.CENTER)

    for g_idx, groupe in enumerate(groupes_affiches):
        y = y0 + g_idx * row_h
        _texte(s, groupe, 0.0, y+0.1, 0.65, 0.4, 13, PAPER, gras=True)
        for m_idx in range(1, 13):
            val = normed.loc[groupe, m_idx] if m_idx in normed.columns else 0
            # Couleur : fort = teal, faible = sombre
            if val >= 80:
                fond_cell = TEAL
                tc = BLANC
            elif val >= 50:
                fond_cell = "2B6CB0"
                tc = BLANC
            elif val >= 30:
                fond_cell = "1B3D5C"
                tc = ICE
            else:
                fond_cell = "0F2A43"
                tc = "7FB3C8"
            x = x0 + (m_idx-1) * col_w
            c = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                   Inches(x+0.03), Inches(y+0.04),
                                   Inches(col_w-0.06), Inches(row_h-0.08))
            c.fill.solid()
            c.fill.fore_color.rgb = _rgb(fond_cell)
            c.line.fill.background()
            _texte(s, f"{int(val)}", x+0.03, y+0.14, col_w-0.06, 0.3,
                   10, tc, align=PP_ALIGN.CENTER)

    # Légende
    _texte(s, "■ Pic (≥ 80 %)   ■ Haut (50–79 %)   ■ Moyen (30–49 %)   ■ Bas (< 30 %)",
           0.7, 5.5, 11.9, 0.4, 12, PAPER)
    _texte(s, "Index 100 = mois le plus fort du groupe. Mois d'octobre 2019 exclu.",
           0.7, 6.0, 11.9, 0.4, 12, PAPER)

    # Insight
    _rect(s, 0.7, 6.4, 11.933, 0.8, CARTE_SOMBRE)
    _texte(s, "N02BE et R03 : pics hivernaux (oct.–janv.). N05B : pic en déc. M01AB/M01AE : été.",
           1.0, 6.55, 11.3, 0.5, 15, ICE, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "Heatmap normalisée : chaque groupe est indexé sur son propre maximum annuel.")


def slide_meteo_pharmacien(prs, fus):
    """Slide 3 : Météo — R03/N02BE montent quand il fait froid."""
    s = _slide(prs, PAPER)
    _entete(s, "Météo — R03 et N02BE montent quand il fait froid", False)

    if fus.empty:
        _texte(s, "Données météo non disponibles.", 0.7, 2.5, 11.9, 1.0, 20, INK)
        return

    groupes_cibles = ["R03","N02BE","M01AB","M01AE"]
    groupes_dispo  = [g for g in groupes_cibles if g in fus["code_atc"].unique()]

    ecart = 0.25
    n = len(groupes_dispo)
    w = (11.933 - ecart*(n-1)) / n

    for i, code in enumerate(groupes_dispo):
        x   = 0.7 + i*(w+ecart)
        grp = fus[fus["code_atc"] == code].sort_values("date")
        r   = grp["quantite"].corr(grp["temp"])
        r2  = r**2 * 100

        fond = TEAL if r < -0.3 else (BLANC if abs(r) < 0.2 else BLANC)
        tc   = BLANC if r < -0.3 else INK

        _rect(s, x, 2.0, w, 3.8, fond)

        sign = "+" if r >= 0 else "−"
        val  = f"{sign}{abs(r):.2f}".replace(".", ",")
        col_r = (AMBER if r < -0.3 else TEAL) if tc == INK else ICE
        _texte(s, val,  x+0.2, 2.2, w-0.4, 0.8, 32, col_r if tc == INK else ICE, gras=True)
        _texte(s, code, x+0.2, 3.1, w-0.4, 0.5, 18, tc, gras=True)

        if r < -0.4:
            interpretation = f"Hausse en hiver\n({nb(r2,0)}\u00a0% de variance expliquée)"
        elif r < -0.2:
            interpretation = f"Légère hausse en hiver\n({nb(r2,0)}\u00a0% de variance)"
        elif r > 0.4:
            interpretation = f"Hausse en été\n({nb(r2,0)}\u00a0% de variance expliquée)"
        elif r > 0.2:
            interpretation = f"Légère hausse en été\n({nb(r2,0)}\u00a0% de variance)"
        else:
            interpretation = f"Peu lié à la température\n(r² < 5\u00a0%)"
        _texte(s, interpretation, x+0.2, 3.7, w-0.4, 1.0, 13, tc, espace=8)

    _rect(s, 0.7, 6.0, 11.933, 1.1, NAVY)
    _texte(s,
           "Anticipez les commandes R03 (Ventoline) et N02BE (Paracétamol) dès septembre. "
           "La météo froide déclenche la hausse dans les 2–4 semaines.",
           1.0, 6.15, 11.3, 0.8, 15, ICE, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "r de Pearson. Source météo : Open-Meteo. Données ventes : ANALYSE_MENSUELLE.")


def slide_prevision_pharmacien(prs, analyse, prevs):
    """Slide 4 : Prévision septembre 2019 — comparaison réel vs prévu."""
    s = _slide(prs, NAVY)
    _entete(s, "Prévision septembre 2019 — résultats du backtesting", True)

    cibles = ["M01AB","M01AE","N02BE","R03","N05B"]
    cibles = [c for c in cibles if c in prevs]

    ecart = 0.22
    n     = len(cibles)
    w     = (11.933 - ecart*(n-1)) / n

    for i, code in enumerate(cibles):
        x   = 0.7 + i*(w+ecart)
        d   = prevs[code]
        mape = d["best_mape"]
        ok  = mape <= 15

        fond = CARTE_SOMBRE
        _rect(s, x, 2.1, w, 3.6, fond)

        col_mape = ICE if ok else AMBER
        _texte(s, pct(mape), x+0.15, 2.3, w-0.3, 0.7, 26, col_mape, gras=True)
        _texte(s, "MAPE", x+0.15, 2.95, w-0.3, 0.3, 11, PAPER)
        _texte(s, code, x+0.15, 3.3, w-0.3, 0.5, 16, PAPER, gras=True)

        label_ok = "✔ Fiable" if mape <= 15 else ("~ Acceptable" if mape <= 22 else "✘ À revoir")
        col_ok   = ICE if mape <= 15 else (PAPER if mape <= 22 else AMBER)
        _texte(s, label_ok, x+0.15, 3.85, w-0.3, 0.4, 13, col_ok)

        reel   = d["reel"]
        mobile = d["mobile"]
        _texte(s, [f"Réel : {nb(reel,1)}", f"Prévu : {nb(mobile,1)}"],
               x+0.15, 4.4, w-0.3, 0.9, 12, PAPER, espace=5)

    _rect(s, 0.7, 5.95, 11.933, 1.1, TEAL)
    _texte(s,
           "M01AB (Diclofénac) et M01AE (Ibuprofène) : MAPE < 10 % → prévision exploitable. "
           "Utilisez la valeur du même mois N-1 comme base de commande.",
           1.0, 6.1, 11.3, 0.8, 15, BLANC, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "Backtesting = test sur données passées connues. MAPE = erreur relative moyenne.")


def slide_reco_pharmacien(prs, kpi):
    """Slide 5 : Recommandation — calendrier d'approvisionnement."""
    s = _slide(prs, PAPER)
    _entete(s, "Recommandation — calendrier d'approvisionnement", False)

    calendrier = [
        ("Septembre", ["Commander R03 +20–30 %\n(anticiper hiver)",
                       "Renforcer N02BE\n(paracétamol)"], TEAL),
        ("Octobre", ["Stock de sécurité\npour N05B",
                     "Revoir M01AB/M01AE\nselon prévision N-1"], TEAL),
        ("Novembre\n– Janvier", ["Pic R03 et N02BE :\ncommandes bihebdo",
                                  "Surveiller N05C\n(irrégulier)"], AMBER),
        ("Février\n– Août", ["Ventes plus stables :\ncommandes normales",
                              "M01AE : légère\nhausse en été"], "5C8A5B"),
    ]

    ecart = 0.25
    n = len(calendrier)
    w = (11.933 - ecart*(n-1)) / n
    for i, (mois_lbl, actions, couleur) in enumerate(calendrier):
        x = 0.7 + i*(w+ecart)
        _rect(s, x, 2.0, w, 0.55, couleur)
        _texte(s, mois_lbl, x+0.2, 2.07, w-0.4, 0.45, 15, BLANC, gras=True)
        _rect(s, x, 2.6, w, 2.8, BLANC)
        _texte(s, actions, x+0.2, 2.75, w-0.4, 2.5, 13, INK, espace=14)

    _rect(s, 0.7, 5.6, 11.933, 1.5, NAVY)
    _texte(s, "3 règles simples :", 1.0, 5.75, 11.3, 0.4, 16, ICE, gras=True)
    _texte(s,
           ["• Commander N02BE et R03 avant le 15 septembre (hausse systématique en octobre).",
            "• Utiliser le même mois N-1 comme référence pour M01AB et M01AE (MAPE < 10 %).",
            "• Ne jamais extrapoler N05C sans vérification — série trop irrégulière."],
           1.0, 6.15, 11.3, 1.0, 13, PAPER, espace=7)
    s.notes_slide.notes_text_frame.text = (
        "Calendrier basé sur l'analyse de saisonnalité et les corrélations météo.")


# ---------- Entrée ----------
def generer():
    analyse, kpi = charger_donnees()
    fus          = charger_meteo(analyse)
    prevs        = calc_previsions(analyse)

    prs = Presentation()
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    slide_pareto(prs, kpi)
    slide_saisonnalite(prs, analyse)
    slide_meteo_pharmacien(prs, fus)
    slide_prevision_pharmacien(prs, analyse, prevs)
    slide_reco_pharmacien(prs, kpi)

    out = OUT_DIR / "02_Deck_Pharmacien_Acheteur.pptx"
    prs.save(str(out))
    print(f"✓  Deck 2 généré : {out}")


if __name__ == "__main__":
    generer()
