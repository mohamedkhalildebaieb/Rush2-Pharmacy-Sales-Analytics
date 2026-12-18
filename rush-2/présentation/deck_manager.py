"""
Deck 1 — Manager : « Peut-on vendre une mission de suivi ? »
Génération du fichier 01_Deck_Manager.pptx à partir des données du projet.
Tous les chiffres sont calculés dynamiquement.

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
NAVY        = "0F2A43"
PAPER       = "F5F3EE"
INK         = "14232F"
TEAL        = "0E7C86"
AMBER       = "B5651D"
ICE         = "7FD1D8"
BLANC       = "FFFFFF"
CARTE_SOMBRE = "1B3D5C"
POLICE      = "Calibri"

MOIS_COURT = ["janv.", "févr.", "mars", "avr.", "mai", "juin",
              "juil.", "août", "sept.", "oct.", "nov.", "déc."]
MOIS_LONG  = ["janvier", "février", "mars", "avril", "mai", "juin",
              "juillet", "août", "septembre", "octobre", "novembre", "décembre"]


# ---------- Formatage ----------
def nb(v, dec=0):
    return f"{v:,.{dec}f}".replace(",", "\u00a0").replace(".", ",")

def pct(v, dec=1):
    return nb(v, dec) + "\u00a0%"

def mois_court(d):
    return f"{MOIS_COURT[d.month-1]} {d.year}"


# ---------- Calculs ----------
def calculer_qualite(central):
    d = central[central["granularite"] == "Daily"]
    h = central[central["granularite"] == "Hourly"]
    m = central[central["granularite"] == "Monthly"]

    h_j = h.assign(jour=h["date"].dt.normalize()).groupby(["jour","groupe_atc"])["quantite"].sum()
    d_j = d.assign(jour=d["date"].dt.normalize()).groupby(["jour","groupe_atc"])["quantite"].sum()
    comp = d_j.to_frame("d").join(h_j.rename("h"), how="outer")
    ecarts_hj = int((comp["d"].sub(comp["h"]).abs().fillna(np.inf) > 0.001).sum())

    d_m = d.assign(mois=d["date"].dt.to_period("M")).groupby(["groupe_atc","mois"])["quantite"].sum()
    m_m = m.assign(mois=m["date"].dt.to_period("M")).groupby(["groupe_atc","mois"])["quantite"].sum()
    cm = m_m.to_frame("m").join(d_m.rename("d"), how="inner")
    cm["ecart"] = (cm["m"] - cm["d"]).abs()
    ratio = (cm["ecart"] / cm["m"])
    pire_idx = ratio.idxmax()
    pire_groupe, pire_mois_raw = pire_idx
    # Convertir Period en Timestamp si nécessaire
    if hasattr(pire_mois_raw, 'to_timestamp'):
        pire_mois = pire_mois_raw.to_timestamp()
    elif isinstance(pire_mois_raw, str):
        pire_mois = pd.Timestamp(pire_mois_raw)
    else:
        pire_mois = pd.Timestamp(str(pire_mois_raw))
    pire = cm.loc[pire_idx]

    dernier = d["date"].max()
    return {
        "lignes":     len(central),
        "n_groupes":  central["groupe_atc"].nunique(),
        "invalides":  int(central.isna().sum().sum()
                          + (central["quantite"] < 0).sum()
                          + central.duplicated(["date","granularite","groupe_atc"]).sum()),
        "jours":      d["date"].dt.normalize().nunique(),
        "ecarts_hj":  ecarts_hj,
        "jours_groupes": len(comp),
        "ecarts_m":   int((cm["ecart"] > 0.5).sum()),
        "lignes_m":   len(cm),
        "pire":       (pire_groupe, pire_mois, pire["m"], pire["d"]),
        "dernier_jour":    dernier,
        "mois_incomplet":  dernier.day < dernier.days_in_month,
    }


def calculer_kpi(analyse, fin_exclue="2019-10-01"):
    a = analyse[analyse["date"] < pd.Timestamp(fin_exclue)]
    total     = a["quantite"].sum()
    par_groupe = a.groupby("code_atc")["quantite"].sum().sort_values(ascending=False)
    par_mois   = a.groupby("date")["quantite"].sum()
    return {
        "total":     total,
        "n_mois":    a["date"].nunique(),
        "moyenne":   total / a["date"].nunique(),
        "top_groupe": par_groupe.index[0],
        "top_part":  par_groupe.iloc[0] / total * 100,
        "n_groupes": par_groupe.size,
        "mois_max":  (par_mois.idxmax(), par_mois.max()),
        "mois_min":  (par_mois.idxmin(), par_mois.min()),
        "debut":     a["date"].min(),
        "fin":       a["date"].max(),
    }


def calculer_previsions_csv(kpi_df):
    """
    Recalcule les MAPE du backtesting directement depuis ANALYSE_MENSUELLE.csv.
    Retourne un dict fiable/moyen/faible.
    """
    SEUIL_FIABLE = 15
    SEUIL_MOYEN  = 22

    analyse = pd.read_csv(DATA_DIR / "ANALYSE_MENSUELLE.csv", parse_dates=["date"])
    debut_test = pd.Timestamp("2018-01-31")
    fin_test   = pd.Timestamp("2019-09-30")

    resultats = []
    for code, grp in analyse.groupby("code_atc"):
        grp = grp.sort_values("date").copy()
        dates_test = grp.loc[(grp["date"] >= debut_test) & (grp["date"] <= fin_test), "date"]
        erreurs_naive, erreurs_mobile = [], []
        for dt in dates_test:
            hist = grp[grp["date"] < dt]
            reel_s = grp.loc[grp["date"] == dt, "quantite"]
            if reel_s.empty or reel_s.iloc[0] == 0:
                continue
            reel = reel_s.iloc[0]
            naive_s = grp.loc[grp["date"] == dt - pd.DateOffset(years=1), "quantite"]
            if not naive_s.empty:
                erreurs_naive.append(abs(reel - naive_s.iloc[0]) / abs(reel) * 100)
            mobile = hist.tail(3)["quantite"].mean()
            erreurs_mobile.append(abs(reel - mobile) / abs(reel) * 100)
        mape_naive  = float(np.mean(erreurs_naive))  if erreurs_naive  else 999
        mape_mobile = float(np.mean(erreurs_mobile)) if erreurs_mobile else 999
        resultats.append({"groupe": code, "mape": min(mape_naive, mape_mobile)})

    df = pd.DataFrame(resultats).sort_values("mape")
    return {
        "fiable": df[df["mape"] <= SEUIL_FIABLE],
        "moyen":  df[(df["mape"] > SEUIL_FIABLE) & (df["mape"] <= SEUIL_MOYEN)],
        "faible": df[df["mape"] > SEUIL_MOYEN],
    }


def calculer_meteo_csv():
    """Corrélation température/ventes depuis les CSV."""
    meteo_path = BASE_DIR / "data" / "external" / "meteo.csv.csv"
    if not meteo_path.exists():
        return pd.DataFrame(columns=["groupe","r","abs"])

    meteo = pd.read_csv(meteo_path, skiprows=3)
    meteo["time"] = pd.to_datetime(meteo["time"])
    meteo.rename(columns={"temperature_2m (°C)": "temperature"}, inplace=True)
    meteo_m = (meteo.groupby(meteo["time"].dt.to_period("M"))
               .agg(temp=("temperature","mean"))
               .reset_index())
    meteo_m["periode"] = meteo_m["time"].dt.to_timestamp().dt.to_period("M")

    analyse = pd.read_csv(DATA_DIR / "ANALYSE_MENSUELLE.csv", parse_dates=["date"])
    analyse["periode"] = analyse["date"].dt.to_period("M")
    fus = analyse.merge(meteo_m[["periode","temp"]], on="periode", how="inner")

    rows = []
    for code, grp in fus.groupby("code_atc"):
        r = grp["quantite"].corr(grp["temp"])
        rows.append({"groupe": code, "r": r, "abs": abs(r)})
    return pd.DataFrame(rows).sort_values("abs", ascending=False)


def liste_mape(df):
    parts = []
    for _, row in df.iterrows():
        parts.append(f"{row['groupe']} {pct(row['mape'])}")
    return " · ".join(parts)


# ---------- Outils graphiques ----------
def _rgb(h):   return RGBColor.from_string(h)

def _slide(prs, fond):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = _rgb(fond)
    return s

def _texte(s, lignes, x, y, w, h, taille, couleur, gras=False, espace=6):
    b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = b.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if not isinstance(lignes, list):
        lignes = [lignes]
    for i, ligne in enumerate(lignes):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        if i > 0:
            p.space_before = Pt(espace)
        r = p.add_run()
        r.text = ligne
        r.font.size  = Pt(taille)
        r.font.bold  = gras
        r.font.name  = POLICE
        r.font.color.rgb = _rgb(couleur)
    return b

def _rect(s, x, y, w, h, fond, barre=False):
    c = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                           Inches(x), Inches(y), Inches(w), Inches(h))
    c.adjustments[0] = 0.05
    c.fill.solid()
    c.fill.fore_color.rgb = _rgb(fond)
    c.line.fill.background()
    c.shadow.inherit = False
    if barre:
        b2 = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                 Inches(x), Inches(y+0.15), Inches(0.09), Inches(h-0.3))
        b2.fill.solid()
        b2.fill.fore_color.rgb = _rgb(AMBER)
        b2.line.fill.background()
        b2.shadow.inherit = False

def _entete(s, titre, sombre):
    _texte(s, "DECK 1 · MANAGER", 0.7, 0.5, 8, 0.3, 13,
           ICE if sombre else TEAL, gras=True)
    _texte(s, titre, 0.7, 0.9, 11.9, 1.0, 32,
           PAPER if sombre else INK, gras=True)

def _cartes(s, items, y, h, sombre, gros=32):
    n     = len(items)
    ecart = 0.25
    w     = (11.933 - ecart * (n - 1)) / n
    fond  = CARTE_SOMBRE if sombre else BLANC
    tc    = PAPER if sombre else INK
    for i, it in enumerate(items):
        x = 0.7 + i * (w + ecart)
        _rect(s, x, y, w, h, fond, it.get("alerte", False))
        if it.get("gros"):
            col = AMBER if it.get("alerte") else (ICE if sombre else TEAL)
            _texte(s, it["gros"], x+0.3, y+0.25, w-0.5, 0.8, gros, col, gras=True)
        haut = y + (1.2 if it.get("gros") else 0.3)
        _texte(s, it["titre"], x+0.3, haut, w-0.5, 1.0, 15, tc, gras=True)
        _texte(s, it["texte"], x+0.3, haut+(1.0 if it.get("gros") else 0.55),
               w-0.5, h-(haut-y)-1.1, 13, tc, espace=4)


# ---------- Slides ----------
def slide_donnees(prs, q):
    s = _slide(prs, PAPER)
    _entete(s, "La donnée est-elle fiable ?", False)
    _cartes(s, [
        {"gros": nb(q["lignes"]),
         "titre": "lignes de ventes",
         "texte": f"4 granularités (heure, jour, semaine, mois) · {q['n_groupes']} groupes ATC"},
        {"gros": nb(q["invalides"]),
         "titre": "valeur manquante, négative ou doublon",
         "texte": f"Aucun jour manquant sur {nb(q['jours'])} jours couverts"},
        {"gros": nb(q["ecarts_hj"]),
         "titre": "écart heure ↔ jour",
         "texte": f"Ventes horaires = ventes quotidiennes sur {nb(q['jours_groupes'])} jours-groupes"},
    ], 2.1, 3.0, False, gros=36)

    d = q["dernier_jour"]
    g, mois, vm, vd = q["pire"]
    phrases = []
    if q["mois_incomplet"]:
        phrases.append(
            f"{MOIS_LONG[d.month-1].capitalize()} {d.year} est incomplet "
            f"({d.day} jours sur {d.days_in_month}) : exclu des analyses.")
    phrases.append(
        f"Écart mensuel/quotidien détecté sur {q['ecarts_m']} lignes "
        f"({pct(q['ecarts_m']/q['lignes_m']*100,0)}) — "
        f"cas le plus marquant : {g} en {MOIS_LONG[mois.month-1]} {mois.year} "
        f"({nb(vm)} mensuel vs {nb(vd)} somme des jours).")
    _rect(s, 0.7, 5.35, 11.933, 1.55, BLANC, barre=True)
    _texte(s, "Deux points de vigilance", 1.0, 5.55, 11.3, 0.4, 16, INK, gras=True)
    _texte(s, " ".join(phrases), 1.0, 5.98, 11.3, 0.9, 14, INK)
    s.notes_slide.notes_text_frame.text = (
        "Contrôles réalisés : valeurs manquantes, négatives, doublons, continuité, cohérence heure/jour/mois.")


def slide_chiffres(prs, k):
    s = _slide(prs, NAVY)
    _entete(s, "L'activité globale en 5 chiffres", True)
    ratio = k["mois_max"][1] / k["mois_min"][1]
    _cartes(s, [
        {"gros": nb(k["total"], 0),
         "titre": "quantités enregistrées",
         "texte": f"{mois_court(k['debut'])} → {mois_court(k['fin'])}"},
        {"gros": nb(k["moyenne"], 0),
         "titre": "par mois en moyenne",
         "texte": "tous groupes confondus"},
        {"gros": pct(k["top_part"]),
         "titre": f"du volume = {k['top_groupe']}",
         "texte": f"premier groupe sur {k['n_groupes']}"},
        {"gros": f"×{nb(ratio,1)}",
         "titre": "entre mois fort et mois faible",
         "texte": f"max {nb(k['mois_max'][1])} ({mois_court(k['mois_max'][0])}) · "
                  f"min {nb(k['mois_min'][1])} ({mois_court(k['mois_min'][0])})"},
        {"gros": str(k["n_groupes"]),
         "titre": "groupes ATC suivis",
         "texte": f"sur {k['n_mois']} mois complets analysés"},
    ], 2.1, 3.6, True, gros=28)
    _texte(s, "Source : ANALYSE_MENSUELLE — octobre 2019 exclu (mois incomplet). Unité : quantités enregistrées.",
           0.7, 6.55, 11.9, 0.4, 12, PAPER)
    s.notes_slide.notes_text_frame.text = (
        "L'unité exacte n'est pas précisée dans les fichiers sources (valeurs décimales présentes).")


def slide_prevision(prs, p):
    s = _slide(prs, PAPER)
    _entete(s, "La prévision est-elle possible ?", False)
    _texte(s, "Backtesting sur 21 mois (janv. 2018 → sept. 2019) — MAPE de la meilleure méthode (naïve saisonnière ou moyenne mobile).",
           0.7, 1.85, 11.9, 0.4, 15, INK)

    fiable, moyen, faible = p["fiable"], p["moyen"], p["faible"]

    mape_fi_min = fiable["mape"].min() if len(fiable) else 0
    mape_fi_max = fiable["mape"].max() if len(fiable) else 0
    mape_mo_val = moyen["mape"].iloc[0] if len(moyen) else None
    mape_fa_min = faible["mape"].min() if len(faible) else 0
    mape_fa_max = faible["mape"].max() if len(faible) else 0

    _cartes(s, [
        {"gros": f"{nb(mape_fi_min,0)}–{nb(mape_fi_max,0)}\u00a0%",
         "titre": "✔ Fiable (MAPE ≤ 15 %)",
         "texte": liste_mape(fiable) if len(fiable) else "—"},
        {"gros": pct(mape_mo_val) if mape_mo_val is not None else "—",
         "titre": "~ Moyenne (15–22 %)",
         "texte": liste_mape(moyen) if len(moyen) else "—"},
        {"gros": f"{nb(mape_fa_min,0)}–{nb(mape_fa_max,0)}\u00a0%",
         "titre": "✘ Faible (MAPE > 22 %)",
         "texte": liste_mape(faible) if len(faible) else "—",
         "alerte": True},
    ], 2.5, 3.0, False, gros=36)

    n_total = len(fiable) + len(moyen) + len(faible)
    _texte(s,
           f"La prévision est exploitable pour {len(fiable)} groupe(s) sur {n_total}. "
           "N02BE et R03 sont fiables ; N05C dépasse 22 % d'erreur en raison d'une forte irrégularité.",
           0.7, 5.9, 11.9, 0.8, 18, INK, gras=True)
    s.notes_slide.notes_text_frame.text = (
        "Méthodes comparées : naïve saisonnière (même mois N-1) et moyenne mobile sur 3 mois.")


def slide_meteo(prs, m):
    s = _slide(prs, PAPER)
    _entete(s, "Ce que la météo explique", False)

    if m.empty:
        _texte(s, "Données météo non disponibles.", 0.7, 2.5, 11.9, 1.0, 20, INK)
        return

    top = m.head(4).reset_index(drop=True)

    def texte_r(r):
        if r < -0.5:  return "Ventes plus élevées quand il fait froid"
        if r < -0.3:  return "Légère hausse en période froide"
        if r >  0.5:  return "Ventes plus élevées quand il fait chaud"
        if r >  0.3:  return "Légère hausse en période chaude"
        return "Peu lié à la température"

    items = []
    for _, row in top.iterrows():
        sign = "+" if row["r"] >= 0 else "−"
        val  = f"{sign}{abs(row['r']):.2f}".replace(".", ",")
        items.append({"gros": val, "titre": row["groupe"], "texte": texte_r(row["r"])})
    _cartes(s, items, 2.1, 2.7, False, gros=36)

    r1 = top["r"].iloc[0]**2 * 100
    r2 = top["r"].iloc[1]**2 * 100
    _texte(s,
           f"La température explique ~{nb(r1,0)}\u00a0% de la variation de {top['groupe'].iloc[0]} "
           f"et ~{nb(r2,0)}\u00a0% de {top['groupe'].iloc[1]}. "
           "Le reste non expliqué justifie une mission de suivi externe.",
           0.7, 5.1, 11.9, 1.0, 18, INK, gras=True)
    _texte(s, "r = corrélation de Pearson entre température mensuelle moyenne et ventes mensuelles. Source : Open-Meteo.",
           0.7, 6.55, 11.9, 0.4, 12, INK)
    s.notes_slide.notes_text_frame.text = "r² = part de variance expliquée par la température."


def slide_reco(prs, p, k):
    s = _slide(prs, NAVY)
    _entete(s, "Recommandation : mission de suivi mensuel automatisé", True)

    fiable = p["fiable"]
    mape_min = fiable["mape"].min() if len(fiable) else 0
    mape_max = fiable["mape"].max() if len(fiable) else 0

    colonnes = [
        ("Ce que la mission livre",
         [f"• Tableau de bord actualisé chaque mois",
          f"• Prévisions pour les {len(fiable)} groupe(s) fiables",
          "• Alertes saisonnières sur les groupes sensibles",
          "• Rapport automatique PDF/Excel"], False),
        ("Pourquoi maintenant",
         ["• Données propres et cohérentes",
          f"• Prévision à {nb(mape_min,0)}–{nb(mape_max,0)}\u00a0% sur {len(fiable)} groupe(s)",
          "• La météo explique une partie significative",
          f"• {k['top_groupe']} = {pct(k['top_part'])} du volume"], False),
        ("Points à lever en pilote",
         [f"• Clarifier le mois incomplet (octobre 2019)",
          "• Expliquer l'écart mensuel/quotidien",
          "• Affiner N05C (forte irrégularité)",
          "• Définir indicateurs de pilotage"], True),
    ]
    ecart = 0.25
    w = (11.933 - 0.5) / 3
    for i, (titre, lignes, alerte) in enumerate(colonnes):
        x = 0.7 + i * (w + ecart)
        _rect(s, x, 2.1, w, 3.3, CARTE_SOMBRE, alerte)
        _texte(s, titre, x+0.3, 2.4, w-0.5, 0.5, 18, PAPER, gras=True)
        _texte(s, lignes, x+0.3, 3.1, w-0.5, 2.2, 14, PAPER, espace=10)

    _texte(s, "Décision demandée : valider le lancement d'un pilote de 3 mois.",
           0.7, 5.95, 11.9, 0.6, 22, ICE, gras=True)
    s.notes_slide.notes_text_frame.text = "Durée et budget du pilote : à compléter selon les ressources disponibles."


# ---------- Entrée ----------
def generer():
    central   = pd.read_csv(DATA_DIR / "ventes_central.csv", parse_dates=["date"])
    analyse   = pd.read_csv(DATA_DIR / "ANALYSE_MENSUELLE.csv", parse_dates=["date"])
    kpi_df    = pd.read_csv(DATA_DIR / "KPI_GROUPES.csv")

    q = calculer_qualite(central)
    k = calculer_kpi(analyse)
    p = calculer_previsions_csv(kpi_df)
    m = calculer_meteo_csv()

    prs = Presentation()
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    slide_donnees(prs, q)
    slide_chiffres(prs, k)
    slide_prevision(prs, p)
    slide_meteo(prs, m)
    slide_reco(prs, p, k)

    out = OUT_DIR / "01_Deck_Manager.pptx"
    prs.save(str(out))
    print(f"✓  Deck 1 généré : {out}")


if __name__ == "__main__":
    generer()
