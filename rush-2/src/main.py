
import pandas as pd
from pathlib import Path
from dimensions.dim_date import create_dim_date
from dimensions.dim_groupe_atc import create_dim_groupe_atc
from dimensions.dim_granularite import create_dim_granularite 
from fact_table.FACT_VENTES import create_fact_ventes
from analysis.kpi_ventes import create_monthly_analysis
from analysis.graphiques import ajouter_graphique_evolution_excel
from analysis.graphiques import ajouter_graphique_classement_atc_excel
from analysis.kpi_ventes import creer_analyse_saisonnalite
from analysis.graphiques import creer_graphique_saisonnalite
from analysis.graphiques import ajouter_graphique_saisonnalite_excel
from analysis.graphiques import ajouter_graphique_meteo_excel
from analysis.graphiques import ajouter_feuille_previsions_excel
# Chemin vers le dossier contenant les fichiers CSV
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data" 

# Chargement des fichiers
daily = pd.read_csv(DATA_DIR / "Pharma_Ventes_Daily.csv")
hourly = pd.read_csv(DATA_DIR / "Pharma_Ventes_Hourly.csv")
weekly = pd.read_csv(DATA_DIR / "Pharma_Ventes_Weekly.csv")
monthly = pd.read_csv(DATA_DIR / "Pharma_Ventes_Monthly.csv")
# Vérification du chargement
print("Fichiers chargés avec succès !")

print("Daily :", daily.shape)
print("Hourly :", hourly.shape)
print("Weekly :", weekly.shape)
print("Monthly :", monthly.shape)

print("DAILY")
print(daily.dtypes)

print("\nHOURLY")
print(hourly.dtypes)

print("\nWEEKLY")
print(weekly.dtypes)

print("\nMONTHLY")
print(monthly.dtypes)

datasets = {
    "Daily": daily,
    "Hourly": hourly,
    "Weekly": weekly,
    "Monthly": monthly
}

for name, df in datasets.items():
    print(f"\n--- {name} ---")
    print("Valeurs manquantes :")
    print(df.isnull().sum())

for name, df in datasets.items():
    print(f"\n--- {name} ---")
    print("Premières lignes :")
    print(df.head())

    print("Dernières lignes :")
    print(df.tail())

# ==========================================
# ANALYSE DE LA QUALITE DES DONNEES
# ==========================================

datasets = {
    "DAILY": daily,
    "HOURLY": hourly,
    "WEEKLY": weekly,
    "MONTHLY": monthly
}

for name, df in datasets.items():

    print(f"\n{'=' * 50}")
    print(f"CONTROLE : {name}")
    print(f"{'=' * 50}")

    # Nombre de doublons dans les dates
    print("Dates dupliquées :", df["datum"].duplicated().sum())

    # Vérification des dates extrêmes
    print("Première date :", df["datum"].iloc[0])
    print("Dernière date :", df["datum"].iloc[-1])

    # Colonnes de ventes
    sales_columns = [
        "M01AB", "M01AE", "N02BA", "N02BE",
        "N05B", "N05C", "R03", "R06"
    ]

    # Vérification des ventes négatives
    negative_values = (df[sales_columns] < 0).sum().sum()
    print("Valeurs négatives :", negative_values)

    # Statistiques descriptives
    print("\nStatistiques descriptives :")
    print(df[sales_columns].describe())

# Contrôle particulier de la colonne Hour du Daily
print("\nValeurs distinctes de Hour dans DAILY :")
print(sorted(daily["Hour"].unique()))

# ==========================================
# INVESTIGATION DES ANOMALIES
# ==========================================

print("\n--- DISTRIBUTION DE HOUR DANS DAILY ---")
print(daily["Hour"].value_counts().sort_index())

print("\n--- REPARTITION DE HOUR PAR DATE ---")
print(
    daily.groupby("Hour")["datum"]
    .agg(["count", "min", "max"])
)

# ==========================================
# CONVERSION DES DATES
# ==========================================

daily["date"] = pd.to_datetime(
    daily["datum"], format="%m/%d/%Y", errors="coerce"
)

hourly["date"] = pd.to_datetime(
    hourly["datum"], format="%m/%d/%Y %H:%M", errors="coerce"
)

weekly["date"] = pd.to_datetime(
    weekly["datum"], format="%m/%d/%Y", errors="coerce"
)

monthly["date"] = pd.to_datetime(
    monthly["datum"], format="%Y-%m-%d", errors="coerce"
)

# ==========================================
# VERIFICATION DES DATES
# ==========================================

datasets = {
    "DAILY": daily,
    "HOURLY": hourly,
    "WEEKLY": weekly,
    "MONTHLY": monthly
}

for name, df in datasets.items():

    print(f"\n--- VERIFICATION DATE : {name} ---")

    print("Dates non converties :", df["date"].isna().sum())
    print("Dates dupliquées :", df["date"].duplicated().sum())

    print("Première date :", df["date"].min())
    print("Dernière date :", df["date"].max())

# ==========================================
# VERIFICATION YEAR, MONTH ET WEEKDAY
# ==========================================

print("\n--- COHERENCE DES COLONNES DAILY ---")

print(
    "Année incorrecte :",
    (daily["Year"] != daily["date"].dt.year).sum()
)

print(
    "Mois incorrect :",
    (daily["Month"] != daily["date"].dt.month).sum()
)

print(
    "Jour de semaine incorrect :",
    (
        daily["Weekday Name"]
        != daily["date"].dt.day_name()
    ).sum()
)

# ==========================================
# CONTROLE DE LA CONTINUITE DES PERIODES
# ==========================================

def check_date_gaps(df, name, frequency):

    dates = df["date"].sort_values()

    if frequency == "daily":
        expected = pd.date_range(
            start=dates.min(),
            end=dates.max(),
            freq="D"
        )

    elif frequency == "weekly":
        expected = pd.date_range(
            start=dates.min(),
            end=dates.max(),
            freq="7D"
        )

    elif frequency == "monthly":
        expected = pd.date_range(
            start=dates.min(),
            end=dates.max(),
            freq="ME"
        )

    elif frequency == "hourly":
        expected = pd.date_range(
            start=dates.min(),
            end=dates.max(),
            freq="h"
        )

    missing_dates = expected.difference(dates)

    print(f"\n--- CONTINUITE : {name} ---")
    print("Nombre de périodes attendues :", len(expected))
    print("Nombre de périodes présentes :", dates.nunique())
    print("Périodes manquantes :", len(missing_dates))

    if len(missing_dates) > 0:
        print("Exemples de périodes manquantes :")
        print(missing_dates[:15])


check_date_gaps(daily, "DAILY", "daily")
check_date_gaps(hourly, "HOURLY", "hourly")
check_date_gaps(weekly, "WEEKLY", "weekly")
check_date_gaps(monthly, "MONTHLY", "monthly")


# ==========================================
# CONTROLE DES VALEURS NEGATIVES
# ==========================================

sales_columns = [
    "M01AB", "M01AE", "N02BA", "N02BE",
    "N05B", "N05C", "R03", "R06"
]

for name, df in datasets.items():

    print(f"\n--- VALEURS NEGATIVES : {name} ---")

    print((df[sales_columns] < 0).sum())


# ==========================================
# CONTROLE DE LA COLONNE HOUR
# ==========================================

print("\n--- DISTRIBUTION HOUR DAILY ---")
print(daily["Hour"].value_counts().sort_index())

print("\n--- VALEURS HOUR PAR DATE ---")
print(
    daily.groupby("Hour")["date"]
    .agg(["count", "min", "max"])
)

# ==========================================
# COMPARAISON DAILY ET HOURLY
# ==========================================

sales_columns = [
    "M01AB", "M01AE", "N02BA", "N02BE",
    "N05B", "N05C", "R03", "R06"
]

# Extraire uniquement la date du fichier Hourly
hourly["day"] = hourly["date"].dt.normalize()

# Additionner les ventes horaires par jour
hourly_daily = (
    hourly.groupby("day")[sales_columns]
    .sum()
    .reset_index()
)

# Préparer les ventes Daily
daily_compare = daily[["date"] + sales_columns].copy()

# Comparer les deux fichiers
comparison = daily_compare.merge(
    hourly_daily,
    left_on="date",
    right_on="day",
    how="outer",
    suffixes=("_daily", "_hourly"),
    indicator=True
)

print("\n--- COMPARAISON DAILY / HOURLY ---")

print("Jours présents dans les deux fichiers :",
      (comparison["_merge"] == "both").sum())

print("Jours uniquement dans Daily :",
      (comparison["_merge"] == "left_only").sum())

print("Jours uniquement dans Hourly :",
      (comparison["_merge"] == "right_only").sum())

# Calcul des différences par groupe ATC
for col in sales_columns:

    difference = (
        comparison[f"{col}_daily"]
        - comparison[f"{col}_hourly"]
    ).abs()

    print(
        f"{col} : différences supérieures à 0.001 =",
        (difference > 0.001).sum()
    )


# ==========================================
# CONSTRUCTION DU DATASET CENTRAL
# ==========================================

sales_columns = [
    "M01AB", "M01AE", "N02BA", "N02BE",
    "N05B", "N05C", "R03", "R06"
]

def transform_to_long(df, granularity):

    result = df.melt(
        id_vars=["date"],
        value_vars=sales_columns,
        var_name="groupe_atc",
        value_name="quantite"
    )

    result["granularite"] = granularity

    return result


# Transformation de chaque fichier séparément
daily_long = transform_to_long(daily, "Daily")
hourly_long = transform_to_long(hourly, "Hourly")
weekly_long = transform_to_long(weekly, "Weekly")
monthly_long = transform_to_long(monthly, "Monthly")


# Fusion des quatre tables
central_dataset = pd.concat(
    [
        daily_long,
        hourly_long,
        weekly_long,
        monthly_long
    ],
    ignore_index=True
)

# Organisation des colonnes
central_dataset = central_dataset[
    ["date", "granularite", "groupe_atc", "quantite"]
]

# Tri des données
central_dataset = central_dataset.sort_values(
    ["date", "granularite", "groupe_atc"]
).reset_index(drop=True)


print("\n--- DATASET CENTRAL ---")
print(central_dataset.head(15))
print("\nDimensions :", central_dataset.shape)
print("\nRépartition par granularité :")
print(central_dataset["granularite"].value_counts())

# ==========================================
# VALIDATION DU DATASET CENTRAL
# ==========================================

print("\n--- VALIDATION DATASET CENTRAL ---")

print("Dimensions :", central_dataset.shape)

print("\nValeurs manquantes :")
print(central_dataset.isnull().sum())

print("\nNombre de groupes ATC :")
print(central_dataset["groupe_atc"].nunique())

print("\nGroupes ATC disponibles :")
print(central_dataset["groupe_atc"].unique())

print("\nGranularités disponibles :")
print(central_dataset["granularite"].unique())



dim_date = create_dim_date(central_dataset)
dim_groupe_atc = create_dim_groupe_atc(central_dataset)
dim_granularite = create_dim_granularite(central_dataset)


print("\n===== DIM_DATE =====")
print(dim_date.head())
print("Dimensions :", dim_date.shape)
print("Type :", type(dim_date))

print("\n--- CONTROLES DIM_DATE ---")

print("Clés dupliquées :",
      dim_date["date_key"].duplicated().sum())

print("Dates dupliquées :",
      dim_date["date"].duplicated().sum())

print("Valeurs manquantes :",
      dim_date.isnull().sum().sum())


print("\n===== DIM_GROUPE_ATC =====")
print(dim_groupe_atc.to_string(index=False))

print("\nDimensions :", dim_groupe_atc.shape)
print("Codes ATC uniques :", dim_groupe_atc["code_atc"].nunique())
print(
    "Clés primaires dupliquées :",
    dim_groupe_atc["id_groupe_atc"].duplicated().sum()
)
print(
    "Descriptions manquantes :",
    dim_groupe_atc["description"].isna().sum()
)


print(dim_granularite)
print("Dimensions :", dim_granularite.shape)


fact_ventes = create_fact_ventes(
    central_dataset,
    dim_date,
    dim_groupe_atc,
    dim_granularite
)

print("\n--- VALIDATION DU MODELE ---")

# Vérification des clés de groupe
print(
    "Groupes ATC inconnus :",
    (~fact_ventes["id_groupe_atc"].isin(
        dim_groupe_atc["id_groupe_atc"]
    )).sum()
)

# Vérification des granularités
print(
    "Granularités inconnues :",
    (~fact_ventes["id_granularite"].isin(
        dim_granularite["id_granularite"]
    )).sum()
)

# Répartition des lignes par granularité
print("\nNombre de lignes par granularité :")
print(
    fact_ventes["id_granularite"].value_counts().sort_index()
)

# Vérification des quantités négatives
print(
    "\nQuantités négatives :",
    (fact_ventes["quantite"] < 0).sum()
)

# ==========================================
# CREATION DE FACT_VENTES
# ==========================================

fact_ventes = create_fact_ventes(
    central_dataset,
    dim_date,
    dim_groupe_atc,
    dim_granularite
)

print("\n--- FACT_VENTES ---")
print(fact_ventes.head(10))

print("\nDimensions :", fact_ventes.shape)

print("\nValeurs manquantes :")
print(fact_ventes.isna().sum())

print("\nNombre de doublons :", fact_ventes.duplicated().sum())



# ==========================================
# ANALYSE MENSUELLE ET KPI
# ==========================================

analyse_mensuelle, kpi_groupes = create_monthly_analysis(
    fact_ventes,
    dim_date,
    dim_groupe_atc,
    dim_granularite
)

print("\n--- ANALYSE MENSUELLE ---")
print(analyse_mensuelle.head(10))

print("\nDimensions :", analyse_mensuelle.shape)

print("\n--- KPI PAR GROUPE ATC ---")
print(kpi_groupes)

print("\nDimensions :", kpi_groupes.shape)

# ==========================================
# EXPORT DES DONNEES CSV ET EXCEL
# ==========================================

from pathlib import Path
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Chemins du projet
BASE_DIR = Path(__file__).resolve().parent.parent

PROCESSED_DIR = BASE_DIR / "data" / "processed"
EXCEL_DIR = BASE_DIR / "excel"

# Création des dossiers s'ils n'existent pas
PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
EXCEL_DIR.mkdir(parents=True, exist_ok=True)

# ------------------------------------------
# 1. EXPORT DES TABLES EN CSV
# ------------------------------------------

tables = {
    "ventes_central": central_dataset,
    "DIM_DATE": dim_date,
    "DIM_GROUPE_ATC": dim_groupe_atc,
    "DIM_GRANULARITE": dim_granularite,
    "FACT_VENTES": fact_ventes,
    "ANALYSE_MENSUELLE": analyse_mensuelle,
    "KPI_GROUPES": kpi_groupes
}

for nom, dataframe in tables.items():
    chemin = PROCESSED_DIR / f"{nom}.csv"
    dataframe.to_csv(chemin, index=False, encoding="utf-8-sig")
    print(f"Fichier CSV généré : {chemin}")

# ------------------------------------------
# 2. EXPORT DES TABLES DANS UN SEUL EXCEL
# ------------------------------------------

excel_path = EXCEL_DIR / "Modele_Decisionnel_Pharma.xlsx"

with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:

    central_dataset.to_excel(
        writer, sheet_name="VENTES_CENTRAL", index=False
    )

    dim_date.to_excel(
        writer, sheet_name="DIM_DATE", index=False
    )

    dim_groupe_atc.to_excel(
        writer, sheet_name="DIM_GROUPE_ATC", index=False
    )

    dim_granularite.to_excel(
        writer, sheet_name="DIM_GRANULARITE", index=False
    )

    fact_ventes.to_excel(
        writer, sheet_name="FACT_VENTES", index=False
    )
    analyse_mensuelle.to_excel(
    writer, sheet_name="ANALYSE_MENSUELLE", index=False
    )

    kpi_groupes.to_excel(
    writer, sheet_name="KPI_GROUPES", index=False

    
    )
    

    # Mise en forme des feuilles
    for sheet_name, worksheet in writer.sheets.items():

        # En-têtes
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="1F4E78"
            )
            cell.alignment = Alignment(horizontal="center")

        # Filtre et ligne d'en-tête figée
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.freeze_panes = "A2"

        # Ajustement des colonnes
        for column in worksheet.columns:
            max_length = max(
                len(str(cell.value)) if cell.value is not None else 0
                for cell in column
            )

            column_letter = get_column_letter(column[0].column)

            worksheet.column_dimensions[column_letter].width = min(
                max_length + 3, 45
            )

print("\n==========================================")
print("EXPORT TERMINE AVEC SUCCES")
print("==========================================")
print("Classeur Excel :", excel_path)
print("Dossier CSV :", PROCESSED_DIR)
from openpyxl import load_workbook

from openpyxl import load_workbook

# ==========================================
# VERIFICATION DU DASHBOARD
# ==========================================

wb = load_workbook(excel_path, data_only=False)

print("\n===== FEUILLES DISPONIBLES =====")
print(wb.sheetnames)

if "DASHBOARD_VENTES" in wb.sheetnames:

    ws = wb["DASHBOARD_VENTES"]

    print("\n===== CONTENU DASHBOARD =====")

    for ligne in range(1, 90):

        valeurs = [
            ws.cell(row=ligne, column=col).value
            for col in range(1, 6)
        ]

        if any(v is not None for v in valeurs):
            print(ligne, valeurs)

    print("\nNombre de graphiques :", len(ws._charts))

else:
    print("\nDASHBOARD_VENTES n'existe pas.")

wb.close()


# ==========================================
# VERIFICATION DES DONNEES TECHNIQUES
# ==========================================

wb = load_workbook(excel_path, data_only=False)

if "DONNEES_GRAPHIQUE" in wb.sheetnames:

    ws_data = wb["DONNEES_GRAPHIQUE"]

    print("\n===== DONNEES GRAPHIQUE =====")
    print("Dimensions :", ws_data.max_row, ws_data.max_column)

    for ligne in range(1, 6):
        print([
            ws_data.cell(row=ligne, column=col).value
            for col in range(1, 13)
        ])

else:
    print("\nDONNEES_GRAPHIQUE n'existe pas.")

wb.close()
import os
def finaliser_avec_excel(excel_path):
    """
    Ouvre le classeur dans Excel, force le calcul complet puis sauvegarde,
    pour que le graphique soit relié correctement aux cellules.
    """
    try:
        import xlwings as xw
    except ImportError:
        print("xlwings n'est pas installé : pip install xlwings")
        return

    chemin = os.path.abspath(str(excel_path))

    app = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.api.Calculation = -4105  # calcul automatique
        wb = app.books.open(chemin)
        app.api.CalculateFull()
        wb.save()
        wb.close()
        print("Classeur recalculé et sauvegardé par Excel.")
    except Exception as erreur:
        print("Finalisation Excel impossible :", erreur)
        print("Ferme le fichier dans Excel et relance le programme.")
    finally:
        if app is not None:
            app.quit()


ajouter_graphique_evolution_excel(
    excel_path,
    analyse_mensuelle
)

ajouter_graphique_classement_atc_excel(
    excel_path,
    analyse_mensuelle
)
analyse_saisonnalite = creer_analyse_saisonnalite(
    analyse_mensuelle
)

print("\n--- ANALYSE DE SAISONNALITÉ ---")
print(analyse_saisonnalite.to_string(index=False))

creer_graphique_saisonnalite(analyse_saisonnalite)
ajouter_graphique_saisonnalite_excel(excel_path, analyse_saisonnalite)

# ==========================================
# ANALYSE METEO
# ==========================================

from pathlib import Path as _Path
import pandas as _pd

_external = _Path(__file__).resolve().parent.parent / "data" / "external"
_meteo_brute = _pd.read_csv(_external / "meteo.csv.csv", skiprows=3)
_meteo_brute["time"] = _pd.to_datetime(_meteo_brute["time"])
_meteo_brute.rename(columns={"temperature_2m (\u00b0C)": "temperature"}, inplace=True)

_meteo_mensuelle = (
    _meteo_brute.groupby(_meteo_brute["time"].dt.to_period("M"))
    .agg(temperature_moyenne=("temperature", "mean"),
         temperature_minimale=("temperature", "min"),
         temperature_maximale=("temperature", "max"),
         nombre_observations=("temperature", "count"))
    .reset_index()
)
_meteo_mensuelle["date"] = _meteo_mensuelle["time"].dt.to_timestamp()
_meteo_mensuelle["observations_attendues"] = _meteo_mensuelle["date"].dt.days_in_month * 24
_meteo_mensuelle["mois_complet"] = _meteo_mensuelle["nombre_observations"] == _meteo_mensuelle["observations_attendues"]
_meteo_mensuelle["periode_mois"] = _meteo_mensuelle["date"].dt.to_period("M")
_meteo_mensuelle.drop(columns="time", inplace=True)

_am = analyse_mensuelle.copy()
_am["date"] = _pd.to_datetime(_am["date"].astype(str))
_am["periode_mois"] = _am["date"].dt.to_period("M")

_meteo_ok = _meteo_mensuelle[_meteo_mensuelle["mois_complet"]][
    ["periode_mois", "temperature_moyenne", "temperature_minimale", "temperature_maximale"]
]

ventes_meteo = _am.merge(_meteo_ok, on="periode_mois", how="inner")

print("\n--- VENTES + METEO ---")
print(ventes_meteo[["date", "code_atc", "quantite", "temperature_moyenne"]].head(8))
print("Dimensions :", ventes_meteo.shape)

ajouter_graphique_meteo_excel(excel_path, ventes_meteo)

# ==========================================
# PREVISIONS
# ==========================================

import numpy as _np

_resultats_prevision = []
_DATE_TEST = pd.Timestamp("2019-09-30")

for _code, _groupe in analyse_mensuelle.groupby("code_atc"):
    _groupe = _groupe.sort_values("date").copy()
    _groupe["date"] = pd.to_datetime(_groupe["date"].astype(str))
    _entrainement = _groupe[_groupe["date"] < _DATE_TEST]
    _reel = _groupe.loc[_groupe["date"] == _DATE_TEST, "quantite"].iloc[0]
    _naive = _groupe.loc[_groupe["date"] == pd.Timestamp("2018-09-30"), "quantite"].iloc[0]
    _mobile = _entrainement.tail(3)["quantite"].mean()
    _resultats_prevision.append({
        "code_atc": _code,
        "valeur_reelle": _reel,
        "prevision_naive_saisonniere": _naive,
        "prevision_moyenne_mobile": _mobile
    })

comparaison_previsions = pd.DataFrame(_resultats_prevision)

_resultats_bt = []
for _code, _groupe in analyse_mensuelle.groupby("code_atc"):
    _groupe = _groupe.sort_values("date").copy()
    _groupe["date"] = pd.to_datetime(_groupe["date"].astype(str))
    for _date in _groupe.loc[(_groupe["date"] >= pd.Timestamp("2018-01-31")) & (_groupe["date"] <= _DATE_TEST), "date"]:
        _hist = _groupe[_groupe["date"] < _date]
        _reel = _groupe.loc[_groupe["date"] == _date, "quantite"].iloc[0]
        _naive_val = _groupe.loc[_groupe["date"] == _date - pd.DateOffset(years=1), "quantite"]
        if _naive_val.empty:
            continue
        _resultats_bt.append({
            "code_atc": _code,
            "methode": "Naive saisonniere",
            "MAE": abs(_reel - _naive_val.iloc[0]),
            "RMSE": _np.sqrt((_reel - _naive_val.iloc[0])**2),
            "MAPE (%)": abs(_reel - _naive_val.iloc[0]) / abs(_reel) * 100
        })
        _mobile_val = _hist.tail(3)["quantite"].mean()
        _resultats_bt.append({
            "code_atc": _code,
            "methode": "Moyenne mobile",
            "MAE": abs(_reel - _mobile_val),
            "RMSE": _np.sqrt((_reel - _mobile_val)**2),
            "MAPE (%)": abs(_reel - _mobile_val) / abs(_reel) * 100
        })

evaluation_backtesting = (
    pd.DataFrame(_resultats_bt)
    .groupby(["code_atc", "methode"])[["MAE", "RMSE", "MAPE (%)"]]
    .mean()
    .reset_index()
)

print("\n--- EVALUATION BACKTESTING ---")
print(evaluation_backtesting.round(2).to_string(index=False))

ajouter_feuille_previsions_excel(excel_path, comparaison_previsions, evaluation_backtesting)
finaliser_avec_excel(excel_path)