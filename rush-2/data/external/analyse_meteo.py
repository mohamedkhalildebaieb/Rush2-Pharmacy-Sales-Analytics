import pandas as pd
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent

# 1. Chargement des données météorologiques
METEO_BRUTE = pd.read_csv(
    Path(__file__).resolve().parent / "meteo.csv.csv",
    skiprows=3
)

print("\n=== APERÇU DES DONNÉES MÉTÉO ===")
print(METEO_BRUTE.head())
print("\n=== DIMENSIONS ===")
print(METEO_BRUTE.shape)
print("\n=== TYPES DES COLONNES ===")
print(METEO_BRUTE.dtypes)
print("\n=== VALEURS MANQUANTES ===")
print(METEO_BRUTE.isna().sum())

# 2. Conversion et agrégation mensuelle
METEO_BRUTE["time"] = pd.to_datetime(METEO_BRUTE["time"])
METEO_BRUTE.rename(columns={"temperature_2m (°C)": "temperature"}, inplace=True)

meteo_mensuelle = (
    METEO_BRUTE.groupby(METEO_BRUTE["time"].dt.to_period("M"))
    .agg(temp_moyenne=("temperature", "mean"),
         temp_min=("temperature", "min"),
         temp_max=("temperature", "max"))
    .reset_index()
)
meteo_mensuelle["date"] = meteo_mensuelle["time"].dt.to_timestamp().dt.strftime("%Y-%m-%d")
meteo_mensuelle.drop(columns="time", inplace=True)

print("\n=== MÉTÉO MENSUELLE ===")
print(meteo_mensuelle.head(12))

# 3. Chargement de l'analyse mensuelle
analyse_mensuelle = pd.read_csv(BASE_DIR / "processed" / "ANALYSE_MENSUELLE.csv")
analyse_mensuelle["date"] = pd.to_datetime(analyse_mensuelle["date"])
analyse_mensuelle["periode_mois"] = analyse_mensuelle["date"].dt.to_period("M")

# 4. Clé commune sur meteo_mensuelle
meteo_mensuelle["date"] = pd.to_datetime(meteo_mensuelle["date"])
meteo_mensuelle["periode_mois"] = meteo_mensuelle["date"].dt.to_period("M")

# 5. Fusion sur la clé YYYY-MM
analyse_meteo = analyse_mensuelle.merge(
    meteo_mensuelle[["periode_mois", "temp_moyenne", "temp_min", "temp_max"]],
    on="periode_mois",
    how="left"
)

print("\n=== ANALYSE MENSUELLE + MÉTÉO ===")
print(analyse_meteo[["date", "code_atc", "quantite", "temp_moyenne"]].head(16))
print("\nValeurs manquantes temp_moyenne :", analyse_meteo["temp_moyenne"].isna().sum())
print("Dimensions :", analyse_meteo.shape)

# 6. Corrélation température / ventes par groupe ATC
print("\n=== CORRÉLATION TEMPÉRATURE / VENTES ===")
for code, groupe in analyse_meteo.groupby("code_atc"):
    corr = groupe["quantite"].corr(groupe["temp_moyenne"])
    print(f"{code} : r = {corr:.3f}")


def nettoyer_donnees_meteo(METEO_BRUTE):

    # 1. Copier les données originales
    meteo = METEO_BRUTE.copy()

    # 2. Renommer les colonnes
    meteo = meteo.rename(columns={
        "time": "date",
        "temperature_2m (°C)": "temperature"
    })

    # 3. Convertir la date
    meteo["date"] = pd.to_datetime(meteo["date"])

    # 4. Convertir la température en numérique
    meteo["temperature"] = pd.to_numeric(
        meteo["temperature"],
        errors="coerce"
    )

    # 5. Trier chronologiquement
    meteo = meteo.sort_values("date").reset_index(drop=True)

    return meteo


# Application du nettoyage
METEO = nettoyer_donnees_meteo(METEO_BRUTE)

print("\n=== DONNEES METEO NETTOYEES ===")
print(METEO.head())

print("\n=== TYPES DES COLONNES ===")
print(METEO.dtypes)

print("\n=== DOUBLONS ===")
print(METEO.duplicated(subset=["date"]).sum())

print("\n=== STATISTIQUES DES TEMPERATURES ===")
print(METEO["temperature"].describe())

print("\n=== PERIODE COUVERTE ===")
print(METEO["date"].min())
print(METEO["date"].max())

# Vérification de la continuité horaire

date_debut = METEO["date"].min()
date_fin = METEO["date"].max()

# Création de toutes les heures attendues
heures_attendues = pd.date_range(
    start=date_debut,
    end=date_fin,
    freq="h"
)

# Identification des heures absentes
heures_existantes = pd.DatetimeIndex(METEO["date"])

heures_manquantes = heures_attendues.difference(
    heures_existantes
)

print("\n=== CONTROLE DE LA CONTINUITE HORAIRE ===")
print("Nombre d'heures attendues :", len(heures_attendues))
print("Nombre d'heures disponibles :", len(METEO))
print("Nombre d'heures manquantes :", len(heures_manquantes))

print("\n=== PREMIERES HEURES MANQUANTES ===")
print(heures_manquantes[:20])


def calculer_meteo_mensuelle(METEO):

    meteo_mensuelle = (
        METEO.set_index("date")
        .resample("MS")["temperature"]
        .agg(
            temperature_moyenne="mean",
            temperature_minimale="min",
            temperature_maximale="max",
            nombre_observations="count"
        )
        .reset_index()
    )

    return meteo_mensuelle


# Calcul des statistiques mensuelles
METEO_MENSUELLE = calculer_meteo_mensuelle(METEO)


print("\n=== METEO MENSUELLE ===")
print(METEO_MENSUELLE.head(10))

print("\n=== DIMENSIONS ===")
print(METEO_MENSUELLE.shape)

print("\n=== DERNIERS MOIS ===")
print(METEO_MENSUELLE.tail(5))


def verifier_mois_complets(METEO_MENSUELLE):

    meteo = METEO_MENSUELLE.copy()

    # Nombre de jours dans chaque mois
    jours_mois = meteo["date"].dt.days_in_month

    # Nombre d'heures attendues (données en GMT)
    meteo["observations_attendues"] = jours_mois * 24

    # Vérifier si le mois est complet
    meteo["mois_complet"] = (
        meteo["nombre_observations"]
        == meteo["observations_attendues"]
    )

    return meteo


METEO_MENSUELLE = verifier_mois_complets(METEO_MENSUELLE)


print("\n=== VERIFICATION DES MOIS INCOMPLETS ===")

print(
    METEO_MENSUELLE[
        METEO_MENSUELLE["mois_complet"] == False
    ][[
        "date",
        "nombre_observations",
        "observations_attendues",
        "mois_complet"
    ]]
)


def analyser_temperatures_mensuelles(METEO_MENSUELLE):

    # On conserve les mois complets pour cette analyse
    donnees = METEO_MENSUELLE[
        METEO_MENSUELLE["mois_complet"]
    ].copy()

    # Statistiques descriptives
    statistiques = donnees[
        [
            "temperature_moyenne",
            "temperature_minimale",
            "temperature_maximale"
        ]
    ].describe()

    # Mois le plus froid
    mois_plus_froid = donnees.loc[
        donnees["temperature_moyenne"].idxmin()
    ]

    # Mois le plus chaud
    mois_plus_chaud = donnees.loc[
        donnees["temperature_moyenne"].idxmax()
    ]

    print("\n=== STATISTIQUES DES TEMPERATURES MENSUELLES ===")
    print(statistiques)

    print("\n=== MOIS LE PLUS FROID ===")
    print(mois_plus_froid)

    print("\n=== MOIS LE PLUS CHAUD ===")
    print(mois_plus_chaud)

    return donnees


ANALYSE_METEO = analyser_temperatures_mensuelles(
    METEO_MENSUELLE
)

def analyser_temperatures_saisonnieres(ANALYSE_METEO):

    donnees = ANALYSE_METEO.copy()

    saisons = {
        12: "Hiver",
        1: "Hiver",
        2: "Hiver",
        3: "Printemps",
        4: "Printemps",
        5: "Printemps",
        6: "Été",
        7: "Été",
        8: "Été",
        9: "Automne",
        10: "Automne",
        11: "Automne"
    }

    donnees["mois_num"] = donnees["date"].dt.month

    donnees["saison"] = donnees["mois_num"].map(saisons)

    analyse_saisons = (
        donnees.groupby("saison")
        .agg(
            temperature_moyenne=("temperature_moyenne", "mean"),
            temperature_minimale=("temperature_minimale", "mean"),
            temperature_maximale=("temperature_maximale", "mean"),
            nombre_mois=("date", "count")
        )
        .reindex(["Hiver", "Printemps", "Été", "Automne"])
        .reset_index()
    )

    print("\n=== ANALYSE DES TEMPERATURES PAR SAISON ===")
    print(analyse_saisons)

    return analyse_saisons


ANALYSE_SAISONS = analyser_temperatures_saisonnieres(
    ANALYSE_METEO
)

def analyser_temperatures_saisonnieres(ANALYSE_METEO):

    donnees = ANALYSE_METEO.copy()

    saisons = {
        12: "Hiver",
        1: "Hiver",
        2: "Hiver",
        3: "Printemps",
        4: "Printemps",
        5: "Printemps",
        6: "Été",
        7: "Été",
        8: "Été",
        9: "Automne",
        10: "Automne",
        11: "Automne"
    }

    donnees["mois_num"] = donnees["date"].dt.month

    donnees["saison"] = donnees["mois_num"].map(saisons)

    analyse_saisons = (
        donnees.groupby("saison")
        .agg(
            temperature_moyenne=("temperature_moyenne", "mean"),
            temperature_minimale=("temperature_minimale", "mean"),
            temperature_maximale=("temperature_maximale", "mean"),
            nombre_mois=("date", "count")
        )
        .reindex(["Hiver", "Printemps", "Été", "Automne"])
        .reset_index()
    )

    print("\n=== ANALYSE DES TEMPERATURES PAR SAISON ===")
    print(analyse_saisons)

    return analyse_saisons


ANALYSE_SAISONS = analyser_temperatures_saisonnieres(
    ANALYSE_METEO
)

import matplotlib.pyplot as plt


def creer_graphique_evolution_meteo(ANALYSE_METEO):

    donnees = ANALYSE_METEO.sort_values("date")

    plt.figure(figsize=(15, 6))

    plt.plot(
        donnees["date"],
        donnees["temperature_moyenne"],
        marker="o",
        markersize=3,
        linewidth=1.5,
        label="Température moyenne"
    )

    plt.title(
        "Évolution mensuelle des températures moyennes (2014-2019)"
    )

    plt.xlabel("Date")
    plt.ylabel("Température moyenne (°C)")

    plt.grid(True, alpha=0.3)
    plt.legend()
    plt.tight_layout()

    plt.show()


creer_graphique_evolution_meteo(ANALYSE_METEO)


def fusionner_ventes_meteo(analyse_mensuelle, METEO_MENSUELLE):

    # 1. Copier les deux tables
    ventes = analyse_mensuelle.copy()
    meteo = METEO_MENSUELLE.copy()

    # 2. Créer une clé commune YYYY-MM
    ventes["date"] = pd.to_datetime(ventes["date"])
    ventes["periode_mois"] = ventes["date"].dt.to_period("M")

    meteo["periode_mois"] = meteo["date"].dt.to_period("M")

    # 3. Conserver uniquement les mois météo complets
    meteo = meteo[
        meteo["mois_complet"]
    ].copy()

    # 4. Sélectionner les indicateurs météo utiles
    meteo = meteo[
        [
            "periode_mois",
            "temperature_moyenne",
            "temperature_minimale",
            "temperature_maximale"
        ]
    ]

    # 5. Fusionner les deux sources
    ventes_meteo = pd.merge(
        ventes,
        meteo,
        on="periode_mois",
        how="inner",
        validate="many_to_one"
    )

    # 6. Afficher le résultat
    print("\n=== VENTES ET METEO FUSIONNEES ===")
    print(ventes_meteo.head(10))

    print("\n=== DIMENSIONS ===")
    print(ventes_meteo.shape)

    print("\n=== PERIODE COUVERTE ===")
    print(ventes_meteo["periode_mois"].min())
    print(ventes_meteo["periode_mois"].max())

    print("\n=== GROUPES ATC ===")
    print(ventes_meteo["code_atc"].value_counts())

    return ventes_meteo


VENTES_METEO = fusionner_ventes_meteo(
    analyse_mensuelle,
    METEO_MENSUELLE
)


# Identifier les lignes sans température moyenne

lignes_sans_meteo = VENTES_METEO[
    VENTES_METEO["temperature_moyenne"].isna()
]

print("\n=== LIGNES SANS DONNEES METEO ===")
print(
    lignes_sans_meteo[
        ["periode_mois", "code_atc", "quantite", "temperature_moyenne"]
    ]
)

print("\n=== NOMBRE DE VALEURS MANQUANTES ===")
print(VENTES_METEO["temperature_moyenne"].isna().sum())

print("\n=== PERIODE DE LA FUSION ===")
print(VENTES_METEO["periode_mois"].min())
print(VENTES_METEO["periode_mois"].max())
