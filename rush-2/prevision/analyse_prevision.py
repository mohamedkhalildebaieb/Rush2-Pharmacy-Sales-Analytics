import pandas as pd
import numpy as np
from pathlib import Path
from statsmodels.tsa.holtwinters import ExponentialSmoothing

# Chemin du fichier CSV
chemin_csv = (
    Path(__file__).resolve().parent.parent
    / "data"
    / "processed"
    / "ANALYSE_MENSUELLE.csv"
)
# Charger les données
analyse_mensuelle = pd.read_csv(
    chemin_csv,
    parse_dates=["date"]
)

print("Données mensuelles chargées !")
print(analyse_mensuelle.shape)

def preparer_donnees_prevision(analyse_mensuelle):

    # 1. Garder les colonnes nécessaires
    donnees = analyse_mensuelle[
        ["date", "code_atc", "quantite"]
    ].copy()

    # 2. Convertir les types
    donnees["date"] = pd.to_datetime(donnees["date"])
    donnees["quantite"] = pd.to_numeric(
        donnees["quantite"], errors="coerce"
    )

    # 3. Trier les données
    donnees = donnees.sort_values(
        ["code_atc", "date"]
    )

    # 4. Créer une série temporelle par groupe ATC
    series_atc = {}

    for code in donnees["code_atc"].unique():

        serie = donnees[
            donnees["code_atc"] == code
        ][["date", "quantite"]].copy()

        serie = serie.set_index("date")

        serie = serie.asfreq("ME")

        series_atc[code] = serie

    return series_atc

import os

# Créer le dossier des résultats s'il n'existe pas
os.makedirs("resultats", exist_ok=True)

# Exporter l'analyse mensuelle
analyse_mensuelle.to_csv(
    "resultats/analyse_mensuelle.csv",
    index=False,
    encoding="utf-8-sig"
)

print("\nAnalyse mensuelle exportée avec succès !")

# ==========================================
# VERIFICATION DES DONNEES POUR LA PREVISION
# ==========================================

print("\n===== VERIFICATION DES DONNEES =====")

print("\nPériode disponible :")
print("Début :", analyse_mensuelle["date"].min())
print("Fin :", analyse_mensuelle["date"].max())

print("\nNombre de lignes par groupe ATC :")
print(
    analyse_mensuelle.groupby("code_atc")["date"].count()
)

print("\nDerniers mois disponibles :")
print(
    analyse_mensuelle[
        ["date", "code_atc", "quantite"]
    ].sort_values("date").tail(16)
)
# ==========================================
# VERIFICATION DE LA COMPLETUDE MENSUELLE
# ==========================================

print("\n===== COMPLETUDE DES DONNEES =====")

verification = (
    analyse_mensuelle
    .groupby(["date", "code_atc"])
    .size()
    .unstack(fill_value=0)
)

print("\nNombre d'observations par mois et groupe ATC :")
print(verification.tail(12))

print("\nDates disponibles :")
print("Première date :", analyse_mensuelle["date"].min())
print("Dernière date :", analyse_mensuelle["date"].max())


# ==========================================
# PREMIER TEST DE PREVISION : SEPTEMBRE 2019
# ==========================================

DATE_TEST = pd.Timestamp("2019-09-30")

resultats_prevision = []

for code, groupe in analyse_mensuelle.groupby("code_atc"):

    groupe = groupe.sort_values("date").copy()

    # Valeurs historiques jusqu'à août 2019
    entrainement = groupe[groupe["date"] < DATE_TEST]

    # Valeur réelle de septembre 2019
    valeur_reelle = groupe.loc[
        groupe["date"] == DATE_TEST, "quantite"
    ].iloc[0]

    # 1. Prévision naïve saisonnière : septembre 2018
    valeur_precedente = groupe.loc[
        groupe["date"] == pd.Timestamp("2018-09-30"),
        "quantite"
    ].iloc[0]

    # 2. Moyenne mobile des trois derniers mois
    trois_derniers_mois = entrainement.tail(3)["quantite"]

    prevision_moyenne_mobile = trois_derniers_mois.mean()

    # Stockage des résultats
    resultats_prevision.append({
        "code_atc": code,
        "valeur_reelle": valeur_reelle,
        "prevision_naive_saisonniere": valeur_precedente,
        "prevision_moyenne_mobile": prevision_moyenne_mobile
    })

# Création du tableau final
comparaison_previsions = pd.DataFrame(resultats_prevision)

print("\n===== COMPARAISON DES PREVISIONS =====")
print(comparaison_previsions.round(3))


# ==========================================
# EVALUATION DES ERREURS
# ==========================================

methodes = {
    "Naive saisonniere": "prevision_naive_saisonniere",
    "Moyenne mobile": "prevision_moyenne_mobile"
}

evaluation = []

for _, ligne in comparaison_previsions.iterrows():

    for nom_methode, colonne in methodes.items():

        reel = ligne["valeur_reelle"]
        prevision = ligne[colonne]

        erreur_absolue = abs(reel - prevision)

        mae = erreur_absolue
        rmse = np.sqrt((reel - prevision) ** 2)
        mape = (erreur_absolue / abs(reel)) * 100

        evaluation.append({
            "code_atc": ligne["code_atc"],
            "methode": nom_methode,
            "MAE": mae,
            "RMSE": rmse,
            "MAPE (%)": mape
        })
   

evaluation_previsions = pd.DataFrame(evaluation)

print("\n===== EVALUATION DES MODELES =====")
print(evaluation_previsions.round(2).to_string(index=False))


# ==========================================
# BACKTESTING SUR PLUSIEURS MOIS
# ==========================================

debut_test = pd.Timestamp("2018-01-31")
fin_test = pd.Timestamp("2019-09-30")

resultats_backtesting = []

for code, groupe in analyse_mensuelle.groupby("code_atc"):

    groupe = groupe.sort_values("date").copy()

    dates_test = groupe.loc[
        (groupe["date"] >= debut_test) &
        (groupe["date"] <= fin_test),
        "date"
    ]

    for date_test in dates_test:

        # Historique disponible avant le mois testé
        historique = groupe[
            groupe["date"] < date_test
        ]

        # Valeur réelle du mois testé
        reel = groupe.loc[
            groupe["date"] == date_test,
            "quantite"
        ].iloc[0]

        # Méthode 1 : naïve saisonnière
        date_annee_precedente = date_test - pd.DateOffset(years=1)

        valeur_naive = groupe.loc[
            groupe["date"] == date_annee_precedente,
            "quantite"
        ]

        if valeur_naive.empty:
            continue

        prevision_naive = valeur_naive.iloc[0]

        # Méthode 2 : moyenne mobile sur 3 mois
        prevision_mobile = historique.tail(3)["quantite"].mean()

        resultats_backtesting.append({
            "date": date_test,
            "code_atc": code,
            "valeur_reelle": reel,
            "prevision_naive": prevision_naive,
            "prevision_mobile": prevision_mobile
        })

backtesting = pd.DataFrame(resultats_backtesting)

print("\n===== RESULTATS DU BACKTESTING =====")
print(backtesting.head(20).round(3).to_string(index=False))



# ==========================================
# CALCUL DES INDICATEURS GLOBAUX
# ==========================================

evaluation_backtesting = []

methodes_backtesting = {
    "Naive saisonniere": "prevision_naive",
    "Moyenne mobile": "prevision_mobile"
}

for code, groupe in backtesting.groupby("code_atc"):

    print(f"\nGroupe {code} : {len(groupe)} observations")

    for nom_methode, colonne in methodes_backtesting.items():

        # Calcul des erreurs
        erreurs = groupe["valeur_reelle"] - groupe[colonne]

        # Vérification des erreurs
        print(
            nom_methode,
            "| Nombre d'erreurs :", len(erreurs),
            "| Erreurs :", erreurs.head(5).tolist()
        )

        # Calcul MAE et RMSE
        mae = erreurs.abs().mean()
        rmse = np.sqrt((erreurs ** 2).mean())

        print("MAE :", mae)
        print("RMSE :", rmse)

        # Calcul du MAPE
        masque = (
            groupe["valeur_reelle"].notna() &
            groupe[colonne].notna() &
            (groupe["valeur_reelle"] != 0)
        )

        mape = (
            (
                groupe.loc[masque, "valeur_reelle"] -
                groupe.loc[masque, colonne]
            ).abs()
            /
            groupe.loc[masque, "valeur_reelle"].abs()
        ).mean() * 100

        # Stockage des résultats
        evaluation_backtesting.append({
            "code_atc": code,
            "methode": nom_methode,
            "MAE": mae,
            "RMSE": rmse,
            "MAPE (%)": mape
        })

# Création du tableau final
evaluation_backtesting = pd.DataFrame(
    evaluation_backtesting
)

print("\n===== EVALUATION FINALE DU BACKTESTING =====")

print(
    evaluation_backtesting
    .round(2)
    .to_string(index=False)
)