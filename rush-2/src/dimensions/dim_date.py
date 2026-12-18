
import pandas as pd


def create_dim_date(central_dataset):

    # Déterminer la période couverte par les données
    date_min = central_dataset["date"].min().normalize()
    date_max = central_dataset["date"].max().normalize()

    # Générer un calendrier continu
    dates = pd.date_range(
        start=date_min,
        end=date_max,
        freq="D"
    )

    # Créer le DataFrame
    dim_date = pd.DataFrame({
        "date": dates
    })

    # Clé primaire au format AAAAMMJJ
    dim_date["date_key"] = (
        dim_date["date"].dt.strftime("%Y%m%d").astype(int)
    )

    # Année et mois
    dim_date["annee"] = dim_date["date"].dt.year
    dim_date["mois_num"] = dim_date["date"].dt.month

    # Noms français des mois
    mois_fr = {
        1: "Janvier", 2: "Février", 3: "Mars",
        4: "Avril", 5: "Mai", 6: "Juin",
        7: "Juillet", 8: "Août", 9: "Septembre",
        10: "Octobre", 11: "Novembre", 12: "Décembre"
    }

    dim_date["mois_nom"] = dim_date["mois_num"].map(mois_fr)

    # Trimestre
    dim_date["trimestre"] = (
        "T" + dim_date["date"].dt.quarter.astype(str)
    )

    # Jour du mois
    dim_date["jour"] = dim_date["date"].dt.day

    # Jour de la semaine
    jours_fr = {
        0: "Lundi", 1: "Mardi", 2: "Mercredi",
        3: "Jeudi", 4: "Vendredi",
        5: "Samedi", 6: "Dimanche"
    }

    dim_date["jour_semaine_num"] = dim_date["date"].dt.weekday
    dim_date["jour_semaine"] = (
        dim_date["jour_semaine_num"].map(jours_fr)
    )

    # Week-end
    dim_date["weekend"] = dim_date["jour_semaine_num"].isin([5, 6])

    # Saison
    saisons = {
        12: "Hiver", 1: "Hiver", 2: "Hiver",
        3: "Printemps", 4: "Printemps", 5: "Printemps",
        6: "Été", 7: "Été", 8: "Été",
        9: "Automne", 10: "Automne", 11: "Automne"
    }

    dim_date["saison"] = dim_date["mois_num"].map(saisons)

    # Organisation finale des colonnes
    dim_date = dim_date[
        [
            "date_key",
            "date",
            "annee",
            "mois_num",
            "mois_nom",
            "trimestre",
            "jour",
            "jour_semaine_num",
            "jour_semaine",
            "weekend",
            "saison"
        ]
    ]

    return dim_date
