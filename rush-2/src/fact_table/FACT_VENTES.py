
import pandas as pd


def create_fact_ventes(
        
    central_dataset,
    dim_date,
    dim_groupe_atc,
    dim_granularite
):

    # Copier les données centrales
    fact = central_dataset.copy()

    # 1. Création de la clé de date
    fact["date_key"] = (
        fact["date"]
        .dt.normalize()
        .dt.strftime("%Y%m%d")
        .astype(int)
    )

    # 2. Conserver l'heure pour les données horaires
    fact["heure"] = fact["date"].dt.hour

    fact.loc[
        fact["granularite"] != "Hourly",
        "heure"
    ] = pd.NA

    fact["heure"] = fact["heure"].astype("Int64")

    # 3. Liaison avec DIM_GROUPE_ATC
    fact = fact.merge(
        dim_groupe_atc[["id_groupe_atc", "code_atc"]],
        left_on="groupe_atc",
        right_on="code_atc",
        how="left",
        validate="many_to_one"
    )

    # 4. Liaison avec DIM_GRANULARITE
    fact = fact.merge(
        dim_granularite[["id_granularite", "granularite"]],
        on="granularite",
        how="left",
        validate="many_to_one"
    )

    # 5. Vérification des clés de date
    dates_valides = set(dim_date["date_key"])
    dates_fact = set(fact["date_key"])

    dates_absentes = dates_fact - dates_valides

    if dates_absentes:
        raise ValueError(
            f"Dates absentes de DIM_DATE : {dates_absentes}"
        )

    # 6. Vérification des clés étrangères
    colonnes_cles = [
        "id_groupe_atc",
        "id_granularite"
    ]

    if fact[colonnes_cles].isna().any().any():
        raise ValueError(
            "Clés étrangères manquantes dans FACT_VENTES."
        )

    # 7. Sélection des colonnes finales
    fact = fact[
        [
            "date_key",
            "id_groupe_atc",
            "id_granularite",
            "heure",
            "quantite"
        ]
    ].copy()

    return fact

