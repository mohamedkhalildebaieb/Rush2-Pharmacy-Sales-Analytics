
import pandas as pd


def create_monthly_analysis(
    fact_ventes,
    dim_date,
    dim_groupe_atc,
    dim_granularite
):
    # 1. Identifier la granularité Monthly
    id_monthly = dim_granularite.loc[
        dim_granularite["granularite"] == "Monthly",
        "id_granularite"
    ].iloc[0]

    # 2. Garder uniquement les ventes mensuelles
    monthly = fact_ventes[
        fact_ventes["id_granularite"] == id_monthly
    ].copy()

    # 3. Ajouter les informations du calendrier
    monthly = monthly.merge(
        dim_date[
            ["date_key", "date", "annee", "mois_num", "mois_nom"]
        ],
        on="date_key",
        how="left",
        validate="many_to_one"
    )

    # 4. Ajouter les informations des groupes ATC
    monthly = monthly.merge(
        dim_groupe_atc[
            ["id_groupe_atc", "code_atc", "type_therapeutique"]
        ],
        on="id_groupe_atc",
        how="left",
        validate="many_to_one"
    )

    # 5. Vérifier la continuité des mois
    monthly["periode"] = monthly["date"].dt.to_period("M")

    for code, groupe in monthly.groupby("code_atc"):
        periodes = groupe["periode"].sort_values().tolist()

        periodes_attendues = list(
            pd.period_range(
                start=periodes[0],
                end=periodes[-1],
                freq="M"
            )
        )

        if periodes != periodes_attendues:
            raise ValueError(
                f"Des mois sont manquants pour le groupe {code}"
            )

    # 6. Trier les données
    monthly = monthly.sort_values(
        ["code_atc", "date"]
    ).reset_index(drop=True)

    # 7. Calculer les variations mensuelles et annuelles
    grouped = monthly.groupby("code_atc")["quantite"]

    monthly["quantite_mois_precedent"] = grouped.shift(1)
    monthly["quantite_meme_mois_annee_precedente"] = grouped.shift(12)

    monthly["variation_mensuelle_pct"] = (
        (
            monthly["quantite"]
            - monthly["quantite_mois_precedent"]
        )
        / monthly["quantite_mois_precedent"]
        * 100
    ).where(monthly["quantite_mois_precedent"] != 0)

    monthly["variation_annuelle_pct"] = (
        (
            monthly["quantite"]
            - monthly["quantite_meme_mois_annee_precedente"]
        )
        / monthly["quantite_meme_mois_annee_precedente"]
        * 100
    ).where(
        monthly["quantite_meme_mois_annee_precedente"] != 0
    )

    # 8. Calculer les KPI par groupe ATC
    kpi_groupes = (
        monthly.groupby(
            ["id_groupe_atc", "code_atc", "type_therapeutique"]
        )
        .agg(
            quantite_totale=("quantite", "sum"),
            quantite_moyenne_mensuelle=("quantite", "mean"),
            quantite_maximale=("quantite", "max"),
            quantite_minimale=("quantite", "min")
        )
        .reset_index()
    )

    # 9. Identifier les mois de maximum et minimum
    idx_max = monthly.groupby("code_atc")["quantite"].idxmax()
    idx_min = monthly.groupby("code_atc")["quantite"].idxmin()

    mois_max = monthly.loc[
        idx_max, ["code_atc", "mois_nom", "annee"]
    ].rename(columns={
        "mois_nom": "mois_maximum",
        "annee": "annee_maximum"
    })

    mois_min = monthly.loc[
        idx_min, ["code_atc", "mois_nom", "annee"]
    ].rename(columns={
        "mois_nom": "mois_minimum",
        "annee": "annee_minimum"
    })

    kpi_groupes = kpi_groupes.merge(
        mois_max, on="code_atc", validate="one_to_one"
    )

    kpi_groupes = kpi_groupes.merge(
        mois_min, on="code_atc", validate="one_to_one"
    )

    # 10. Calculer la contribution de chaque groupe
    total_general = kpi_groupes["quantite_totale"].sum()

    kpi_groupes["contribution_pct"] = (
        kpi_groupes["quantite_totale"]
        / total_general
        * 100
    )

    kpi_groupes = kpi_groupes.sort_values(
        "quantite_totale",
        ascending=False
    ).reset_index(drop=True)
    kpi_groupes = kpi_groupes.sort_values(
        "quantite_totale",
        ascending=False
        ).reset_index(drop=True)
    
    # Contribution cumulée
    kpi_groupes["contribution_cumulee_pct"] = (
    kpi_groupes["contribution_pct"].cumsum()
    )
    
    return monthly, kpi_groupes

def creer_analyse_saisonnalite(analyse_mensuelle):

    # 1. Copier les données
    donnees = analyse_mensuelle.copy()

    # 2. Exclure octobre 2019
    donnees = donnees[
        donnees["date"] < pd.Timestamp("2019-10-01")
    ].copy()

    # 3. Extraire le numéro du mois
    donnees["mois_num"] = donnees["date"].dt.month

    # 4. Associer le numéro au nom du mois
    noms_mois = {
        1: "Janvier",
        2: "Février",
        3: "Mars",
        4: "Avril",
        5: "Mai",
        6: "Juin",
        7: "Juillet",
        8: "Août",
        9: "Septembre",
        10: "Octobre",
        11: "Novembre",
        12: "Décembre"
    }

    donnees["mois"] = donnees["mois_num"].map(noms_mois)

    # 5. Calculer la quantité moyenne par mois et par groupe ATC
    analyse = (
        donnees
        .groupby(
            ["mois_num", "mois", "code_atc"],
            as_index=False
        )["quantite"]
        .mean()
    )

    # 6. Transformer les groupes ATC en colonnes
    tableau = analyse.pivot(
        index=["mois_num", "mois"],
        columns="code_atc",
        values="quantite"
    ).reset_index()

    # 7. Trier les mois dans l'ordre chronologique
    tableau = tableau.sort_values("mois_num")

    return tableau