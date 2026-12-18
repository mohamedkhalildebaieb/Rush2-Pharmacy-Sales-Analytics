
import pandas as pd

def create_dim_granularite(central_dataset):

    granularites = {
        "Hourly": "Ventes enregistrées par heure",
        "Daily": "Ventes enregistrées par jour",
        "Weekly": "Ventes enregistrées par semaine",
        "Monthly": "Ventes enregistrées par mois"
    }

    # Récupérer les granularités présentes dans les données
    granularites_presentes = sorted(
        central_dataset["granularite"].dropna().unique(),
        key=lambda x: ["Hourly", "Daily", "Weekly", "Monthly"].index(x)
    )

    dim_granularite = pd.DataFrame({
        "granularite": granularites_presentes
    })

    dim_granularite.insert(
        0,
        "id_granularite",
        range(1, len(dim_granularite) + 1)
    )

    dim_granularite["description"] = (
        dim_granularite["granularite"].map(granularites)
    )

    return dim_granularite
