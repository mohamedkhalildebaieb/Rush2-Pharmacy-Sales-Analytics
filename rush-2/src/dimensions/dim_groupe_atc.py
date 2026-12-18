
import pandas as pd


def create_dim_groupe_atc(central_dataset):

    # Dictionnaire descriptif des groupes ATC
    descriptions_atc = {

        "M01AB": {
            "groupe_anatomique": "Musculo-skeletal system",
            "type_therapeutique": "AINS - dérivés de l'acide acétique",
            "description": (
                "Anti-inflammatoires et antirhumatismaux "
                "non stéroïdiens (AINS)."
            ),
            "exemples_substances": "Diclofénac, Indométacine",
            "niveau_atc": 4
        },

        "M01AE": {
            "groupe_anatomique": "Musculo-skeletal system",
            "type_therapeutique": "AINS - dérivés de l'acide propionique",
            "description": (
                "Anti-inflammatoires non stéroïdiens "
                "couramment utilisés."
            ),
            "exemples_substances": "Ibuprofène, Naproxène, Kétoprofène",
            "niveau_atc": 4
        },

        "N02BA": {
            "groupe_anatomique": "Nervous system",
            "type_therapeutique": "Analgésiques - salicylés",
            "description": (
                "Analgésiques et antipyrétiques de la famille "
                "des salicylés."
            ),
            "exemples_substances": "Aspirine (acide acétylsalicylique)",
            "niveau_atc": 4
        },

        "N02BE": {
            "groupe_anatomique": "Nervous system",
            "type_therapeutique": "Anilides",
            "description": (
                "Analgésiques et antipyrétiques de la famille "
                "des anilides."
            ),
            "exemples_substances": (
                "Paracétamol (Doliprane, Dafalgan), Propacétamol"
            ),
            "niveau_atc": 4
        },

        "N05B": {
            "groupe_anatomique": "Nervous system",
            "type_therapeutique": "Anxiolytiques",
            "description": (
                "Médicaments psycholeptiques utilisés "
                "pour traiter l'anxiété."
            ),
            "exemples_substances": "Benzodiazépines",
            "niveau_atc": 3
        },

        "N05C": {
            "groupe_anatomique": "Nervous system",
            "type_therapeutique": "Hypnotiques et sédatifs",
            "description": (
                "Médicaments psycholeptiques induisant "
                "le sommeil ou le calme."
            ),
            "exemples_substances": (
                "Mélatonine, Zopiclone, Barbituriques"
            ),
            "niveau_atc": 3
        },

        "R03": {
            "groupe_anatomique": "Respiratory system",
            "type_therapeutique": (
                "Médicaments des syndromes obstructifs "
                "des voies aériennes"
            ),
            "description": (
                "Traitements de l'asthme et de la BPCO."
            ),
            "exemples_substances": (
                "Salbutamol (Ventoline), Corticoïdes inhalés"
            ),
            "niveau_atc": 2
        },

        "R06": {
            "groupe_anatomique": "Respiratory system",
            "type_therapeutique": "Antihistaminiques à usage systémique",
            "description": (
                "Médicaments principalement utilisés "
                "contre les allergies."
            ),
            "exemples_substances": (
                "Cétirizine, Loratadine, Desloratadine"
            ),
            "niveau_atc": 2
        }
    }

    # Récupérer les groupes réellement présents
    groupes = sorted(
        central_dataset["groupe_atc"].dropna().unique()
    )

    # Vérifier que tous les codes disposent d'une description
    codes_inconnus = set(groupes) - set(descriptions_atc.keys())

    if codes_inconnus:
        raise ValueError(
            f"Codes ATC sans description : {codes_inconnus}"
        )

    # Construire la dimension
    dim_groupe_atc = pd.DataFrame({
        "code_atc": groupes
    })

    # Clé primaire
    dim_groupe_atc.insert(
        0,
        "id_groupe_atc",
        range(1, len(dim_groupe_atc) + 1)
    )

    # Extraire le code anatomique
    dim_groupe_atc["code_anatomique"] = (
        dim_groupe_atc["code_atc"].str[0]
    )

    # Ajouter les informations descriptives
    dim_groupe_atc["groupe_anatomique"] = (
        dim_groupe_atc["code_atc"].map(
            lambda code: descriptions_atc[code]["groupe_anatomique"]
        )
    )

    for colonne in [
        "type_therapeutique",
        "description",
        "exemples_substances",
        "niveau_atc"
    ]:
        dim_groupe_atc[colonne] = (
            dim_groupe_atc["code_atc"].map(
                lambda code: descriptions_atc[code][colonne]
            )
        )

    return dim_groupe_atc
