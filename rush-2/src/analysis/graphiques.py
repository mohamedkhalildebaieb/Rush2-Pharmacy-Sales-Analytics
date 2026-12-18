import pandas as pd
import matplotlib.pyplot as plt

from openpyxl import load_workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def preparer_evolution_mensuelle(analyse_mensuelle, code_atc):
    """
    Prépare les quantités mensuelles d'un groupe ATC
    pour construire un graphique d'évolution.
    """

    # 1. Sélectionner le groupe ATC demandé
    donnees = analyse_mensuelle[
        analyse_mensuelle["code_atc"] == code_atc
    ].copy()

    if donnees.empty:
        raise ValueError(f"Aucune donnée trouvée pour {code_atc}")

    # 2. Exclure octobre 2019, dont la complétude
    # n'est pas encore confirmée
    donnees = donnees[
        donnees["date"] < pd.Timestamp("2019-10-01")
    ].copy()

    # 3. Trier les données chronologiquement
    donnees = donnees.sort_values("date")

    # 4. Garder uniquement les colonnes utiles au graphique
    donnees = donnees[["date", "quantite"]].reset_index(drop=True)

    return donnees


def creer_graphique_evolution(donnees, code_atc):

    plt.figure(figsize=(14, 6))

    plt.plot(
        donnees["date"],
        donnees["quantite"],
        marker="o",
        linewidth=2,
        markersize=4,
        label=code_atc
    )

    plt.title(
        f"Évolution mensuelle des quantités - {code_atc}",
        fontsize=15
    )

    plt.xlabel("Période")
    plt.ylabel("Quantité enregistrée")

    plt.xticks(rotation=45)

    plt.grid(True, alpha=0.3)
    plt.legend()

    plt.tight_layout()

    plt.show()


def ajouter_graphique_evolution_excel(excel_path, analyse_mensuelle):

    # 0. Ouvrir le classeur Excel
    wb = load_workbook(excel_path)
    

    # 1. Préparer les données : janvier 2014 à septembre 2019
    donnees = analyse_mensuelle[
        analyse_mensuelle["date"] < pd.Timestamp("2019-10-01")
    ].copy()

    tableau = donnees.pivot(
        index="date",
        columns="code_atc",
        values="quantite"
    ).sort_index()

    # 2. Supprimer les anciennes feuilles pour éviter les doublons
    for nom in ["EVOLUTION", "DASHBOARD_VENTES", "DONNEES_GRAPHIQUE"]:
        if nom in wb.sheetnames:
            del wb[nom]

    # 3. Créer la feuille technique des données
    ws_data = wb.create_sheet("DONNEES_GRAPHIQUE")

    ws_data.append(["date"] + list(tableau.columns))

    for date, valeurs in tableau.iterrows():
        ws_data.append([date.to_pydatetime()] + valeurs.tolist())

    ws_data.sheet_state = "hidden"

    # 4. Créer le dashboard unique
    ws = wb.create_sheet("DASHBOARD_VENTES")

    ws["A1"] = "TABLEAU DE BORD - ÉVOLUTION DES VENTES"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells("A1:F1")

    ws["A2"] = "Sélectionner un groupe ATC :"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = "N02BE"

    # 5. Liste déroulante des groupes ATC
    groupes = list(tableau.columns)

    validation = DataValidation(
        type="list",
        formula1='"' + ",".join(groupes) + '"',
        allow_blank=False
    )

    validation.promptTitle = "Groupe ATC"
    validation.prompt = "Sélectionnez un groupe de médicaments."
    validation.error = "Veuillez choisir un groupe dans la liste."

    ws.add_data_validation(validation)
    validation.add(ws["B2"])

    # 6. Préparer le tableau dynamique
    ws["A5"] = "Date"
    ws["B5"] = "Quantité"

    for cell in ws[5][:2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    nombre_lignes = len(tableau)

    # Dernière colonne des groupes (ex. 'I' pour 8 groupes)
    derniere_col = get_column_letter(1 + len(groupes))

    for ligne in range(6, 6 + nombre_lignes):

        ligne_source = ligne - 4

        # Récupérer la date depuis la feuille technique
        ws.cell(
            row=ligne,
            column=1,
            value=f"=DONNEES_GRAPHIQUE!A{ligne_source}"
        )

        # Récupérer la quantité selon le groupe ATC sélectionné en B2
        ws.cell(
            row=ligne,
            column=2,
            value=(
                f"=INDEX(DONNEES_GRAPHIQUE!$B$2:${derniere_col}${nombre_lignes + 1},"
                f"ROWS($A$6:A{ligne}),"
                f"MATCH($B$2,DONNEES_GRAPHIQUE!$B$1:${derniere_col}$1,0))"
            )
        )

        ws.cell(row=ligne, column=1).number_format = "mmm yyyy"
        ws.cell(row=ligne, column=2).number_format = "#,##0.00"

    # 7. Graphique pointant directement sur DONNEES_GRAPHIQUE — 8 séries
    chart = LineChart()
    chart.title = "Évolution mensuelle des quantités"
    chart.style = 13
    chart.y_axis.title = "Quantité enregistrée"
    chart.x_axis.title = "Mois"
    chart.height = 10
    chart.width = 22
    chart.smooth = True
    chart.display_blanks = "gap"
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.number_format = "mmm yyyy"
    chart.x_axis.delete = False
    chart.y_axis.delete = False

    # Catégories = colonne A de DONNEES_GRAPHIQUE (dates réelles)
    categories = Reference(
        ws_data,
        min_col=1,
        min_row=2,
        max_row=1 + nombre_lignes
    )

    # Une série par groupe ATC — colonnes B à I de DONNEES_GRAPHIQUE
    for col_idx in range(2, len(groupes) + 2):
        serie = Reference(
            ws_data,
            min_col=col_idx,
            min_row=1,
            max_row=1 + nombre_lignes
        )
        chart.add_data(serie, titles_from_data=True)

    chart.set_categories(categories)

    ws.add_chart(chart, "D4")

    # 8. Présentation
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20

    # 9. Recalcul automatique des formules dans Excel
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"

    # 10. Sauvegarder
    wb.save(excel_path)

    print("Graphique d'évolution ajouté au dashboard.")


def ajouter_graphique_classement_atc_excel(excel_path, analyse_mensuelle):

    # 1. Garder uniquement les mois complets
    donnees = analyse_mensuelle[
        analyse_mensuelle["date"] < pd.Timestamp("2019-10-01")
    ].copy()

    # 2. Ouvrir le classeur Excel
    wb = load_workbook(excel_path)
    print("1. Classeur ouvert :", excel_path)
    ws = wb.create_sheet("DASHBOARD_VENTES")

    print("2. Dashboard créé :", ws.title)
    # 3. Récupérer la feuille du dashboard
    if "DASHBOARD_VENTES" in wb.sheetnames:
        ws = wb["DASHBOARD_VENTES"]
    elif "EVOLUTION" in wb.sheetnames:
        ws = wb["EVOLUTION"]
        ws.title = "DASHBOARD_VENTES"
    else:
        raise ValueError("La feuille EVOLUTION est introuvable.")

    # 4. Récupérer la feuille technique cachée
    if "DONNEES_GRAPHIQUE" not in wb.sheetnames:
        raise ValueError("La feuille DONNEES_GRAPHIQUE est introuvable.")

    ws_data = wb["DONNEES_GRAPHIQUE"]

    # 5. Créer les listes déroulantes des mois
    derniere_ligne_source = ws_data.max_row

    dates_disponibles = [
        ws_data.cell(row=i, column=1).value
        for i in range(2, derniere_ligne_source + 1)
        if ws_data.cell(row=i, column=1).value is not None
    ]

    if not dates_disponibles:
        raise ValueError("Aucune date disponible dans DONNEES_GRAPHIQUE.")

    # Placer la liste des mois dans une colonne technique cachée
    ws["X1"] = "Liste des mois"

    for i, date in enumerate(dates_disponibles, start=2):
        cellule = ws.cell(row=i, column=24, value=date)
        cellule.number_format = "mmmm yyyy"

    ws.column_dimensions["X"].hidden = True

    # Présentation des filtres
    ws["A3"] = "Date de début :"
    ws["B3"] = dates_disponibles[0]

    ws["C3"] = "Date de fin :"
    ws["D3"] = dates_disponibles[-1]

    for cellule in ["A3", "C3"]:
        ws[cellule].font = Font(bold=True)

    for cellule in ["B3", "D3"]:
        ws[cellule].number_format = "mmmm yyyy"
        ws[cellule].fill = PatternFill("solid", fgColor="D9EAF7")
        ws[cellule].alignment = Alignment(horizontal="center")

    # Liste déroulante pour les dates
    derniere_ligne_dates = len(dates_disponibles) + 1

    validation_mois = DataValidation(
        type="list",
        formula1=f"=$X$2:$X${derniere_ligne_dates}",
        allow_blank=False
    )

    validation_mois.promptTitle = "Sélection du mois"
    validation_mois.prompt = "Choisissez un mois dans la liste."
    validation_mois.error = "Veuillez choisir un mois disponible."

    ws.add_data_validation(validation_mois)
    validation_mois.add(ws["B3"])
    validation_mois.add(ws["D3"])

    # 6. Préparer les quantités par groupe ATC
    groupes = [
        "M01AB", "M01AE", "N02BA", "N02BE",
        "N05B", "N05C", "R03", "R06"
    ]

    # Les données mensuelles occupent les colonnes B à I
    derniere_ligne = ws_data.max_row

    # Tableau technique des quantités calculées
    ws_data["K1"] = "code_atc"
    ws_data["L1"] = "quantite_totale"

    for i, code in enumerate(groupes, start=2):

        ws_data.cell(row=i, column=11, value=code)

        # B à I : une colonne par groupe ATC
        colonne_source = get_column_letter(i)

        formule = (
            f'=SUMIFS('
            f'DONNEES_GRAPHIQUE!{colonne_source}$2:{colonne_source}${derniere_ligne},'
            f'DONNEES_GRAPHIQUE!$A$2:$A${derniere_ligne},'
            f'">="&EOMONTH(DASHBOARD_VENTES!$B$3,-1)+1,'
            f'DONNEES_GRAPHIQUE!$A$2:$A${derniere_ligne},'
            f'"<="&EOMONTH(DASHBOARD_VENTES!$D$3,0))'
        )

        ws_data.cell(row=i, column=12, value=formule)

    # 7. Créer le tableau de classement sur le dashboard

    ws["A77"] = "Classement des groupes ATC"

    ws["A78"] = "Groupe ATC"
    ws["B78"] = "Quantité totale"
    ws["C78"] = "Contribution (%)"
    ws["D78"] = "Contribution cumulée (%)"
    ws["E78"] = "Classe Pareto"

    # Mise en forme des titres
    for cellule in ws[78][:5]:
        cellule.font = Font(bold=True, color="FFFFFF")
        cellule.fill = PatternFill(
            "solid", fgColor="1F4E78"
        )
        cellule.alignment = Alignment(
            horizontal="center",
            wrap_text=True
        )

    # Classement dynamique : du plus grand au plus petit
    for ligne in range(79, 87):

        rang = ligne - 78

        # 1. Groupe ATC
        ws.cell(
            row=ligne,
            column=1,
            value=(
                f'=INDEX(DONNEES_GRAPHIQUE!$K$2:$K$9,'
                f'MATCH(LARGE(DONNEES_GRAPHIQUE!$L$2:$L$9,'
                f'{rang}),DONNEES_GRAPHIQUE!$L$2:$L$9,0))'
            )
        )

        # 2. Quantité totale
        ws.cell(
            row=ligne,
            column=2,
            value=(
                f'=LARGE(DONNEES_GRAPHIQUE!$L$2:$L$9,'
                f'{rang})'
            )
        )

        # 3. Contribution individuelle
        ws.cell(
            row=ligne,
            column=3,
            value=(
                f'=IFERROR(B{ligne}/SUM($B$79:$B$86),0)'
            )
        )

        # 4. Contribution cumulée
        ws.cell(
            row=ligne,
            column=4,
            value=(
                f'=SUM($C$79:C{ligne})'
            )
        )

        # 5. Classe Pareto
        # Le groupe qui permet de franchir le seuil des 80 %
        # reste dans la classe A.
        ws.cell(
            row=ligne,
            column=5,
            value=(
                f'=IF(D{ligne}-C{ligne}<80%,"A",'
                f'IF(D{ligne}-C{ligne}<95%,"B","C"))'
            )
        )

        # Formats numériques
        ws.cell(row=ligne, column=2).number_format = "#,##0.00"
        ws.cell(row=ligne, column=3).number_format = "0.00%"
        ws.cell(row=ligne, column=4).number_format = "0.00%"
        ws.column_dimensions["A"].width = 18
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 28
        ws.column_dimensions["E"].width = 16
        ws["A77"].font = Font(bold=True, color="FFFFFF")
        ws["A77"].fill = PatternFill("solid", fgColor="1F4E78")
    # 8. Créer le graphique horizontal
    graphique = BarChart()

    graphique.type = "bar"
    graphique.style = 10
    graphique.title = "Classement des groupes ATC par quantité"
    graphique.x_axis.title = "Quantité enregistrée"
    graphique.y_axis.title = "Groupe ATC"

    graphique.height = 10
    graphique.width = 22

    donnees_graphique = Reference(
        ws,
        min_col=2,
        min_row=78,
        max_row=86
    )

    categories = Reference(
        ws,
        min_col=1,
        min_row=79,
        max_row=86
    )

    graphique.add_data(
        donnees_graphique,
        titles_from_data=True
    )

    graphique.set_categories(categories)
    graphique.legend = None
    graphique.y_axis.scaling.orientation = "maxMin"

    # Éviter d'ajouter plusieurs fois le même graphique
    for ancien in list(ws._charts):
        try:
            titre = ancien.title.tx.rich.p[0].r[0].t
        except (AttributeError, IndexError, TypeError):
            titre = None

        if titre == "Classement des groupes ATC par quantité":
            ws._charts.remove(ancien)

    # Ajouter le graphique sous le premier
    ws.add_chart(graphique, "D26")

    # 9. Demander à Excel de recalculer les formules à l'ouverture
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"

    # 10. Sauvegarder le classeur
    wb.save(excel_path)
    print("3. Classeur sauvegardé :", excel_path)
    print("Feuilles finales :", wb.sheetnames)

    print("Graphique de classement ATC ajouté au dashboard.")


def creer_graphique_saisonnalite(tableau):

    groupes = [
        "M01AB", "M01AE", "N02BA", "N02BE",
        "N05B", "N05C", "R03", "R06"
    ]

    plt.figure(figsize=(14, 6))

    for code in groupes:
        if code in tableau.columns:
            plt.plot(
                tableau["mois"],
                tableau[code],
                marker="o",
                linewidth=2,
                markersize=4,
                label=code
            )

    plt.title("Saisonnalité mensuelle moyenne par groupe ATC", fontsize=15)
    plt.xlabel("Mois")
    plt.ylabel("Quantité moyenne")
    plt.xticks(rotation=45)
    plt.grid(True, alpha=0.3)
    plt.legend()
    plt.tight_layout()
    plt.show()


def ajouter_graphique_saisonnalite_excel(excel_path, tableau):

    wb = load_workbook(excel_path)

    # Supprimer l'ancienne feuille si elle existe
    if "SAISONNALITE" in wb.sheetnames:
        del wb["SAISONNALITE"]

    ws = wb.create_sheet("SAISONNALITE")

    # Titre
    ws["A1"] = "SAISONNALITÉ MENSUELLE MOYENNE PAR GROUPE ATC"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells("A1:I1")

    groupes = [
        "M01AB", "M01AE", "N02BA", "N02BE",
        "N05B", "N05C", "R03", "R06"
    ]

    # En-têtes
    ws.cell(row=3, column=1, value="Mois")
    for i, code in enumerate(groupes, start=2):
        ws.cell(row=3, column=i, value=code)

    for cell in ws[3]:
        if cell.value:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center")

    # Données
    for row_idx, row in tableau.iterrows():
        ligne = row_idx + 4
        ws.cell(row=ligne, column=1, value=row["mois"])
        for i, code in enumerate(groupes, start=2):
            if code in tableau.columns:
                ws.cell(row=ligne, column=i, value=round(row[code], 4))

    nombre_lignes = len(tableau)

    # Graphique
    chart = LineChart()
    chart.title = "Saisonnalité mensuelle moyenne"
    chart.style = 13
    chart.y_axis.title = "Quantité moyenne"
    chart.x_axis.title = "Mois"
    chart.height = 12
    chart.width = 24
    chart.smooth = True

    categories = Reference(ws, min_col=1, min_row=4, max_row=3 + nombre_lignes)

    for col_idx in range(2, len(groupes) + 2):
        serie = Reference(ws, min_col=col_idx, min_row=3, max_row=3 + nombre_lignes)
        chart.add_data(serie, titles_from_data=True)

    chart.set_categories(categories)
    ws.add_chart(chart, "A16")

    ws.column_dimensions["A"].width = 14
    for i in range(2, len(groupes) + 2):
        ws.column_dimensions[get_column_letter(i)].width = 14

    wb.calculation.fullCalcOnLoad = True
    wb.save(excel_path)
    print("Graphique de saisonnalité ajouté dans la feuille SAISONNALITE.")


def ajouter_feuille_previsions_excel(excel_path, comparaison_previsions, evaluation_backtesting):

    wb = load_workbook(excel_path)

    if "PREVISIONS" in wb.sheetnames:
        del wb["PREVISIONS"]

    ws = wb.create_sheet("PREVISIONS")

    # --- Titre ---
    ws["A1"] = "PRÉVISIONS — BACKTESTING 2018-2019"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells("A1:G1")

    # --- Section 1 : Comparaison septembre 2019 ---
    ws["A3"] = "Comparaison des prévisions — Septembre 2019"
    ws["A3"].font = Font(bold=True, size=12, color="FFFFFF")
    ws["A3"].fill = PatternFill("solid", fgColor="2E75B6")
    ws.merge_cells("A3:G3")

    entetes1 = ["Groupe ATC", "Valeur réelle", "Prévision naïve", "Erreur naïve", "Prévision mobile", "Erreur mobile", "Meilleure méthode"]
    for col, titre in enumerate(entetes1, start=1):
        cell = ws.cell(row=4, column=col, value=titre)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    for i, row in comparaison_previsions.iterrows():
        ligne = 5 + i
        reel = row["valeur_reelle"]
        naive = row["prevision_naive_saisonniere"]
        mobile = row["prevision_moyenne_mobile"]
        err_naive = abs(reel - naive)
        err_mobile = abs(reel - mobile)
        meilleure = "Naïve" if err_naive <= err_mobile else "Mobile"

        ws.cell(row=ligne, column=1, value=row["code_atc"])
        ws.cell(row=ligne, column=2, value=round(reel, 3)).number_format = "#,##0.000"
        ws.cell(row=ligne, column=3, value=round(naive, 3)).number_format = "#,##0.000"
        ws.cell(row=ligne, column=4, value=round(err_naive, 3)).number_format = "#,##0.000"
        ws.cell(row=ligne, column=5, value=round(mobile, 3)).number_format = "#,##0.000"
        ws.cell(row=ligne, column=6, value=round(err_mobile, 3)).number_format = "#,##0.000"
        ws.cell(row=ligne, column=7, value=meilleure)

    # --- Section 2 : Évaluation backtesting ---
    ligne_titre2 = 5 + len(comparaison_previsions) + 2
    ws.cell(row=ligne_titre2, column=1, value="Évaluation du backtesting (jan 2018 → sep 2019)")
    ws.cell(row=ligne_titre2, column=1).font = Font(bold=True, size=12, color="FFFFFF")
    ws.cell(row=ligne_titre2, column=1).fill = PatternFill("solid", fgColor="2E75B6")
    ws.merge_cells(start_row=ligne_titre2, start_column=1, end_row=ligne_titre2, end_column=5)

    entetes2 = ["Groupe ATC", "Méthode", "MAE", "RMSE", "MAPE (%)"]
    for col, titre in enumerate(entetes2, start=1):
        cell = ws.cell(row=ligne_titre2 + 1, column=col, value=titre)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    for i, row in evaluation_backtesting.iterrows():
        ligne = ligne_titre2 + 2 + i
        ws.cell(row=ligne, column=1, value=row["code_atc"])
        ws.cell(row=ligne, column=2, value=row["methode"])
        ws.cell(row=ligne, column=3, value=round(row["MAE"], 2)).number_format = "#,##0.00"
        ws.cell(row=ligne, column=4, value=round(row["RMSE"], 2)).number_format = "#,##0.00"
        ws.cell(row=ligne, column=5, value=round(row["MAPE (%)"], 2)).number_format = "0.00%"

    # --- Graphique MAPE par groupe et méthode ---
    ligne_graph = ligne_titre2 + 2 + len(evaluation_backtesting) + 2

    # Données source pour le graphique
    ws_src_prev = None
    if "DONNEES_PREVISIONS" in wb.sheetnames:
        del wb["DONNEES_PREVISIONS"]
    ws_src_prev = wb.create_sheet("DONNEES_PREVISIONS")
    ws_src_prev.sheet_state = "hidden"

    groupes = evaluation_backtesting["code_atc"].unique()
    ws_src_prev.cell(row=1, column=1, value="Groupe ATC")
    ws_src_prev.cell(row=1, column=2, value="Naïve MAPE")
    ws_src_prev.cell(row=1, column=3, value="Mobile MAPE")

    for i, code in enumerate(groupes):
        subset = evaluation_backtesting[evaluation_backtesting["code_atc"] == code]
        naive_mape = subset[subset["methode"] == "Naive saisonniere"]["MAPE (%)"].values[0]
        mobile_mape = subset[subset["methode"] == "Moyenne mobile"]["MAPE (%)"].values[0]
        ws_src_prev.cell(row=i + 2, column=1, value=code)
        ws_src_prev.cell(row=i + 2, column=2, value=round(naive_mape, 2))
        ws_src_prev.cell(row=i + 2, column=3, value=round(mobile_mape, 2))

    chart = BarChart()
    chart.type = "col"
    chart.title = "MAPE (%) par groupe ATC — Backtesting"
    chart.style = 10
    chart.y_axis.title = "MAPE (%)"
    chart.height = 12
    chart.width = 22

    data = Reference(ws_src_prev, min_col=2, max_col=3, min_row=1, max_row=1 + len(groupes))
    cats = Reference(ws_src_prev, min_col=1, min_row=2, max_row=1 + len(groupes))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    ws.add_chart(chart, f"A{ligne_graph}")

    # Largeurs colonnes
    for col, width in zip("ABCDEFG", [14, 16, 18, 16, 18, 16, 18]):
        ws.column_dimensions[col].width = width

    wb.calculation.fullCalcOnLoad = True
    wb.save(excel_path)
    print("Feuille PREVISIONS ajoutée dans l'Excel.")


def ajouter_graphique_meteo_excel(excel_path, ventes_meteo):

    wb = load_workbook(excel_path)

    if "ANALYSE_METEO" in wb.sheetnames:
        del wb["ANALYSE_METEO"]

    ws = wb.create_sheet("ANALYSE_METEO")

    # Titre
    ws["A1"] = "ANALYSE MÉTÉO — CORRÉLATION TEMPÉRATURE / VENTES"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells("A1:E1")

    groupes = sorted(ventes_meteo["code_atc"].unique())

    # Tableau des corrélations
    ws["A3"] = "Groupe ATC"
    ws["B3"] = "Corrélation (r)"
    ws["C3"] = "Interprétation"

    for cell in [ws["A3"], ws["B3"], ws["C3"]]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    correlations = {}
    for i, code in enumerate(groupes):
        groupe = ventes_meteo[ventes_meteo["code_atc"] == code]
        r = groupe["quantite"].corr(groupe["temperature_moyenne"])
        correlations[code] = round(r, 3)

        interpretation = (
            "Ventes élevées en hiver" if r < -0.3
            else "Ventes élevées en été" if r > 0.3
            else "Peu lié à la température"
        )

        ligne = 4 + i
        ws.cell(row=ligne, column=1, value=code)
        ws.cell(row=ligne, column=2, value=round(r, 3))
        ws.cell(row=ligne, column=3, value=interpretation)
        ws.cell(row=ligne, column=2).number_format = "0.000"

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 30

    # 8 graphiques en boucle — 2 colonnes, 4 lignes
    positions = [
        "A13", "H13",
        "A30", "H30",
        "A47", "H47",
        "A64", "H64",
    ]

    # Données source : une feuille cachée par groupe
    if "DONNEES_METEO" in wb.sheetnames:
        del wb["DONNEES_METEO"]
    ws_src = wb.create_sheet("DONNEES_METEO")
    ws_src.sheet_state = "hidden"

    # Écrire toutes les données dans DONNEES_METEO
    # Structure : col 1 = date, col 2 = temp, col 3+ = quantite par groupe
    dates = sorted(ventes_meteo["date"].unique())
    ws_src.cell(row=1, column=1, value="date")
    ws_src.cell(row=1, column=2, value="temperature")
    for j, code in enumerate(groupes):
        ws_src.cell(row=1, column=3 + j, value=code)

    pivot = ventes_meteo.pivot(index="date", columns="code_atc", values="quantite").sort_index()
    pivot_temp = ventes_meteo.drop_duplicates("date").set_index("date")["temperature_moyenne"].sort_index()

    for row_i, date in enumerate(pivot.index):
        r = row_i + 2
        ws_src.cell(row=r, column=1, value=pd.Timestamp(date).to_pydatetime())
        ws_src.cell(row=r, column=1).number_format = "mmm yyyy"
        ws_src.cell(row=r, column=2, value=round(float(pivot_temp.loc[date]), 2))
        for j, code in enumerate(groupes):
            val = pivot.loc[date, code] if code in pivot.columns else None
            ws_src.cell(row=r, column=3 + j, value=round(float(val), 4) if val is not None else None)

    nb_lignes = len(pivot)

    for idx, code in enumerate(groupes):
        chart = LineChart()
        chart.title = f"{code} — Ventes vs Température"
        chart.style = 10
        chart.height = 10
        chart.width = 20
        chart.y_axis.title = "Quantité"
        chart.x_axis.title = "Mois"
        chart.smooth = True

        # Série ventes
        col_ventes = 3 + idx
        serie_ventes = Reference(ws_src, min_col=col_ventes, min_row=1, max_row=1 + nb_lignes)
        chart.add_data(serie_ventes, titles_from_data=True)

        # Série température (axe secondaire)
        serie_temp = Reference(ws_src, min_col=2, min_row=1, max_row=1 + nb_lignes)
        chart.add_data(serie_temp, titles_from_data=True)
        chart.series[1].graphicalProperties.line.solidFill = "FF0000"
        chart.series[1].axId = 200

        # Axe secondaire
        from openpyxl.chart.axis import NumericAxis
        chart.y_axis.axId = 100
        chart.y_axis.crosses = "autoZero"
        chart.series[1].axId = 200

        # Catégories
        categories = Reference(ws_src, min_col=1, min_row=2, max_row=1 + nb_lignes)
        chart.set_categories(categories)

        # Annotation corrélation
        r_val = correlations[code]
        chart.title = f"{code}  (r = {r_val:+.3f})"

        ws.add_chart(chart, positions[idx])

    wb.calculation.fullCalcOnLoad = True
    wb.save(excel_path)
    print(f"Feuille ANALYSE_METEO créée avec {len(groupes)} graphiques.")


def finaliser_avec_excel(excel_path):
    """
    Ouvre le classeur dans Excel, force le calcul complet puis sauvegarde.
    openpyxl écrit les formules sans aucune valeur calculée : Excel construit
    alors les graphiques avant d'avoir calculé le tableau, et le lien entre
    le graphique et les cellules peut rester "mort".
    En laissant Excel recalculer et sauvegarder lui-même, le graphique est
    reconstruit avec les bonnes valeurs et se met à jour avec le filtre.
    Nécessite Excel installé et le fichier fermé dans Excel.
    """
    import os

    try:
        import xlwings as xw
    except ImportError:
        print("xlwings n'est pas installé : pip install xlwings")
        return

    chemin = os.path.abspath(str(excel_path))

    app = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.api.Calculation = -4105  # xlCalculationAutomatic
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