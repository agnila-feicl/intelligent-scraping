

from openpyxl import Workbook, load_workbook
from pathlib import Path

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

premiere_execution = 1

def calculer_la_plage_actuelle_du_tableau(feuille):
    if feuille.max_row < 2 or feuille.max_column < 1:
        feuille.tables.clear()
        return

    # S'assure que tous les en-têtes (ligne 1) sont non vides et uniques
    noms_vus = {}
    for col_idx in range(1, feuille.max_column + 1):
        cell = feuille.cell(row=1, column=col_idx)
        texte = str(cell.value).strip() if cell.value is not None else ""
        if not texte:
            texte = f"Colonne_{col_idx}"
        if texte in noms_vus:
            noms_vus[texte] += 1
            texte = f"{texte}_{noms_vus[texte]}"
        else:
            noms_vus[texte] = 1
        cell.value = texte

    # Recrée proprement la table sur la plage exacte
    feuille.tables.clear()

    derniere_colonne = get_column_letter(feuille.max_column)
    derniere_ligne = feuille.max_row
    plage = f"A1:{derniere_colonne}{derniere_ligne}"

    tableau_feuille = Table(displayName="Tableau_Composants", ref=plage)
    tableau_feuille.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    feuille.add_table(tableau_feuille)

def exthetique_des_cellules(feuille):
# Activer le retour à la ligne sur les cellules pour éviter le débordement
    for row in feuille.iter_rows(
        min_row=1, max_row=feuille.max_row, min_col=1, max_col=feuille.max_column
    ):
        for cell in row:
            cell.alignment = Alignment(wrap_text=False, vertical="top")

# Ajuster la largeur de chaque colonne selon le contenu des cellules
    for col in feuille.columns:
        col_lettre = get_column_letter(col[0].column)
        largeur_max = max(len(str(cell.value or "")) for cell in col)
        if largeur_max > 30:
            largeur_max = 20        
        feuille.column_dimensions[col_lettre].width = largeur_max + 4

def creer_la_feuille_exel(liste_valeur_de_colonne, nom_colonne_composant):
    global premiere_execution
# Si la feuille exel existe deja    
    fichier_exel = Path("Bom.xlsx")
    if fichier_exel.exists():
        classeur = load_workbook(fichier_exel)
    else:
        classeur = Workbook()

    feuille = classeur.active
    feuille.title = "Tableau de Composant"

    # Ajouter les en-têtes uniquement si la feuille est vide
    #if feuille.max_row == 1 and feuille["A1"].value is None:
    if premiere_execution:
        feuille.delete_rows(1, amount=feuille.max_row)
        feuille.append(nom_colonne_composant)
        premiere_execution = 0

    # Ajouter la ligne de valeurs
    #print (liste_valeur_de_colonne)
    for val_colonne in liste_valeur_de_colonne:
        feuille.append(val_colonne)
    #    print (val_colonne)
        
    calculer_la_plage_actuelle_du_tableau(feuille)

    exthetique_des_cellules(feuille)

    classeur.save(fichier_exel)
    classeur.close()
