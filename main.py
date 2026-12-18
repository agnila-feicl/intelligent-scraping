import requests 
from bs4 import BeautifulSoup
import sys

from openpyxl import Workbook, load_workbook
from pathlib import Path
from urllib.parse import urljoin
import json
import re
import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
import threading
import time


premiere_execution = 1
liste_valeur_de_colonne = []
nom_colonne_composant = [
"Manufacturer Part",
"Reference LCLC",
"Size component",
"Comment"
"+10"
]
lock = threading.Lock()
semaphore = threading.Semaphore(3)
HEADER = {"User-Agent" : "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36"}

selecteurs_lcsc = {
    "title_page": ("h1", "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"),

    "bloc_main_information": ("div", "mt-3"),

    "bloc_stock": ("div", "flex justify-between flex-wrap"),

    "bloc_unit_price": ("div", "mt-[16px]"),

    "bloc_first_table_information": ("div", "mt-[16px]"),

    "bloc_second_table_information": ("div", "md:ml-[20px] md:flex-1 md:min-w-0"),
}

def get_text_clean(el):
    if not el:
        return ""
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip()

def get_text_if_not_none(e):
    if e:
        return e.text.strip()
    return None

def telecharger_fichier (url_file, path_file, header=None):
    r = requests.get(url_file, headers=header, stream=True, timeout=30)
    r.raise_for_status()
    with open (path_file, "wb") as f:
        for chunk in r.iter_content(chunk_size=8192):
            if chunk:
                f.write(chunk)

def recuperer_le_vrai_lien_telecharger_ensuite (html_lien, titre, header=None):

# Récuperer le lien des pdf et les telecharger ensuite
    if html_lien and html_lien.get("href"):
        lien_pdf = urljoin (url, html_lien.get("href"))
        print (lien_pdf)
        dossier_url = Path("PDF")
        dossier_url.mkdir(parents=True, exist_ok=True)
        fichier_pdf = dossier_url / f"{titre}.pdf"

        if not fichier_pdf.exists():
            reponse=requests.get(lien_pdf, headers=header)
            reponse.raise_for_status()
            html=reponse.text
            petite_soup=BeautifulSoup(html, "html5lib")
            data=json.loads(petite_soup.find("script", id="__NEXT_DATA__").string)
            if not data:
                return print ("Erreur1")
            vrai_lien=data.get("props", {}).get("pageProps", {}).get("previewPdfUrl")
            if not vrai_lien:
                return print ("Erreur2")
            return telecharger_fichier (vrai_lien, fichier_pdf, header=header)
        else:
            print(f"Le fichier {titre}.pdf existe déjà")

# def calculer_la_plage_actuelle_du_tableau(feuille):
#      # Calculer la plage actuelle du tableau
#         if feuille.max_row >= 2 and feuille.max_column >= 1:
#             derniere_colonne = get_column_letter(feuille.max_column)
#             derniere_ligne = feuille.max_row
#             plage = f"A1:{derniere_colonne}{derniere_ligne}"
    
#             nom_tableau = "Table"
#             if nom_tableau not in feuille.tables:
#                 tableau_feuille = Table(displayName=nom_tableau, ref=plage)
#                 tableau_feuille.tableStyleInfo = TableStyleInfo(
#                     name="TableStyleMedium9",
#                     showFirstColumn=False,
#                     showLastColumn=False,
#                     showRowStripes=True,
#                     showColumnStripes=False,
#                 )
#                 feuille.add_table(tableau_feuille)
#             else:
#                 feuille.tables[nom_tableau].ref = plage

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
            cell.alignment = Alignment(wrap_text=True, vertical="top")

# Ajuster la largeur de chaque colonne selon le contenu des cellules
    for col in feuille.columns:
        col_lettre = get_column_letter(col[0].column)
        largeur_max = max(len(str(cell.value or "")) for cell in col)
        if largeur_max > 30:
            largeur_max = 30        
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

def get_next_data_webdata(soup):
    script = soup.find("script", id="__NEXT_DATA__")
    if not script or not script.string:
        return {}
    try:
        data = json.loads(script.string)
        return (
            data.get("props", {})
            .get("pageProps", {})
            .get("webData", {})
        )
    except (json.JSONDecodeError, TypeError):
        return {}

def extraire_title(soup, web_data):
    h1 = soup.find("h1")
    if h1:
        # Clone/extrait le texte en ignorant les SVG internes
        for svg in h1.find_all("svg"):
            svg.decompose()
        titre = get_text_clean(h1)
        if titre:
            return {"title": titre}
    if web_data.get("title"):
        return {"title": web_data["title"]}
    return {}

def extraire_stock(soup, web_data):
    bloc = soup.find("div", attrs={"data-spm": "jgq"})
    if bloc and not bloc.find(attrs={"aria-busy": "true"}):
        # Cherche un texte mentionnant "stock" si présent dans le DOM rendu
        for el in bloc.find_all(["span", "div"]):
            if not el.find(["span", "div"]):
                txt = get_text_clean(el)
                if "stock" in txt.lower() and any(ch.isdigit() for ch in txt):
                    return {"In stock": txt}

    # Repli fiable via __NEXT_DATA__
    if web_data:
        stock_num = web_data.get("stockNumber")
        dom = (web_data.get("domesticStockVO") or {}).get("total", 0)
        ov = (web_data.get("overseasStockVO") or {}).get("total", 0)
        total = stock_num if stock_num is not None else (dom + ov)
        return {
            "In stock": total,
            "domestic_stock": dom,
            "overseas_stock": ov,
        }
    return {}

def extraire_unit_price(soup, web_data):
    table = soup.find("table", class_=lambda c: c and "priceTable" in c.split())
    if table:
        tbody = table.find("tbody")
        premiere_ligne = tbody.find("tr") if tbody else None
        if premiere_ligne:
            cellules = premiere_ligne.find_all("td")
            if len(cellules) >= 2:
                qte = get_text_clean(cellules[0])
                span_prix = cellules[1].find("span") or cellules[1]
                print(span_prix)
                prix = get_text_clean(span_prix)
                if qte and prix:
                    return {
                        "Qty": qte,
                        "Unit Price": prix,
                    }

    # Repli via __NEXT_DATA__ si le tableau n'est pas dans le DOM
    price_list = web_data.get("productPriceList") or []
    if price_list:
        premier = price_list[0]
        qte = premier.get("ladder")
        prix = premier.get("currencyPrice") or premier.get("productPrice")
        symbol = web_data.get("currencySymbol") or "$"
        if qte is not None and prix is not None:
            infos = {"Qty": f"{qte}+","Unit Price": f"{symbol}{prix}"}
            return infos

    return {}

def extraire_tableaux_bas(soup, colonne_index=0):
    """
    Extrait les lignes des tableaux 'Products Specifications' (data-spm="ssx").
    colonne_index=0 pour le tableau de gauche, 1 pour celui de droite (sur desktop).
    """
    section = soup.find("div", attrs={"data-spm": "ssx"})
    if not section:
        return {}

    desktop_wrap = section.find("div", class_=lambda c: c and "md:flex" in c)
    conteneur = desktop_wrap if desktop_wrap else section

    # Chaque sous-bloc direct de md:flex correspond à une colonne de tableau
    colonnes = conteneur.find_all("div", recursive=False)
    if colonne_index >= len(colonnes):
        return {}

    infos = {}
    for tr in colonnes[colonne_index].find_all("tr"):
        tds = tr.find_all("td")
        if len(tds) < 2:
            continue
        cle = get_text_clean(tds[0]).rstrip(" :")
        cible = tds[1].find(["span", "a"]) or tds[1]
        valeur = get_text_clean(cible)
        if cle and valeur:
            infos[cle] = valeur
    return infos

def extraire_infos_main_dict(soup, cle_selecteur):
    web_data = get_next_data_webdata(soup)

    if cle_selecteur == "title_page":
        return extraire_title(soup, web_data)

    if cle_selecteur == "bloc_stock":
        return extraire_stock(soup, web_data)

    if cle_selecteur == "bloc_unit_price":
        return extraire_unit_price(soup,web_data)

    if cle_selecteur == "bloc_first_table_information":
        return extraire_tableaux_bas(soup, colonne_index=0)

    if cle_selecteur == "bloc_second_table_information":
        return extraire_tableaux_bas(soup, colonne_index=1)

    if cle_selecteur == "bloc_main_information":
        infos = {}
        for tr in soup.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 2:
                continue
            cle = get_text_clean(tds[0]).rstrip(" :")
            if not cle:
                continue
            # Cherche en priorité un <span> ou <a> contenant du texte, sinon le <td>
            candidats = [
                el for el in tds[1].find_all(["span", "a"])
                if get_text_clean(el)
            ]
            cible = candidats[0] if candidats else tds[1]
            valeur = get_text_clean(cible)
            if valeur and cle not in infos:
                infos[cle] = valeur
        return infos
        
    return {"Error": "unknown"}

def recuperer_url_composants_faire_requests():
  soup_liste = []
  url_liste = []

  with open("liens.txt", "r", encoding="utf-8") as fichier:
    for ligne in fichier:
      url = ligne.strip()
      if url:
        url_liste.append(url)

  print(f"{len(url_liste)} URL(s) trouvée(s).")

  for url in url_liste:
    time.sleep(1)
    try:
      response = requests.get(url, headers=HEADER, timeout=15)
      response.raise_for_status()
    except requests.RequestException as err:
      print(f"Erreur requête pour {url} : {err}")
      continue

    response.encoding = response.apparent_encoding
    soup = BeautifulSoup(response.text, "html5lib")
    soup_liste.append(soup)

    f = open ("LCSC.html", "w", encoding= "utf-8")
    f.write(response.text)
    f.close

  return soup_liste

x=0
thread_info = []
thread_telechargement = []
liste_info = []
libelle_exel = []
cle_voulu = [
    "title",
    "Manufacturer",
    "MPN",
    "LCSC Part #",
    "Package",
    "Key Attributes",
    "Alternative Parts",
    "In stock",
    "Qty",
    "Unit Price",
    "Category"
]

nom_colonne_composant = [
    "Title page",
    "Manufacturer",
    "Manufacturer Part number",
    "LCSC Part number",
    "Size",
    "Comment",
    "Alternative Parts",
    "In stock",
    "Quantity",
    "Price",
    "Category"
]

liste_information = []
liste_valeur_de_colonne=[]
liste_valeur=[]

print ("Start")

soup_liste = recuperer_url_composants_faire_requests()
lignes_excel = []

for soup in soup_liste:
    ligne_composant = {}

    for cle_selecteur in selecteurs_lcsc:
        infos = extraire_infos_main_dict(soup, cle_selecteur) # Il relache une info pour chaque element de selecteurs_lcsc
        if isinstance(infos, dict):
            ligne_composant.update(infos) # Si elles existent, elle sont rassemblée pour former un gros dictionnaire 
    for cle in cle_voulu:
        liste_valeur_de_colonne.append(ligne_composant.get(cle, "-"))

    liste_information.append(liste_valeur_de_colonne)
    liste_valeur_de_colonne = []

print (liste_information)

creer_la_feuille_exel(liste_information,nom_colonne_composant)   


#print(liste_information)

#     if ligne_composant:
#         lignes_excel.append(ligne_composant) # Ensuite toutes les bibliotheque de chacun des composant sont mise dans une liste

# for ligne in lignes_excel:
#     for cle in cle_voulu:
#         liste_information.append(ligne.get(cle, "-"))
# print(liste_information)

print("===Fin===")











# def extraire_infos_main_dict(soup, cle_selecteur):

#     if cle_selecteur not in selecteurs_lcsc: return {}
#     bloc_principal = soup.find(selecteurs_lcsc[cle_selecteur][0], class_=selecteurs_lcsc[cle_selecteur][1])

#     if not bloc_principal:
#         return {}
    
#     infos = {}

#     if cle_selecteur in ("bloc_main_information", "bloc_first_table_information", "bloc_second_table_information"):
#         for ligne in bloc_principal.find_all("tr"):
#             cellules = ligne.find_all("td")
#             if len(cellules) < 2:
#                 continue
#             cle = get_text_if_not_none(cellules[0])
#             cible = cellules[1].find(["span", "a"])
#             valeur = get_text_if_not_none(cible)

#             if cle and valeur:
#                 cle_propre = cle.rstrip(" :")
#                 infos[cle_propre] = valeur
#         return infos
  
#     elif cle_selecteur in ("bloc_unit_price","title_page"):

#         valeurs_finales = [
#             texte
#             for div in bloc_principal.find_all("div", class_=True)
#             if not div.find("div") and (texte := get_text_if_not_none(div))
#         ]

#         entetes = valeurs_finales[:4]
#         ligne = valeurs_finales[4:8]
#         total = valeurs_finales[8] if len(valeurs_finales) > 8 else None

#         infos = dict(zip(entetes, ligne))
#         if total:
#             infos["Total"] = total
#         return infos

#     elif cle_selecteur == "bloc_stock" :
#         info = get_text_if_not_none(bloc_principal.find("span"))
#         if info :
#             return {"In stock": info}
    
#     return{"Error":"unknow"}



# def recuperer_url_composants_faire_requests():
#     html_liste = []
#     soup_liste = []
#     url_liste = []
#     with open("liens.txt", "r", encoding="utf-8") as fichier:
#         # Pour chaque url du fichier lien.txt
#         for ligne in fichier:
#             if ligne:
#                 print(ligne)
#                 url_liste = ligne.strip()
#             print("==Fin des ligne du fichier lien.txt==")
#         fichier.close()
    
#     for url in url_liste:
#         time.sleep(1)
#         # Faire une requests
#         try:
#             response = requests.get(url, headers=HEADER)
#         except:
#             print(f"code d'erreur {response.status_code}")

#         response.encoding = response.apparent_encoding
    
#         if response.status_code == 200:
#             html_liste = response.text
#             for html in html_liste:
#                 soup_liste = BeautifulSoup(html, "html5lib")
#     return soup_liste



    # if cle_selecteur == "bloc_main_information":
    #     infos = {}
    #     for tr in soup.find_all("tr"):
    #         tds = tr.find_all("td")
    #         if len(tds) < 2:
    #             continue
    #         cle = get_text_clean(tds[0]).rstrip(" :")
    #         if not cle:
    #             continue
    #         # Cherche en priorité un <span> ou <a> contenant du texte, sinon le <td>
    #         candidats = [
    #             el for el in tds[1].find_all(["span", "a"])
    #             if get_text_clean(el)
    #         ]
    #         cible = candidats[0] if candidats else tds[1]
    #         valeur = get_text_clean(cible)
    #         if valeur and cle not in infos:
    #             infos[cle] = valeur
    #     return infos


#     titre  = get_text_if_not_none(soup.find("h1", class_ = "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"))
#     html_lien = soup.find("a" , class_ = "inline-flex text-primary hover:underline")

#     t2 = threading.Thread(
#         target=recuperer_le_vrai_lien_telecharger_ensuite, 
#         args = (html_lien, titre,), 
#         kwargs = {"header" : HEADER},  
#         name= f"telechargement{x}")

#     t2.start()
#     thread_telechargement.append(t2)


# for tt in thread_info:
#     tt.join()

# creer_la_feuille_exel(liste_valeur_de_colonne,nom_colonne_composant)

# for ttt in thread_telechargement:
#     ttt.join()

    # t = threading.Thread(
    #     target=extraire_les_informations, 
    #     args = (soup,),
    #     name= f"extract_info{x}")
    # t.start()
    # thread_info.append(t)

# selecteurs_lcsc = {
#     "title_page": {
#         "bloc": ("h1", "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"),
#         "items": None,
#     },
#     "bloc_main_information": {
#         "bloc": ("div", "mt-3"),
#         "items": ("span", "break-all cursor-pointer text-major2"),
#     },
#     "bloc_stock": {
#         "bloc": ("div", "flex justify-between flex-wrap"),
#         "items": ("div", "w-[25%] text-major2"),
#     },
#     "bloc_unit_price": {
#         "bloc": ("div", "flex mt-[6px] text-[14px]"),
#         "items": None,
#     },
#     "bloc_first_table_information": {
#         "bloc": ("div", "md:flex-1 md:min-w-0"),
#         "items": None,
#     },
#     "bloc_second_table_information": {
#         "bloc": ("div", "md:ml-[20px] md:flex-1 md:min-w-0"),
#         "items": None,
#     },




# def extraire_les_informations(soup):

#     liste_info_rechercher = ()

#     # Recuperer les information rechercher
#     titre_page = soup.find(balise_html_dictionnaire["title_page"][0], class_ = balise_html_dictionnaire["title_page"][1])
#     bloc_main_information = soup.find(balise_html_dictionnaire["bloc_main_information"][0], class_ = balise_html_dictionnaire["bloc_main_information"][1])
#     # bloc_stock = soup.find(balise_html_dictionnaire["bloc_stock"][0], class_ = balise_html_dictionnaire["bloc_stock"][1])
#     # bloc_first_table_information = soup.find(balise_html_dictionnaire["bloc_first_table_information"][0], class_ = balise_html_dictionnaire["bloc_first_table_information"][1])
#     # bloc_second_table_information = soup.find(balise_html_dictionnaire["bloc_second_table_information"][0], class_ = balise_html_dictionnaire["bloc_second_table_information"][1])

#     liste_main_information = bloc_main_information.find_all("span", class_ = "break-all cursor-pointer text-major2")
#     liste_main_information.append()   


#     # Creer des liste d'info et les placer dans la feuille exel
#     valeur_de_colonne = [info.text.strip() for info in information_composant]
#     with lock:
#         liste_valeur_de_colonne.append(valeur_de_colonne)


# Aperçu dans la console (1 dictionnaire = 1 ligne)
#for ligne in lignes_excel: # Pour chaque dictionnaire de la liste
    
# Export direct vers Excel en choisissant les colonnes souhaitées
# df = pd.DataFrame(lignes_excel)
# print(df)

# soup_liste = recuperer_url_composants_faire_requests()
# for soup in soup_liste:
#     for cle_selecteur in selecteurs_lcsc:
#         liste_info.append(extraire_infos_main_dict(soup, cle_selecteur))
#     for i in liste_info:
#         #for j in i:
#         print (i)
       
# print("==Fin==")
