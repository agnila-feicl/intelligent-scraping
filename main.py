import requests 
from bs4 import BeautifulSoup
import sys

from openpyxl import Workbook, load_workbook
from pathlib import Path
from urllib.parse import urljoin
import json

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
import threading
import time


premiere_execution = 1
liste_valeur_de_colonne = []
nom_colonne_composant = [
"Manufacturer Part",
"Reference LCLC",
"Size component",
"Comment"
]
lock = threading.Lock()
semaphore = threading.Semaphore(3)
HEADER = {"User-Agent" : "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36"}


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

def creer_la_feuille_exel(liste_valeur_de_colonne, nom_colonne_composant):
    global premiere_execution

    fichier_exel = Path("Bom.xlsx")
    if fichier_exel.exists():
        classeur = load_workbook(fichier_exel)
    else:
        classeur = Workbook()

    feuille = classeur.active
    feuille.title = "Tableau de Composant"

    # Ajouter les en-têtes uniquement si la feuille est vide
    if premiere_execution == 1:
        feuille.delete_rows(1, amount=feuille.max_row)
        feuille.append(nom_colonne_composant)
        premiere_execution = 0

#    if feuille.max_row == 1 and feuille["A1"].value is None:
        

    # Ajouter la ligne de valeurs
    for val_colonne in liste_valeur_de_colonne:
        feuille.append(val_colonne)

    # Calculer la plage actuelle du tableau
    if feuille.max_row >= 2 and feuille.max_column >= 1:
        derniere_colonne = get_column_letter(feuille.max_column)
        derniere_ligne = feuille.max_row
        plage = f"A1:{derniere_colonne}{derniere_ligne}"

        nom_tableau = "Table"
        if nom_tableau not in feuille.tables:
            tableau_feuille = Table(displayName=nom_tableau, ref=plage)
            tableau_feuille.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium9",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            feuille.add_table(tableau_feuille)
        else:
            feuille.tables[nom_tableau].ref = plage

    # Ajuster la largeur de chaque colonne selon le contenu des cellules
    for col in feuille.columns:
        col_lettre = get_column_letter(col[0].column)
        largeur_max = max(len(str(cell.value or "")) for cell in col)
        feuille.column_dimensions[col_lettre].width = largeur_max + 4

    classeur.save(fichier_exel)
    classeur.close()

def extraire_les_informations(soup):

# Recuperer les information rechercher                
    information_composant = soup.find_all("span", class_ = "break-all cursor-pointer text-major2")

# Creer des liste d'info et les placer dans la feuille exel
    valeur_de_colonne = [info.text.strip() for info in information_composant]
    with lock:
        liste_valeur_de_colonne.append(valeur_de_colonne)

x=0
thread_info = []
thread_telechargement = []

print ("Start")

# Pour chaque url du fichier lien.txt
with open("liens.txt", "r", encoding="utf-8") as fichier:
    for ligne in fichier:
        url = ligne.strip()
        if url:
            print(url)
            with semaphore:
                # Faire une requette .get 
                response = requests.get(url, headers=HEADER)
                response.encoding = response.apparent_encoding
                time.sleep(1)
                x+=1
                # Si la requette est accepter...
                if response.status_code == 200:
                    html = response.text
                    # f = open ("LCSC.html","w",encoding="utf-8")
                    # f.write(html)
                    # f.close()
                    soup = BeautifulSoup(html, "html5lib")

                    t = threading.Thread(
                        target=extraire_les_informations, 
                        args = (soup,), 
                        name= f"Thread_extraction_info {x}")
                    
                    t.start()
                    thread_info.append(t)
                    titre  = get_text_if_not_none(soup.find("h1", class_ = "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"))
                    html_lien = soup.find("a" , class_ = "inline-flex text-primary hover:underline")

                    t2 = threading.Thread(
                        target=recuperer_le_vrai_lien_telecharger_ensuite, 
                        args = (html_lien, titre,), 
                        kwargs = {"header" : HEADER},  
                        name= f"Thread_telechargement {x}")
                    
                    t2.start()
                    thread_telechargement.append(t2)


    print("==Fin des urls==")

    for tt in thread_info:
        tt.join()

    creer_la_feuille_exel(liste_valeur_de_colonne,nom_colonne_composant)

    for ttt in thread_telechargement:
        ttt.join()
       
print("==Fin==")


# https://fr.moonbooks.org/Articles/Obtenir-une-liste-des-liens-dune-page-HTML-en-python/


# f = open ("LCSC.html","w",encoding="utf-8")
# f.write(html)
# f.close()

# print(titre)
# for info, titre_info in zip(information_composant , titre_information_composant):
#     info = info.text.strip()
#     print(f"{titre_info} --> {info}")

# print("Code HTTP :", response.status_code)
# print("URL finale :", response.url)
# print("Type de contenu :", response.headers.get("Content-Type"))
# print("Début de la réponse :", response.text[:500])

# # Ingredients 
# div_ingredient = soup.find ("div", class_= "ingredients")
# e_ingredients = div_ingredient.find_all("p")
# for e_ingredients in e_ingredients:
#     print ("INGREDIENT", e_ingredients.text)

# # Preparations
# e_preparation_etape =  soup.find_all("td", class_ = "preparation_etape")
# for e_preparation_etape in e_preparation_etape:
#     print (e_preparation_etape.text)


# def extract_product_page_infos (html):
#     info = {}
#     info ["title"] = ""
#     info ["nb_ratings"] = 0
#     info ["price"] = 0.0
#     info ["description"] = ""

#     bs =BeautifulSoup (html, "htlm5lib")
#     info ["title"] = get_text_if_not_none(bs.find("", class_ = ""))
#     info ["nb_ratings"] = 0
#     nb_rating_text = (get_text_if_not_none(bs.find("", class_ = ""))).split()[0]
#     if nb_rating_text.isdigit():
#         info ["nb_ratings"] = int(nb_rating_text)
