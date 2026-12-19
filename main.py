import requests 
from bs4 import BeautifulSoup
import sys

from extraire_info import extraire_infos_main_dict, get_text_if_not_none
from feuille_exel import creer_la_feuille_exel
from telecharger_PDF import recuperer_le_vrai_lien_telecharger_ensuite
from pathlib import Path
from urllib.parse import urljoin

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import threading
import time


HEADER = {"User-Agent" : "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36"}
x=0
liste_information = []
url_liste = []
selecteurs_lcsc = {
    "title_page": ("h1", "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"),

    "bloc_main_information": ("div", "mt-3"),

    "bloc_stock": ("div", "flex justify-between flex-wrap"),

    "bloc_unit_price": ("div", "mt-[16px]"),

    "bloc_first_table_information": ("div", "mt-[16px]"),

    "bloc_second_table_information": ("div", "md:ml-[20px] md:flex-1 md:min-w-0"),
}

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


def recuperer_url_composants ():
    global url_liste
    with open("liens.txt", "r", encoding="utf-8") as fichier:
        for ligne in fichier:
            url = ligne.strip()
            if url:
                url_liste.append(url)
    print(f"{len(url_liste)} URL(s) trouvée(s).")            
    return url_liste

def faire_requests(url):

    time.sleep(2)
    try:
        response = requests.get(url, headers=HEADER, timeout=15)
        response.raise_for_status()            
    except requests.RequestException as err:
        print(f"Erreur requête pour {url} : {err}")
        return
    response.encoding = response.apparent_encoding
    soup = BeautifulSoup(response.text, "html5lib")

    f = open ("LCSC.html", "w", encoding= "utf-8")
    f.write(response.text)
    f.close

    return soup

def main_programme():
    url_liste = recuperer_url_composants()
    thread_telechargement = []

    for url in url_liste:
        soup = faire_requests(url)

        ligne_composant = {}
        liste_valeur_de_colonne = []

        for cle_selecteur in selecteurs_lcsc:
            infos = extraire_infos_main_dict(soup, cle_selecteur) # Il relache une info pour chaque element de selecteurs_lcsc
            if isinstance(infos, dict):
                ligne_composant.update(infos) # Si elles existent, elle sont rassemblée pour former un gros dictionnaire 
        for cle in cle_voulu:
            liste_valeur_de_colonne.append(ligne_composant.get(cle, "-"))

        liste_information.append(liste_valeur_de_colonne)
        titre  = get_text_if_not_none(soup.find("h1", class_ = "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px] cursor-pointer"))
        html_lien = soup.find("a" , class_ = "inline-flex text-primary hover:underline")

        t2 = threading.Thread(
            target=recuperer_le_vrai_lien_telecharger_ensuite, 
            args = (url, html_lien, titre,), 
            kwargs = {"header" : HEADER},  
            name= f"telechargement{x}")

        t2.start()
        thread_telechargement.append(t2)

    for tt in thread_telechargement:
            tt.join()

print ("Start")

main_programme()
creer_la_feuille_exel(liste_information,nom_colonne_composant)   

print("===Fin===")