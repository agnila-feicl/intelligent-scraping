

from bs4 import BeautifulSoup
import sys

from urllib.parse import urljoin
import json
import re

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")



def get_text_clean(el):
    if not el:
        return ""
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip()

def get_text_if_not_none(e):
    if e:
        return e.text.strip()
    return None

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

def extraire_stock(web_data):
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

def extraire_unit_price(web_data):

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
        return extraire_stock(web_data)

    if cle_selecteur == "bloc_unit_price":
        return extraire_unit_price(web_data)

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