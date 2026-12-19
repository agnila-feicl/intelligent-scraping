import requests 
from bs4 import BeautifulSoup
import sys

from pathlib import Path
from urllib.parse import urljoin
import json


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def telecharger_fichier (url_file, path_file, header=None):
    r = requests.get(url_file, headers=header, stream=True, timeout=30)
    r.raise_for_status()
    with open (path_file, "wb") as f:
        for chunk in r.iter_content(chunk_size=8192):
            if chunk:
                f.write(chunk)
    print ("Fin du téléchargement")

def recuperer_le_vrai_lien_telecharger_ensuite (url, html_lien, titre, header=None):

# Récuperer le lien des pdf et les telecharger ensuite
    if html_lien and html_lien.get("href"):
        lien_pdf = urljoin (url, html_lien.get("href"))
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
            
            print (f"{titre} est en cours de téléchargement...")
            return telecharger_fichier (vrai_lien, fichier_pdf, header=header)
        else:
            print(f"Le fichier {titre}.pdf est déja présent à l'adresse {fichier_pdf}")