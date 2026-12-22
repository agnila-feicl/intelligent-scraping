import requests 
from bs4 import BeautifulSoup
import sys

from extraire_info import extraire_infos_main_dict, get_text_if_not_none
from feuille_exel import creer_la_feuille_exel
from telecharger_PDF import recuperer_le_vrai_lien_telecharger_ensuite
from pathlib import Path
from urllib.parse import urljoin
from lire_bom_cao_et_liens import lire_bom_cao_et_liens
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import threading
import time
import customtkinter as ctk

HEADER = {"User-Agent" : "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36"}
x=0
liste_information = []
liste_information_V2 = []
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
    ("title", "Title page", False),
    ("Manufacturer", "Manufacturer", False),
    ("MPN", "Manufacturer Part number", True),
    ("LCSC Part #", "LCSC Part number", True),
    ("Package", "Size", False),
    ("Key Attributes", "Comment", True),
    ("Alternative Parts", "Alternative Parts", False),
    ("In stock", "In stock", False),
    ("Qty", "Qty for price", False),
    ("Unit Price", "Price for qty", False),
    ("Category", "Category", False)
]

nom_colonne_composant = []
nom_colonne_composant_V2 = []
path_commande = "Bom_commande.xlsx"
path = "info_composant.xlsx"
security = [
    "Title page",
    "Manufacturer",
    "Manufacturer Part number",
    "LCSC Part number",
    "Size",
    "Comment",
    "Alternative Parts",
    "In stock",
    "Price",
    "Category",
    "_url_lcsc", 
]

MODE_COMMANDE = True
TELECHARGEMENT = True
INTERVALE_REQUETES = 2

# Valeurs par défaut de cle_voulu : (clé LCSC, nom colonne Excel, actif en mode commande)
CLE_VOULU_DEFAUT = list(cle_voulu)

class ApplicationBOM(ctk.CTk):

  def __init__(
      self,
      chemin_bom="SMT-ASSY.xlsx",
      fichier_commande_defaut="Bom_commande.xlsx",
      fichier_infos_defaut="info_composant.xlsx",
  ):
    super().__init__()
    self.title("Export BOM LCSC / CAO")
    self.geometry("580x800+100+0")

    self.fichier_commande_defaut = fichier_commande_defaut
    self.fichier_infos_defaut = fichier_infos_defaut

    self.var_mode_commande = ctk.BooleanVar(value=MODE_COMMANDE)
    self.var_perso_sortie = ctk.BooleanVar(value=False)
    self.options_vars = []
    self.var_telechargement = ctk.BooleanVar(value=TELECHARGEMENT)
    #self.var_intervalle_actif = ctk.BooleanVar(value=bool(INTERVALE_REQUETES > 0))
    self.var_intervalle_actif = ctk.BooleanVar(
    value=bool(INTERVALE_REQUETES > 0)
    )
    self._construire_ui(chemin_bom)
    self._actualiser_visibilite_options()
    self._actualiser_visibilite_sortie()

  def _construire_ui(self, chemin_bom):
    # --- Fichier source ---
    cadre_source = ctk.CTkFrame(self, fg_color="transparent")
    cadre_source.pack(padx=16, pady=(14, 6), fill="x")

    ctk.CTkLabel(cadre_source, text="Fichier BOM source :").pack(anchor="w")
    self.entry_source = ctk.CTkEntry(cadre_source)
    self.entry_source.insert(0, chemin_bom)
    self.entry_source.pack(pady=(4, 0), fill="x")

    # --- Sélecteur mode commande ---
    self.switch_mode = ctk.CTkSwitch(
        self,
        text="Mode Passer Commande (filtre les colonnes à ajouter au fichier source)",
        variable=self.var_mode_commande,
        command=self._actualiser_visibilite_options,
    )
    self.switch_mode.pack(padx=16, pady=(10, 6), anchor="w")

    # --- Options colonnes en mode commande ---
    self.cadre_options = ctk.CTkScrollableFrame(
        self, label_text="Colonnes LCSC en mode commande (True / False)"
    )
    self.cadre_options.pack(padx=16, pady=6, fill="both", expand=True)

    for cle_lcsc, nom_col, actif in CLE_VOULU_DEFAUT:
      var = ctk.BooleanVar(value=bool(actif))
      cb = ctk.CTkCheckBox(
          self.cadre_options,
          text=f"{nom_col}  ({cle_lcsc})",
          variable=var,
      )
      cb.pack(padx=10, pady=4, anchor="w")
      self.options_vars.append((cle_lcsc, nom_col, var))

    self.btn_reset = ctk.CTkButton(
        self,
        text="Réinitialiser options de base",
        fg_color="gray35",
        hover_color="gray25",
        command=self._reinitialiser_options,
    )
    self.btn_reset.pack(padx=16, pady=(0, 8))

    # --- Options telehargement / intervale ---
    cadre_perf = ctk.CTkFrame(self, fg_color="transparent")
    cadre_perf.pack(padx=16, pady=(4, 6), fill="x")

    self.cb_telechargement = ctk.CTkCheckBox(
        cadre_perf,
        text="Activer les téléchargements (TELECHARGEMENT)",
        variable=self.var_telechargement,
    )
    self.cb_telechargement.pack(pady=2, anchor="w")

    # Champ affiché pour le temps d'intervale
    self.cb_intervalle = ctk.CTkCheckBox(
        cadre_perf,
        text=f"Pause entre requettes par défaut ({INTERVALE_REQUETES}s)",
        variable=self.var_intervalle_actif,
        command=self._actualiser_champ_intervalle,
    )
    self.cb_intervalle.pack(pady=2, anchor="w")

    # Champ affiché quand la case est décochée
    self.entry_intervalle = ctk.CTkEntry(
        cadre_perf,
        placeholder_text="Durée de pause en secondes (ex: 1.5 ou 0)",
    )
    self.entry_intervalle.insert(0, str(INTERVALE_REQUETES))

    # Appel initial pour afficher ou masquer selon l'état de la case
    self._actualiser_champ_intervalle()


    # --- Optionnel : noms des fichiers de sortie ---
    self.cb_perso_sortie = ctk.CTkCheckBox(
        self,
        text="Optionnel : personnaliser les noms des fichiers de sortie",
        variable=self.var_perso_sortie,
        command=self._actualiser_visibilite_sortie,
    )
    self.cb_perso_sortie.pack(padx=16, pady=(6, 4), anchor="w")

    self.cadre_sortie = ctk.CTkFrame(self)
    ctk.CTkLabel(self.cadre_sortie, text="Nom du fichier à passer pour la commande :").pack(
        padx=10, pady=(8, 2), anchor="w"
    )
    self.entry_sortie_commande = ctk.CTkEntry(self.cadre_sortie)
    self.entry_sortie_commande.insert(0, self.fichier_commande_defaut)
    self.entry_sortie_commande.pack(padx=10, pady=(0, 6), fill="x")

    ctk.CTkLabel(
        self.cadre_sortie, text="Nom du fichier pour les infomations completes :"
    ).pack(padx=10, pady=(2, 2), anchor="w")
    self.entry_sortie_infos = ctk.CTkEntry(self.cadre_sortie)
    self.entry_sortie_infos.insert(0, self.fichier_infos_defaut)
    self.entry_sortie_infos.pack(padx=10, pady=(0, 10), fill="x")

    # --- Lancement et statut ---
    self.btn_lancer = ctk.CTkButton(
        self,
        text="Générer Excel",
        command=self._lancer_traitement,
    )
    self.btn_lancer.pack(padx=16, pady=(10, 8))

    self.label_statut = ctk.CTkLabel(self, text="Prêt.")
    self.label_statut.pack(padx=16, pady=(0, 12))

  def _actualiser_champ_intervalle(self):
    if self.var_intervalle_actif.get():
      self.entry_intervalle.pack_forget()
    else:
      self.entry_intervalle.pack(pady=(4, 4), fill="x")

  def _actualiser_visibilite_options(self):
    if self.var_mode_commande.get():
      self.cadre_options.pack(padx=16, pady=6, fill="both", expand=True)
      self.btn_reset.pack(padx=16, pady=(0, 8))
    else:
      self.cadre_options.pack_forget()
      self.btn_reset.pack_forget()

  def _actualiser_visibilite_sortie(self):
    if self.var_perso_sortie.get():
      self.cadre_sortie.pack(padx=16, pady=(0, 6), fill="x")
    else:
      self.cadre_sortie.pack_forget()

  def _reinitialiser_options(self):
    defauts_par_cle = {c: a for c, _, a in CLE_VOULU_DEFAUT}
    for cle_lcsc, _, var in self.options_vars:
      var.set(bool(defauts_par_cle.get(cle_lcsc, False)))

  @staticmethod
  def _normaliser_xlsx(nom, valeur_defaut):
    texte = (nom or "").strip()
    if not texte:
      return valeur_defaut
    if not texte.lower().endswith(".xlsx"):
      texte += ".xlsx"
    return texte

  def _lancer_traitement(self):
    global MODE_COMMANDE, cle_voulu, path_commande, path
    global liste_information, liste_information_V2
    global nom_colonne_composant, nom_colonne_composant_V2
    global TELECHARGEMENT, INTERVALE_REQUETES

    chemin_source = self.entry_source.get().strip() or "SMT-ASSY.xlsx"

    if self.var_perso_sortie.get():
      path_commande = self._normaliser_xlsx(
          self.entry_sortie_commande.get(), self.fichier_commande_defaut
      )
      path = self._normaliser_xlsx(
          self.entry_sortie_infos.get(), self.fichier_infos_defaut
      )
    else:
      path_commande = self.fichier_commande_defaut
      path = self.fichier_infos_defaut

    if self.var_perso_sortie.get():
      path_commande = self._normaliser_xlsx(
          self.entry_sortie_commande.get(), self.fichier_commande_defaut
      )
      path = self._normaliser_xlsx(
          self.entry_sortie_infos.get(), self.fichier_infos_defaut
    )
    else:
      path_commande = self.fichier_commande_defaut
      path = self.fichier_infos_defaut

    if self.var_intervalle_actif.get():
      INTERVALE_REQUETES = 2
    else:
      texte_val = self.entry_intervalle.get().strip().replace(",", ".")
      try:
        valeur = float(texte_val)
        INTERVALE_REQUETES = max(0.0, valeur)
      except ValueError:
        INTERVALE_REQUETES = 0.0

    MODE_COMMANDE = self.var_mode_commande.get()
    TELECHARGEMENT = self.var_telechargement.get()
    #INTERVALE_REQUETES = 2 if self.var_intervalle_actif.get() else 0

    cle_voulu = [
        (cle_lcsc, nom_col, var.get())
        for cle_lcsc, nom_col, var in self.options_vars
    ]

    liste_information = []
    liste_information_V2 = []
    nom_colonne_composant = []
    nom_colonne_composant_V2 = []

    self.btn_lancer.configure(state="disabled")
    self.label_statut.configure(text="Traitement en cours...")

    def executer():
      try:
        main_programme(chemin_source)
        self.after(
            0, lambda: self.label_statut.configure(text="Terminé avec succès.")
        )
      except Exception as e:
        self.after(
            0, lambda err=e: self.label_statut.configure(text=f"Erreur : {err}")
        )
      finally:
        self.after(0, lambda: self.btn_lancer.configure(state="normal"))

    threading.Thread(target=executer, daemon=True).start()

def threads_telechargement(soup,idx,url):
    titre = get_text_if_not_none(
        soup.find(
            "h1",
            class_=(
                "text-[20px] font-Bold-600 text-[#1C1F23] leading-[28px]"
                " cursor-pointer"
            ),
        )
    )
    html_lien = soup.find("a", class_="inline-flex text-primary hover:underline")

    t2 = threading.Thread(
        target=recuperer_le_vrai_lien_telecharger_ensuite,
        args=(
            url,
            html_lien,
            titre,
        ),
        kwargs={"header": HEADER},
        name=f"telechargement{idx}",
    )
    t2.start()
    return t2
            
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

    if INTERVALE_REQUETES > 0: time.sleep(INTERVALE_REQUETES)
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

def main_programme(chemin_bom="bom_cao.xlsx"):

    colonnes_cao, lignes_cao = lire_bom_cao_et_liens(chemin_bom)
    print(f"{len(lignes_cao)} ligne(s) trouvée(s) dans le BOM CAO.")

    thread_telechargement = []

    for idx, dico_cao in enumerate(lignes_cao):
        url = dico_cao.get("_url_lcsc", "")
        if not url:
            continue

        soup = faire_requests(url)
        if not soup:
            continue

        ligne_composant = {}
        liste_valeur_de_colonne = []
        liste_valeur_de_colonne_V2 = []

        for cle_selecteur in selecteurs_lcsc:
            infos = extraire_infos_main_dict(soup, cle_selecteur)
            if isinstance(infos, dict):
                ligne_composant.update(infos)

        # Valeurs correspondant aux colonnes ajoutées depuis le BOM CAO
        for col in colonnes_cao:
            if col and col not in security:
                liste_valeur_de_colonne.append(dico_cao.get(col, ""))
                liste_valeur_de_colonne_V2.append(dico_cao.get(col, ""))

            # Valeurs correspondant aux clés LCSC voulues
        for cle in cle_voulu:
            liste_valeur_de_colonne_V2.append(ligne_composant.get(cle[0], "-"))
            if MODE_COMMANDE:
                if cle[2]:
                    liste_valeur_de_colonne.append(ligne_composant.get(cle[0], "-"))
            else:
                liste_valeur_de_colonne.append(ligne_composant.get(cle[0], "-"))
        if MODE_COMMANDE:
            liste_information.append(liste_valeur_de_colonne)
            liste_information_V2.append(liste_valeur_de_colonne_V2)
        else:
            liste_information.append(liste_valeur_de_colonne)

        if TELECHARGEMENT:
            thread_telechargement.append(threads_telechargement(soup,idx,url))

    if TELECHARGEMENT:
        for tt in thread_telechargement:
            tt.join()        

    # Ajoute les colonnes du BOM CAO à la fin de nom_colonne_composant (sans doublon)
    for col in colonnes_cao:
        if col and col not in security:
            nom_colonne_composant.append(col)
            if MODE_COMMANDE:
                nom_colonne_composant_V2.append(col)
        
    for key in cle_voulu:
        if MODE_COMMANDE:
            if key[1] and key[1] not in nom_colonne_composant:
                nom_colonne_composant_V2.append(key[1])
                if key[2]:
                    nom_colonne_composant.append(key[1])
        elif key[1] and key[1] not in nom_colonne_composant:
            nom_colonne_composant.append(key[1])

    if MODE_COMMANDE:
        creer_la_feuille_exel(liste_information, nom_colonne_composant, path_commande)
        creer_la_feuille_exel(liste_information_V2, nom_colonne_composant_V2, path)    
    else:
        creer_la_feuille_exel(liste_information, nom_colonne_composant, path)   


if __name__ == "__main__":
  ctk.set_appearance_mode("dark")
  app = ApplicationBOM("SMT-ASSY.xlsx")
  app.mainloop()