# intelligent-scraping

> *Pour la réception des documents : voir les travaux de Matis.*

Avez-vous déjà vécu cette situation : devoir mettre à jour plusieurs composants sur un PCB, ou faire face à une commande où l'on vous demande de remplacer une dizaine de pièces par manque de stock ? N'avez-vous pas trouvé cela épuisant quand il faut ouvrir chaque page produit, vérifier les références et tout copier-coller à la main, autant en contexte professionnel que sur vos projets personnels ?

**intelligent-scraping** fait désormais tout ce travail pour vous, de la récolte des données jusqu'au téléchargement des documents : il se charge de tout, et tout ce que vous avez à faire, c'est de fournir un lien !

---

## Comment il fonctionne

À partir de liens **LCSC** des composants dont vous souhaitez intégrer les informations dans votre BOM, **intelligent-scraping** scrape la page HTML afin de récupérer les informations telles que :
* `Title page`
* `Manufacturer`
* `Manufacturer Part number`
* `LCSC Part number`
* `Size`
* `Comment`
* `Alternative Parts`
* `In stock`
* `Price`
* `Category`
* et bien d'autres informations disponibles sur la fiche.

Il ne se contente pas de récolter les données : il aide aussi à mettre à jour votre BOM et a telecharger les PDF de chacun de vos composant. Si un composant de votre PCB doit être remplacé et que vous voulez éviter de ressaisir manuellement les informations dans Altium ou KiCad, vous pouvez mettre à jour votre BOM (ou un autre document personnel) simplement en changeant le lien. Les données non disponibles en ligne (comme les codes d'emplacement ou paramètres propres à votre bibliothèque locale) ne sont pas modifiées par ce mécanisme, seules les informations issues de la page en ligne le sont. De plus, plutôt que d'enchaîner les copier-coller onglet par onglet, vous rassemblez vos liens, lancez la génération et retrouvez les informations centralisées au même endroit pour faciliter votre reprise vers Altium ou votre suivi.

---

## Comment utiliser le programme

### 1. Préparer le fichier source Excel
Le programme lit un fichier source Excel (par exemple un export CAO/BOM comme `SMT-ASSY.xlsx` ou `bom_cao.xlsx` contenant vos composants et vos liens) :
* Le document doit contenir **au minimum une colonne avec des liens de pages LCSC** (en texte ou en hyperlien) accompagnée d'un **libellé (en-tête) sur la première ligne**. C'est indispensable, sinon le programme ne s'exécutera pas correctement.
* Le nom du libellé importe peu, mais **toutes les colonnes utilisées dans le fichier source doivent avoir un libellé ou un titre sur la première ligne** : la première ligne est toujours utilisée comme ligne d'en-têtes et les données se trouvent en dessous.

### 2. Lancer le programme
1. Placez votre fichier source au bon endroit et assurez-vous que la première ligne contient bien tous les libellés.
2. Démarrez le programme depuis un terminal (en étant dans le dossier parent / du projet) ou directement depuis **VS Code**.
3. Indiquez le **fichier source** à utiliser dans l'interface graphique (champ obligatoire), ajustez vos options si besoin, puis lancez la génération.

### 3. Résultat produit (output)
Le programme génère un ou plusieurs nouveaux fichiers Excel (par défaut `Bom_commande.xlsx` pour le mode commande et `info_composant.xlsx` pour le suivi/informations complètes, avec possibilité de personnaliser les noms de sortie) contenant :
* les informations extraites depuis LCSC selon vos paramètres,
* les colonnes issues de votre fichier source CAO/BOM selon le mode et les cases cochées.

---

## Modes et options de l'interface graphique

L'interface graphique (`CustomTkinter`) vous permet de régler le comportement avant de lancer l'export :

* **Fichier source (obligatoire) :** indique le chemin/nom du fichier Excel d'entrée à lire.
* **Mode Commande (`True` / `False`) :**
  * **Activé :** prépare un export orienté commande (`Bom_commande.xlsx`) filtré selon les colonnes sélectionnées, tout en permettant de générer aussi le fichier d'informations (`info_composant.xlsx`).
  * **Désactivé :** génère l'export d'informations (`info_composant.xlsx`) avec l'ensemble des colonnes prévues.
* **Cases à cocher (`True` / `False`) des colonnes en mode commande :** en mode commande, vous disposez des options de base et pouvez cocher ou décocher chaque colonne (ou réinitialiser les valeurs par défaut) pour décider lesquelles inclure.
* **Téléchargements (`TELECHARGEMENT`) :** case à cocher pour activer ou non le téléchargement des documents associés via thread.
* **Pause entre requêtes (`INTERVALE_REQUETES`) :** permet de contrôler le délai entre deux requêtes HTTP (ex. `2` secondes par défaut ou valeur personnalisée).
* **Noms des fichiers de sortie (optionnel) :** permet de garder les noms par défaut (`Bom_commande.xlsx` et `info_composant.xlsx`) ou de saisir des noms personnalisés.

---

## Référence des colonnes pour une commande JLCPCB (JLC)

| Colonne | Garder pour JLC ? | Rôle dans la commande / votre fichier |
| :--- | :---: | :--- |
| **`Designator`** | Oui (obligatoire) | Indique l'emplacement des composants sur la carte (`R1`, `R2`, `U1`) et sert de lien avec le fichier de placement (`CPL`). |
| **`Footprint`** | Oui (recommandé) | Indique le boîtier (`0603`, `0805`, `SOIC-8`) pour vérifier la correspondance physique. |
| **`Comment`** | Oui (recommandé) | Décrit la valeur/spécification du composant (ex. `100nF 50V`). *(Attention : dans le script, `Comment` est actuellement mappé sur `Key Attributes` — vérifiez que cela reste lisible).* |
| **`LCSC Part number`** | Oui (le plus fiable) | Contient le code `Cxxxxx` (ex. `C49678`), qui permet à JLC d'identifier la pièce exacte sans ambiguïté. |
| **`Quantity`** | Utile (à garder) | Pratique pour votre suivi de commande et la quantité par carte, même si JLC déduit souvent la quantité à partir de `Designator`. |
| **`Manufacturer Part number`** | Optionnel (info) | Utile pour vérifier la référence fabricant, mais le code `LCSC Part number` reste la clé la plus directe chez JLC. |
| **`Title page`, `Manufacturer`, `Alternative Parts`, `In stock`, `Qty for price`, `Price for qty`, `Category`, `Description`, `LibRef`** | Non (pour l'upload JLC) | Colonnes d'aide à la décision, d'affichage ou d'origine CAO (`LibRef`). À conserver dans votre Excel de travail/analyse, mais à retirer du fichier BOM envoyé à JLC. |
| **`_url_lcsc`** | Non (temporaire) | Variable interne utilisée par le script pour récupérer la page ; inutile dans le tableau final. |

---

## Contraintes et limites à connaître

* **Usage principal :** la force première du programme reste la **récolte et la centralisation des données** depuis les pages LCSC.
* **Ce qu'il ne modifie pas / limites de la mise à jour du BOM :** il n'écrase pas l'ensemble des données d'origine du BOM : il ajoute les données récupérées en ligne et met principalement à jour le champ `Comment` (une évolution graphique est envisagée pour choisir précisément quelles zones du BOM conserver).
* **Données liées à la CAO et aux bibliothèques :** la majorité des informations d'un BOM proviennent des bibliothèques et du PCB lui-même ; elles ne sont pas réécrites par le scraping. Pour modifier des données non gérées par le programme (comme l'emplacement ou les propriétés propres à votre bibliothèque), **recréez un BOM depuis Altium** après avoir effectué la modification sur votre PCB.
* **Cas d'usage typique en mode BOM :** très utile pour récupérer ou mettre à jour `Comment`, `Manufacturer Part number` et `LCSC Part number` lorsque la modification a été faite sur Altium mais que les informations liées au `Comment` étaient absentes ou inexactes dans la configuration de la bibliothèque schématique : à partir d'un lien valide, vous pouvez produire un BOM mis à jour même si les commentaires initiaux étaient faux ou manquants.
* **Structure obligatoire du fichier d'entrée :** la **1re ligne doit impérativement contenir les libellés** et les **données doivent se trouver en dessous**.
* **Instabilité liée au scraping :** la collecte repose sur l'analyse HTML (`BeautifulSoup` / `html5lib`) plutôt que sur un appel d'API officiel ; si LCSC modifie la structure ou les classes de ses pages, certains champs peuvent nécessiter une mise à jour des sélecteurs.

---

## Améliorations pour plus de stabilité à venir

* **Sélecteurs plus résilients :** réduire la dépendance aux classes CSS utilitaires longues (qui changent facilement lors d'une refonte front-end) au profit de repères structurels ou de données structurées lorsque disponibles.
* **Gestion des erreurs et reprises :** journaliser clairement les URLs en échec (timeout, HTTP 403/429/500, lien manquant) et permettre de relancer uniquement les lignes non traitées sans perdre le reste.
* **Validation du fichier d'entrée :** vérifier automatiquement la présence de la ligne d'en-tête et d'au moins une colonne de liens avant de lancer les requêtes.
* **Choix fin des colonnes du BOM à conserver :** ajouter dans l'interface graphique une sélection explicite des colonnes du BOM source à conserver ou à mettre à jour.