from pathlib import Path
from openpyxl import load_workbook


def lire_bom_cao_et_liens(chemin_bom="bom_cao.xlsx"):
  chemin = Path(chemin_bom)
  wb = load_workbook(chemin, data_only=False)
  ws = wb.active

  lignes = list(ws.iter_rows())
  if not lignes:
    wb.close()
    return [], [] 
  # 1. Noms de colonnes du BOM CAO
  colonnes_cao = [
      str(cell.value).strip() if cell.value is not None else ""
      for cell in lignes[0]
  ]

  lignes_cao = []

  # 2. Dictionnaire par ligne + recherche du lien dans la ligne
  for row in lignes[1:]:
    if not any(cell.value is not None for cell in row):
      continue

    dico_ligne = {}
    url_trouvee = ""

    for idx, col_name in enumerate(colonnes_cao):
      if not col_name or idx >= len(row):
        continue

      cell = row[idx]
      val = cell.value

      # Récupère l'URL depuis un hyperlien Excel ou un texte commençant par http
      lien = ""
      if cell.hyperlink and cell.hyperlink.target:
        lien = str(cell.hyperlink.target).strip()
      elif isinstance(val, str) and val.strip().startswith(
          ("http://", "https://")
      ):
        lien = val.strip()

      if lien and not url_trouvee:
        url_trouvee = lien

      dico_ligne[col_name] = "" if val is None else val

    dico_ligne["_url_lcsc"] = url_trouvee
    lignes_cao.append(dico_ligne)

  wb.close()
  return colonnes_cao, lignes_cao
