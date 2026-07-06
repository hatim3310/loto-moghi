"""
Scraper du Loto Marocain — Version API JSON (100% fiable)
Utilise l'API interne de eloterie.ma pour récupérer les résultats.
Génère un fichier Excel Dashboard + un fichier JSON pour le site web.
"""

import json
import datetime
import urllib.request
import urllib.error
import time

# === CONFIGURATION ===
API_BASE_URL = "https://www.eloterie.ma/loto-info-web/loto/draw/draw-history"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}


def fetch_month_data(year, month):
    """
    Récupère les résultats du Loto pour un mois/année donné via l'API JSON.
    Retourne une liste de dictionnaires parsés.
    """
    url = f"{API_BASE_URL}/{year}/{month}?showOpenDraws=false"
    req = urllib.request.Request(url, headers=HEADERS)
    
    try:
        with urllib.request.urlopen(req, timeout=15) as response:
            raw = response.read().decode("utf-8")
            data = json.loads(raw)
            return data
    except urllib.error.HTTPError as e:
        print(f"  ⚠ Erreur HTTP {e.code} pour {year}/{month}")
        return []
    except urllib.error.URLError as e:
        print(f"  ⚠ Erreur réseau pour {year}/{month}: {e.reason}")
        return []
    except json.JSONDecodeError:
        print(f"  ⚠ Réponse non-JSON pour {year}/{month}")
        return []


def parse_draw(draw_obj):
    """
    Parse un objet tirage JSON en un dictionnaire propre.
    
    Structure API:
    - draw-date-time: "2024-01-01 21:00:00.0"
    - draw-id.number: "1"
    - results.winning-numbers.series.extractions:
        - id=1 "ordinary": les 6 numéros gagnants
        - id=2 "complementary": le numéro complémentaire
        - id=3 "joker": les 7 chiffres du Joker
    """
    try:
        # Date
        raw_date = draw_obj["draw-date-time"]  # "2024-01-01 21:00:00.0"
        dt = datetime.datetime.strptime(raw_date, "%Y-%m-%d %H:%M:%S.%f")
        date_str = dt.strftime("%d/%m/%Y")
        
        # Numéro du tirage
        draw_number = draw_obj["draw-id"]["number"]
        draw_year = draw_obj["draw-id"]["year"]
        
        # Extractions
        extractions = draw_obj["results"]["winning-numbers"]["series"]["extractions"]
        
        nums_ordinaires = []
        num_complementaire = None
        joker_digits = []
        
        for ext in extractions:
            if ext["id"] == "1":  # ordinary — les 6 numéros
                nums_ordinaires = ext["numbers"]
            elif ext["id"] == "2":  # complementary
                num_complementaire = ext["numbers"][0] if ext["numbers"] else None
            elif ext["id"] == "3":  # joker — 7 chiffres
                joker_digits = ext["numbers"]
        
        # Construire le numéro Joker (7 chiffres concaténés)
        joker_str = "".join(map(str, joker_digits)) if joker_digits else None
        
        if len(nums_ordinaires) != 6:
            return None
        
        return {
            "Date": date_str,
            "Tirage": f"{draw_year}-{draw_number}",
            "N1": nums_ordinaires[0],
            "N2": nums_ordinaires[1],
            "N3": nums_ordinaires[2],
            "N4": nums_ordinaires[3],
            "N5": nums_ordinaires[4],
            "N6": nums_ordinaires[5],
            "Complementaire": num_complementaire,
            "Joker": joker_str,
        }
    except (KeyError, IndexError, ValueError) as e:
        print(f"  ⚠ Erreur de parsing d'un tirage: {e}")
        return None


def scraper_loto_periode(annee_debut, annee_fin):
    """
    Récupère tous les tirages du Loto Marocain pour une plage d'années.
    Boucle mois par mois via l'API JSON.
    """
    donnees = []
    
    for annee in range(annee_debut, annee_fin + 1):
        print(f"\n[*] Annee {annee}")
        for mois in range(1, 13):
            print(f"  -> Mois {mois:02d}...", end=" ")
            raw_draws = fetch_month_data(annee, mois)
            
            count = 0
            for draw in raw_draws:
                parsed = parse_draw(draw)
                if parsed:
                    donnees.append(parsed)
                    count += 1
            
            print(f"{count} tirages")
            time.sleep(0.3)  # Respecter le serveur
    
    print(f"\n[OK] Total: {len(donnees)} tirages extraits.")
    return donnees


def traiter_donnees(raw_data):
    """Traite les données brutes pour générer les statistiques."""
    print("\n[STATS] Traitement des donnees...")
    
    if not raw_data:
        return raw_data, [], []
    
    # Calcul de la parité pour chaque tirage
    for row in raw_data:
        nums = [row["N1"], row["N2"], row["N3"], row["N4"], row["N5"], row["N6"]]
        row["Pairs"] = sum(1 for n in nums if n % 2 == 0)
        row["Impairs"] = sum(1 for n in nums if n % 2 != 0)
    
    # Fréquences des numéros
    freq = {}
    for row in raw_data:
        for key in ["N1", "N2", "N3", "N4", "N5", "N6"]:
            n = row[key]
            freq[n] = freq.get(n, 0) + 1
    
    sorted_freq = sorted(freq.items(), key=lambda x: x[1], reverse=True)
    top_5_chauds = [n for n, _ in sorted_freq[:5]]
    top_5_froids = [n for n, _ in sorted_freq[-5:]]
    
    print(f"  [HOT] Chauds: {top_5_chauds}")
    print(f"  [COLD] Froids: {top_5_froids}")
    
    return raw_data, top_5_chauds, top_5_froids


def generer_excel(data, hot_numbers, cold_numbers, periode_str):
    """Génère le fichier Excel interactif avec Openpyxl."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
    
    fichier_sortie = f"Dashboard_Loto_{periode_str}.xlsx"
    print(f"\n[EXCEL] Creation du fichier Excel: {fichier_sortie}")
    
    wb = Workbook()
    
    # --- ONGLET 1: HISTORIQUE ---
    ws_hist = wb.active
    ws_hist.title = "Historique"
    
    # En-têtes
    headers = ["Date", "Tirage", "N1", "N2", "N3", "N4", "N5", "N6", "Complementaire", "Joker", "Pairs", "Impairs"]
    ws_hist.append(headers)
    
    # Données
    for row in data:
        ws_hist.append([row.get(h, "") for h in headers])
    
    # Tableau Excel formaté
    if data:
        max_row = len(data) + 1
        max_col = get_column_letter(len(headers))
        tab = Table(displayName="TableHistorique", ref=f"A1:{max_col}{max_row}")
        style = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False,
                               showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        tab.tableStyleInfo = style
        ws_hist.add_table(tab)
        
        # Ajuster les largeurs
        for col_cells in ws_hist.columns:
            col_letter = col_cells[0].column_letter
            max_len = max(len(str(c.value or "")) for c in col_cells) + 2
            ws_hist.column_dimensions[col_letter].width = max_len
    
    # --- ONGLET 2: DASHBOARD ---
    ws_dash = wb.create_sheet(title="Dashboard")
    
    # Styles
    title_font = Font(size=14, bold=True, color="FFFFFF")
    title_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    
    # Recherche par Date
    ws_dash["B2"] = "Saisir la date (JJ/MM/AAAA) :"
    ws_dash["B2"].font = header_font
    ws_dash["C2"] = data[0]["Date"] if data else "01/01/2024"
    ws_dash["C2"].fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
    
    # En-têtes résultat
    res_headers = ["N1", "N2", "N3", "N4", "N5", "N6", "Complementaire", "Joker", "Pairs", "Impairs"]
    for i, h in enumerate(res_headers):
        col = get_column_letter(2 + i)
        cell = ws_dash[f"{col}4"]
        cell.value = h
        cell.font = title_font
        cell.fill = title_fill
        cell.alignment = center
        
        # Formule INDEX/EQUIV liée à l'onglet Historique
        col_hist = get_column_letter(3 + i)  # C=N1, D=N2, ..., L=Impairs
        formule = f'=IFERROR(INDEX(Historique!{col_hist}:{col_hist},MATCH($C$2,Historique!$A:$A,0)),"-")'
        ws_dash[f"{col}5"].value = formule
        ws_dash[f"{col}5"].alignment = center
    
    # Stats Chauds
    ws_dash["B8"] = "🔥 Top 5 Numéros Chauds"
    ws_dash["B8"].font = title_font
    ws_dash["B8"].fill = PatternFill(start_color="E26B0A", end_color="E26B0A", fill_type="solid")
    ws_dash.merge_cells("B8:C8")
    for i, n in enumerate(hot_numbers):
        ws_dash[f"{get_column_letter(2+i)}9"] = n
        ws_dash[f"{get_column_letter(2+i)}9"].alignment = center
        ws_dash[f"{get_column_letter(2+i)}9"].font = Font(size=16, bold=True, color="E26B0A")
    
    # Stats Froids
    ws_dash["B11"] = "❄️ Top 5 Numéros Froids"
    ws_dash["B11"].font = title_font
    ws_dash["B11"].fill = PatternFill(start_color="31869B", end_color="31869B", fill_type="solid")
    ws_dash.merge_cells("B11:C11")
    for i, n in enumerate(cold_numbers):
        ws_dash[f"{get_column_letter(2+i)}12"] = n
        ws_dash[f"{get_column_letter(2+i)}12"].alignment = center
        ws_dash[f"{get_column_letter(2+i)}12"].font = Font(size=16, bold=True, color="31869B")
    
    wb.save(fichier_sortie)
    print(f"[OK] Excel enregistre: {fichier_sortie}")


def sauvegarder_json(data, hot_numbers, cold_numbers):
    """Exporte les données en JSON pour l'application Web."""
    output = {
        "historique": data,
        "chauds": hot_numbers,
        "froids": cold_numbers,
    }
    with open("loto_data.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print("[OK] JSON enregistre: loto_data.json")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Scraper du Loto Marocain (API JSON)")
    parser.add_argument("--annee_debut", type=int, default=2023, help="Année de début (ex: 2023)")
    parser.add_argument("--annee_fin", type=int, default=2026, help="Année de fin (ex: 2026)")
    args = parser.parse_args()
    
    print(f"{'='*50}")
    print(f"  LOTO MAROCAIN - Extraction {args.annee_debut} a {args.annee_fin}")
    print(f"{'='*50}")
    
    # 1. Scraping via API
    donnees = scraper_loto_periode(args.annee_debut, args.annee_fin)
    
    # 2. Traitement statistique
    donnees, chauds, froids = traiter_donnees(donnees)
    
    # 3. Export JSON (prioritaire pour l'app web) + Excel
    periode = f"{args.annee_debut}-{args.annee_fin}"
    sauvegarder_json(donnees, chauds, froids)
    
    try:
        generer_excel(donnees, chauds, froids, periode)
    except PermissionError:
        print("\n[!] ERREUR: Le fichier Excel est ouvert dans une autre application.")
        print("  Fermez-le puis relancez le script.")
    
    print(f"\n{'='*50}")
    print(f"  TERMINE ! {len(donnees)} tirages traites.")
    print(f"{'='*50}")
