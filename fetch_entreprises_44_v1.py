import requests
import time
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

API_URL = "https://recherche-entreprises.api.gouv.fr/search"
MAX_ENTREPRISES = 5000
PER_PAGE = 25
SLEEP_BETWEEN = 0.3  # ~3 req/s, bien sous la limite de 7/s

TRANCHE_LABELS = {
    "NN": "Non employeuse",
    "00": "0 salarié",
    "01": "1-2 salariés",
    "02": "3-5 salariés",
    "03": "6-9 salariés",
    "11": "10-19 salariés",
    "12": "20-49 salariés",
}

def fetch_page(page, retry=0):
    params = {
        "departement": "44",
        "etat_administratif": "A",
        "tranche_effectif_salarie": "NN,00,01,02,03,11,12",
        "page": page,
        "per_page": PER_PAGE,
    }
    headers = {"User-Agent": "Script-prospection-PME/1.0"}
    try:
        r = requests.get(API_URL, params=params, headers=headers, timeout=30)
        if r.status_code == 429 or r.status_code >= 500:
            if retry < 5:
                wait = 2 ** (retry + 1)
                print(f"  ⚠ HTTP {r.status_code}, retry dans {wait}s...")
                time.sleep(wait)
                return fetch_page(page, retry + 1)
            print(f"  ✗ Abandon page {page} après 5 retries")
            return None
        r.raise_for_status()
        return r.json()
    except requests.exceptions.RequestException as e:
        if retry < 3:
            time.sleep(2 ** (retry + 1))
            return fetch_page(page, retry + 1)
        print(f"  ✗ Erreur réseau page {page}: {e}")
        return None

def extract_entreprise(result):
    siege = result.get("siege", {}) or {}
    nom = result.get("nom_complet", "") or ""
    siren = result.get("siren", "") or ""
    activite = result.get("activite_principale", "") or ""
    libelle_activite = result.get("libelle_activite_principale", "") or ""
    section = result.get("section_activite_principale", "") or ""
    tranche = result.get("tranche_effectif_salarie", "") or ""
    tranche_label = TRANCHE_LABELS.get(str(tranche), str(tranche) if tranche else "Non renseigné")

    parts = []
    for field in ["numero_voie", "type_voie", "libelle_voie"]:
        v = siege.get(field)
        if v:
            parts.append(str(v))
    adresse = " ".join(parts) if parts else ""
    complement = siege.get("complement_adresse", "") or ""
    if complement:
        adresse = f"{complement}, {adresse}" if adresse else complement

    return {
        "nom": nom,
        "siren": siren,
        "activite": libelle_activite if libelle_activite else activite,
        "section_naf": section,
        "tranche_effectif": tranche_label,
        "adresse": adresse,
        "code_postal": siege.get("code_postal", "") or "",
        "ville": siege.get("libelle_commune", "") or "",
    }

def main():
    print("=" * 60)
    print("  EXTRACTION ENTREPRISES — Loire-Atlantique (44)")
    print("  < 50 salariés | En activité | Tous secteurs")
    print("=" * 60)

    data = fetch_page(1)
    if not data:
        print("\n❌ Échec de la première requête. Vérifiez votre connexion.")
        return

    total_results = data.get("total_results", 0)
    total_pages = data.get("total_pages", 0)
    max_pages = min(total_pages, MAX_ENTREPRISES // PER_PAGE)
    print(f"\n  📊 Total trouvé par l'API : {total_results:,} entreprises")
    print(f"  📄 Pages à parcourir : {max_pages} (plafond {MAX_ENTREPRISES})")
    print(f"  ⏱  Temps estimé : ~{max_pages * SLEEP_BETWEEN:.0f}s\n")

    entreprises = []
    for result in data.get("results", []):
        entreprises.append(extract_entreprise(result))

    for page in range(2, max_pages + 1):
        if len(entreprises) >= MAX_ENTREPRISES:
            break
        pct = (page / max_pages) * 100
        print(f"  [{pct:5.1f}%] Page {page}/{max_pages} — {len(entreprises)} entreprises", end="\r")
        time.sleep(SLEEP_BETWEEN)
        data = fetch_page(page)
        if not data:
            continue
        for result in data.get("results", []):
            entreprises.append(extract_entreprise(result))
            if len(entreprises) >= MAX_ENTREPRISES:
                break

    print(f"\n\n  ✅ {len(entreprises):,} entreprises collectées.\n")

    entreprises.sort(key=lambda e: e["nom"].lower())

    # --- Génération Excel ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Entreprises 44"

    headers = [
        "Nom de l'entreprise",
        "SIREN",
        "Activité principale",
        "Section NAF",
        "Effectif salarié",
        "Adresse siège",
        "Code postal",
        "Ville",
    ]
    col_widths = [42, 14, 48, 14, 18, 42, 13, 25]
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="2F5496")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        bottom=Side(style="thin", color="D9D9D9")
    )
    body_font = Font(name="Arial", size=10)

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    for i, e in enumerate(entreprises, 2):
        row = [
            e["nom"], e["siren"], e["activite"], e["section_naf"],
            e["tranche_effectif"], e["adresse"], e["code_postal"], e["ville"]
        ]
        for col, val in enumerate(row, 1):
            cell = ws.cell(row=i, column=col, value=val)
            cell.font = body_font
            cell.border = thin_border

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w

    ws.auto_filter.ref = f"A1:H{len(entreprises) + 1}"
    ws.freeze_panes = "A2"

    output = "entreprises_44.xlsx"
    wb.save(output)
    print(f"  📁 Fichier généré : {output}")
    print(f"     {len(entreprises)} lignes | 8 colonnes | Filtres activés")
    print("=" * 60)

if __name__ == "__main__":
    main()
