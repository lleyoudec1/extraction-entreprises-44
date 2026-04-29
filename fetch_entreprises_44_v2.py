import requests
import time
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

API_URL = "https://recherche-entreprises.api.gouv.fr/search"
MAX_ENTREPRISES = 5000
PER_PAGE = 25
SLEEP_BETWEEN = 0.4

EXISTING_FILE = "entreprises_44.xlsx"
OUTPUT_FILE = "entreprises_44_v2.xlsx"

TRANCHE_LABELS = {
    "01": "1-2 salariés",
    "02": "3-5 salariés",
    "03": "6-9 salariés",
    "11": "10-19 salariés",
    "12": "20-49 salariés",
}

def load_existing_sirens(path):
    try:
        wb = load_workbook(path, read_only=True)
        ws = wb.active
        sirens = set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[1]:
                sirens.add(str(row[1]).strip())
        wb.close()
        return sirens
    except FileNotFoundError:
        return set()

def fetch_page(page, retry=0):
    params = {
        "departement": "44",
        "etat_administratif": "A",
        "tranche_effectif_salarie": "01,02,03,11,12",
        "page": page,
        "per_page": PER_PAGE,
    }
    headers = {"User-Agent": "Script-prospection-PME/1.0"}
    try:
        r = requests.get(API_URL, params=params, headers=headers, timeout=30)
        if r.status_code == 429 or r.status_code >= 500:
            if retry < 5:
                wait = 2 ** (retry + 1)
                print(f"\n  ⚠ HTTP {r.status_code}, retry dans {wait}s...")
                time.sleep(wait)
                return fetch_page(page, retry + 1)
            print(f"\n  ✗ Abandon page {page} après 5 retries")
            return None
        r.raise_for_status()
        return r.json()
    except requests.exceptions.RequestException as e:
        if retry < 3:
            time.sleep(2 ** (retry + 1))
            return fetch_page(page, retry + 1)
        print(f"\n  ✗ Erreur réseau page {page}: {e}")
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

    code_postal = siege.get("code_postal", "") or ""

    return {
        "nom": nom,
        "siren": siren,
        "activite": libelle_activite if libelle_activite else activite,
        "section_naf": section,
        "tranche_effectif": tranche_label,
        "adresse": adresse,
        "code_postal": code_postal,
        "ville": siege.get("libelle_commune", "") or "",
        "_cp": code_postal,
    }

def main():
    print("=" * 60)
    print("  EXTRACTION ENTREPRISES v2 — Loire-Atlantique (44)")
    print("  1 à 49 salariés | En activité | Siège en 44")
    print("=" * 60)

    existing_sirens = load_existing_sirens(EXISTING_FILE)
    print(f"\n  📂 SIRENs déjà connus (à exclure) : {len(existing_sirens)}")

    data = fetch_page(1)
    if not data:
        print("\n❌ Échec de la première requête. Vérifiez votre connexion.")
        return

    total_results = data.get("total_results", 0)
    total_pages = data.get("total_pages", 0)
    max_pages = min(total_pages, MAX_ENTREPRISES // PER_PAGE)
    print(f"  📊 Total trouvé par l'API : {total_results:,} entreprises")
    print(f"  📄 Pages à parcourir : {max_pages} (plafond {MAX_ENTREPRISES})")
    print(f"  ⏱  Temps estimé : ~{max_pages * SLEEP_BETWEEN:.0f}s\n")

    entreprises = []
    skipped_siren = 0
    skipped_cp = 0

    def process_results(results):
        nonlocal skipped_siren, skipped_cp
        for result in results:
            e = extract_entreprise(result)
            if e["siren"] in existing_sirens:
                skipped_siren += 1
                continue
            if not e["_cp"].startswith("44"):
                skipped_cp += 1
                continue
            del e["_cp"]
            entreprises.append(e)
            if len(entreprises) >= MAX_ENTREPRISES:
                break

    process_results(data.get("results", []))

    for page in range(2, max_pages + 1):
        if len(entreprises) >= MAX_ENTREPRISES:
            break
        pct = (page / max_pages) * 100
        print(
            f"  [{pct:5.1f}%] Page {page}/{max_pages} — "
            f"{len(entreprises)} nouvelles | "
            f"exclus: {skipped_siren} doublons, {skipped_cp} hors-44",
            end="\r"
        )
        time.sleep(SLEEP_BETWEEN)
        data = fetch_page(page)
        if not data:
            continue
        process_results(data.get("results", []))

    print(f"\n\n  ✅ {len(entreprises):,} nouvelles entreprises retenues.")
    print(f"  🔁 Exclusions : {skipped_siren} doublons | {skipped_cp} sièges hors département 44\n")

    entreprises.sort(key=lambda e: e["nom"].lower())

    # --- Génération Excel ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Entreprises 44 v2"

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
    header_fill = PatternFill("solid", fgColor="1F6B3A")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(bottom=Side(style="thin", color="D9D9D9"))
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

    wb.save(OUTPUT_FILE)
    print(f"  📁 Fichier généré : {OUTPUT_FILE}")
    print(f"     {len(entreprises)} lignes | 8 colonnes | Filtres activés")
    print("=" * 60)

if __name__ == "__main__":
    main()
