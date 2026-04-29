# Extraction entreprises Loire-Atlantique (44)

Pipeline Python d'extraction et d'enrichissement de données d'entreprises en Loire-Atlantique (département 44), à partir de l'[API Recherche Entreprises](https://recherche-entreprises.api.gouv.fr) du gouvernement français.

---

## Contexte

Ce projet a été conçu dans une logique de **prospection commerciale B2B** : constituer une base de données propre d'entreprises locales (PME, TPE) actives, avec leur siège réel en Loire-Atlantique, leurs coordonnées et leur activité détaillée.

---

## Ce que fait ce pipeline

### Étape 1 — Extraction brute (`fetch_entreprises_44_v1.py`)

- Interroge l'API Recherche Entreprises avec les filtres :
  - Département : `44`
  - État administratif : `A` (actif)
  - Tranches d'effectif : de 0 à 49 salariés
- Pagine automatiquement les résultats (25 résultats/page, jusqu'à 5 000 entreprises)
- Gère les erreurs HTTP 429 (rate limiting) avec backoff exponentiel
- Exporte un fichier Excel `.xlsx` formaté (en-têtes, filtres, colonnes dimensionnées)

**Colonnes exportées :** Nom · SIREN · Activité principale · Section NAF · Effectif salarié · Adresse siège · Code postal · Ville

**Résultat :** ~5 000 entreprises extraites, dont une partie avec siège hors département 44 (limitation de l'API).

---

### Étape 2 — Extraction filtrée et dédoublonnée (`fetch_entreprises_44_v2.py`)

À partir d'une liste déjà constituée (fichier Excel existant), ce script :

- **Charge les SIRENs déjà connus** et les exclut de la nouvelle extraction
- **Filtre strictement par code postal** : seules les entreprises avec un siège dont le code postal commence par `44` sont retenues
- **Retire les tranches 0 salarié** (`NN`, `00`) pour ne garder que les entreprises employeuses (≥ 1 salarié)
- Affiche en temps réel le nombre de doublons et d'entreprises hors-44 écartées
- Produit un second fichier Excel (en-tête vert distinct du premier)

**Résultat :** 2 112 nouvelles entreprises, après exclusion de 304 doublons et 2 584 sièges hors département 44.

---

### Étape 3 — Enrichissement NAF (`add_naf_labels.py`)

- **Vérifie l'absence de doublons SIREN** dans le fichier final
- **Insère une colonne "Libellé NAF"** entre le code activité et la section, avec le libellé officiel INSEE (nomenclature NAF rév. 2, 2008) pour chacun des 321 codes distincts présents dans la base
- Conserve la mise en forme Excel (filtres, colonnes, style d'en-tête)

**Résultat :** 0 doublon détecté · 321 codes NAF couverts à 100%.

---

## Stack technique

| Composant | Détail |
|---|---|
| Langage | Python 3.10+ |
| Librairies | `requests`, `openpyxl` |
| Source de données | [recherche-entreprises.api.gouv.fr](https://recherche-entreprises.api.gouv.fr) |
| Référentiel NAF | INSEE — NAF rév. 2 (2008), 732 classes |
| Format de sortie | `.xlsx` (Excel) |

---

## Installation

```bash
pip install requests openpyxl
```

---

## Utilisation

```bash
# Étape 1 : extraction initiale
python fetch_entreprises_44_v1.py
# → génère entreprises_44.xlsx

# Étape 2 : extraction complémentaire (sans doublons, siège en 44 uniquement)
# Placer le fichier corrigé issu de l'étape 1 sous le nom entreprises_44.xlsx
python fetch_entreprises_44_v2.py
# → génère entreprises_44_v2.xlsx

# Étape 3 : enrichissement NAF
# Renommer ou ajuster le fichier cible dans add_naf_labels.py si besoin
python add_naf_labels.py
# → génère entreprises_44_v3.xlsx
```

---

## Résultats

| Fichier | Contenu | Lignes |
|---|---|---|
| `entreprises_44.xlsx` | Extraction brute v1 (filtrée manuellement) | 304 |
| `entreprises_44_v2.xlsx` | Nouvelles entreprises, siège 44, ≥ 1 salarié | 2 112 |
| `entreprises_44_v3.xlsx` | Base finale enrichie avec libellés NAF | 2 112 |

---

## Limites connues

- L'API Recherche Entreprises plafonne les résultats à **10 000 par requête** (400 pages × 25 résultats). Ce pipeline en extrait jusqu'à 5 000 par exécution.
- Le filtre `departement=44` de l'API s'applique à l'immatriculation, pas nécessairement au siège physique — d'où le filtre complémentaire sur le code postal.
- Les libellés d'activité (`libelle_activite_principale`) ne sont pas toujours renseignés par l'API ; le code NAF brut est alors conservé en colonne C.

---

## Licence

Données issues de l'[API gouvernementale](https://recherche-entreprises.api.gouv.fr) — usage libre sous [Licence Ouverte v2.0 (Etalab)](https://www.etalab.gouv.fr/licence-ouverte-open-licence).
