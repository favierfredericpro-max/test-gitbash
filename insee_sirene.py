# -*- coding: utf-8 -*-
"""
INSEE Sirene 3.11 (v3.3 debug)
- Recherche en 2 étapes : /siren par nom → /siret par siren → statut
- Corrigé : q = champs plats, champs = hiérarchiques
- N’écrit que dans Excel (Activité + SIREN), plus de CSV
- Mode debug : affiche les requêtes et un extrait des réponses JSON
"""

import os
import re
import time
import random
import threading
import unicodedata
from difflib import SequenceMatcher
from functools import lru_cache
from typing import Dict, Any, List, Optional, Tuple

import requests
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# ========= CONFIG =========
API_KEY = os.getenv("INSEE_API_KEY", "8a0a104c-432e-4743-b982-611f170fe192")

INPUT_FILE = r"C:\\Users\\Fred\\Desktop\\Relance prospection\\Fichier sans mail\\sans adresse.xlsx"
OUTPUT_FILE = r"C:\\Users\\Fred\\Desktop\\Relance prospection\\Fichier sans mail\\sans adresse - activité (INSEE).xlsx"

SKIP_ALREADY_FILLED = True
AUTOSAVE_EVERY = 50
BASE_PAUSE = 1.0

BASE_URL = "https://api.insee.fr/api-sirene/3.11"
HEADERS = {
    "X-INSEE-Api-Key-Integration": API_KEY,
    "Accept": "application/json",
}
REQUEST_TIMEOUT = 30

SIREN_MAX = 15
SIRET_MAX = 30

# Activer/désactiver le mode debug
DEBUG = True
# ==========================

# ---------- Utils ----------
def normalize_str(x: Any) -> str:
    return str(x).strip() if x is not None else ""


def strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def normalize_name(raw: str) -> str:
    if not raw:
        return ""
    s = normalize_str(raw)
    s = re.sub(r"^\d+\s*[-–_]*\s*", "", s)
    s = re.sub(r"[_/|]+", " ", s)
    return " ".join(s.split()).strip()


def quote(v: str) -> str:
    v = normalize_str(v)
    if not v:
        return '""'
    v = v.replace('"', r'\"')
    return f'"{v}"'


def similar(a: str, b: str) -> float:
    a = strip_accents(normalize_str(a).lower())
    b = strip_accents(normalize_str(b).lower())
    return SequenceMatcher(None, a, b).ratio() if a and b else 0.0


# ---------- HTTP ----------
_rate_lock = threading.Lock()
_last_call_ts = 0.0
_global_backoff_until = 0.0


def _throttle_wait():
    global _last_call_ts, _global_backoff_until
    with _rate_lock:
        now = time.time()
        if now < _global_backoff_until:
            time.sleep(_global_backoff_until - now)
            now = time.time()
        min_next = _last_call_ts + BASE_PAUSE + random.uniform(0, 0.25)
        if now < min_next:
            time.sleep(min_next - now)
        _last_call_ts = time.time()


def http_get(url: str, params: Optional[Dict[str, Any]] = None) -> Optional[requests.Response]:
    _throttle_wait()
    try:
        if DEBUG:
            print(f"\n➡️ GET {url}")
            print(f"   params={params}")
        r = requests.get(url, headers=HEADERS, params=params, timeout=REQUEST_TIMEOUT)
        if r.status_code == 429:
            wait = int(r.headers.get("Retry-After", 3))
            print(f"⚠️ 429 Too Many Requests → pause {wait}s")
            time.sleep(wait)
            return None
        r.raise_for_status()
        if DEBUG:
            txt = r.text[:400].replace("\n", " ")
            print(f"   response={txt}...")
        return r
    except requests.exceptions.RequestException as e:
        print(f"❌ HTTP error: {e}")
        return None


# ---------- API ----------
@lru_cache(maxsize=10000)
def _cached_siren_search(q: str, champs: str, nombre: int) -> List[Dict[str, Any]]:
    r = http_get(f"{BASE_URL}/siren", {"q": q, "champs": champs, "nombre": nombre})
    return r.json().get("unitesLegales", []) if r else []


@lru_cache(maxsize=10000)
def _cached_siret_search(q: str, champs: str, nombre: int) -> List[Dict[str, Any]]:
    r = http_get(f"{BASE_URL}/siret", {"q": q, "champs": champs, "nombre": nombre})
    return r.json().get("etablissements", []) if r else []


def siren_search_by_name(name: str) -> List[Dict[str, Any]]:
    """
    Recherche robuste avec fallbacks pour éviter les 400.
    Variantes testées, dans l'ordre :
      V1: GET /siren?q=denominationUniteLegale:"Nom exact" & champs=siren,denominationUniteLegale,etatAdministratifUniteLegale
      V2: idem sans guillemets
      V3: idem avec valeur désaccentuée
      V4: même recherche mais en demandant des CHAMPS plats stricts (sans 'uniteLegale.')
      V5: sans param 'champs' (laisser la sortie par défaut)
      V6: (contournement) on bascule sur /siret avec le même q, on récupère un SIREN depuis les établissements
    """
    base_raw = normalize_name(name)
    if not base_raw:
        return []

    def _try(endpoint: str, q: str, champs: Optional[str]) -> Optional[List[Dict[str, Any]]]:
        params = {"q": q, "nombre": SIREN_MAX}
        if champs:
            params["champs"] = champs
        if DEBUG:
            print(f"\n➡️ TRY {endpoint}  q={q}  champs={champs}")
        r = http_get(f"{BASE_URL}/{endpoint}", params)
        if not r:
            return None
        data = r.json()
        return data.get("unitesLegales") if endpoint == "siren" else data.get("etablissements")

    # Prépare les variantes de q
    q_qt = f'denominationUniteLegale:{quote(base_raw)}'  # avec guillemets
    q_noqt = f"denominationUniteLegale:{normalize_str(base_raw)}"  # sans guillemets
    base_na = strip_accents(base_raw)
    q_na_qt = f'denominationUniteLegale:{quote(base_na)}'  # désaccentué + guillemets
    q_na = f"denominationUniteLegale:{base_na}"  # désaccentué sans guillemets

    # Variantes de 'champs'
    champs_hier = "siren,uniteLegale.denominationUniteLegale,uniteLegale.etatAdministratifUniteLegale"
    champs_plat = "siren,denominationUniteLegale,etatAdministratifUniteLegale"

    # --- V1 : /siren + guillemets + champs hiérarchiques
    hits = _try("siren", q_qt, champs_hier)
    if hits:
        return hits

    # --- V2 : /siren + sans guillemets + champs hiérarchiques
    hits = _try("siren", q_noqt, champs_hier)
    if hits:
        return hits

    # --- V3 : /siren + désaccentué + guillemets + champs hiérarchiques
    hits = _try("siren", q_na_qt, champs_hier)
    if hits:
        return hits

    # --- V4 : /siren + (avec/sans guillemets) + champs PLATS
    for qv in (q_qt, q_noqt, q_na_qt, q_na):
        hits = _try("siren", qv, champs_plat)
        if hits:
            return hits

    # --- V5 : /siren sans 'champs' (laisser défaut)
    for qv in (q_qt, q_noqt, q_na_qt, q_na):
        hits = _try("siren", qv, None)
        if hits:
            return hits

    # --- V6 : Contournement via /siret si /siren est grincheux
    # On cherche des établissements par dénomination, puis on déduplit par SIREN.
    for qv in (q_qt, q_noqt, q_na_qt, q_na):
        siret_champs = "siret,siren,uniteLegale.denominationUniteLegale"
        etabs = _try("siret", qv, siret_champs)
        if etabs:
            # On recompose une liste d'UL synthétiques à partir des SIREN trouvés
            seen = set()
            ul = []
            for e in etabs:
                s = normalize_str(e.get("siren"))
                if s and s not in seen:
                    seen.add(s)
                    ul.append({"siren": s, "uniteLegale": {"denominationUniteLegale": _hit_denomination(e)}})
                    if len(ul) >= SIREN_MAX:
                        break
            if ul:
                if DEBUG:
                    print(f"   ↪️ Fallback /siret → {len(ul)} siren candidat(s)")
                return ul

    # Rien trouvé
    if DEBUG:
        print("   ❔ Aucun résultat (toutes variantes)")
    return []


def siret_list_by_siren(siren: str) -> List[Dict[str, Any]]:
    q = f"siren:{siren}"
    champs = (
        "siret,siren,uniteLegale.denominationUniteLegale,"
        "adresseEtablissement.codePostalEtablissement,"
        "adresseEtablissement.libelleCommuneEtablissement"
    )
    return _cached_siret_search(q, champs, SIRET_MAX)


def _hit_cp(hit: Dict[str, Any]) -> str:
    return (hit.get("adresseEtablissement") or {}).get("codePostalEtablissement") or ""


def _hit_ville(hit: Dict[str, Any]) -> str:
    return (hit.get("adresseEtablissement") or {}).get("libelleCommuneEtablissement") or ""


def _hit_denomination(hit: Dict[str, Any]) -> str:
    return (hit.get("uniteLegale") or {}).get("denominationUniteLegale") or ""


def _score_estab(hit: Dict[str, Any], base: str, cp: str, ville: str) -> float:
    score = 0.0
    if cp and _hit_cp(hit) == cp:
        score += 3
    if ville and strip_accents(_hit_ville(hit).lower()) == strip_accents(ville.lower()):
        score += 2
    score += similar(base, _hit_denomination(hit))
    return score


def best_estab(hits: List[Dict[str, Any]], cp: str, ville: str, base: str) -> Optional[Dict[str, Any]]:
    if not hits:
        return None
    return max(hits, key=lambda h: _score_estab(h, base, cp, ville))


@lru_cache(maxsize=100000)
def get_status(siren: str) -> str:
    r = http_get(
        f"{BASE_URL}/siren/{siren}",
        {"champs": "uniteLegale.etatAdministratifUniteLegale"},
    )
    if not r:
        return "À vérifier"
    etat = (r.json().get("uniteLegale") or {}).get("etatAdministratifUniteLegale")
    return "En activité" if etat == "A" else ("Radiée / Dissoute" if etat == "C" else "À vérifier")


def find_siren_and_status(nom: str, cp: str, ville: str) -> Tuple[Optional[str], str]:
    base = normalize_name(nom)
    if not base:
        return None, "À vérifier"
    ul = siren_search_by_name(base)
    best = None
    for u in ul:
        siren = u.get("siren")
        if not siren:
            continue
        etabs = siret_list_by_siren(siren)
        estab = best_estab(etabs, cp, ville, base)
        if estab:
            sc = _score_estab(estab, base, cp, ville)
            if not best or sc > best[0]:
                best = (sc, siren)
        time.sleep(BASE_PAUSE)
    if not best:
        return None, "À vérifier"
    return best[1], get_status(best[1])


# ---------- Excel ----------
def map_headers(ws: Worksheet) -> Dict[str, int]:
    return {normalize_str(c.value).lower(): c.column for c in ws[1] if c.value}


def find_or_create_activity_column(ws: Worksheet) -> int:
    headers = map_headers(ws)
    col_act = headers.get("activité") or headers.get("activite")
    if col_act:
        return col_act
    new_col = ws.max_column + 1
    ws.cell(row=1, column=new_col, value="Activité")
    return new_col


def find_or_create_siren_column(ws: Worksheet) -> int:
    headers = map_headers(ws)
    if "siren" in headers:
        return headers["siren"]
    new_col = ws.max_column + 1
    ws.cell(row=1, column=new_col, value="SIREN")
    return new_col


# ---------- Main ----------
def main() -> None:
    wb = load_workbook(INPUT_FILE)
    ws = wb.active

    headers = map_headers(ws)
    col_nom = headers.get("nom societe") or headers.get("nom société") or headers.get("nom")
    col_cp = headers.get("code postale") or headers.get("code postal") or headers.get("cp")
    col_ville = headers.get("ville")

    col_act = find_or_create_activity_column(ws)
    col_siren = find_or_create_siren_column(ws)

    total = ws.max_row - 1
    processed, last_autosave = 0, 0

    for row in range(2, ws.max_row + 1):
        nom = normalize_str(ws.cell(row=row, column=col_nom).value)
        cp = normalize_str(ws.cell(row=row, column=col_cp).value) if col_cp else ""
        ville = normalize_str(ws.cell(row=row, column=col_ville).value) if col_ville else ""
        if not nom:
            continue

        activity_cell = ws.cell(row=row, column=col_act)
        siren_cell = ws.cell(row=row, column=col_siren)
        if SKIP_ALREADY_FILLED and (normalize_str(activity_cell.value) or normalize_str(siren_cell.value)):
            processed += 1
            continue

        siren, statut = find_siren_and_status(nom, cp, ville)
        activity_cell.value = statut
        siren_cell.value = siren or ""

        processed += 1
        if processed - last_autosave >= AUTOSAVE_EVERY:
            wb.save(OUTPUT_FILE)
            last_autosave = processed
            print(f"💾 Sauvegarde intermédiaire ({processed}/{total})")

    wb.save(OUTPUT_FILE)
    print(f"✅ Terminé : {processed}/{total} lignes → {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
