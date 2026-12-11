import json
import re
import unicodedata
from datetime import datetime, timezone
from io import BytesIO
import openpyxl
import requests

FANTACALCIO_URL = "https://www.fantacalcio.it/api/v1/Excel/stats/21/1"
# Endpoint FotMob Serie A (leagueId=55) per Expected Goals e Expected Assists Opta
FOTMOB_XG_URL = "https://data.fotmob.com/stats/55/season/23819/expected_goals.json"
FOTMOB_XA_URL = "https://data.fotmob.com/stats/55/season/23819/expected_assists.json"
FOTMOB_LEAGUE_URL = "https://www.fotmob.com/api/leagues?id=55"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
}

# Disambiguazione omonimi Fantacalcio -> Nome completo FotMob/Opta
EXACT_ALIASES = {
    "thuram": "marcus thuram",
    "thuram k": "khephren thuram",
    "adams a": "akor adams",
    "adams c": "che adams",
    "esposito fp": "francesco pio esposito",
    "esposito se": "sebastiano esposito",
    "martinez l": "lautaro martinez",
    "martinez jo": "josep martinez",
    "stankovic f": "filip stankovic",
    "stankovic a": "aleksandar stankovic",
    "rrahmani": "amir rrahmani",
    "rrahmani al": "albion rrahmani",
    "gudmundsson a": "albert gudmundsson",
    "kone m": "manu kone",
    "paz n": "nico paz",
    "pellegrino m": "mateo pellegrino",
    "taylor k": "kenneth taylor",
    "sucic p": "petar sucic",
    "coulibaly l": "lassana coulibaly",
    "tavares n": "nuno tavares",
    "sanchez ro": "robert sanchez",
    "varela g": "gustavo varela",
    "milinkovicsavic v": "vanja milinkovic-savic",
}


def normalize(text):
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9 ]", "", text.lower()).strip()


def resolve_fotmob_stat_urls():
    """Recupera dinamicamente gli URL aggiornati delle classifiche xG e xA della stagione corrente su FotMob."""
    try:
        resp = requests.get(FOTMOB_LEAGUE_URL, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        data = resp.json()
        xg_url, xa_url = None, None
        for group in data.get("stats", {}).get("players", []):
            header = str(group.get("header", "")).lower()
            fetch_url = group.get("fetchAllUrl")
            if not fetch_url:
                continue
            if "expected goals" in header and "90" not in header and "against" not in header:
                xg_url = fetch_url
            elif "expected assists" in header and "90" not in header:
                xa_url = fetch_url
        if xg_url and xa_url:
            return xg_url, xa_url
    except Exception as e:
        print(f"Avviso risoluzione dinamica FotMob ({e}), uso URL di fallback.")
    return FOTMOB_XG_URL, FOTMOB_XA_URL


def fetch_fotmob_metric(url):
    """Estrae una mappa {nome_normalizzato: valore_float} da una tabella statistiche FotMob."""
    result = {}
    resp = requests.get(url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    payload = resp.json()
    top_lists = payload.get("TopLists", [])
    if not top_lists:
        return result
    for item in top_lists[0].get("StatList", []):
        pname = normalize(item.get("ParticipantName", ""))
        val = round(float(item.get("StatValue", 0) or 0), 2)
        if pname:
            result[pname] = val
    return result


def fetch_xg_xa_map():
    """Scarica xG e xA reali (Opta via FotMob) per tutti i giocatori della Serie A."""
    xg_map = {}
    try:
        xg_url, xa_url = resolve_fotmob_stat_urls()
        xg_dict = fetch_fotmob_metric(xg_url)
        xa_dict = fetch_fotmob_metric(xa_url)
        all_names = set(xg_dict.keys()) | set(xa_dict.keys())

        by_surname = {}
        for full_name in all_names:
            entry = {"xg": xg_dict.get(full_name, 0.0), "xa": xa_dict.get(full_name, 0.0)}
            xg_map[full_name] = entry
            surname = full_name.split()[-1]
            # Registra per cognome solo se non ambiguo
            if surname in by_surname:
                by_surname[surname] = None
            else:
                by_surname[surname] = entry

        for surname, entry in by_surname.items():
            if entry is not None and surname not in xg_map:
                xg_map[surname] = entry

        print(f"Scaricati xG/xA reali da FotMob per {len(all_names)} giocatori.")
    except Exception as e:
        print(f"Avviso FotMob non disponibile ({e}), xG/xA impostati a 0.0.")
    return xg_map


def parse_float(val):
    try:
        return round(float(str(val).replace(",", ".")), 2)
    except (TypeError, ValueError):
        return 0.0


def parse_int(val):
    try:
        return int(float(str(val).replace(",", ".")))
    except (TypeError, ValueError):
        return 0


def main():
    resp = requests.get(FANTACALCIO_URL, headers=HEADERS, timeout=30)
    resp.raise_for_status()

    wb = openpyxl.load_workbook(BytesIO(resp.content), data_only=True)
    ws = wb.active

    header_row_idx = None
    headers = []
    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
        row_clean = [str(c).strip() if c is not None else "" for c in row]
        if "Nome" in row_clean and ("Pv" in row_clean or "Mv" in row_clean):
            header_row_idx = idx
            headers = row_clean
            break

    if not header_row_idx:
        raise RuntimeError("Intestazioni non trovate nel file Excel di Fantacalcio.it")

    col = {name: i for i, name in enumerate(headers)}
    xg_map = fetch_xg_xa_map()

    players_out = []
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if not row or len(row) <= col.get("Nome", 3):
            continue
        nome = row[col["Nome"]]
        if not nome:
            continue

        ruolo = str(row[col.get("R", 1)] or "").strip().upper()
        squadra = str(row[col.get("Squadra", 4)] or "").strip()

        def get_val(key, default=0):
            return row[col[key]] if key in col and col[key] < len(row) else default

        norm_nome = normalize(nome)
        alias = EXACT_ALIASES.get(norm_nome)
        clean_surname = normalize(re.sub(r"\b[A-Z]\.", "", str(nome)))
        xg_data = (
            (xg_map.get(alias) if alias else None)
            or xg_map.get(norm_nome)
            or xg_map.get(clean_surname)
            or {"xg": 0.0, "xa": 0.0}
        )

        players_out.append({
            "name": str(nome).strip(),
            "role": ruolo,
            "club": squadra,
            "pv": parse_int(get_val("Pv")),
            "mv": parse_float(get_val("Mv")),
            "fm": parse_float(get_val("Fm")),
            "gf": parse_int(get_val("Gf")),
            "gs": parse_int(get_val("Gs")),
            "rp": parse_int(get_val("Rp")),
            "rc": parse_int(get_val("Rc")),
            "r_plus": parse_int(get_val("R+")),
            "r_minus": parse_int(get_val("R-")),
            "ass": parse_int(get_val("Ass")),
            "amm": parse_int(get_val("Amm")),
            "esp": parse_int(get_val("Esp")),
            "au": parse_int(get_val("Au")),
            "xg": 0.0 if ruolo == "P" else xg_data["xg"],
            "xa": 0.0 if ruolo == "P" else xg_data["xa"],
        })

    output = {
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "count": len(players_out),
        "players": players_out,
    }

    with open("stats_aggiornate.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"Salvati {len(players_out)} giocatori in stats_aggiornate.json")


if __name__ == "__main__":
    main()
