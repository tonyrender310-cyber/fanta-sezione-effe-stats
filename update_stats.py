import json
import re
import unicodedata
from datetime import datetime, timezone
from io import BytesIO
import openpyxl
import requests

FANTACALCIO_URL = "https://www.fantacalcio.it/api/v1/Excel/stats/21/1"
UNDERSTAT_URL = "https://understat.com/league/Serie_A/2026"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
}


def normalize(text):
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9 ]", "", text.lower()).strip()


def fetch_understat_xg():
    """Scarica xG e xA della Serie A da Understat. Se fallisce, restituisce un dizionario vuoto."""
    xg_map = {}
    try:
        resp = requests.get(UNDERSTAT_URL, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        match = re.search(r"playersData\s*=\s*JSON\.parse\('([^']+)'\)", resp.text)
        if not match:
            return xg_map
        raw_json = match.group(1).encode("utf-8").decode("unicode_escape")
        players = json.loads(raw_json)
        for p in players:
            full_name = normalize(p.get("player_name", ""))
            parts = full_name.split()
            surname = parts[-1] if parts else full_name
            entry = {
                "xg": round(float(p.get("xG", 0) or 0), 2),
                "xa": round(float(p.get("xA", 0) or 0), 2),
            }
            xg_map[full_name] = entry
            if surname not in xg_map:
                xg_map[surname] = entry
    except Exception as e:
        print(f"Avviso Understat non disponibile ({e}), continuo con i dati Fantacalcio.it.")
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

    # Trova automaticamente la riga delle intestazioni (di solito riga 2)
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
    xg_map = fetch_understat_xg()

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
        first_token = norm_nome.split()[0] if norm_nome else ""
        xg_data = xg_map.get(norm_nome) or xg_map.get(first_token) or {"xg": 0.0, "xa": 0.0}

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
            "xg": xg_data["xg"],
            "xa": xg_data["xa"],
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
