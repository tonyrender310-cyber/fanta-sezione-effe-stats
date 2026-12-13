import json
import re
import unicodedata
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
import openpyxl
import requests

FOTMOB_XG_URL = "https://data.fotmob.com/stats/55/season/23819/expected_goals.json"
FOTMOB_XA_URL = "https://data.fotmob.com/stats/55/season/23819/expected_assists.json"
FOTMOB_LEAGUE_URL = "https://www.fotmob.com/api/leagues?id=55"
SOS_RSS_URL = "https://www.sosfanta.com/feed/"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
}

# Disambiguazione omonimi Fantacalcio -> FotMob/Opta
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


def resolve_fotmob_urls():
    try:
        r = requests.get(FOTMOB_LEAGUE_URL, headers=HEADERS, timeout=20)
        r.raise_for_status()
        data = r.json()
        xg_u, xa_u = None, None
        for g in data.get("stats", {}).get("players", []):
            h = str(g.get("header", "")).lower()
            u = g.get("fetchAllUrl")
            if not u:
                continue
            if "expected goals" in h and "90" not in h and "against" not in h:
                xg_u = u
            elif "expected assists" in h and "90" not in h:
                xa_u = u
        if xg_u and xa_u:
            return xg_u, xa_u
    except Exception:
        pass
    return FOTMOB_XG_URL, FOTMOB_XA_URL


def fetch_fotmob_metric(url):
    res = {}
    r = requests.get(url, headers=HEADERS, timeout=20)
    r.raise_for_status()
    top = r.json().get("TopLists", [])
    if not top:
        return res
    for item in top[0].get("StatList", []):
        pname = normalize(item.get("ParticipantName", ""))
        val = round(float(item.get("StatValue", 0) or 0), 2)
        if pname:
            res[pname] = val
    return res


def fetch_xg_xa_map():
    xg_map = {}
    try:
        xg_u, xa_u = resolve_fotmob_urls()
        xg_dict = fetch_fotmob_metric(xg_u)
        xa_dict = fetch_fotmob_metric(xa_u)
        all_names = set(xg_dict.keys()) | set(xa_dict.keys())
        by_surname = {}
        for full_name in all_names:
            entry = {"xg": xg_dict.get(full_name, 0.0), "xa": xa_dict.get(full_name, 0.0)}
            xg_map[full_name] = entry
            surname = full_name.split()[-1]
            by_surname[surname] = None if surname in by_surname else entry
        for surname, entry in by_surname.items():
            if entry is not None and surname not in xg_map:
                xg_map[surname] = entry
    except Exception as e:
        print(f"Avviso FotMob ({e}), xG/xA impostati a 0.0.")
    return xg_map


def fetch_sos_news():
    news = []
    try:
        r = requests.get(SOS_RSS_URL, headers=HEADERS, timeout=15)
        r.raise_for_status()
        root = ET.fromstring(r.content)
        for item in root.findall(".//item")[:15]:
            title = item.findtext("title", "").strip()
            link = item.findtext("link", "").strip()
            pub = item.findtext("pubDate", "").strip()
            if title:
                news.append({"title": title, "link": link, "date": pub})
    except Exception as e:
        print(f"Avviso SOS Fanta RSS ({e}).")
    return news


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
    wb = openpyxl.load_workbook("statistiche.xlsx", data_only=True)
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
        raise RuntimeError("Intestazioni non trovate in statistiche.xlsx")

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
        "source": "Fantacalcio.it (statistiche.xlsx) + FotMob Opta + SOS Fanta",
        "count": len(players_out),
        "players": players_out,
        "news": fetch_sos_news(),
    }

    with open("stats_aggiornate.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"Salvati {len(players_out)} giocatori in stats_aggiornate.json")


if __name__ == "__main__":
    main()
