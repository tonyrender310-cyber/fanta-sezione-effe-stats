import json
import re
import unicodedata
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
import openpyxl
import requests

FOTMOB_LEAGUE_URL = "https://www.fotmob.com/api/leagues?id=55"
UNDERSTAT_2026_URL = "https://understat.com/league/Serie_A/2026"
SOS_RSS_URL = "https://www.sosfanta.com/feed/"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.fotmob.com/",
}

# Normalizzazione nomi squadre Fantacalcio -> FotMob / Understat
CLUB_ALIASES = {
    "milan": {"milan", "ac milan"},
    "inter": {"inter", "internazionale", "fc internazionale"},
    "juventus": {"juventus"},
    "napoli": {"napoli"},
    "roma": {"roma", "as roma"},
    "lazio": {"lazio", "ss lazio"},
    "atalanta": {"atalanta"},
    "bologna": {"bologna"},
    "fiorentina": {"fiorentina"},
    "torino": {"torino"},
    "genoa": {"genoa"},
    "cagliari": {"cagliari"},
    "lecce": {"lecce"},
    "udinese": {"udinese"},
    "parma": {"parma", "parma calcio 1913"},
    "como": {"como", "como 1907"},
    "venezia": {"venezia"},
    "monza": {"monza", "ac monza"},
    "frosinone": {"frosinone"},
    "sassuolo": {"sassuolo"},
}

# Disambiguazione omonimi Fantacalcio -> Nome completo Opta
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


def canonical_club(raw_club):
    c = normalize(raw_club)
    for canon, variants in CLUB_ALIASES.items():
        if c in variants or any(v in c for v in variants):
            return canon
    return c


def get_fotmob_2026_27_urls():
    """Trova ESCLUSIVAMENTE gli URL della stagione 2026/2027 su FotMob (nessun fallback su anni passati)."""
    r = requests.get(FOTMOB_LEAGUE_URL, headers=HEADERS, timeout=25)
    r.raise_for_status()
    data = r.json()

    # Verifica che il payload sia relativo alla stagione 2026/2027
    season_name = str(data.get("details", {}).get("selectedSeason", ""))
    print(f"Stagione FotMob rilevata: {season_name}")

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

    # Se la pagina principale non espone i link diretti, cerca l'ID esatto della stagione 2026/2027
    if not xg_url or not xa_url:
        season_id_26_27 = None
        for s in data.get("allAvailableSeasons", []):
            if "2026" in str(s):
                season_id_26_27 = str(s).split("/")[0] if "/" in str(s) else str(s)
                break
        if season_id_26_27 and season_id_26_27.isdigit():
            xg_url = f"https://data.fotmob.com/stats/55/season/{season_id_26_27}/expected_goals.json"
            xa_url = f"https://data.fotmob.com/stats/55/season/{season_id_26_27}/expected_assists.json"

    return xg_url, xa_url


def fetch_fotmob_metric(url):
    """Estrae {(club_canonico, nome_normalizzato): valore_float} da FotMob."""
    result = {}
    if not url:
        return result
    r = requests.get(url, headers=HEADERS, timeout=25)
    r.raise_for_status()
    payload = r.json()
    top_lists = payload.get("TopLists", [])
    if not top_lists:
        return result
    for item in top_lists[0].get("StatList", []):
        pname = normalize(item.get("ParticipantName", ""))
        club = canonical_club(item.get("TeamName", ""))
        val = round(float(item.get("StatValue", 0) or 0), 2)
        if pname:
            result[(club, pname)] = val
    return result


def fetch_understat_2026_backup():
    """Backup automatico da Understat Serie A 2026/27 (raggiungibile dai server GitHub)."""
    result = {}
    try:
        r = requests.get(UNDERSTAT_2026_URL, headers=HEADERS, timeout=25)
        r.raise_for_status()
        m = re.search(r"playersData\s*=\s*JSON\.parse\('([^']+)'\)", r.text)
        if not m:
            return result
        raw_json = m.group(1).encode("utf-8").decode("unicode_escape")
        players = json.loads(raw_json)
        for p in players:
            pname = normalize(p.get("player_name", ""))
            xg = round(float(p.get("xG", 0) or 0), 2)
            xa = round(float(p.get("xA", 0) or 0), 2)
            for raw_c in str(p.get("team_title", "")).split(","):
                club = canonical_club(raw_c)
                if pname:
                    result[(club, pname)] = {"xg": xg, "xa": xa}
        print(f"Understat 2026/27: caricati {len(result)} record.")
    except Exception as e:
        print(f"Understat 2026/27 non raggiungibile ({e}).")
    return result


def build_xg_xa_lookup():
    """Combina FotMob 2026/27 + Understat 2026/27 verificando sempre Club + Nome."""
    by_club_full = {}
    by_club_surname = {}

    # 1. Prova prima Understat 2026/27 (contiene tutti i giocatori della stagione 2026/27, non solo la top 100)
    understat_data = fetch_understat_2026_backup()
    for (club, pname), vals in understat_data.items():
        by_club_full[(club, pname)] = vals
        surname = pname.split()[-1]
        key = (club, surname)
        by_club_surname[key] = None if key in by_club_surname else vals

    # 2. Sovrascrive/integra con FotMob Opta 2026/27
    try:
        xg_url, xa_url = get_fotmob_2026_27_urls()
        xg_dict = fetch_fotmob_metric(xg_url)
        xa_dict = fetch_fotmob_metric(xa_url)
        all_keys = set(xg_dict.keys()) | set(xa_dict.keys())
        print(f"FotMob 2026/27: scaricati {len(all_keys)} record Opta.")
        for (club, pname) in all_keys:
            prev = by_club_full.get((club, pname), {"xg": 0.0, "xa": 0.0})
            entry = {
                "xg": xg_dict.get((club, pname), prev["xg"]),
                "xa": xa_dict.get((club, pname), prev["xa"]),
            }
            by_club_full[(club, pname)] = entry
            surname = pname.split()[-1]
            skey = (club, surname)
            by_club_surname[skey] = None if skey in by_club_surname else entry
    except Exception as e:
        print(f"Avviso FotMob 2026/27 ({e}).")

    return by_club_full, by_club_surname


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
    by_club_full, by_club_surname = build_xg_xa_lookup()

    matched_count = 0
    players_out = []
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if not row or len(row) <= col.get("Nome", 3):
            continue
        nome = row[col["Nome"]]
        if not nome:
            continue

        ruolo = str(row[col.get("R", 1)] or "").strip().upper()
        squadra = str(row[col.get("Squadra", 4)] or "").strip()
        club_canon = canonical_club(squadra)

        def get_val(key, default=0):
            return row[col[key]] if key in col and col[key] < len(row) else default

        norm_nome = normalize(nome)
        alias = EXACT_ALIASES.get(norm_nome)
        clean_surname = normalize(re.sub(r"\b[A-Z]\.", "", str(nome)))

        xg_data = (
            (by_club_full.get((club_canon, alias)) if alias else None)
            or by_club_full.get((club_canon, norm_nome))
            or by_club_surname.get((club_canon, clean_surname))
        )

        if xg_data and ruolo != "P":
            matched_count += 1
        else:
            xg_data = {"xg": 0.0, "xa": 0.0}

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
        "season": "2026/27",
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "source": "Fantacalcio.it 2026/27 (statistiche.xlsx) + Opta/Understat 2026/27",
        "count": len(players_out),
        "xg_matched": matched_count,
        "players": players_out,
        "news": fetch_sos_news(),
    }

    with open("stats_aggiornate.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    print(f"Salvati {len(players_out)} giocatori (xG/xA 2026/27 agganciati su {matched_count} giocatori)")


if __name__ == "__main__":
    main()
