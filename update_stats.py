import json
import re
import unicodedata
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
import openpyxl
import requests

UNDERSTAT_AJAX_URL = "https://understat.com/getLeagueData/Serie_A/2026"
UNDERSTAT_PAGE_URL = "https://understat.com/league/Serie_A/2026"
SOS_RSS_URL = "https://www.sosfanta.com/feed/"

# Normalizzazione nomi squadre Fantacalcio -> Understat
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

# Disambiguazione omonimi Fantacalcio -> Nome completo Understat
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
    "milinkovicsavic v": "vanja milinkovic savic",
    "ndicka": "evan ndicka",
    "soule": "matias soule",
    "hojlund": "rasmus hojlund",
    "pulisic": "christian pulisic",
    "zaccagni": "mattia zaccagni",
    "kean": "moise kean",
    "malen": "donyell malen",
    "douvikas": "anastasios douvikas",
    "yildiz": "kenan yildiz",
    "dybala": "paulo dybala",
    "orsolini": "riccardo orsolini",
    "mctominay": "scott mctominay",
    "calhanoglu": "hakan calhanoglu",
    "dimarco": "federico dimarco",
    "bastoni": "alessandro bastoni",
    "bremer": "gleison bremer",
    "bellanova": "raoul bellanova",
    "ostigard": "leo ostigard",
    "dovbyk": "artem dovbyk",
    "boga": "jeremie boga",
    "gnonto": "wilfried gnonto",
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


def fetch_understat_2026_players():
    """Scarica tutti i giocatori Serie A 2026/27 dall'endpoint AJAX ufficiale di Understat."""
    session = requests.Session()
    base_headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9,it;q=0.8",
    }

    # 1. Visita la pagina principale per ottenere i cookie di sessione
    r_page = session.get(UNDERSTAT_PAGE_URL, headers=base_headers, timeout=25)
    r_page.raise_for_status()

    players = None

    # 2. Chiama l'endpoint JSON AJAX getLeagueData
    ajax_headers = {
        **base_headers,
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "X-Requested-With": "XMLHttpRequest",
        "Referer": UNDERSTAT_PAGE_URL,
    }
    r_ajax = session.get(UNDERSTAT_AJAX_URL, headers=ajax_headers, timeout=25)
    if r_ajax.status_code == 200:
        try:
            payload = r_ajax.json()
            if isinstance(payload, dict) and "players" in payload:
                players = payload["players"]
                print(f"Understat AJAX OK: trovati {len(players)} giocatori per la stagione 2026/27.")
        except Exception as e:
            print(f"Errore parsing JSON AJAX Understat: {e}")

    # 3. Fallback sul blocco playersData nell'HTML della stessa sessione
    if not players:
        m = re.search(r"playersData\s*=\s*JSON\.parse\('([^']+)'\)", r_page.text)
        if m:
            raw_json = m.group(1).encode("utf-8").decode("unicode_escape")
            players = json.loads(raw_json)
            print(f"Understat HTML OK: trovati {len(players)} giocatori per la stagione 2026/27.")

    if not players:
        print(f"ATTENZIONE: Understat non ha restituito giocatori (status AJAX={r_ajax.status_code}).")
        return {}, {}, {}

    by_club_full = {}
    by_club_surname = {}
    by_unique_full = {}

    for p in players:
        pname = normalize(p.get("player_name", ""))
        if not pname:
            continue
        xg = round(float(p.get("xG", 0) or 0), 2)
        xa = round(float(p.get("xA", 0) or 0), 2)
        entry = {"xg": xg, "xa": xa}

        # Registra per nome completo se non duplicato
        by_unique_full[pname] = None if pname in by_unique_full else entry

        for raw_c in str(p.get("team_title", "")).split(","):
            club = canonical_club(raw_c)
            by_club_full[(club, pname)] = entry
            surname = pname.split()[-1]
            skey = (club, surname)
            by_club_surname[skey] = None if skey in by_club_surname else entry

    return by_club_full, by_club_surname, by_unique_full


def fetch_sos_news():
    news = []
    try:
        r = requests.get(
            SOS_RSS_URL,
            headers={"User-Agent": "Mozilla/5.0"},
            timeout=15,
        )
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
    by_club_full, by_club_surname, by_unique_full = fetch_understat_2026_players()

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

        xg_data = None
        if ruolo != "P":
            xg_data = (
                (by_club_full.get((club_canon, alias)) if alias else None)
                or by_club_full.get((club_canon, norm_nome))
                or by_club_surname.get((club_canon, clean_surname))
                or (by_unique_full.get(alias) if alias else None)
                or by_unique_full.get(norm_nome)
            )

        if xg_data:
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
        "source": "Fantacalcio.it 2026/27 (statistiche.xlsx) + Understat 2026/27",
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
