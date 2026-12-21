# ==============================================================================
# NÁVOD K POUŽITÍ (Ubuntu Linux + Fish Shell)
# ==============================================================================
# 1. Aktivace virtuálního prostředí:
#    source venv/bin/activate.fish
#
# 2. Spuštění skriptu:
#    python convert_results.py -i vysledky_z_elevienu.xlsx -t sablona.xlsx -o vysledky_vyplneno.xlsx
#
# Volitelné parametry:
#    -v {auto,best,first,avg}   režim přeskoku (výchozí auto = zjistí se z dat)
#    -n POCET                   kolik nejlepších známek na nářadí se v družstvu počítá
#                               (výchozí: zjistí se z Elevienu podle závorek [..])
#    -c REGEX                   regulární výraz pro název kategorie v názvech listů
#                               (výchozí 'U\d+', např. U9, U11, U13)
#    --team-keyword TEXT        část názvu listu v šabloně, podle které se pozná list
#                               družstev (výchozí 'druzstv', bez diakritiky)
#
# Co skript dělá:
#  - ve vstupním souboru (export z Elevienu) sám najde bloky listů jednotlivých
#    kategorií (nářadí, víceboj, družstva),
#  - v šabloně sám najde list jednotlivců a družstev každé kategorie podle názvu,
#  - jednotlivci: převod D, E, pen, výsledku a víceboje, barevné označení
#    chybějících / nových závodníků a nesrovnalostí, seřazení,
#  - družstva: známky členů, vzorce LARGE pro bodované členy, kontrola proti
#    Elevienu, doplnění družstev navíc, seřazení.
#
# Rozšíření (2. 12. 2026):
#  - muži (MAG) i ženy (WAG) – pozná se podle záhlaví listů šablony a předpony MAG/WAG v exportu,
#    oba v jednom souboru,
#  - šablona bez přihlášek (mezinárodní závod: kategorie v GIS založené, startovka stažená prázdná):
#    závodníci a družstva se doplní z Elevienu, pořadí se převezme z Elevienu (shody, DNF bez pořadí),
#  - finále na jednom nářadí: list šablony s 'FINAL'/'finále' a nářadím v názvu
#    ('16394_WAG FINAL VAULT'); přeskok = průměr dvou skoků (D a pen průměr, E dopočteno),
#  - přeskok ve víceboji: zapíše se ten skok, který Elevien započítal do víceboje; bonus k D,
#  - páry (Mixed Pairs): listy šablony podle kola ('GP MAG 1st ROUND' ↔ 'Mixed Pairs 1st Round'),
#    pořadí = pořadí páru, pár a součet v poznámce; bez výsledků jednotlivců v Elevienu jen výsledné známky,
#  - sloupec 'pozn' (DNS/DNF, rozpis přeskoku, pár).
#
# Vše, co je závislé na konkrétním formátu (názvy nářadí, hlavičky sloupců,
# rozložení šablony), je v sekci KONFIGURACE hned níže.
# ==============================================================================

import argparse
import math
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from collections import Counter
from copy import copy
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

# ==============================================================================
# KONFIGURACE
# ==============================================================================

# Nářadí v pořadí, v jakém jdou ve sloupcích šablony (klíč, klíčová slova v názvu listu ve vstupu).
# Muži (MAG, SGM) a ženy (WAG, SGŽ) – přepíná se funkcí set_discipline().
APPARATUS_BY_DISCIPLINE = {
    "MAG": [
        ("floor",    ["floor"]),
        ("pommel",   ["pommel"]),
        ("rings",    ["rings"]),
        ("vault",    ["vault"]),
        ("parallel", ["parallel"]),
        ("bar",      ["horizontal", "high bar"]),
    ],
    "WAG": [
        ("vault",    ["vault"]),
        ("bars",     ["uneven"]),
        ("beam",     ["beam"]),
        ("floor",    ["floor"]),
    ],
}
# Názvy nářadí v záhlaví šablony GIS (podle nich se pozná, zda je list mužský, nebo ženský)
TEMPLATE_APP_LABELS = {
    "MAG": ["prostná", "kůň", "kruhy", "přeskok", "bradla", "hrazda"],
    "WAG": ["přeskok", "bradla", "kladina", "prostná"],
}
# Slova, podle kterých se v názvu listu šablony pozná finále na jednom nářadí
# (např. '16394_WAG FINAL VAULT', 'Finále přeskok'); víceslovné výrazy mají přednost.
FINAL_APP_WORDS = {
    "MAG": {"floor": ["floor", "fx", "prostna"], "pommel": ["pommel", "ph", "kun"],
            "rings": ["rings", "sr", "kruhy"], "vault": ["vault", "vt", "preskok"],
            "parallel": ["parallel bars", "parallel", "pb", "bradla"],
            "bar": ["high bar", "horizontal bar", "horizontal", "hb", "hrazda"]},
    "WAG": {"vault": ["vault", "vt", "preskok"], "bars": ["uneven bars", "bars", "ub", "bradla"],
            "beam": ["beam", "bb", "kladina"], "floor": ["floor", "fx", "prostna"]},
}
FINAL_KEYWORDS = ["final", "finale"]
APPARATUS = APPARATUS_BY_DISCIPLINE["MAG"]
AA_KEYWORDS = ["around"]       # list s vícebojem
TEAM_KEYWORDS = ["team"]       # list s výsledky družstev

# Rozložení šablony (čísla sloupců, 1 = A)
FIRST_APP_COL = 8              # první sloupec nářadí (H); každé nářadí = D, E, pen, výsledek
COLS_PER_APP = 4
NAME_COL = 4                   # sloupec se jménem (D)
META_COLS = [2, 3, 4, 5, 6, 7] # B..G: ev. č., č. oddílu, jméno, ročník, oddíl, trenér
HEADER_LABEL = "jméno"         # text v záhlaví tabulky (sloupec se jménem)
SUMMARY_LABEL = "Celkem"       # text v souhrnném řádku družstva
DEFAULT_FIRST_DATA_ROW = 7     # použije se, pokud se záhlaví nenajde

# Hlavičky ve vstupním souboru (Elevien)
COL_NAME = "Name"
COL_FINAL = "Final Score"
COL_D, COL_E, COL_P, COL_STICK = "D Score", "E Score", "P Score", "Stick bonus"
COL_VAULT_BONUS = "Vault bonus"    # WAG: bonus k výsledku přeskoku (jeden na řádek)
COL_COUNTRY, COL_CLUB = "Country", "Club"
NOTE_LABEL = "pozn"                # sloupec poznámky v šabloně GIS (hned za 'celkem')
ATTEMPT_SUFFIX = " {n}. attempt"   # přeskok se dvěma pokusy: "D Score 1. attempt"
TEAM_COL_TEAM, TEAM_COL_MEMBER, TEAM_COL_FINAL, TEAM_COL_RANK = "Team", "Member name", "Final score", "Rank"

# Barvy
FILL_NEW_IN_INPUT = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")     # jednotlivec: není v družstvu
FILL_MISSING_IN_INPUT = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid") # jednotlivec: chybí ve výsledcích
FILL_MISMATCH = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")         # nesrovnalost
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")              # družstva
FILL_GIS_WARN = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")         # ev. č. nedohledáno
BOLD_FONT = Font(bold=True)
REGULAR_FONT = Font(bold=False)

# Odvozené hodnoty (nastaví set_discipline)
DISCIPLINE = "MAG"
N_APP = APP_KEYS = APP_START_COLS = TOTAL_COL = APPARATUS_COLUMNS = TOTAL_LETTER = None


def set_discipline(discipline):
    """Přepne rozložení sloupců a nářadí na muže ('MAG') nebo ženy ('WAG')."""
    global DISCIPLINE, APPARATUS, N_APP, APP_KEYS, APP_START_COLS, TOTAL_COL, APPARATUS_COLUMNS, TOTAL_LETTER
    DISCIPLINE = discipline
    APPARATUS = APPARATUS_BY_DISCIPLINE[discipline]
    N_APP = len(APPARATUS)
    APP_KEYS = [k for k, _ in APPARATUS]
    APP_START_COLS = [FIRST_APP_COL + i * COLS_PER_APP for i in range(N_APP)]
    TOTAL_COL = FIRST_APP_COL + N_APP * COLS_PER_APP
    APPARATUS_COLUMNS = {
        key: {"D": sc, "E": sc + 1, "PEN": sc + 2, "SUM": sc + 3}
        for key, sc in zip(APP_KEYS, APP_START_COLS)
    }
    TOTAL_LETTER = get_column_letter(TOTAL_COL)


set_discipline("MAG")


def total_formula(r):
    """Součet výsledků ze všech nářadí v řádku r."""
    return "=" + "+".join(f"{get_column_letter(sc + 3)}{r}" for sc in APP_START_COLS)


# ==============================================================================
# POMOCNÉ FUNKCE
# ==============================================================================

def strip_accents(text: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", text) if unicodedata.category(c) != "Mn")


def normalize_name_key(name: str) -> str:
    """'Příjmení Jméno' i 'Jméno Příjmení' -> jednotný seřazený klíč bez diakritiky."""
    if not name or not isinstance(name, str):
        return ""
    cleaned = re.sub(r"\s+", " ", name.replace("\xa0", " ")).strip().lower()
    return " ".join(sorted(strip_accents(cleaned).split()))


def normalize_club(name: str) -> str:
    if not name or not isinstance(name, str):
        return ""
    s = strip_accents(name.lower())
    for noise in ["telocvicna jednota", "telovychovna jednota", "t.j.", "tj", "z.s.", "spolek", "o.s.", ","]:
        s = s.replace(noise, " ")
    return re.sub(r"\s+", " ", s).strip()


# ------------------------------------------------------------------------------
# Čtení exportu z Elevienu (dřív pandas.read_excel(header=1); bez pandas se web načte o polovinu rychleji)
# ------------------------------------------------------------------------------

NA_STRINGS = {"", "#N/A", "#N/A N/A", "#NA", "-1.#IND", "-1.#QNAN", "-NaN", "-nan", "1.#IND", "1.#QNAN",
              "<NA>", "N/A", "NA", "NULL", "NaN", "None", "n/a", "nan", "null"}   # jako pandas: prázdná buňka


def isna(v):
    return v is None or (isinstance(v, float) and math.isnan(v))


def _cell(v):
    if isinstance(v, str) and v in NA_STRINGS:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


class Sheet:
    """List exportu: 1. neprázdný řádek je nadpis, 2. záhlaví (sloupce), dál data jako slovníky."""

    def __init__(self, rows):
        hdr = rows[0] if rows else []
        width = max((len(r) for r in rows), default=0)
        self.columns, seen = [], Counter()
        for i in range(width):
            c = hdr[i] if i < len(hdr) and hdr[i] is not None else f"Unnamed: {i}"
            self.columns.append(f"{c}.{seen[c]}" if seen[c] else c)   # duplicitní záhlaví jako pandas
            seen[c] += 1
        self.rows = [dict(zip(self.columns, r)) for r in rows[1:]]

    def iterrows(self):
        return enumerate(self.rows)


class ExcelBook:
    """Export z Elevienu načtený jednou celý (hodnoty, ne vzorce)."""

    def __init__(self, path):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        self.sheet_names = wb.sheetnames
        self._rows = {}
        for ws in wb.worksheets:
            rows = []
            for r in ws.iter_rows(values_only=True):
                r = [_cell(v) for v in r]
                while r and r[-1] is None:
                    r.pop()
                if r:                    # prázdné řádky se přeskakují (jako pandas)
                    rows.append(r)
            self._rows[ws.title] = rows
        wb.close()

    def read(self, sheet, nrows=None):
        rows = self._rows[sheet][1:]
        return Sheet(rows if nrows is None else rows[:nrows + 1])


def parse_float(val):
    if val is None or (isinstance(val, float) and isna(val)):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().strip("[]").replace(",", ".")
    if not s or s.upper() in {"DNS", "DNF", "DSQ", "-"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def safe_float(val, default=0.0):
    v = parse_float(val)
    return default if v is None else v


def trunc3(x: float) -> float:
    """Ořez (ne zaokrouhlení) na 3 desetinná místa – stejně jako Elevien u průměru dvou pokusů."""
    return math.floor(x * 1000 + 1e-6) / 1000


def same(a, b) -> bool:
    """Přesná shoda na 3 desetinná místa (bez jakékoli tolerance; ošetřuje jen nepřesnost float)."""
    return int(round(a * 1000)) == int(round(b * 1000))


def is_dns_dnf(val) -> bool:
    if val is None or (isinstance(val, float) and isna(val)):
        return False
    return str(val).strip().strip("[]").upper() in {"DNS", "DNF", "DSQ"}


def get_name_key(name):
    """Seřazená n-tice slov (jednotlivci) – párování příjmení/jméno v libovolném pořadí."""
    if not name or isna(name):
        return ()
    return tuple(sorted(str(name).replace("\xa0", " ").strip().lower().split()))


def find_col(cols: dict, *names):
    """Najde sloupec podle názvu bez ohledu na velikost písmen (přesná shoda)."""
    lowered = {k.lower(): c for k, c in cols.items()}
    for n in names:
        if n.lower() in lowered:
            return lowered[n.lower()]
    return None


def has_attempt_cols(df) -> bool:
    return any("attempt" in str(c).lower() for c in df.columns)


def input_sheet_discipline(title):
    """'MAG …' / 'WAG …' podle nadpisu nebo názvu listu exportu Elevienu, jinak None."""
    t = (title or "").strip().upper()
    for d in ("MAG", "WAG"):
        if t.startswith(d + " "):
            return d
    return None


def template_sheet_discipline(ws):
    """'MAG' / 'WAG' podle názvu prvního nářadí v záhlaví listu šablony, jinak None."""
    for r in range(1, min(ws.max_row, 40) + 1):
        v = ws.cell(r, NAME_COL).value
        if isinstance(v, str) and strip_accents(v).strip().lower() == strip_accents(HEADER_LABEL).lower():
            first_app = strip_accents(str(ws.cell(r, FIRST_APP_COL + 3).value or "")).strip().lower()
            for d, labels in TEMPLATE_APP_LABELS.items():
                if first_app == strip_accents(labels[0]).lower():
                    return d
            return None
    return None


def final_apparatus_of(sheet_name, discipline):
    """Klíč nářadí, pokud je list šablony finále jednoho nářadí ('16394_WAG FINAL VAULT'), jinak None."""
    toks = _tokens(sheet_name)
    if not any(k in toks for k in FINAL_KEYWORDS):
        return None
    best = None
    for key, words in FINAL_APP_WORDS[discipline].items():
        for w in words:
            wt = _tokens(w)
            if _contains_tokens(toks, wt) and (best is None or len(wt) > best[1]):
                best = (key, len(wt))
    return best[0] if best else None


REPORT = []   # souhrn převodu: {"list", "jmeno", "stav": ok|neprevedeno|zkontrolovat, "duvod"}
NAMES_TO_CHECK = set()   # jména doplněná z Elevienu, kde nejde spolehlivě poznat příjmení
NAME_PARTICLES = {"van", "von", "de", "du", "der", "den", "da", "di", "del", "della", "le", "la", "dos", "das", "ten", "ter"}


# ==============================================================================
# DOHLEDÁNÍ EV. Č. NA GYMFED.CZ
# ==============================================================================
# Chybí-li v šabloně ev. č., najde se podle jména ve veřejném adresáři osob ČGF
# (www.gymfed.cz/vyhledat/<jméno>, detail www.gymfed.cz/osoby/<ev. č.>).

GYMFED_URL = "https://www.gymfed.cz"
# Webová verze (Pyodide v prohlížeči) čte gymfed.cz přes vlastní Cloudflare Worker (cloudflare/worker.js):
# gymfed.cz neposílá CORS hlavičky, prohlížeč by stránky jinak nepustil.
GYMFED_PROXY_URL = "https://gymfed-proxy.nemecekdan.workers.dev"
GIS_SPORT = {"MAG": "SGM", "WAG": "SGZ"}       # sportovní gymnastika muži / ženy
IN_BROWSER = sys.platform == "emscripten"
GIS = {"enabled": True, "offline": None, "cache": {}, "skipped": 0}


def parse_search_people(html):
    """Výsledky vyhledávání na gymfed.cz -> [(ev. č., jméno)] ze záložky Osoby."""
    i = html.find('id="block-cat4"')
    if i < 0:
        return []
    part = html[i:html.find("</table>", i)]
    return [(pid, re.sub(r"\s+", " ", n).strip())
            for pid, n in re.findall(r'href="/osoby/(\d+)">\s*<h8>([^<]*)</h8>', part)]


def parse_person(html):
    """Detail osoby -> (ročník | None, [(název oddílu, množina sportů, např. {'SGM'})], trenér | None)."""
    m = re.search(r"Ročník:</th>\s*<td>\s*(\d{4})", html)
    t = re.search(r"Trenér:</th>\s*<td>([^<]*)</td>", html)
    clubs = []
    for td in re.findall(r"Oddíl:</th>\s*<td>(.*?)</td>", html, re.S):
        for club, grp in re.findall(r"<a[^>]*>([^<]*)</a>\s*\(([^)]*)\)", td):
            clubs.append((re.sub(r"\s+", " ", club).strip(), {x.strip().upper() for x in grp.split(",")}))
    return (int(m.group(1)) if m else None), clubs, (re.sub(r"\s+", " ", t.group(1)).strip() or None if t else None)


def parse_club_directory(html):
    """Adresář oddílů na gymfed.cz -> {název oddílu: č. oddílu}."""
    return {re.sub(r"\s+", " ", n).strip(): int(i)
            for i, n in re.findall(r'href="/adresar/oddil/(\d+)">\s*<h8>([^<]*)</h8>', html)}


def club_number(club_name):
    """Č. oddílu podle názvu z adresáře SGM + SGZ (stáhne se jednou za převod); None = nenalezeno."""
    if "clubs" not in GIS:
        GIS["clubs"] = {}
        for sp in sorted(set(GIS_SPORT.values())):
            GIS["clubs"].update(parse_club_directory(_fetch(f"{GYMFED_URL}/adresar/?sport={sp}")))
    return GIS["clubs"].get(club_name)


def _fetch(url):
    if IN_BROWSER:
        from pyodide.http import open_url      # synchronní XHR – převod běží v jednom kroku
        try:
            return open_url(url.replace(GYMFED_URL, GYMFED_PROXY_URL)).read()
        except Exception as e:                 # chyba z JS (síť, CORS) -> stejné chování jako bez sítě
            raise OSError(str(e)) from e
    req = urllib.request.Request(url, headers={"User-Agent": "prevod-vysledku"})
    with urllib.request.urlopen(req, timeout=20) as r:
        return r.read().decode("utf-8", errors="replace")


def gis_candidates(name):
    """Osoby sportovní gymnastiky (aktuální disciplíny) se stejným jménem:
    [{"id", "rocnik", "oddil" (č. oddílu | None), "trener", "url"}]. None, když gymfed.cz nejde použít."""
    if not GIS["enabled"] or GIS["offline"]:
        GIS["skipped"] += 1          # kolik ev. č. zůstalo nedohledaných (webová verze to oznámí)
        return None
    sport = GIS_SPORT.get(DISCIPLINE, "SGM")
    key = (normalize_name_key(name), sport)
    if key not in GIS["cache"]:
        try:
            found = parse_search_people(_fetch(f"{GYMFED_URL}/vyhledat/{urllib.parse.quote(str(name).strip())}"))
            cands = []
            for pid in dict.fromkeys(p for p, n in found if normalize_name_key(n) == key[0]):
                year, clubs, trainer = parse_person(_fetch(f"{GYMFED_URL}/osoby/{pid}"))
                nums = {club_number(c) for c, sports in clubs if sport in sports}
                if nums:      # oddíl s tímto sportem; č. oddílu jen když je jednoznačné
                    cands.append({"id": int(pid), "rocnik": year, "trener": trainer, "url": f"{GYMFED_URL}/osoby/{pid}",
                                  "oddil": nums.pop() if len(nums) == 1 else None})
        except OSError as e:
            GIS["offline"] = str(e)
            print(f"  ! gymfed.cz nedostupný ({e}) – chybějící ev. č. se nedohledají")
            return None
        GIS["cache"][key] = cands
    return GIS["cache"][key]


def gis_lookup(name, rocnik=None, quiet_missing=False):
    """Vrací (nalezená osoba | None, důvod do souhrnu | None, kandidáti k výběru | None);
    osoba i kandidáti jsou slovníky z gis_candidates()."""
    if not name or not str(name).strip():
        return None, None, None
    cands = gis_candidates(name)
    if cands is None:
        return None, None, None
    try:
        rocnik = int(rocnik)
    except (TypeError, ValueError):
        rocnik = None
    if len(cands) > 1 and rocnik:
        cands = [c for c in cands if c["rocnik"] == rocnik] or cands
    if len(cands) == 1:
        print(f"  GIS: {name} -> ev. č. {cands[0]['id']}, č. oddílu {cands[0]['oddil'] or '?'}")
        return cands[0], None, None
    if not cands:
        return None, (None if quiet_missing else "ev. č. nenalezeno na gymfed.cz (sportovní gymnastika)"), None
    return None, "víc osob se stejným jménem na gymfed.cz – vyberte ev. č.", cands


def fill_person_meta(meta, person):
    """Doplní do prázdných údajů řádku ev. č., č. oddílu, ročník a trenéra z gymfed.cz.
    meta = [ev. č., č. oddílu, jméno, ročník, oddíl, trenér]; ročník 0 = prázdný (tak ho vrací GIS)."""
    for i, key in ((0, "id"), (1, "oddil"), (3, "rocnik"), (5, "trener")):
        if meta[i] in (None, "", 0) and person.get(key):
            meta[i] = person[key]
    return meta


def mark_gis_cell(ws, r, reason, cands):
    """Buňka ev. č., které se nepodařilo jednoznačně doplnit: oranžová + komentář."""
    cell = ws.cell(r, 2)
    cell.fill = copy(FILL_GIS_WARN)
    text = reason + ("".join(f"\n{c['id']} ({c['rocnik'] or '?'}) {c['url']}" for c in cands) if cands else "")
    cell.comment = Comment(text, "Převod výsledků", width=320, height=120)


def apply_gis_choice(path, sheet, row, ev_c, name, oddil=None, rocnik=None, trener=None):
    """Zapíše vybranou osobu (ev. č.; prázdné č. oddílu, ročník a trenéra) do hotového souboru, odstraní varování."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    cell = ws.cell(int(row), 2)
    if normalize_name_key(str(ws.cell(int(row), NAME_COL).value or "")) != normalize_name_key(name) \
            or cell.value not in (None, ""):
        raise ValueError(f"Na řádku {row} listu {sheet} není {name} bez ev. č. (soubor se mezitím změnil?)")
    fill = copy(ws.cell(int(row), 3).fill)
    cell.comment = None
    meta = fill_person_meta([ws.cell(int(row), c).value for c in META_COLS],
                            {"id": int(ev_c), "oddil": int(oddil) if oddil else None,
                             "rocnik": int(rocnik) if rocnik else None, "trener": trener or None})
    for c, v in zip(META_COLS, meta):
        ws.cell(int(row), c).value = v
    cell.fill = fill
    wb.save(path)


def gis_name(name):
    """'Jméno Příjmení' (Elevien) -> 'Příjmení Jméno' (GIS). Předložky (van, de, du…) patří k příjmení.
    Víceslovná příjmení bez předložky ('Pastor Abrines') se poznat nedají – vypíšou se ke kontrole."""
    parts = str(name).split()
    if len(parts) < 2:
        return str(name)
    if len(parts) > 2:
        NAMES_TO_CHECK.add(str(name))
    i = len(parts) - 1
    while i > 1 and parts[i - 1].lower() in NAME_PARTICLES:
        i -= 1
    return " ".join(parts[i:] + parts[:i])


def _fmt(x):
    return f"{x:.3f}".rstrip("0").rstrip(".") if abs(x - round(x, 1)) < 1e-9 else f"{x:.3f}"


def pick_vault(attempts, target, bonus, mode):
    """
    Vybere, jak zapsat přeskok se dvěma skoky do jednoho D/E/pen.
    attempts: [(D, E, pen, výsledek skoku)], target: výsledek, který má v listině vyjít
    (výsledek přeskoku ve víceboji, jinak výsledek z listu přeskoku), bonus: bonus za přeskok.
    Vrací (D, E, pen, poznámka). Při průměru jsou D a pen průměry (+ bonus k D) a E se dopočte,
    aby D + E - pen přesně dalo výsledek z Elevienu.
    """
    a = [x for x in attempts if x is not None]
    if not a:
        return None
    if len(a) == 1 or (len(a) == 2 and a[1][3] == 0 and a[1][0] == 0 and a[1][1] == 0):
        d, e, p, _ = a[0]
        return round(d + bonus, 3), e, p, None
    (d1, e1, p1, f1), (d2, e2, p2, f2) = a
    if mode == "auto" and target is not None:
        if same(target, f1 + bonus):
            mode = "first"
        elif same(target, f2 + bonus):
            mode = "second"
        else:
            mode = "avg"
    if mode == "first":
        return round(d1 + bonus, 3), e1, p1, None
    if mode == "second":
        return round(d2 + bonus, 3), e2, p2, None
    if mode == "best":
        return (round(d2 + bonus, 3), e2, p2, None) if f2 > f1 else (round(d1 + bonus, 3), e1, p1, None)
    # průměr dvou skoků
    tot = target if target is not None else trunc3((f1 + f2) / 2) + bonus
    d = round((d1 + d2) / 2 + bonus, 3)
    p = round((p1 + p2) / 2, 3)
    e = round(tot - d + p, 3)
    note = (f"přeskok: 1. skok D {_fmt(d1)} E {e1:.3f} pen {_fmt(p1)} = {f1:.3f}; "
            f"2. skok D {_fmt(d2)} E {e2:.3f} pen {_fmt(p2)} = {f2:.3f}; průměr"
            + (f" + bonus {_fmt(bonus)}" if bonus else "") + f" = {tot:.3f} (D a pen průměr, E dopočteno)")
    return d, e, p, note


# ==============================================================================
# ROZPOZNÁNÍ STRUKTURY (bez pevných názvů listů)
# ==============================================================================

def classify_sheet(name):
    """Vrátí ('team'|'aa'|'apparatus', klíč) nebo None podle klíčových slov v názvu listu."""
    n = name.lower()
    if any(k in n for k in TEAM_KEYWORDS):
        return "team", None
    if any(k in n for k in AA_KEYWORDS):
        return "aa", None
    for key, words in APPARATUS:
        if any(w in n for w in words):
            return "apparatus", key
    return None


def _common_word_suffix(texts):
    """Nejdelší společný konec textů po celých slovech (seznam slov)."""
    words = [t.split() for t in texts if t]
    if not words:
        return []
    out = []
    for i in range(1, min(len(w) for w in words) + 1):
        w = words[0][-i]
        if all(x[-i] == w for x in words):
            out.insert(0, w)
        else:
            break
    return out


def labels_from_titles(blocks, titles):
    """
    Název kategorie z nadpisů listů (buňka A1), když ho nejde vyčíst z (zkrácených) názvů listů.
    Nadpis v Elevienu = '<typ listu> <kategorie> <název závodu>', např.
    'MAG Team results I. liga Extraliga, I. liga, II. liga 2026' -> 'I. liga'.
    """
    def sheets_of(b):
        return list(b["apparatus"].values()) + [x for x in (b["aa"], b["team"]) if x]

    all_titles = [titles.get(sh) or "" for b in blocks for sh in sheets_of(b)]
    comp = _common_word_suffix(all_titles) if len(blocks) > 1 else []
    labels = []
    for b in blocks:
        stripped = []
        for sh in sheets_of(b):
            w = (titles.get(sh) or "").split()
            stripped.append(" ".join(w[:len(w) - len(comp)] if comp else w))
        cat = _common_word_suffix(stripped)
        # nesmí to být celý nadpis (to by znamenalo, že list je v bloku sám)
        labels.append(" ".join(cat) if cat and len(stripped) > 1 else None)
    return labels


def group_input_sheets(sheet_names, category_regex, titles=None):
    """
    Rozdělí listy vstupního souboru na kategorie. Nový blok začíná, když se opakuje
    typ listu nebo když se změní označení kategorie v názvu listu.
    Pokud se kategorie nedá vyčíst z názvů listů (regulárním výrazem), použije se
    nadpis listů (titles = {list: text v A1}).
    Vrací: {kategorie: {'apparatus': {klíč: list}, 'aa': list|None, 'team': list|None}}
    """
    rx = re.compile(category_regex, re.IGNORECASE)
    blocks, cur, cur_label = [], None, None

    def new_block():
        return {"apparatus": {}, "aa": None, "team": None, "label": None}

    for sh in sheet_names:
        cl = classify_sheet(sh)
        if not cl:
            continue
        kind, key = cl
        m = rx.search(sh)
        label = m.group(0).upper() if m else None

        start_new = cur is None
        if cur is not None:
            if kind == "apparatus" and key in cur["apparatus"]:
                start_new = True
            elif kind in ("aa", "team") and cur[kind] is not None:
                start_new = True
            elif label and cur_label and not (label.startswith(cur_label) or cur_label.startswith(label)):
                # názvy listů bývají zkrácené (U1 místo U11), proto se porovnává jen předpona
                start_new = True
        if start_new:
            cur, cur_label = new_block(), None
            blocks.append(cur)

        if kind == "apparatus":
            cur["apparatus"][key] = sh
        else:
            cur[kind] = sh
        if label and (not cur_label or (len(label) > len(cur_label) and label.startswith(cur_label))):
            cur_label = label          # vždy se drží nejdelší (nejúplnější) označení
            cur["label"] = label

    title_labels = labels_from_titles(blocks, titles) if titles else [None] * len(blocks)
    groups = {}
    for i, (b, tl) in enumerate(zip(blocks, title_labels), start=1):
        label = b.pop("label") or tl or f"K{i}"
        while label in groups:
            label += "_"
        groups[label] = b
    return groups


def _tokens(text):
    return re.findall(r"[a-z0-9]+", strip_accents(str(text)).lower())


def _contains_tokens(hay, needle):
    n = len(needle)
    return n > 0 and any(hay[i:i + n] == needle for i in range(len(hay) - n + 1))


def is_team_template_sheet(ws, team_keyword):
    """List družstev: podle názvu (team_keyword), záhlaví ('ev. č./č.družstva'), jinak podle obsahu
    (řádky 'Celkem')."""
    plain = strip_accents(ws.title).lower()
    if strip_accents(team_keyword).lower() in plain:
        return True
    if "jednotliv" in plain:
        return False
    for r in range(1, min(ws.max_row, 40) + 1):
        v = ws.cell(r, NAME_COL).value
        if isinstance(v, str) and strip_accents(v).strip().lower() == strip_accents(HEADER_LABEL).lower():
            if "druzstv" in strip_accents(str(ws.cell(r, 2).value or "")).lower():
                return True
            break
    for r in range(1, min(ws.max_row, 300) + 1):
        v = ws.cell(r, NAME_COL).value
        if isinstance(v, str) and v.strip() == SUMMARY_LABEL:
            return True
    return False


def find_template_sheets(wb, categories, team_keyword, sheets=None):
    """
    K každé kategorii najde v šabloně list jednotlivců a list družstev podle názvu.
    Kategorie se v názvu listu hledá po slovech bez ohledu na diakritiku, tečky a mezery
    ('I. liga' najde '15585_I.liga', ale ne '15586_II.liga').
    """
    mapping = {c: {"ind": None, "team": None} for c in categories}
    cat_tokens = {c: _tokens(c) for c in categories}
    # delší názvy kategorií dřív, aby 'II. liga' nepřebila 'I. liga' apod.
    ordered = sorted(categories, key=lambda c: -len(cat_tokens[c]))
    unmatched = []
    for sn in (sheets if sheets is not None else wb.sheetnames):
        plain = strip_accents(sn)
        st = _tokens(sn)
        hit = None
        for cat in ordered:
            if _contains_tokens(st, cat_tokens[cat]) or re.search(
                    rf"(?<![A-Za-z0-9]){re.escape(cat)}(?![0-9])", plain, re.IGNORECASE):
                hit = cat
                break
        if hit is None:
            unmatched.append(sn)
            continue
        slot = "team" if is_team_template_sheet(wb[sn], team_keyword) else "ind"
        if mapping[hit][slot] is None:
            mapping[hit][slot] = sn
    # jediná kategorie a název nesouhlasí -> vezmi listy podle obsahu
    if len(categories) == 1:
        m = mapping[categories[0]]
        for sn in unmatched:
            ws = wb[sn]
            if not has_header(ws):
                continue          # list bez tabulky výsledků (poznámky, rozhodčí…)
            slot = "team" if is_team_template_sheet(ws, team_keyword) else "ind"
            if m[slot] is None:
                m[slot] = sn
    return mapping


def has_header(ws):
    """True, pokud list obsahuje záhlaví tabulky výsledků ('jméno' ve sloupci se jménem)."""
    for r in range(1, min(ws.max_row, 40) + 1):
        v = ws.cell(r, NAME_COL).value
        if isinstance(v, str) and strip_accents(v).strip().lower() == strip_accents(HEADER_LABEL).lower():
            return True
    return False


def first_data_row(ws):
    """První řádek s daty = řádek pod záhlavím tabulky (najde buňku 'jméno' ve sloupci se jménem)."""
    for r in range(1, min(ws.max_row, 40) + 1):
        v = ws.cell(r, NAME_COL).value
        if isinstance(v, str) and strip_accents(v).strip().lower() == strip_accents(HEADER_LABEL).lower():
            return r + 1
    return DEFAULT_FIRST_DATA_ROW


# ==============================================================================
# DRUŽSTVA
# ==============================================================================

def _read_attempt(row, cols, suffix=""):
    """Načte jeden pokus (D, E, penalizace, bonus, výsledek)."""
    def col(n):
        return find_col(cols, n + suffix)
    d = parse_float(row.get(col(COL_D))) if col(COL_D) else None
    e = parse_float(row.get(col(COL_E))) if col(COL_E) else None
    p = parse_float(row.get(col(COL_P))) if col(COL_P) else None
    b = parse_float(row.get(col(COL_STICK))) if col(COL_STICK) else None
    t = parse_float(row.get(col(COL_FINAL))) if col(COL_FINAL) else None
    if d is None and e is None and t is None:
        return None
    d_fin = round((d or 0.0) + (b or 0.0), 3)
    e_fin = round(e or 0.0, 3)
    p_fin = round(abs(p), 3) if p is not None else 0.0
    calc = round(d_fin + e_fin - p_fin, 3)
    official = round(t, 3) if t is not None else calc
    if abs(d_fin) < 1e-9 and abs(e_fin) < 1e-9 and abs(official) < 1e-9:
        return None
    return {"D": d_fin, "E": e_fin, "pen": p_fin, "total": official, "calc_total": calc}


def load_category_scores(xls, group, vault_mode="best"):
    """
    Známky jednotlivců ze všech nářadí a víceboje pro jednu kategorii (použito pro družstva).
    Vrací: norm_name -> {'raw_name', 'apparatus': {index nářadí: {...}}, 'aa_total'}
    """
    athletes = {}
    aa = read_aa_scores(xls, group.get("aa"))

    for app_idx, key in enumerate(APP_KEYS):
        sheet_name = group["apparatus"].get(key)
        if not sheet_name:
            continue
        df = xls.read(sheet_name)
        cols = {str(c).strip(): c for c in df.columns}
        name_col = find_col(cols, COL_NAME, "Gymnast", "Jméno")
        if not name_col:
            continue
        official_col = find_col(cols, COL_FINAL)
        is_vault = key == "vault" and has_attempt_cols(df)

        for _, row in df.iterrows():
            raw_name = row.get(name_col)
            if isna(raw_name) or not str(raw_name).strip():
                continue
            raw_name = re.sub(r"\s+", " ", str(raw_name).replace("\xa0", " ")).strip()
            nkey = normalize_name_key(raw_name)
            if nkey not in athletes:
                athletes[nkey] = {"raw_name": raw_name, "apparatus": {}, "aa_total": None}

            official_final = parse_float(row.get(official_col)) if official_col else None
            if official_col and is_dns_dnf(row.get(official_col)):
                continue

            if is_vault:
                attempts = [a for a in (_read_attempt(row, cols, ATTEMPT_SUFFIX.format(n=1)),
                                        _read_attempt(row, cols, ATTEMPT_SUFFIX.format(n=2))) if a]
                if not attempts:
                    continue
                bonus = safe_float(row.get(find_col(cols, COL_VAULT_BONUS))) if find_col(cols, COL_VAULT_BONUS) else 0.0
                aa_vault = aa.get(get_name_key(raw_name), {}).get("apps", {}).get(key)
                target = aa_vault if aa_vault is not None else official_final
                mode = vault_mode if vault_mode in ("first", "best", "avg") and aa_vault is None else "auto"
                d, e, p, _ = pick_vault([(a["D"], a["E"], a["pen"], a["total"]) for a in attempts], target, bonus, mode)
                calc = round(d + e - p, 3)
                official = round(target, 3) if target is not None else calc
                athletes[nkey]["apparatus"][app_idx] = {
                    "D": d, "E": e, "pen": p if p > 1e-9 else None,
                    "total": official, "calc_total": calc, "ok": same(calc, official),
                }
                continue

            att = _read_attempt(row, cols)
            if not att:
                continue
            official = round(official_final, 3) if official_final is not None else att["calc_total"]
            athletes[nkey]["apparatus"][app_idx] = {
                "D": att["D"], "E": att["E"], "pen": att["pen"] if att["pen"] > 1e-9 else None,
                "total": official, "calc_total": att["calc_total"],
                "ok": same(att["calc_total"], official),
            }

    if group.get("aa"):
        df_aa = xls.read(group["aa"])
        aa_cols = {str(c).strip(): c for c in df_aa.columns}
        aa_name_col = find_col(aa_cols, COL_NAME, "Gymnast", "Jméno")
        aa_tot_col = find_col(aa_cols, COL_FINAL, "Total", "Score", "All around")
        if aa_name_col and aa_tot_col:
            for _, row in df_aa.iterrows():
                raw_name = row.get(aa_name_col)
                if isna(raw_name):
                    continue
                nkey = normalize_name_key(str(raw_name))
                val = parse_float(row.get(aa_tot_col))
                if nkey in athletes and val is not None:
                    athletes[nkey]["aa_total"] = round(val, 3)

    return athletes


def load_source_teams(xls, sheet_name):
    """Výsledky družstev z Elevienu."""
    df = xls.read(sheet_name)
    cols = {str(c).strip(): c for c in df.columns}
    c_team, c_member = find_col(cols, TEAM_COL_TEAM), find_col(cols, TEAM_COL_MEMBER)
    c_final, c_rank = find_col(cols, TEAM_COL_FINAL), find_col(cols, TEAM_COL_RANK)
    teams, current = [], None

    for _, row in df.iterrows():
        team_name = row.get(c_team) if c_team else None
        member_name = row.get(c_member) if c_member else None
        if not isna(team_name) and str(team_name).strip():
            if current:
                teams.append(current)
            current = {
                "rank": parse_float(row.get(c_rank)) if c_rank else None,
                "team_name": str(team_name).strip(),
                "final_score": parse_float(row.get(c_final)) if c_final else None,
                "members": [],
            }
        elif current is not None and not isna(member_name) and str(member_name).strip():
            m_clean = re.sub(r"\s+", " ", str(member_name).replace("\xa0", " ")).strip()
            current["members"].append({"name": m_clean, "key": normalize_name_key(m_clean)})
    if current:
        teams.append(current)
    return teams


def detect_team_count(xls, sheet_name, default=3):
    """Kolik nejlepších známek na nářadí se v družstvu počítá – zjistí se z Elevienu
    (nebodované známky jsou v hranatých závorkách)."""
    df = xls.read(sheet_name)
    cols = {str(c).strip(): c for c in df.columns}
    c_team, c_member = find_col(cols, TEAM_COL_TEAM), find_col(cols, TEAM_COL_MEMBER)
    if not c_team or not c_member:
        return default
    score_cols = [c for c in df.columns if str(c).lower().startswith("member") and c != c_member]
    # pro každé družstvo: kolik známek se počítá na nářadí (maximum přes nářadí)
    per_team_max = []
    cur = Counter()
    for _, row in df.iterrows():
        if not isna(row.get(c_team)):
            if cur:
                per_team_max.append(max(cur.values()))
            cur = Counter()
        elif not isna(row.get(c_member)):
            for i, c in enumerate(score_cols):
                v = row.get(c)
                if not isna(v) and not str(v).strip().startswith("["):
                    cur[i] += 1
    if cur:
        per_team_max.append(max(cur.values()))
    return max(per_team_max) if per_team_max else default


def style_score_cells(ws, row_idx):
    """Formátování čísel a tučné písmo pro známky."""
    for sc in APP_START_COLS:
        ws.cell(row_idx, sc).number_format = "0.0;;;"
        ws.cell(row_idx, sc + 1).number_format = "0.000;;;"
        ws.cell(row_idx, sc + 2).number_format = "0.0;;;"
        tot_cell = ws.cell(row_idx, sc + 3)
        tot_cell.number_format = "0.000;;;"
        f = copy(tot_cell.font)
        f.bold = True
        tot_cell.font = f
    cell = ws.cell(row_idx, TOTAL_COL)
    cell.number_format = "0.000;;;"
    f = copy(cell.font)
    f.bold = True
    cell.font = f


def set_clean_column_widths(ws):
    widths = {1: 10.0, 2: 12.0, 3: 10.0, 4: 32.0, 5: 8.0, 6: 26.0, 7: 26.0, TOTAL_COL: 10.0}
    for sc in APP_START_COLS:
        widths[sc], widths[sc + 1], widths[sc + 2], widths[sc + 3] = 6.5, 7.5, 6.5, 8.5
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def match_source_team(block_team_name, member_keys, source_teams, used_indices):
    """Spáruje tým ze šablony s týmem ve výsledcích z Elevienu (podle členů, pak podle oddílu)."""
    member_set = {k for k in member_keys if k}
    best_idx, best_overlap = None, 0
    for idx, st in enumerate(source_teams):
        if idx in used_indices:
            continue
        overlap = len(member_set & {m["key"] for m in st["members"] if m["key"]})
        if overlap > best_overlap:
            best_overlap, best_idx = overlap, idx
    if best_idx is not None and best_overlap >= 1:
        return best_idx, source_teams[best_idx]

    norm_target = normalize_club(block_team_name)
    for idx, st in enumerate(source_teams):
        if idx not in used_indices and normalize_club(st["team_name"]) == norm_target:
            return idx, st
    return None, None


def read_team_blocks(ws, first_row):
    """Rozdělí list družstev na bloky: záhlaví družstva, členové, souhrnný řádek (počet členů se zjistí)."""
    blocks, start = [], None
    for r in range(first_row, ws.max_row + 1):
        label = ws.cell(r, NAME_COL).value
        if label is not None and str(label).strip() == SUMMARY_LABEL:
            if start is not None and r - start >= 1:
                rows = []
                for rr in range(start, r + 1):
                    rows.append({
                        "vals": [ws.cell(rr, c).value for c in range(1, TOTAL_COL + 1)],
                        "styles": [copy(ws.cell(rr, c)._style) for c in range(1, TOTAL_COL + 1)],
                    })
                blocks.append({
                    "header_vals": rows[0]["vals"],
                    "member_rows": rows[1:-1],
                    "summary_vals": rows[-1]["vals"],
                    "styles": [x["styles"] for x in rows],
                    "is_extra_team": False,
                })
            start = None
        elif start is None and label is not None:
            start = r
    return blocks


def elevien_to_template_name(name):
    """'Kryštof Trachta' (Elevien) -> 'Trachta Kryštof' (šablona: příjmení první)."""
    parts = str(name).split()
    return " ".join([parts[-1]] + parts[:-1]) if len(parts) > 1 else str(name)


def add_unregistered_members(blk, member_keys, src_team, sheet_title):
    """Členy družstva z Elevienu, kteří v šabloně nejsou, doplní na volná místa v bloku (označí se)."""
    have = set(member_keys)
    for m in src_team["members"]:
        if not m["key"] or m["key"] in have:
            continue
        slot = next((mr for mr in blk["member_rows"]
                     if mr["vals"][NAME_COL - 1] is None or str(mr["vals"][NAME_COL - 1]).strip() == ""), None)
        team = blk["header_vals"][NAME_COL - 1]
        if slot is None:
            print(f"  ! {sheet_title}: v družstvu '{team}' není volné místo pro {m['name']} – nedoplněno")
            REPORT.append({"list": sheet_title, "jmeno": gis_name(m["name"]), "stav": "neprevedeno",
                           "duvod": f"v družstvu '{team}' není v šabloně volné místo"})
            continue
        slot["vals"] = list(slot["vals"])
        slot["vals"][1] = slot["vals"][2] = None
        slot["vals"][NAME_COL - 1] = elevien_to_template_name(m["name"])
        slot["extra"] = True
        have.add(m["key"])
        print(f"  {sheet_title}: do družstva '{team}' doplněn {m['name']} (není v přihláškách)")


def process_team_sheet(ws, athletes, source_teams, team_count, meta_by_key=None):
    """
    Družstva: doplní známky členů, vzorce LARGE (bodované členy), zkontroluje součty
    proti Elevienu (neshoda = červený řádek Celkem), doplní družstva navíc, seřadí a očísluje.
    """
    first_row = first_data_row(ws)
    blocks = read_team_blocks(ws, first_row)
    empty_template = not blocks
    if empty_template:
        # šablona bez přihlášených družstev (mezinárodní závod): družstva se vytvoří z Elevienu
        if not source_teams:
            print(f"  ! V listu '{ws.title}' nejsou družstva ani v šabloně, ani ve výsledcích – přeskakuji.")
            return
        n_members = max(len(st["members"]) for st in source_teams)
        print(f"  {ws.title}: šablona bez přihlášek – družstva podle Elevienu ({len(source_teams)}, max {n_members} členů)")
    else:
        n_members = len(blocks[0]["member_rows"])
    used_source_indices = set()

    for blk in blocks:
        member_keys = [normalize_name_key(str(mr["vals"][NAME_COL - 1] or ""))
                       for mr in blk["member_rows"] if mr["vals"][NAME_COL - 1] is not None]
        src_idx, src_team = match_source_team(str(blk["header_vals"][NAME_COL - 1] or ""),
                                              member_keys, source_teams, used_source_indices)
        if src_idx is not None:
            used_source_indices.add(src_idx)
        blk["src_team"] = src_team
        if src_team:
            add_unregistered_members(blk, member_keys, src_team, ws.title)

    # družstva z Elevienu, která v šabloně chybí
    for idx, st in enumerate(source_teams):
        if idx in used_source_indices:
            continue
        header_vals = [None] * TOTAL_COL
        header_vals[NAME_COL - 1] = st["team_name"]
        member_rows = []
        for m_i in range(n_members):
            m_vals = [None] * TOTAL_COL
            if m_i < len(st["members"]):
                m_name = st["members"][m_i]["name"]
                m_vals[NAME_COL - 1] = gis_name(m_name)
                info = (meta_by_key or {}).get(get_name_key(m_name))
                if info:
                    m_vals[5] = info.get("club") or info.get("country")
            else:
                m_vals[1] = 0
                m_vals[2] = 0
            member_rows.append({"vals": m_vals})
        summary_vals = [None] * TOTAL_COL
        summary_vals[NAME_COL - 1] = SUMMARY_LABEL
        for sc in APP_START_COLS:
            summary_vals[sc + 1] = 0
        blocks.append({
            "header_vals": header_vals, "member_rows": member_rows, "summary_vals": summary_vals,
            "styles": blocks[0]["styles"] if blocks else None, "is_extra_team": not empty_template,
            "src_team": st,
        })

    # výpočet bodů družstva (pro seřazení a kontrolu)
    for blk in blocks:
        app_member_scores = {a: [] for a in range(N_APP)}
        for mr in blk["member_rows"]:
            key = normalize_name_key(str(mr["vals"][NAME_COL - 1] or ""))
            ath = athletes.get(key) if key else None
            for a_idx in range(N_APP):
                app_member_scores[a_idx].append(ath["apparatus"][a_idx]["total"] if ath and a_idx in ath["apparatus"] else 0.0)
        team_total = 0.0
        for a_idx, sc in enumerate(APP_START_COLS):
            top = sorted(app_member_scores[a_idx], reverse=True)[:team_count]
            team_pen = parse_float(blk["summary_vals"][sc + 1]) or 0.0
            team_total += round(sum(top) - team_pen, 3)
        blk["calc_team_total"] = round(team_total, 3)

    blocks.sort(key=lambda b: b["calc_team_total"], reverse=True)

    block_size = n_members + 2
    last_row = first_row - 1 + len(blocks) * block_size
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)

    use_count = max(1, min(team_count, n_members))

    for b_idx, blk in enumerate(blocks):
        blk_report = []
        base_r = first_row + b_idx * block_size
        sum_r = base_r + block_size - 1

        if blk["styles"]:
            for offset in range(block_size):
                for c in range(1, TOTAL_COL + 1):
                    ws.cell(base_r + offset, c)._style = copy(blk["styles"][offset][c - 1])

        # 1) záhlaví družstva + pořadí
        for c in range(1, TOTAL_COL + 1):
            ws.cell(base_r, c).value = blk["header_vals"][c - 1]
        # pořadí: číselné porovnání (bez převodu na text, který způsoboval posun o 1 kvůli desetinným chybám)
        rng_d = f"$D${first_row}:$D${last_row}"
        rng_t = f"${TOTAL_LETTER}${first_row}:${TOTAL_LETTER}${last_row}"
        ws.cell(base_r, 1).value = (
            f'=IF({TOTAL_LETTER}{sum_r}>0, 1+SUMPRODUCT(({rng_d}="{SUMMARY_LABEL}")*'
            f'(ROUND({rng_t},3)>ROUND({TOTAL_LETTER}{sum_r},3))), "")'
        )

        # 2) členové
        gis_warn_rows = []
        for m_offset in range(n_members):
            curr_r = base_r + 1 + m_offset
            mr = blk["member_rows"][m_offset]
            for c in range(1, max(META_COLS) + 1):
                ws.cell(curr_r, c).value = mr["vals"][c - 1]
            ws.cell(curr_r, 1).value = None

            m_name = mr["vals"][NAME_COL - 1]
            is_empty_slot = m_name is None or str(m_name).strip() == ""
            key = normalize_name_key(str(m_name or ""))
            ath = athletes.get(key) if key else None

            for a_idx, sc in enumerate(APP_START_COLS):
                tot_formula = f"={get_column_letter(sc)}{curr_r}+{get_column_letter(sc + 1)}{curr_r}-{get_column_letter(sc + 2)}{curr_r}"
                if not is_empty_slot and ath and a_idx in ath["apparatus"]:
                    info = ath["apparatus"][a_idx]
                    ws.cell(curr_r, sc).value = info["D"]
                    ws.cell(curr_r, sc + 1).value = info["E"]
                    ws.cell(curr_r, sc + 2).value = info["pen"]
                    if not info["ok"]:
                        for c_off in range(4):
                            ws.cell(curr_r, sc + c_off).fill = copy(RED_FILL)
                else:
                    # prázdné místo / bez známky (DNS) -> 0 kvůli LARGE()
                    ws.cell(curr_r, sc).value = 0
                    ws.cell(curr_r, sc + 1).value = 0
                    ws.cell(curr_r, sc + 2).value = 0
                ws.cell(curr_r, sc + 3).value = tot_formula

            ws.cell(curr_r, TOTAL_COL).value = total_formula(curr_r)
            style_score_cells(ws, curr_r)
            if not is_empty_slot:
                reasons, gis_found, gis_reason, entry = [], False, None, {}
                if ws.cell(curr_r, 2).value in (None, ""):
                    person, gis_reason, cands = gis_lookup(m_name, ws.cell(curr_r, 5).value, quiet_missing=empty_template)
                    if person:
                        meta = fill_person_meta([ws.cell(curr_r, c).value for c in META_COLS], person)
                        for c, v in zip(META_COLS, meta):
                            ws.cell(curr_r, c).value = v
                        gis_found = True
                    elif gis_reason:
                        gis_warn_rows.append((curr_r, gis_reason, cands))
                        if cands:
                            entry["gis"] = {"row": curr_r, "kandidati": cands}
                if not ath:
                    reasons.append("přihlášen v GIS, ale v Elevienu nemá výsledky")
                if mr.get("extra") or blk["is_extra_team"]:
                    reasons.append("není v přihláškách GIS" + (" (údaje doplněny z gymfed.cz)" if gis_found
                                                               else "" if gis_reason else " (chybí ev. č.)"))
                if ath and not all(i["ok"] for i in ath["apparatus"].values()):
                    reasons.append("D + E − pen nesedí se známkou")
                if gis_reason:
                    reasons.append(gis_reason)
                entry.update({"list": ws.title, "jmeno": str(m_name), "duvod": reasons,
                              "stav": "neprevedeno" if not ath else "zkontrolovat" if reasons else "ok"})
                blk_report.append(entry)
            if mr.get("extra"):
                for c in range(1, TOTAL_COL + 1):
                    if ws.cell(curr_r, c).fill.fill_type is None:
                        ws.cell(curr_r, c).fill = copy(FILL_NEW_IN_INPUT)

        # 3) souhrnný řádek
        for c in range(1, TOTAL_COL + 1):
            ws.cell(sum_r, c).value = None
        ws.cell(sum_r, NAME_COL).value = SUMMARY_LABEL
        m_first, m_last = base_r + 1, base_r + n_members
        for sc in APP_START_COLS:
            pen_let, tot_let = get_column_letter(sc + 2), get_column_letter(sc + 3)
            ws.cell(sum_r, sc + 2).value = parse_float(blk["summary_vals"][sc + 1]) or 0
            terms = "+".join(f"LARGE({tot_let}{m_first}:{tot_let}{m_last},{k})" for k in range(use_count, 0, -1))
            ws.cell(sum_r, sc + 3).value = f"={terms}-{pen_let}{sum_r}"
        ws.cell(sum_r, TOTAL_COL).value = total_formula(sum_r)
        style_score_cells(ws, sum_r)

        # 4) kontrola proti Elevienu
        src_team = blk.get("src_team")
        team_mismatch = False
        if src_team is None and blk["calc_team_total"] > 0:
            team_mismatch = True
        elif src_team is not None and src_team["final_score"] is not None:
            team_mismatch = not same(blk["calc_team_total"], src_team["final_score"])

        for r in blk_report:
            if team_mismatch and r["stav"] != "neprevedeno":
                r["stav"] = "zkontrolovat"
                r["duvod"].append(f"součet družstva '{blk['header_vals'][NAME_COL - 1]}' nesedí s Elevienem")
            r["duvod"] = "; ".join(r["duvod"])
        REPORT.extend(blk_report)

        if blk["is_extra_team"]:
            for offset in range(block_size):
                for c in range(1, TOTAL_COL + 1):
                    ws.cell(base_r + offset, c).fill = copy(RED_FILL)
        elif team_mismatch:
            for c in range(1, TOTAL_COL + 1):
                ws.cell(sum_r, c).fill = copy(RED_FILL)
        for r, reason, cands in gis_warn_rows:      # až po obarvení bloku, ať se varování nepřepíše
            mark_gis_cell(ws, r, reason, cands)

    if ws.max_column > TOTAL_COL:
        ws.delete_cols(TOTAL_COL + 1, ws.max_column - TOTAL_COL)
    set_clean_column_widths(ws)


# ==============================================================================
# JEDNOTLIVCI
# ==============================================================================

def parse_team_data(wb, mapping):
    """Údaje o závodnících z listů družstev v ŠABLONĚ (volat před úpravou listů)."""
    team_info = {}
    for cat, m in mapping.items():
        sheet = m["team"]
        if not sheet:
            continue
        ws = wb[sheet]
        team_info[cat] = {}
        for r in range(first_data_row(ws), ws.max_row + 1):
            name_val = ws.cell(row=r, column=NAME_COL).value
            rocnik_val = ws.cell(row=r, column=5).value
            if name_val and str(name_val).strip() != SUMMARY_LABEL and rocnik_val is not None:
                team_info[cat][get_name_key(name_val)] = {
                    "ev_c": ws.cell(row=r, column=2).value,
                    "c_oddilu": ws.cell(row=r, column=3).value,
                    "jmeno": str(name_val).strip(),
                    "rocnik": rocnik_val,
                    "oddil": ws.cell(row=r, column=6).value,
                    "trener": ws.cell(row=r, column=7).value,
                }
    return team_info


def detect_sheet_vault_mode(df):
    """Automaticky určí režim přeskoku (avg / best / first) podle známek v listu."""
    avg_count = best_count = first_count = 0
    for _, r in df.iterrows():
        if isna(r.get(COL_NAME)):
            continue
        fs = safe_float(r.get(COL_FINAL, 0))
        f1 = safe_float(r.get(COL_FINAL + ATTEMPT_SUFFIX.format(n=1), 0))
        f2 = safe_float(r.get(COL_FINAL + ATTEMPT_SUFFIX.format(n=2), 0))
        if fs == 0 or (f1 == 0 and f2 == 0):
            continue
        best, avg = max(f1, f2), (f1 + f2) / 2.0
        if abs(fs - avg) < 0.01 and abs(f1 - f2) > 0.01:
            avg_count += 1
        elif abs(fs - best) < 0.01 and abs(f1 - f2) > 0.01:
            best_count += 1
        elif abs(fs - f1) < 0.01 and abs(f1 - f2) > 0.01:
            first_count += 1
    if avg_count > best_count and avg_count > first_count:
        return "avg"
    if best_count > avg_count and best_count > first_count:
        return "best"
    if first_count > avg_count and first_count > best_count:
        return "first"
    return "best"


def read_aa_scores(xls, sheet):
    """Víceboj: name_key -> {'total', 'rank', 'apps': {klíč nářadí: výsledek}} (výsledek přeskoku ve
    víceboji rozhoduje, který skok se zapíše)."""
    out = {}
    if not sheet:
        return out
    df = xls.read(sheet)
    app_cols = {}
    for c in df.columns:
        cl = str(c).lower()
        if cl.endswith("final score") and cl != COL_FINAL.lower():
            for key, words in APPARATUS:
                if any(w in cl for w in words):
                    app_cols[key] = c
    for _, row in df.iterrows():
        name = row.get(COL_NAME)
        if isna(name):
            continue
        out[get_name_key(name)] = {
            "total": round(safe_float(row.get(COL_FINAL, 0)), 3),
            "rank": parse_float(row.get("Rank")),
            "dnf": is_dns_dnf(row.get(COL_FINAL)),
            "apps": {k: parse_float(row.get(c)) for k, c in app_cols.items()},
        }
    return out


def parse_input_results(xls, groups, vault_mode_setting="auto"):
    """Známky D, E, PEN a výsledek za nářadí + víceboj. Vrací (data, vault_modes)."""
    parsed, vault_modes = {}, {}

    for cat, group in groups.items():
        parsed[cat] = {}
        aa = read_aa_scores(xls, group.get("aa"))
        for app, sheet in group["apparatus"].items():
            df = xls.read(sheet)
            two_attempts = app == "vault" and has_attempt_cols(df)
            v_mode = vault_mode_setting
            if two_attempts:
                if vault_mode_setting == "auto" and not aa:
                    # bez víceboje: výsledek přeskoku = průměr (finále) nebo lepší/první skok
                    v_mode = detect_sheet_vault_mode(df)
                    if v_mode == "avg":
                        v_mode = "auto"      # pick_vault: průměr s dopočteným E
                vault_modes[cat] = v_mode if v_mode != "auto" else ("víceboj" if aa else "avg")
                print(f"Režim přeskoku pro {cat}: {vault_modes[cat].upper()}")

            for _, row in df.iterrows():
                name = row.get(COL_NAME)
                if isna(name):
                    continue
                n_key = get_name_key(name)
                if n_key not in parsed[cat]:
                    parsed[cat][n_key] = {"original_name": str(name).strip(), "notes": []}
                    for fld, col in (("country", COL_COUNTRY), ("club", COL_CLUB)):
                        v = row.get(col)
                        parsed[cat][n_key][fld] = None if isna(v) else str(v).strip()
                sum_final = safe_float(row.get(COL_FINAL, 0))
                if is_dns_dnf(row.get(COL_FINAL)):
                    parsed[cat][n_key]["notes"].append((app, f"{TEMPLATE_APP_LABELS[DISCIPLINE][APP_KEYS.index(app)]}: {str(row.get(COL_FINAL)).strip()}"))
                    continue
                note = None

                if two_attempts:
                    def g(col, n):
                        return safe_float(row.get(col + ATTEMPT_SUFFIX.format(n=n), 0))
                    f1, f2 = g(COL_FINAL, 1), g(COL_FINAL, 2)
                    if sum_final == 0 and f1 == 0 and f2 == 0:
                        continue
                    bonus = safe_float(row.get(COL_VAULT_BONUS, 0))
                    attempts = [(g(COL_D, n) + g(COL_STICK, n), g(COL_E, n), g(COL_P, n), g(COL_FINAL, n)) for n in (1, 2)]
                    aa_vault = aa.get(n_key, {}).get("apps", {}).get(app)
                    target = aa_vault if aa_vault is not None else sum_final
                    mode = "auto" if aa_vault is not None and vault_mode_setting == "auto" else v_mode
                    d_final, e_final, p_final, note = pick_vault(attempts, target, bonus, mode)
                    if aa_vault is not None:
                        sum_final = aa_vault     # do víceboje (a tedy do listiny) se počítá tento výsledek
                else:
                    d_final = safe_float(row.get(COL_D, 0)) + safe_float(row.get(COL_STICK, 0))
                    e_final = safe_float(row.get(COL_E, 0))
                    p_final = safe_float(row.get(COL_P, 0))

                parsed[cat][n_key][app] = {
                    "D": round(d_final, 3), "E": round(e_final, 3),
                    "PEN": round(p_final, 3), "SUM": round(sum_final, 3),
                }
                if note:
                    parsed[cat][n_key]["notes"].append((app, note))
                rank = parse_float(row.get("Rank"))
                parsed[cat][n_key].setdefault("app_rank", {})[app] = rank

        for n_key, a in aa.items():
            if n_key in parsed[cat]:
                parsed[cat][n_key]["TOTAL_SCORE"] = a["total"]
                parsed[cat][n_key]["aa_rank"] = a["rank"]
                if a["dnf"]:
                    parsed[cat][n_key]["notes"].insert(0, (None, "DNF"))

    return parsed, vault_modes


def process_individual_sheet(ws, cat_data, cat_team_data, empty_template=False):
    """Vyplní, zkontroluje, seřadí a obarví list jednotlivců jedné kategorie.
    empty_template: šablona bez přihlášek (mezinárodní závod) – závodníci se neobarvují jako „navíc“
    a pořadí se přebírá z Elevienu (včetně shod a DNF bez pořadí)."""
    first_row = first_data_row(ws)

    target_names = {}
    for row in range(first_row, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=NAME_COL).value
        if cell_val:
            target_names[get_name_key(cell_val)] = row

    matched_input_keys = set()
    rows_to_process = []

    def build_row_dict(meta, gymnast_results, in_input, in_team):
        row_dict = {"meta": meta, "in_input": in_input, "in_team": in_team, "app_mismatches": set(),
                    "rank": (gymnast_results or {}).get("aa_rank"),
                    "notes": [t for _, t in (gymnast_results or {}).get("notes", [])]}
        app_sums = []
        if gymnast_results:
            for app in APP_KEYS:
                if app in gymnast_results:
                    res = gymnast_results[app]
                    d_val, e_val, pen_val, sum_val = res["D"], res["E"], res["PEN"], res["SUM"]
                    row_dict[f"{app}_D"] = None if d_val == 0 else d_val
                    row_dict[f"{app}_E"] = None if e_val == 0 else e_val
                    row_dict[f"{app}_PEN"] = None if pen_val == 0 else pen_val
                    row_dict[f"{app}_SUM"] = None if sum_val == 0 else sum_val
                    if sum_val > 0:
                        if not res.get("only_final") and not same(sum_val, d_val + e_val - pen_val):
                            row_dict["app_mismatches"].add(app)
                        app_sums.append(sum_val)
                else:
                    for k in ("D", "E", "PEN", "SUM"):
                        row_dict[f"{app}_{k}"] = None
            imported_total = gymnast_results.get("TOTAL_SCORE", sum(app_sums) if app_sums else 0.0)
            row_dict["TOTAL"] = None if imported_total == 0 else round(imported_total, 3)
            calc_total = round(sum(app_sums), 3) if app_sums else 0.0
            row_dict["total_mismatch"] = bool(imported_total != 0 and not same(imported_total, calc_total))
        else:
            for app in APP_KEYS:
                for k in ("D", "E", "PEN", "SUM"):
                    row_dict[f"{app}_{k}"] = None
            row_dict["TOTAL"] = None
            row_dict["total_mismatch"] = False
        return row_dict

    # 1. předregistrovaní závodníci
    for n_key, row in target_names.items():
        meta = [ws.cell(row=row, column=c).value for c in META_COLS]
        if n_key in cat_data:
            matched_input_keys.add(n_key)
            rows_to_process.append(build_row_dict(meta, cat_data[n_key], True, True))
        else:
            rows_to_process.append(build_row_dict(meta, None, False, True))

    # 2. nespárovaní závodníci z výsledků
    for n_key in [k for k in cat_data if k not in matched_input_keys]:   # zachová pořadí z Elevienu
        res = cat_data[n_key]
        orig_name = res.get("original_name", " ".join(n_key))
        if n_key in cat_team_data:
            t = cat_team_data[n_key]
            meta, in_team = [t["ev_c"], t["c_oddilu"], t["jmeno"], t["rocnik"], t["oddil"], t["trener"]], True
        else:
            meta = [None, None, gis_name(orig_name), None, res.get("club") or res.get("country"), None]
            in_team = empty_template
        rows_to_process.append(build_row_dict(meta, res, True, in_team))

    if empty_template:
        rows_to_process.sort(key=lambda rd: (rd["rank"] is None, rd["rank"] or 0,
                                             -(rd["TOTAL"] or 0), str(rd["meta"][2])))
    else:
        rows_to_process.sort(key=lambda rd: rd["TOTAL"] if rd["TOTAL"] is not None else -1.0, reverse=True)

    # vyčištění listu
    max_r = max(ws.max_row, len(rows_to_process) + first_row - 1)
    for r in range(first_row, max_r + 1):
        for c in range(1, TOTAL_COL + 4):
            cell = ws.cell(row=r, column=c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
    if ws.max_column > TOTAL_COL:
        ws.delete_cols(TOTAL_COL + 1, ws.max_column - TOTAL_COL)

    last_data_row = first_row - 1 + len(rows_to_process)

    for idx, rd in enumerate(rows_to_process, start=first_row):
        reasons, gis_extra = [], None
        if rd["meta"][0] in (None, ""):
            person, gis_reason, cands = gis_lookup(rd["meta"][2], rd["meta"][3], quiet_missing=empty_template)
            if person:
                fill_person_meta(rd["meta"], person)
                rd["gis_found"] = True
            elif gis_reason:
                rd["gis_warn"] = (gis_reason, cands)
                gis_extra = {"row": idx, "kandidati": cands} if cands else None
        if not rd["in_input"]:
            stav, reasons = "neprevedeno", ["přihlášen v GIS, ale v Elevienu nemá výsledky"]
        else:
            if not rd["in_team"] and not empty_template:
                reasons.append("není v přihláškách GIS" + (" (údaje doplněny z gymfed.cz)" if rd.get("gis_found")
                                                           else "" if rd.get("gis_warn") else " (chybí ev. č.)"))
            if rd["app_mismatches"]:
                reasons.append("D + E − pen nesedí se známkou: " + ", ".join(sorted(rd["app_mismatches"])))
            if rd.get("total_mismatch"):
                reasons.append("celkem nesedí se součtem nářadí")
            if not rd["in_team"] and str(rd["meta"][2]) in {gis_name(n) for n in NAMES_TO_CHECK}:
                reasons.append("víceslovné jméno – zkontrolujte pořadí příjmení a jména")
        if rd.get("gis_warn"):
            reasons.append(rd["gis_warn"][0])
        if rd["in_input"]:
            stav = "zkontrolovat" if reasons else "ok"
        entry = {"list": ws.title, "jmeno": str(rd["meta"][2] or ""), "stav": stav, "duvod": "; ".join(reasons)}
        if gis_extra:
            entry["gis"] = gis_extra
        REPORT.append(entry)

    any_notes = any(rd["notes"] for rd in rows_to_process)
    if any_notes:
        ws.cell(row=first_row - 1, column=TOTAL_COL + 1, value=NOTE_LABEL)._style = copy(
            ws.cell(row=first_row - 1, column=TOTAL_COL)._style)
        ws.column_dimensions[get_column_letter(TOTAL_COL + 1)].width = 60

    for idx, rd in enumerate(rows_to_process, start=first_row):
        if empty_template:
            ws.cell(row=idx, column=1, value=int(rd["rank"]) if rd["rank"] is not None else None)
        else:
            ws.cell(row=idx, column=1, value=(
                f'=IF({TOTAL_LETTER}{idx}>0, RANK({TOTAL_LETTER}{idx}, ${TOTAL_LETTER}${first_row}:${TOTAL_LETTER}${last_data_row}), "")'))
        if rd["notes"]:
            ws.cell(row=idx, column=TOTAL_COL + 1, value="; ".join(rd["notes"]))
        for col, val in zip(META_COLS, rd["meta"]):
            ws.cell(row=idx, column=col, value=val)

        for app, cols in APPARATUS_COLUMNS.items():
            ws.cell(row=idx, column=cols["D"], value=rd[f"{app}_D"])
            ws.cell(row=idx, column=cols["E"], value=rd[f"{app}_E"])
            ws.cell(row=idx, column=cols["PEN"], value=rd[f"{app}_PEN"])
            ws.cell(row=idx, column=cols["SUM"], value=rd[f"{app}_SUM"])
            if app in rd["app_mismatches"]:
                ws.cell(row=idx, column=cols["SUM"]).fill = FILL_MISMATCH

        ws.cell(row=idx, column=TOTAL_COL, value=rd["TOTAL"])
        if rd.get("total_mismatch"):
            ws.cell(row=idx, column=TOTAL_COL).fill = FILL_MISMATCH

        if not rd["in_input"]:
            for col in range(1, TOTAL_COL + 1):
                ws.cell(row=idx, column=col).fill = FILL_MISSING_IN_INPUT
        elif not rd["in_team"]:
            for col in range(1, TOTAL_COL + 1):
                ws.cell(row=idx, column=col).fill = FILL_NEW_IN_INPUT
        if rd.get("gis_warn"):
            mark_gis_cell(ws, idx, *rd["gis_warn"])

        for cols in APPARATUS_COLUMNS.values():
            for key, fmt, font in (("D", "0.0;;;", REGULAR_FONT), ("E", "0.000;;;", REGULAR_FONT),
                                   ("PEN", "0.0;;;", REGULAR_FONT), ("SUM", "0.000;;;", BOLD_FONT)):
                c = ws.cell(row=idx, column=cols[key])
                c.font, c.number_format = font, fmt
        ws.cell(row=idx, column=TOTAL_COL).font = BOLD_FONT
        ws.cell(row=idx, column=TOTAL_COL).number_format = "0.000;;;"


# ==============================================================================
# MAIN
# ==============================================================================

def read_sheet_titles(path):
    """Nadpisy listů (buňka A1) – obsahují celý název kategorie, i když je název listu zkrácený."""
    titles = {}
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True):
                if row and row[0] is not None:
                    titles[ws.title] = re.sub(r"\s+", " ", str(row[0])).strip()
        wb.close()
    except Exception:
        pass
    return titles


def is_final_label(label):
    toks = _tokens(label or "")
    return "semi" not in toks and any(t.startswith("final") for t in toks)


def sheet_has_scores(xls, sh):
    """True, pokud je v listu exportu aspoň jedna známka (prázdné listy, např. družstva u párové
    soutěže, se přeskočí – jinak by kazily rozpoznání názvů kategorií)."""
    df = xls.read(sh)
    cols = {str(c).strip(): c for c in df.columns}
    c = find_col(cols, COL_FINAL)
    return c is not None and any(parse_float(r.get(c)) is not None for _, r in df.iterrows())


def group_has_data(xls, group):
    """True, pokud má kategorie v exportu aspoň jednu známku."""
    sheets = list(group["apparatus"].values()) + [x for x in (group["aa"], group["team"]) if x]
    return any(sheet_has_scores(xls, sh) for sh in sheets)


def sheet_has_entries(ws):
    """True, pokud jsou v listu šablony přihlášení závodníci nebo družstva."""
    fr = first_data_row(ws)
    return any(ws.cell(r, NAME_COL).value not in (None, "") for r in range(fr, ws.max_row + 1))


# ---- páry (Mixed Pairs: jedna žena + jeden muž, vlastní listina družstev v Elevienu) ----------

def pair_column_app(col_name):
    """'Member Uneven Bars final score' -> ('WAG', 'bars'); jinak None."""
    c = str(col_name).lower()
    if not (c.startswith("member ") and c.endswith("final score")):
        return None
    if "(w)" in c or "uneven" in c or "beam" in c:
        disc = "WAG"
    elif "(m)" in c or any(w in c for w in ("pommel", "rings", "parallel", "horizontal", "high bar")):
        disc = "MAG"
    else:
        return None
    for key, words in APPARATUS_BY_DISCIPLINE[disc]:
        if any(w in c for w in words):
            return disc, key
    return None


def is_pair_list(xls, sheet, title):
    if input_sheet_discipline(title) is not None:
        return False
    df = xls.read(sheet, nrows=1)
    discs = {x[0] for x in (pair_column_app(c) for c in df.columns) if x}
    return TEAM_COL_MEMBER in [str(c).strip() for c in df.columns] and discs == {"MAG", "WAG"}


def load_pair_list(xls, sheet):
    """Páry s pořadím, součtem a výslednými známkami členů po nářadích."""
    df = xls.read(sheet)
    cols = {str(c).strip(): c for c in df.columns}
    c_team, c_member = find_col(cols, TEAM_COL_TEAM), find_col(cols, TEAM_COL_MEMBER)
    c_final, c_rank = find_col(cols, TEAM_COL_FINAL), find_col(cols, TEAM_COL_RANK)
    app_cols = {c: pair_column_app(c) for c in df.columns if pair_column_app(c)}
    pairs, cur = [], None
    for _, row in df.iterrows():
        t = row.get(c_team)
        if not isna(t) and str(t).strip():
            cur = {"rank": parse_float(row.get(c_rank)), "name": str(t).strip(),
                   "total": parse_float(row.get(c_final)), "members": []}
            pairs.append(cur)
        elif cur is not None and not isna(row.get(c_member)):
            sc = {da: parse_float(row.get(c)) for c, da in app_cols.items() if parse_float(row.get(c)) is not None}
            cur["members"].append({"name": re.sub(r"\s+", " ", str(row.get(c_member))).strip(), "scores": sc})
    return pairs


def pair_member_country(pair_name, member_name):
    """'Vlková (CZE) & Kuebler (USA)' + 'Nicolas Kuebler' -> 'USA'."""
    m_toks = set(_tokens(member_name))
    for part in pair_name.split("&"):
        mm = re.match(r"\s*(.+?)\s*\((\w+)\)\s*$", part)
        if mm and set(_tokens(mm.group(1))) <= m_toks:
            return mm.group(2)
    return None


def build_pair_sheet_data(pairs, disc, ind_data=None):
    """cat_data pro list jednotlivců jedné disciplíny a jednoho kola párové soutěže.
    Pořadí = pořadí páru, v poznámce pár a jeho součet. D/E se doplní z ind_data (jednotlivé
    nářadí z Elevienu), jinak jen výsledné známky."""
    out, missing_de = {}, 0
    for p in pairs:
        if p["rank"] is None:
            continue            # pár v tomto kole nestartoval
        for m in p["members"]:
            apps = {k: v for (d, k), v in m["scores"].items() if d == disc}
            if not apps:
                continue
            key = get_name_key(m["name"])
            src = (ind_data or {}).get(key, {})
            rec = {"original_name": m["name"], "country": pair_member_country(p["name"], m["name"]),
                   "club": src.get("club"), "aa_rank": p["rank"],
                   "notes": [(None, f"pár {p['name']}: {p['total']:.3f}")]}
            for app, val in apps.items():
                if app in src and same(src[app]["SUM"], val):
                    rec[app] = src[app]
                    rec["notes"] += [(a, t) for a, t in src.get("notes", []) if a == app]
                else:
                    rec[app] = {"D": 0.0, "E": 0.0, "PEN": 0.0, "SUM": round(val, 3), "only_final": True}
                    missing_de += 1
            rec["TOTAL_SCORE"] = round(sum(v["SUM"] for k, v in rec.items() if k in APP_KEYS), 3)
            out[key] = rec
    return out, missing_de


# ---- hlavní zpracování ---------------------------------------------------------------------

def process_discipline(xls, titles, wb, in_sheets, tpl_sheets, pair_lists, vault_mode, team_count,
                       category_regex, team_keyword):
    groups = group_input_sheets([sh for sh in in_sheets if sheet_has_scores(xls, sh)], category_regex, titles)
    groups = {c: g for c, g in groups.items() if group_has_data(xls, g)}
    print("Nalezené kategorie ve vstupu: " + (", ".join(groups) or "—"))
    data, vault_modes = parse_input_results(xls, groups, vault_mode) if groups else ({}, {})

    # listy šablony: finále na jednom nářadí / páry / ostatní
    final_sheets = {sn: final_apparatus_of(sn, DISCIPLINE) for sn in tpl_sheets}
    final_sheets = {sn: a for sn, a in final_sheets.items() if a}
    regular = [sn for sn in tpl_sheets if sn not in final_sheets]

    pair_sheets = {}
    if pair_lists:
        toks = {pl: _tokens(titles.get(pl) or pl) for pl in pair_lists}
        common = 0
        if len(pair_lists) > 1:
            while all(len(t) > common for t in toks.values()) and len({t[common] for t in toks.values()}) == 1:
                common += 1
        rounds = {pl: t[common:] for pl, t in toks.items()}
        order = sorted(pair_lists, key=lambda pl: -len(rounds[pl]))
        for sn in list(regular):
            if is_team_template_sheet(wb[sn], team_keyword):
                continue
            st = _tokens(sn)
            hit = next((pl for pl in order if rounds[pl] and _contains_tokens(st, rounds[pl])), None)
            if hit:
                pair_sheets[sn] = (hit, rounds[hit])
                regular.remove(sn)

    main_groups = [c for c in groups if not is_final_label(c)]
    final_groups = [c for c in groups if is_final_label(c)]

    mapping = find_template_sheets(wb, main_groups, team_keyword, sheets=regular) if main_groups else {}
    for cat, m in mapping.items():
        print(f"  {cat}: jednotlivci -> {m['ind'] or '— (nenalezeno)'}, družstva -> {m['team'] or '— (nenalezeno)'}")

    team_data = parse_team_data(wb, mapping)   # ze šablony, DŘÍVE než se listy družstev přepíšou

    for cat, m in mapping.items():
        if not m["ind"]:
            if not m["team"]:
                for v in data.get(cat, {}).values():
                    REPORT.append({"list": cat, "jmeno": gis_name(v.get("original_name", "")), "stav": "neprevedeno",
                                   "duvod": f"kategorie '{cat}' nemá v šabloně GIS list"})
            continue
        cat_data = data.get(cat, {})
        ind_ws = wb[m["ind"]]
        empty = not sheet_has_entries(ind_ws) and not (m["team"] and sheet_has_entries(wb[m["team"]]))
        if m["team"] and groups[cat]["team"] and not empty:
            # Jsou v listu jednotlivců přihlášení i členové družstev? Pokud ne (samostatná
            # soutěž jednotlivců, nebo jen závod družstev), patří sem jen závodníci mimo družstva.
            team_keys = set(team_data.get(cat, {}))
            team_keys |= {get_name_key(mem["name"])
                          for t in load_source_teams(xls, groups[cat]["team"]) for mem in t["members"]}
            fr = first_data_row(ind_ws)
            ind_keys = {get_name_key(ind_ws.cell(r, NAME_COL).value)
                        for r in range(fr, ind_ws.max_row + 1) if ind_ws.cell(r, NAME_COL).value}
            if not (ind_keys & team_keys):
                cat_data = {k: v for k, v in cat_data.items() if k not in team_keys}
                print(f"  {cat}: list jednotlivců neobsahuje členy družstev -> vyplňuji jen závodníky "
                      f"mimo družstva ({len(cat_data)})")
        if empty:
            print(f"  {m['ind']}: šablona bez přihlášek – všichni závodníci z Elevienu, pořadí z Elevienu")
        process_individual_sheet(ind_ws, cat_data, team_data.get(cat, {}), empty_template=empty)

    for cat, m in mapping.items():
        group = groups[cat]
        if not (m["team"] and group["team"]):
            continue
        athletes = load_category_scores(xls, group, vault_modes.get(cat, "best"))
        source_teams = load_source_teams(xls, group["team"])
        n = team_count or detect_team_count(xls, group["team"])
        print(f"  {cat}: v družstvu se počítá {n} nejlepších známek na nářadí")
        process_team_sheet(wb[m["team"]], athletes, source_teams, n, meta_by_key=data.get(cat, {}))

    # finále na jednotlivých nářadích
    for sn, app in final_sheets.items():
        if len(final_groups) == 1:
            fg = final_groups[0]
        else:
            st = set(_tokens(sn))
            cands = [c for c in final_groups if set(_tokens(c)) - {"finals", "final", "finale"} <= st]
            fg = cands[0] if len(cands) == 1 else None
        if fg is None:
            print(f"  ! {sn}: nenašel jsem odpovídající finále v Elevienu ({', '.join(final_groups) or 'žádné'}) – přeskakuji")
            continue
        fdata = {}
        for k, v in data.get(fg, {}).items():
            if app not in v or not v[app]["SUM"]:
                continue                      # rezervy bez známky
            fdata[k] = {"original_name": v["original_name"], "club": v.get("club"), "country": v.get("country"),
                        app: v[app], "TOTAL_SCORE": v[app]["SUM"],
                        "aa_rank": v.get("app_rank", {}).get(app),
                        "notes": [(a, t) for a, t in v.get("notes", []) if a == app]}
        print(f"  {sn}: finále {app} z '{fg}' ({len(fdata)} finalistů)")
        process_individual_sheet(wb[sn], fdata, {}, empty_template=not sheet_has_entries(wb[sn]))

    # páry
    for sn, (pl, rnd) in pair_sheets.items():
        pairs = load_pair_list(xls, pl)
        ind = {}
        for c in groups:                       # jednotlivé nářadí téhož kola (pokud je Elevien exportuje)
            ct = _tokens(c)
            if groups[c]["apparatus"] and _contains_tokens(ct, rnd) and ("semi" in rnd or "semi" not in ct):
                ind.update(data.get(c, {}))
        pdata, missing = build_pair_sheet_data(pairs, DISCIPLINE, ind)
        print(f"  {sn}: páry z '{titles.get(pl) or pl}' ({len(pdata)} závodníků)"
              + (f" – {missing} známek bez D/E (v Elevienu nejsou výsledky jednotlivců)" if missing else ""))
        process_individual_sheet(wb[sn], pdata, {}, empty_template=not sheet_has_entries(wb[sn]))

    unused = [sn for sn in regular if not any(sn in (m["ind"], m["team"]) for m in mapping.values())]
    for sn in unused:
        print(f"  ! list šablony '{sn}' zůstal nevyplněný")


def process_excel(input_path, target_path, output_path, vault_mode="auto",
                  team_count=None, category_regex=r"U\d+", team_keyword="druzstv", gis=True):
    xls = ExcelBook(input_path)
    GIS["enabled"], GIS["offline"], GIS["skipped"] = gis, None, 0
    titles = read_sheet_titles(input_path)
    wb = openpyxl.load_workbook(target_path)
    REPORT.clear()

    in_by_disc, other = {"MAG": [], "WAG": []}, []
    for sh in xls.sheet_names:
        d = input_sheet_discipline(titles.get(sh) or sh)
        (in_by_disc[d] if d else other).append(sh)
    pair_lists = [sh for sh in other if is_pair_list(xls, sh, titles.get(sh) or sh)]
    if not in_by_disc["MAG"] and not in_by_disc["WAG"]:
        in_by_disc["MAG"] = [sh for sh in other if sh not in pair_lists]     # starší export bez MAG/WAG

    tpl_by_disc = {"MAG": [], "WAG": []}
    for sn in wb.sheetnames:
        d = template_sheet_discipline(wb[sn])
        if d:
            tpl_by_disc[d].append(sn)
    if not any(in_by_disc.values()) and not pair_lists:
        raise SystemExit("Ve vstupním souboru se nepodařilo najít žádné listy s výsledky.")

    for disc in ("MAG", "WAG"):
        if not tpl_by_disc[disc]:
            continue
        if not in_by_disc[disc] and not pair_lists:
            print(f"== {disc}: v exportu nejsou žádné výsledky – listy {', '.join(tpl_by_disc[disc])} nechávám")
            continue
        set_discipline(disc)
        print(f"== {disc} ({'muži' if disc == 'MAG' else 'ženy'}) ==")
        process_discipline(xls, titles, wb, in_by_disc[disc], tpl_by_disc[disc], pair_lists,
                           vault_mode, team_count, category_regex, team_keyword)
    set_discipline("MAG")

    check = sorted({gis_name(n) for n in NAMES_TO_CHECK})
    if check:
        print("Zkontrolujte pořadí příjmení a jména (víceslovná jména, GIS páruje i podle jména): "
              + ", ".join(check))
    NAMES_TO_CHECK.clear()
    wb.save(output_path)
    n = Counter(r["stav"] for r in REPORT)
    print(f"Souhrn: {n['ok']} bez problému, {n['neprevedeno']} nepřevedeno, {n['zkontrolovat']} ke kontrole")
    for r in REPORT:
        if r["stav"] != "ok":
            print(f"  {'✗' if r['stav'] == 'neprevedeno' else '?'} {r['list']}: {r['jmeno']} – {r['duvod']}")
    print(f"Hotovo! Výsledný soubor uložen do: {output_path}")
    return list(REPORT)


def main():
    parser = argparse.ArgumentParser(description="Převod, kontrola, vyčištění a seřazení gymnastických výsledků z exportu do výsledkové listiny.")
    parser.add_argument("-i", "--input", required=True, help="Vstupní soubor s výsledky (.xlsx)")
    parser.add_argument("-t", "--target", required=True, help="Cílová šablona výsledkové listiny (.xlsx)")
    parser.add_argument("-o", "--output", default="vysledky_vyplneno.xlsx", help="Cesta pro uložení výstupu")
    parser.add_argument("-v", "--vault", choices=["auto", "best", "first", "avg"], default="auto", help="Režim výpočtu přeskoku")
    parser.add_argument("-n", "--team-count", type=int, default=None, help="Počet bodovaných známek na nářadí v družstvu (výchozí: z Elevienu)")
    parser.add_argument("-c", "--category-regex", default=r"U\d+", help=r"Regulární výraz pro kategorii v názvech listů (výchozí U\d+)")
    parser.add_argument("--team-keyword", default="druzstv", help="Část názvu listu družstev v šabloně (výchozí 'druzstv')")
    parser.add_argument("--bez-gis", action="store_true", help="Nedohledávat chybějící ev. č. na gymfed.cz")
    args = parser.parse_args()

    process_excel(args.input, args.target, args.output, vault_mode=args.vault,
                  team_count=args.team_count, category_regex=args.category_regex, team_keyword=args.team_keyword,
                  gis=not args.bez_gis)


if __name__ == "__main__":
    main()
