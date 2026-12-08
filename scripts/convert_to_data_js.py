"""
Builds data.js for the Furman Softball analytics site from the stats spreadsheet.

Where the spreadsheet comes from:
  - If the EXCEL_URL environment variable is set, the script downloads that Excel workbook
    from OneDrive/SharePoint (share link must be "Anyone with the link can view").
  - If the SHEET_ID environment variable is set, the script downloads that Google Sheet
    (it must be shared as "Anyone with the link can view"). This is what the GitHub
    Action does every 15 minutes, so the coaches only ever edit the Google Sheet.
  - Otherwise it reads game_goals.xlsx sitting next to this script (handy for testing
    on your own computer: python scripts/convert_to_data_js.py).

Each season lives on its own tabs ("2026 Week 1", "2027 Week 1", …) in the same workbook,
so the file and its link never change. Tabs named just "Week N" take the year from cell A1.
New opponents' logos can be added on the workbook's "Logos" tab.

data.js is only rewritten when the stats actually change, so the site's
"Last updated" time reflects the last real edit.
"""

import base64
import io
import json
import os
import re
import sys
import urllib.parse
import urllib.error
import urllib.request
from datetime import datetime, timezone

import pandas as pd

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
SITE_DIR    = os.path.dirname(SCRIPT_DIR)
LOCAL_FILE  = os.path.join(SCRIPT_DIR, "game_goals.xlsx")
OUTPUT_FILE = os.path.join(SITE_DIR, "data.js")

# ESPN logo IDs for schools we already know. New opponents are looked up automatically
# on ESPN; the workbook's "Logos" tab overrides both. With no match, the site shows
# the school's first letter instead.
LOGO_IDS = {
    "App State":           "2026",
    "Bowling Green":       "189",
    "Bucknell":            "2083",
    "Charleston Southern": "2127",
    "Chattanooga":         "236",
    "Clemson":             "228",
    "ETSU":                "2193",
    "Gardner Webb":        "2241",
    "George Mason":        "2244",
    "Georgia Tech":        "59",
    "Kennesaw State":      "338",
    "Lipscomb":            "288",
    "Mercer":              "2382",
    "Nicholls":            "2447",
    "Omaha":               "2437",
    "Presbyterian":        "2506",
    "Queens":              "2511",
    "Samford":             "2535",
    "Seton Hall":          "2550",
    "Tarleton St":         "2627",
    "Troy":                "2653",
    "UNCG":                "2430",
    "Upstate":             "2908",
    "West Georgia":        "2698",
    "Western":             "2717",
    "Winthrop":            "2737",
    "Wofford":             "2747",
    "Youngstown St":       "2754",
}

# row numbers for every stat (0-based) — same layout on every "Week N" tab
ROWS = {
    "opponent":           1,   # opponent name + score e.g. "Tarleton St (5-17)"
    "quality_pa":         3,
    "leadoff_ob":         4,
    "two_strike":         5,
    "risp":               6,
    "furman_big_innings": 7,
    "score_first":        8,
    "furman_extra_60s":   9,
    "furman_runs_60s":    10,
    "furman_babip":       11,
    "furman_sb":          12,
    "leadoff_outs":       14,
    "innings_123":        15,
    "opp_sb":             16,
    "opp_extra_60s":      17,
    "opp_big_innings":    18,
    "opp_babip":          19,
    "opp_runs_60s":       20,
    "first_pitch_strike": 22,
    "strike_pct":         23,
}

SECTION_HEADERS = {"offensive results", "defensive results", "pitching results", "team results"}


# ── Getting the workbook ──────────────────────────────────────────────────────
def _with_download_flag(url):
    """OneDrive/SharePoint share links download the file itself when ?download=1 is added."""
    parts = urllib.parse.urlsplit(url)
    query = urllib.parse.parse_qsl(parts.query, keep_blank_values=True)
    query = [(k, v) for k, v in query if k != "download"] + [("download", "1")]
    return urllib.parse.urlunsplit(parts._replace(query=urllib.parse.urlencode(query)))


def _fetch(url):
    """Returns (bytes, final_url, status, content_type). Never raises for HTTP errors."""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 furman-softball-site"})
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            return resp.read(), resp.geturl(), resp.status, resp.headers.get("Content-Type", "")
    except urllib.error.HTTPError as e:
        return e.read() or b"", e.geturl() or url, e.code, e.headers.get("Content-Type", "") if e.headers else ""
    except Exception as e:
        return b"", url, f"failed ({e.__class__.__name__})", ""


def _share_token(url):
    """Encodes a sharing link the way Microsoft's 'shares' API expects (u!<base64url>)."""
    b64 = base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")
    return "u!" + b64


def _download_attempts(share_url):
    """Different ways Microsoft lets you download from an 'Anyone with the link' share link."""
    yield "share link + download=1", _with_download_flag(share_url)

    # follow the short link / sharing page to its real address, then ask for the download there
    _, final_url, _, _ = _fetch(share_url)
    if final_url and final_url != share_url:
        yield "redirected link + download=1", _with_download_flag(final_url)

    # SharePoint / OneDrive for work or school: the built-in download page
    host = urllib.parse.urlsplit(final_url or share_url)
    if "sharepoint.com" in host.netloc:
        m = re.search(r"/:x:/[a-z]/(?:personal|sites|teams)/([^/]+)/([^/?]+)", share_url) or \
            re.search(r"/:x:/[a-z]/(?:personal|sites|teams)/([^/]+)/([^/?]+)", final_url)
        if m:
            site_type = "personal" if "/personal/" in (share_url + final_url) else ("teams" if "/teams/" in share_url else "sites")
            yield "SharePoint download page", (f"https://{host.netloc}/{site_type}/{m.group(1)}"
                                                f"/_layouts/15/download.aspx?share={m.group(2)}")

    # personal OneDrive (1drv.ms / onedrive.live.com): Microsoft's public 'shares' API
    yield "OneDrive shares API", f"https://api.onedrive.com/v1.0/shares/{_share_token(share_url)}/root/content"


def load_excel_online(share_url):
    """Downloads an Excel workbook from a OneDrive / SharePoint 'Anyone with the link' share link."""
    host = urllib.parse.urlsplit(share_url).netloc or "(not a web address)"
    print(f"Downloading Excel workbook from {host}…")
    if not share_url.lower().startswith("http"):
        sys.exit("Error: EXCEL_URL doesn't look like a link. Paste the whole link, starting with https://")

    report = []
    for label, url in _download_attempts(share_url):
        content, final_url, status, ctype = _fetch(url)
        if content.startswith(b"PK"):          # a real .xlsx file is a zip, which starts with "PK"
            print(f"  ✓ got the workbook ({label})")
            return pd.read_excel(io.BytesIO(content), sheet_name=None, header=None)
        landed = urllib.parse.urlsplit(final_url).netloc
        kind = "a sign-in page" if "login." in landed or "signin" in final_url.lower() else (ctype.split(";")[0] or "nothing")
        report.append(f"  ✗ {label}: HTTP {status}, got {kind} from {landed}")

    print("\n".join(report))
    signin = any("sign-in" in r for r in report)
    sys.exit("Error: couldn't download the workbook from OneDrive/SharePoint.\n" +
             ("Microsoft asked for a sign-in, so the link isn't public. Set the link to 'Anyone with the link "
              "can view'. If that option is greyed out, Furman's settings block it; use a personal OneDrive "
              "or Google Sheets instead." if signin else
              "Check the link opens in a private/incognito window without signing in, then send the lines "
              "above to whoever set this up."))


def load_workbook():
    excel_url = os.environ.get("EXCEL_URL", "").strip()
    if excel_url:
        return load_excel_online(excel_url)

    sheet_id = os.environ.get("SHEET_ID", "").strip()
    if sheet_id:
        url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
        print("Downloading Google Sheet…")
        req = urllib.request.Request(url, headers={"User-Agent": "furman-softball-site"})
        with urllib.request.urlopen(req, timeout=60) as resp:
            content = resp.read()
        # a real xlsx file is a zip, which always starts with "PK"
        if not content.startswith(b"PK"):
            sys.exit("Error: Google didn't return a spreadsheet. Check that the sheet is shared as "
                     "'Anyone with the link can view' and that SHEET_ID is correct.")
        return pd.read_excel(io.BytesIO(content), sheet_name=None, header=None)

    if not os.path.exists(LOCAL_FILE):
        sys.exit(f"Error: no SHEET_ID set and could not find {LOCAL_FILE}")
    print(f"Reading local file {os.path.basename(LOCAL_FILE)}…")
    return pd.read_excel(LOCAL_FILE, sheet_name=None, header=None)


# ── Value parsers (forgiving of typos like "20%(2/10)" or "40% (4/10") ────────
def _to_float(v):
    try:
        return float(v)
    except (ValueError, TypeError):
        return None


def parse_pct(v):
    """'42.3% (11/26)' -> 42.3.  A bare number (0.423 or 42.3) also works."""
    if v is None:
        return None
    s = str(v).strip()
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*%", s)
    if m:
        return float(m.group(1))
    f = _to_float(s)
    if f is None:
        return None
    return round(f * 100, 1) if f <= 1.0 else round(f, 1)


def parse_dec(v):
    """Pitching %: stored as 0.41 in the sheet. Also accepts '41%' or 41."""
    if v is None:
        return None
    s = str(v).strip()
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*%", s)
    if m:
        return round(float(m.group(1)), 1)
    f = _to_float(s)
    if f is None:
        return None
    return round(f * 100, 1) if f <= 1.5 else round(f, 1)


def parse_babip(v):
    f = _to_float(v)
    return f"{f:.3f}" if f is not None and f > 0 else None


def parse_yes_no(v):
    if v is None:
        return None
    s = str(v).strip().lower()
    if s in ("yes", "y", "true", "1"):
        return "yes"
    if s in ("no", "n", "false", "0"):
        return "no"
    return None


def cell(df, row, col):
    if row >= len(df) or col >= len(df.columns):
        return None
    v = df.iloc[row, col]
    if pd.isna(v):
        return None
    if isinstance(v, str) and not v.strip():
        return None
    return v


def as_str(v):
    return str(v).strip() if v is not None else None


def as_int(v):
    f = _to_float(v)
    return int(f) if f is not None else None


# ── Conversion ────────────────────────────────────────────────────────────────
WEEK_TAB = re.compile(r"^\s*(?:(20\d{2})\s+)?week\s*(\d+)\s*$", re.IGNORECASE)


def title_year(df):
    """Year from the title cell (e.g. 'Furman Softball 2026'), used for tabs named just 'Week N'."""
    m = re.search(r"(20\d{2})", as_str(cell(df, 0, 0)) or "")
    return m.group(1) if m else None


def load_logo_ids(xl):
    """Built-in logo list, plus anything the coaches add on the 'Logos' tab (the tab wins)."""
    ids = dict(LOGO_IDS)
    for name, df in xl.items():
        if name.strip().lower() != "logos":
            continue
        for r in range(1, len(df)):
            school, logo = as_str(cell(df, r, 0)), cell(df, r, 1)
            logo_num = as_int(logo)
            if school and logo_num is not None:
                ids[school] = str(logo_num)
    return ids


# ── Automatic logo lookup for new opponents ───────────────────────────────────
# ESPN uses one team ID per school across all sports, and its college basketball
# directory lists every Division I school, so it works for softball opponents too.
ESPN_TEAM_LISTS = [
    "https://site.api.espn.com/apis/site/v2/sports/basketball/mens-college-basketball/teams?limit=1000",
    "https://site.api.espn.com/apis/site/v2/sports/basketball/womens-college-basketball/teams?limit=1000",
]


def normalize_school(name):
    """'Gardner-Webb' / 'Gardner Webb' / 'gardner webb' all become 'gardner webb'; 'St.' becomes 'state'."""
    s = str(name).lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    words = ["state" if w == "st" else w for w in s.split()]
    return " ".join(words)


def _find_teams(obj, found):
    """Collects every team object in ESPN's JSON, wherever it's nested."""
    if isinstance(obj, dict):
        if "id" in obj and "displayName" in obj and ("location" in obj or "shortDisplayName" in obj):
            found.append(obj)
        for v in obj.values():
            _find_teams(v, found)
    elif isinstance(obj, list):
        for v in obj:
            _find_teams(v, found)


def fetch_espn_teams():
    for url in ESPN_TEAM_LISTS:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 furman-softball-site"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            teams = []
            _find_teams(data, teams)
            if teams:
                return teams
        except Exception as e:  # lookup is a nice-to-have; never let it break the update
            print(f"  (couldn't reach ESPN's team list: {e})")
    return []


def build_name_index(teams):
    """Maps every way ESPN names a school to its team ID(s)."""
    index = {}
    for t in teams:
        tid = str(t.get("id"))
        location, nick = t.get("location") or "", t.get("name") or ""
        names = {location, t.get("nickname"), t.get("shortDisplayName"), t.get("displayName"),
                 t.get("abbreviation"), f"{location} {nick}"}
        for n in names:
            if n:
                index.setdefault(normalize_school(n), set()).add(tid)
    return index


def auto_logo_ids(schools, known):
    """Finds ESPN IDs for schools that have no logo yet. Only uses an unambiguous match."""
    missing = sorted({s for s in schools if s not in known})
    if not missing:
        return {}
    print(f"Looking up logos for new opponents: {', '.join(missing)}")
    teams = fetch_espn_teams()
    if not teams:
        print("  Skipped — those schools will show their first letter until the next run.")
        return {}
    index = build_name_index(teams)
    found = {}
    for school in missing:
        ids = index.get(normalize_school(school), set())
        if len(ids) == 1:
            found[school] = next(iter(ids))
            print(f"  ✓ {school} → ESPN ID {found[school]}")
        elif len(ids) > 1:
            print(f"  ? {school} matches more than one school — add it to the Logos tab to pick one.")
        else:
            print(f"  ✗ {school} not found — spell it like ESPN does, or add it to the Logos tab.")
    return found


def convert(xl, previous_ids=None):
    """Returns {"2026": [games...], "2027": [...]} — one list per season."""
    logo_ids = {**(previous_ids or {}), **load_logo_ids(xl)}   # Logos tab / built-in win over earlier lookups

    week_tabs = []
    for name, df in xl.items():
        m = WEEK_TAB.match(name)
        if m:
            year = m.group(1) or title_year(df) or str(datetime.now().year)
            week_tabs.append((year, int(m.group(2)), df))
    week_tabs.sort(key=lambda t: (t[0], t[1]))  # tab order in the workbook doesn't matter

    # every opponent typed anywhere, so new schools can get their logo looked up
    schools = set()
    for _, _, df in week_tabs:
        for col in range(1, len(df.columns)):
            raw = as_str(cell(df, ROWS["opponent"], col))
            if raw and raw.lower() not in SECTION_HEADERS:
                schools.add(re.sub(r"\s*\(\s*\d+\s*-\s*\d+\s*\)\s*$", "", raw).strip())
    logo_ids.update(auto_logo_ids(schools, logo_ids))

    seasons = {}
    for year, week_num, df in week_tabs:
        all_games = seasons.setdefault(year, [])
        for col in range(1, len(df.columns)):
            raw = as_str(cell(df, ROWS["opponent"], col))
            if not raw or raw.lower() in SECTION_HEADERS:
                continue

            # "Tarleton St (5-17)" -> school + scores (spaces around the dash are OK)
            score_match = re.search(r"\(\s*(\d+)\s*-\s*(\d+)\s*\)\s*$", raw)
            furman_score = int(score_match.group(1)) if score_match else None
            opp_score    = int(score_match.group(2)) if score_match else None
            school = re.sub(r"\s*\(\s*\d+\s*-\s*\d+\s*\)\s*$", "", raw).strip()

            logo_id  = logo_ids.get(school)
            logo_url = f"https://a.espncdn.com/i/teamlogos/ncaa/500/{logo_id}.png" if logo_id else None

            def c(key):
                return cell(df, ROWS[key], col)

            stat_keys = [k for k in ROWS if k != "opponent"]
            has_data = any(c(k) is not None for k in stat_keys)

            game = {
                "id":           len(all_games),
                "week":         week_num,
                "school":       school,
                "furman_score": furman_score,
                "opp_score":    opp_score,
                "logo_url":     logo_url,
                "has_data":     has_data,

                "quality_pa_raw":  as_str(c("quality_pa")),
                "quality_pa_pct":  parse_pct(c("quality_pa")),
                "leadoff_ob_raw":  as_str(c("leadoff_ob")),
                "leadoff_ob_pct":  parse_pct(c("leadoff_ob")),
                "two_strike_raw":  as_str(c("two_strike")),
                "two_strike_pct":  parse_pct(c("two_strike")),
                "risp_raw":        as_str(c("risp")),
                "risp_pct":        parse_pct(c("risp")),

                "score_first":        parse_yes_no(c("score_first")),
                "furman_big_innings": as_int(c("furman_big_innings")),
                "furman_extra_60s":   as_int(c("furman_extra_60s")),
                "furman_runs_60s":    as_int(c("furman_runs_60s")),
                "furman_sb":          as_int(c("furman_sb")),
                "furman_babip":       parse_babip(c("furman_babip")),

                "leadoff_outs": as_int(c("leadoff_outs")),
                "innings_123":  as_int(c("innings_123")),

                "opp_sb":          as_int(c("opp_sb")),
                "opp_extra_60s":   as_int(c("opp_extra_60s")),
                "opp_big_innings": as_int(c("opp_big_innings")),
                "opp_babip":       parse_babip(c("opp_babip")),
                "opp_runs_60s":    as_int(c("opp_runs_60s")),

                "first_pitch_strike_pct": parse_dec(c("first_pitch_strike")),
                "strike_pct":             parse_dec(c("strike_pct")),
            }
            all_games.append(game)

    return seasons


def read_existing_payload():
    """Returns the seasons currently in data.js, so we can skip no-op rewrites."""
    if not os.path.exists(OUTPUT_FILE):
        return None
    text = open(OUTPUT_FILE, encoding="utf-8").read()
    m = re.search(r"const ALL_SEASONS = (\{.*?\});\s*$", text, re.DOTALL | re.MULTILINE)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except json.JSONDecodeError:
        return None


def previous_logo_ids(payload):
    """Logos found on earlier runs (kept in data.js), so a failed ESPN lookup never removes one."""
    ids = {}
    for games in (payload or {}).values():
        for g in games:
            m = re.search(r"/(\d+)\.png$", g.get("logo_url") or "")
            if m:
                ids[g["school"]] = m.group(1)
    return ids


def main():
    xl = load_workbook()

    if not any(WEEK_TAB.match(n) for n in xl):
        sys.exit("Error: no week tabs found. Tabs should be named like '2027 Week 1'.")

    seasons = convert(xl, previous_logo_ids(read_existing_payload()))
    for year in sorted(seasons):
        games    = seasons[year]
        played   = [g for g in games if g["has_data"]]
        wins     = [g for g in played if g["furman_score"] is not None and g["opp_score"] is not None and g["furman_score"] > g["opp_score"]]
        losses   = [g for g in played if g["furman_score"] is not None and g["opp_score"] is not None and g["furman_score"] < g["opp_score"]]
        print(f"Season {year}: {len(games)} games | Played: {len(played)} | Wins: {len(wins)} | "
              f"Losses: {len(losses)} | Upcoming: {len(games) - len(played)}")
        if not games:
            print(f"  No opponents entered for {year} yet — the site will show 'Schedule coming soon'.")

    if read_existing_payload() == seasons:
        print("No changes since last update — data.js left as is.")
        return

    updated = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(f'const LAST_UPDATED = "{updated}";\n')
        f.write(f"const ALL_SEASONS = {json.dumps(seasons, indent=2)};\n")
    print(f"data.js updated ({updated}).")


if __name__ == "__main__":
    main()
