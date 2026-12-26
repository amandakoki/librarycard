import re
import sys
from collections import Counter
from datetime import date
from html import escape

import pandas as pd

# ───────────────────────── 1. SETTINGS ─────────────────────────
SOURCE = "https://docs.google.com/spreadsheets/d/1jlPeaG0Gqe4pj8jALObuA8-ogE-kEaWVzhH4B24Q6J0/edit?usp=sharing"
# SOURCE can be a Google Sheets link (must be shared as "Anyone with the link: Viewer"),
# or a local .csv / .xlsx file such as "books.csv".
GID = None                    # tab id: the number after gid= in the sheet's URL when the right tab is open. None = first tab.
YEAR = 2026
GOAL = 50                     # your reading goal for the year
OUT = "reading_wrapped.html"
NAME = "koki"                # name shown on the library card

# Handwriting font. Pick one of the names below, or any other Google Fonts name
# (e.g. "Indie Flower"). Open font_preview.html in your browser to compare them.
HAND_FONT = "Gaegu"
# name: (Google Fonts family string, bold weight available?, size tweak)
HAND_FONTS = {
    "Patrick Hand":       ("Patrick+Hand", False, 0.85),
    "Kalam":              ("Kalam:wght@400;700", True, 0.80),
    "Gaegu":              ("Gaegu:wght@400;700", True, 0.95),
    "Shadows Into Light": ("Shadows+Into+Light", False, 0.95),
    "Reenie Beanie":      ("Reenie+Beanie", False, 1.20),
    "Homemade Apple":     ("Homemade+Apple", False, 0.62),
    "Indie Flower":       ("Indie+Flower", False, 0.80),
    "Nanum Pen Script":   ("Nanum+Pen+Script", False, 1.25),
    "Handlee":            ("Handlee", False, 0.85),
    "Covered By Your Grace": ("Covered+By+Your+Grace", False, 1.15),
}
PHONE_TEXT_SCALE = 0.88       # handwriting size on phones, as a share of desktop size (1 = same size)

# Column names are matched case-insensitively. Add your own header names
# to any list if your spreadsheet uses something different.
COLUMNS = {
    "title":       ["title", "book", "name"],
    "author":      ["author", "authors"],
    "rating":      ["my rating", "rating", "ratings", "stars", "star rating", "my stars"],
    "pages":       ["number of pages", "pages", "page count"],
    "date_started": ["date started", "start date", "started", "started on", "date began", "began", "start"],
    "date_read":   ["date read", "date finished", "finished", "date", "end date", "finish date", "date completed", "completed", "month read", "month finished", "month"],
    "status":      ["exclusive shelf", "status", "shelf", "dnf", "read status", "finished?"],
    "shelves":     ["bookshelves", "shelves", "tags"],
    "genre":       ["genre", "genres"],
    "tropes":      ["tropes", "themes", "tropes and themes", "tropes/themes", "tropes & themes"],
    "series_type": ["series type", "series_type", "series", "standalone/series", "standalone or series", "series?"],
    "reread":      ["reread", "re-read", "rereads", "read count"],
}

SERIES_MAP = {
    "standalone": "Standalone", "stand-alone": "Standalone", "stand alone": "Standalone",
    "duology": "Duology", "trilogy": "Trilogy", "series": "Series", "saga": "Saga",
}
SERIES_ORDER = ["Standalone", "Duology", "Trilogy", "Series", "Saga"]


# ───────────────────────── 2. LOAD + CLEAN ─────────────────────────
def sheet_csv_url(link):
    """Turn a normal Google Sheets link into its CSV export link."""
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", link)
    if not m:
        raise ValueError("That doesn't look like a Google Sheets link.")
    url = f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=csv"
    gid = GID if GID is not None else (re.search(r"gid=(\d+)", link) or [None, None])[1]
    return url + (f"&gid={gid}" if gid is not None else "")


def load(path):
    if path.startswith("http"):
        df = pd.read_csv(sheet_csv_url(path))
    elif path.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path)
    print("Sheet headers:", list(df.columns))
    lookup = {str(c).strip().lower(): c for c in df.columns}
    out = pd.DataFrame(index=df.index)
    for field, names in COLUMNS.items():
        col = next((lookup[n] for n in names if n in lookup), None)
        if col is None:   # fall back to headers that merely contain the name, e.g. "Rating (out of 5)"
            col = next((orig for n in names if len(n) >= 5
                        for key, orig in lookup.items() if n in key), None)
        out[field] = df[col] if col is not None else None
    return out


def split_multi(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return []
    return [p.strip().title() for p in re.split(r"[,;|/]", str(value)) if p.strip()]


def shelf_tokens(value, prefix):
    """Goodreads has no genre/trope fields, so read them from shelves named
    genre-fantasy, trope-enemies-to-lovers, series-trilogy."""
    toks = [t.strip().lower() for t in str(value or "").split(",")]
    return [t[len(prefix):].replace("-", " ").title() for t in toks if t.startswith(prefix)]


def truthy_reread(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return False
    s = str(v).strip().lower()
    if s in ("yes", "y", "true", "reread", "re-read", "x", "✓"):
        return True
    try:
        return float(s) > 1          # Goodreads "Read Count"
    except ValueError:
        return False


def parse_rating(v):
    """Accepts 4.5, "4.5", "4/5", "4.5 stars", or star symbols like ★★★★½."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip()
    stars_n = t.count("★") + t.count("⭐") + 0.5 * t.count("½")
    if stars_n:
        return stars_n
    m = re.search(r"\d+(?:[.,]\d+)?", t)
    return float(m.group(0).replace(",", ".")) if m else None


def prepare(df):
    df = df.copy()
    df["date_read"] = pd.to_datetime(df["date_read"], errors="coerce")
    df["date_started"] = pd.to_datetime(df["date_started"], errors="coerce")
    df["rating"] = pd.to_numeric(df["rating"].apply(parse_rating), errors="coerce").replace(0, pd.NA)
    df["pages"] = pd.to_numeric(df["pages"].astype(str).str.replace(",", "", regex=False), errors="coerce")

    status = df["status"].astype(str).str.lower()
    shelves = df["shelves"].astype(str).str.lower()
    df["dnf"] = status.str.contains("dnf|did not finish", regex=True) | shelves.str.contains("dnf|did-not-finish", regex=True)

    in_year = df["date_read"].dt.year == YEAR
    df["is_read"] = ~df["dnf"] & in_year
    df["is_dnf"] = df["dnf"] & (in_year | df["date_read"].isna())

    df["genres"] = [split_multi(g) or shelf_tokens(s, "genre-") for g, s in zip(df["genre"], df["shelves"])]
    df["tropes_l"] = [split_multi(t) or shelf_tokens(s, "trope-") for t, s in zip(df["tropes"], df["shelves"])]

    def series(v, shelf):
        raw = str(v).strip().lower() if v is not None and not pd.isna(v) else ""
        if not raw:
            toks = shelf_tokens(shelf, "series-")
            raw = toks[0].lower() if toks else ""
        return SERIES_MAP.get(raw, raw.title() if raw else None)

    df["series_t"] = [series(v, s) for v, s in zip(df["series_type"], df["shelves"])]
    df["reread_b"] = df["reread"].apply(truthy_reread)
    return df


# ───────────────────────── 3. STATS ─────────────────────────
def distribution(lists):
    c = Counter(x for items in lists for x in items)
    total = sum(c.values())
    return [(k, n, (n / total * 100 if total else 0)) for k, n in c.most_common()]


PHASE_COMMENTS = {
    "sci-fi": "Consider the quote 'to infinity and beyond' for your headstone maybe.",
    "fantasy": "Don't worry. Sam Altman can't reach you here",
    "romantasy": "The best of both worlds.",
    "romance": "Making up for your lack of a love life irl, huh?",
    "thriller": "Lights on, doors locked, just one more chapter.",
    "mystery": "Trust NOBODY, suspect EVERYBODY.",
    "horror": "Sleep was optional this season.",
    "historical": "Yeah, I wouldn't want to live in 2026 either",
    "contemporary": "Real life, but make it dramatic.",
    "dystopian": "Everything was bleak and you could not look away.",
    "young adult": "Covid stole your teenagehood, you're so valid to steal some back.",
    "lgbtq": "Give me sunshine I need your eyes.",
    "literary": "You were feeling very thoughtful and a little tortured.",
    "classic": "Dusty spines and big opinions.",
    "non-fiction": "Fun facts, unlimited. You were so informed.",
    "nonfiction": "Fun facts, unlimited. You were so informed.",
    "memoir": "You wanted other people's real lives. Nosy.",
    "mythology": "Gods, monsters and messy family drama.",
    "retelling": "Same story, new tragedy. You loved it.",
    "enemies to lovers": "Bickering, tension and an inevitable kiss.",
    "friends to lovers": "Years of pining, finally rewarded.",
    "slow burn": "Maybe they'll hold hands in chapter 10...maybe a hug in chapter 51...a kiss in book 2",
    "second chance": "You believed in love getting another go.",
    "found family": "You wanted a chaotic group of people to love each other.",
    "academia": "Dark academia energy: candles, Latin and questionable decisions.",
    "women in stem": "Brilliant women saving the day, with receipts.",
    "time travel": "You had to rewrite the timeline. Again.",
    "heist": "Trust nobody, plan everything.",
    "magic": "You were absolutely waiting for your letter.",
}


def phase_comment(tag):
    t = tag.lower()
    if t in PHASE_COMMENTS:
        return PHASE_COMMENTS[t]
    for key in sorted(PHASE_COMMENTS, key=len, reverse=True):
        if key in t:
            return PHASE_COMMENTS[key]
    return f"Something about {tag.lower()} kept calling your name, and you answered."


def compute_phases(read):
    """Find 2-4 stretches of the year where one genre or trope took over."""
    books = []
    for _, r in read.dropna(subset=["date_read"]).iterrows():
        tags = list(dict.fromkeys(list(r["genres"]) + list(r["tropes_l"])))
        books.append((r["date_read"].month, r["title"], tags))
    if not books:
        return []
    year_n = len(books)
    year_count = Counter(t for _, _, tags in books for t in tags)
    by_month = {m: [b for b in books if b[0] == m] for m in range(1, 13)}

    def month_top(m, min_count, prev):
        bk = by_month[m]
        c = Counter(t for _, _, tags in bk for t in tags)
        scores = {}
        for t, n in c.items():
            if n < min_count:
                continue
            lift = (n / len(bk)) / (year_count[t] / year_n)   # how much more than usual
            scores[t] = (n * lift ** 0.5, n)
        if not scores:
            return None
        best = max(scores, key=lambda t: scores[t])
        # keep the previous month's phase going if it is still clearly present
        if prev in scores and scores[prev][0] >= 0.5 * scores[best][0]:
            return prev
        return best

    def pick_tops(min_count):
        tops, prev = {}, None
        for m in range(1, 13):
            tops[m] = month_top(m, min_count, prev) if by_month[m] else None
            if tops[m]:
                prev = tops[m]
        return tops

    tops = pick_tops(2)
    if not any(tops.values()):
        tops = pick_tops(1)

    windows = []
    for m in range(1, 13):
        t = tops[m]
        if not t:
            continue
        if windows and windows[-1]["tag"] == t and m - windows[-1]["end"] <= 2:
            windows[-1]["end"] = m
        else:
            windows.append({"tag": t, "start": m, "end": m})
    for w in windows:
        picked = [b for b in books if w["start"] <= b[0] <= w["end"] and w["tag"] in b[2]]
        w["count"] = len(picked)
        w["titles"] = [str(b[1]) for b in picked][:3]

    best = {}
    for w in windows:
        if w["tag"] not in best or w["count"] > best[w["tag"]]["count"]:
            best[w["tag"]] = w
    chosen = sorted(best.values(), key=lambda w: (-w["count"], w["start"]))[:4]

    # make sure there are at least 3 phases: add your most-read remaining genre/trope,
    # using the busiest stretch of months not already taken by another phase
    used_months = {m for w in chosen for m in range(w["start"], w["end"] + 1)}
    used_tags = {w["tag"] for w in chosen}
    while len(chosen) < 3:
        added = False
        for tag, _ in year_count.most_common():
            if tag in used_tags:
                continue
            counts = {m: sum(1 for b in by_month[m] if tag in b[2]) for m in range(1, 13) if m not in used_months}
            counts = {m: c for m, c in counts.items() if c > 0}
            if not counts:
                continue
            peak = max(counts, key=lambda m: (counts[m], -m))
            start = end = peak
            while start - 1 in counts:
                start -= 1
            while end + 1 in counts:
                end += 1
            picked = [b for b in books if start <= b[0] <= end and tag in b[2]]
            chosen.append({"tag": tag, "start": start, "end": end, "count": len(picked),
                           "titles": [str(b[1]) for b in picked][:3]})
            used_tags.add(tag)
            used_months.update(range(start, end + 1))
            added = True
            break
        if not added:
            break
    return sorted(chosen, key=lambda w: w["start"])


def compute(df):
    read = df[df["is_read"]]
    n = len(read)
    pages = read["pages"].dropna()
    today = date.today()
    days = (today - date(YEAR, 1, 1)).days + 1 if YEAR == today.year else (366 if YEAR % 4 == 0 else 365)

    rated = read.dropna(subset=["rating"])
    rated = rated.assign(rating=rated["rating"].astype(float)).sort_values("date_read")
    top_r = rated["rating"].max() if len(rated) else None
    low_r = rated["rating"].min() if len(rated) else None
    top_books = [(str(t), str(a)) for t, a in zip(rated[rated["rating"] == top_r]["title"], rated[rated["rating"] == top_r]["author"])] if len(rated) else []
    low_books = [(str(t), str(a)) for t, a in zip(rated[rated["rating"] == low_r]["title"], rated[rated["rating"] == low_r]["author"])] if len(rated) else []

    authors = Counter(a for a in read["author"].dropna())
    author_n = max(authors.values()) if authors else 0
    top_authors = [(a, [str(t) for t in read[read["author"] == a]["title"]])
                   for a, n in authors.items() if n == author_n]

    months = [int((read["date_read"].dt.month == m).sum()) for m in range(1, 13)]

    dates = read["date_read"].dropna().sort_values()
    picks = []
    if len(dates):
        k = min(5, len(dates))
        idx = [round(i * (len(dates) - 1) / max(k - 1, 1)) for i in range(k)]
        picks = list(dict.fromkeys(
            f"{dates.iloc[i]:%b} {dates.iloc[i].day} {dates.iloc[i].year}".upper() for i in idx))

    series_c = Counter(read["series_t"].dropna())
    series_rows = [(k, series_c[k]) for k in SERIES_ORDER if k in series_c] + \
                  [(k, v) for k, v in series_c.items() if k not in SERIES_ORDER]

    speed = {"has_start": bool(read["date_started"].notna().any()), "quick": [], "slow": [], "avg": None}
    d = read.dropna(subset=["date_started"]).copy()
    d["days"] = (d["date_read"] - d["date_started"]).dt.days + 1
    d = d[d["days"] >= 1]
    if len(d):
        def pack(x):
            return [(str(t), str(a), None if pd.isna(pg) else int(pg)) for t, a, pg in zip(x["title"], x["author"], x["pages"])]
        qd, sd = int(d["days"].min()), int(d["days"].max())
        speed.update(quick=pack(d[d["days"] == qd]), quick_days=qd,
                     slow=pack(d[d["days"] == sd]), slow_days=sd, avg=round(float(d["days"].mean()), 1))

    stretch = {"week": None, "streak": None, "dry": None, "wait": None, "has_start": speed["has_start"]}
    fin = read.dropna(subset=["date_read"]).sort_values("date_read")
    if len(fin):
        days_ = list(fin["date_read"].dt.normalize())
        titles_ = [str(t) for t in fin["title"]]
        best_idx = None
        for d0 in days_:
            idx = [j for j, d1 in enumerate(days_) if d0 <= d1 <= d0 + pd.Timedelta(days=6)]
            if best_idx is None or len(idx) > len(best_idx):
                best_idx = idx
        stretch["week"] = {"count": len(best_idx), "from": days_[best_idx[0]], "to": days_[best_idx[-1]],
                           "titles": [titles_[j] for j in best_idx]}
        one_day = pd.Timedelta(days=1)
        if speed["has_start"]:
            ivs = []
            for st, en in zip(fin["date_started"], fin["date_read"]):
                if pd.notna(st) and st <= en:
                    ivs.append((max(st.normalize(), pd.Timestamp(YEAR, 1, 1)), en.normalize()))
            ivs.sort()
            merged = []
            for a_, b_ in ivs:
                if merged and a_ <= merged[-1][1] + one_day:
                    merged[-1][1] = max(merged[-1][1], b_)
                else:
                    merged.append([a_, b_])
            if merged:
                lo = max(merged, key=lambda m: (m[1] - m[0]).days)
                stretch["streak"] = {"days": (lo[1] - lo[0]).days + 1, "from": lo[0], "to": lo[1]}
                gaps = [((merged[i + 1][0] - merged[i][1]).days - 1, merged[i][1] + one_day, merged[i + 1][0] - one_day)
                        for i in range(len(merged) - 1)]
                gaps = [g for g in gaps if g[0] > 0]
                if gaps:
                    g = max(gaps, key=lambda x: x[0])
                    stretch["dry"] = {"days": g[0], "from": g[1], "to": g[2]}
        elif len(days_) > 1:
            gaps = [((days_[i + 1] - days_[i]).days, titles_[i], titles_[i + 1]) for i in range(len(days_) - 1)]
            g = max(gaps, key=lambda x: x[0])
            stretch["wait"] = {"days": g[0], "after": g[1], "before": g[2]}

    return {
        "stretch": stretch,
        "speed": speed,
        "n": n,
        "goal": GOAL,
        "dnf": int(df["is_dnf"].sum()),
        "pages_total": int(pages.sum()),
        "pages_avg": round(pages.mean()) if len(pages) else 0,
        "pages_per_day": round(pages.sum() / days, 1) if days else 0,
        "days": days,
        "rating_avg": round(rated["rating"].astype(float).mean(), 2) if len(rated) else None,
        "months": months,
        "genres": distribution(read["genres"]),
        "tropes": distribution(read["tropes_l"]),
        "rereads": int(read["reread_b"].sum()),
        "books": [
            {"date": r.date_read, "title": str(r.title), "author": str(r.author) if pd.notna(r.author) else "",
             "rating": (float(r.rating) if pd.notna(r.rating) else None), "reread": bool(r.reread_b)}
            for r in read.sort_values("date_read").itertuples()],
        "top_books": top_books,
        "top_rating": top_r,
        "low_books": low_books,
        "low_rating": low_r,
        "top_authors": top_authors,
        "author_n": author_n,
        "series": series_rows,
        "stamps": picks,
        "phases": compute_phases(read),
    }


# ───────────────────────── 4. HTML ─────────────────────────
CSS = """
*{box-sizing:border-box}
html,body{margin:0;min-height:100%}
:root{--rose-dark:#a8325c;--rose-mid:#ee93b3;--paper:#fff7f1;--red:#c4284f;--ink:#2b1830;--pink:#e8789f;--muted:#7a5560;--row:54px}
body{background:#f6b8cc;background-image:radial-gradient(rgba(255,255,255,.35) 1.5px,transparent 1.5px);background-size:22px 22px;
  font-family:'Literata',Georgia,serif;color:var(--ink)}
.stage{min-height:100vh;display:flex;padding:24px 14px}

/* stamp-edged frame */
.lc-frame{position:relative;margin:auto;width:min(94vw,560px);background:var(--rose-dark);padding:18px;border-radius:6px;box-shadow:0 18px 40px rgba(120,30,70,.28)}
.lc-frame::before,.lc-frame::after{content:"";position:absolute;left:0;right:0;height:18px;
  background:radial-gradient(circle at 50% 0,var(--rose-mid) 0 8px,transparent 9px) 0 0/26px 18px repeat-x}
.lc-frame::before{top:0}
.lc-frame::after{bottom:0;transform:scaleY(-1)}
.lc-l,.lc-r{position:absolute;top:0;bottom:0;width:18px;background:radial-gradient(circle at 0 50%,var(--rose-mid) 0 8px,transparent 9px) 0 0/18px 26px repeat-y}
.lc-l{left:0}.lc-r{right:0;transform:scaleX(-1)}
.lc-rim{background:var(--rose-mid);padding:14px}

/* the card */
.lc-card{position:relative;overflow:hidden;background:var(--paper);padding:18px 16px 12px;display:flex;flex-direction:column;
  height:calc(100vh - 118px);height:calc(100dvh - 118px);max-height:760px;min-height:540px}
.lc-pages{position:relative;flex:1;min-height:0}
.page{position:absolute;inset:0;display:none;flex-direction:column}
.page.on{display:flex}
.page.on.fade{animation:pagein .35s ease}
@keyframes pagein{from{opacity:0}to{opacity:1}}
.lc-title{font-family:'Special Elite','Courier New',monospace;font-weight:400;font-size:clamp(1.5rem,6.5vw,2.3rem);letter-spacing:.08em;text-align:center;margin:0 0 12px}
.lc-head{display:grid;grid-template-columns:1.5fr 1fr 1.2fr 1.3fr;height:58px;flex:none;border:1px solid var(--muted);font-family:'Special Elite',monospace;font-size:.58rem;letter-spacing:.05em}
.lc-head span{padding:5px 7px;border-right:1px solid var(--muted);overflow:hidden}
.lc-head span:last-child{border-right:0;color:var(--red);font-size:1.3rem;display:flex;align-items:center;justify-content:center}
.lc-head span:nth-child(3){display:flex;align-items:flex-end;justify-content:flex-end;color:var(--muted)}
.lc-head b{display:block;font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(1.65rem*var(--hs));line-height:1.05;color:var(--ink);letter-spacing:0}
.pg-body{flex:1;min-height:0;overflow:auto;padding:10px 4px 10px;margin-top:6px;
  background:repeating-linear-gradient(to bottom,transparent 0,transparent 35px,#ecdcd5 35px,#ecdcd5 36px);background-attachment:local}

/* intro card table */
.lc-cols,.lc-body{display:grid;grid-template-columns:88px 1fr 60px}
.lc-cols{flex:none;font-family:'Special Elite',monospace;font-size:.58rem;letter-spacing:.05em;padding:8px 0 4px;border-bottom:1px solid var(--muted);text-align:center;margin-top:8px}
.lc-body{flex:1;min-height:0;overflow:auto;
  background:repeating-linear-gradient(to bottom,transparent 0,transparent calc(var(--row) - 1px),#c9b8b0 calc(var(--row) - 1px),#c9b8b0 var(--row))}
.lc-mid{border-left:1px solid var(--muted);border-right:1px solid var(--muted);padding:0 6px}
.st{height:var(--row);display:flex;align-items:center;justify-content:center;font-family:'Special Elite',monospace;font-size:.68rem;color:#4a3a45}
.st.red{color:var(--red);font-weight:700;transform:rotate(-2deg)}
.lc-ask{font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(clamp(1.8rem,7.5vw,2.4rem)*var(--hs));line-height:var(--row);margin:0}
.lc-note{font-family:var(--hand);font-size:calc(1.4rem*var(--hs));line-height:var(--row);margin:0;color:#6b4a5c}

/* buttons */
.btn,.nb{font-family:'Special Elite',monospace;letter-spacing:.08em;color:var(--red);background:transparent;border:2.5px solid var(--red);border-radius:4px;cursor:pointer;transition:background .2s,color .2s}
.btn{font-size:1rem;padding:10px 16px;margin:6px 0 0 4px;transform:rotate(-2deg)}
.nb{font-size:.78rem;padding:8px 12px;border-width:2px}
.btn:hover,.btn:focus-visible,.nb:hover:not(:disabled),.nb:focus-visible{background:var(--red);color:var(--paper);outline:none}
.nb:disabled{opacity:.28;cursor:default}
.nb{white-space:nowrap;flex:none}
.lc-nav{flex:none;display:flex;align-items:center;justify-content:space-between;gap:8px;border-top:1px solid var(--muted);padding-top:10px;margin-top:8px}
.dots{display:flex;gap:4px;flex-wrap:wrap;justify-content:center;flex:1}
.dot{flex:none;width:9px;height:9px;border-radius:50%;border:1.5px solid var(--red);background:transparent;padding:0;cursor:pointer}
.dot.on{background:var(--red)}

/* stamp transition */
.lc-slam{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;pointer-events:none;z-index:5}
.lc-slam span{opacity:0;font-family:'Special Elite',monospace;font-size:clamp(1.8rem,9vw,3rem);letter-spacing:.06em;color:var(--red);
  border:5px solid var(--red);padding:6px 16px;border-radius:6px;background:rgba(255,247,241,.6);transform:rotate(var(--rot,-12deg))}
.lc-slam.hit span{animation:slam .38s cubic-bezier(.2,1.4,.4,1) forwards}
.lc-slam.out span{animation:slamout .35s ease forwards}
@keyframes slam{from{opacity:0;transform:scale(2.4) rotate(var(--rot,-12deg))}to{opacity:.93;transform:scale(1) rotate(var(--rot,-12deg))}}
@keyframes slamout{from{opacity:.93;transform:scale(1) rotate(var(--rot,-12deg))}to{opacity:0;transform:scale(1.08) rotate(var(--rot,-12deg))}}

/* content pieces */
.k{font-family:'Special Elite',monospace;font-size:.6rem;letter-spacing:.1em;color:var(--muted);text-transform:uppercase}
.v{font-family:'Special Elite',monospace;font-size:clamp(1.9rem,8vw,2.6rem);color:var(--red);line-height:1.15;margin-top:4px}
.v small{font-size:.42em;color:var(--muted)}
.v.xl{font-size:clamp(3rem,15vw,4.6rem)}
.hand{font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(1.45rem*var(--hs));line-height:1.2;color:#5b3b4c}
.stat{border:1px solid var(--muted);padding:10px 12px;background:rgba(255,255,255,.55);margin-bottom:12px}
.stat-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:12px}
.stat-grid .stat{margin:0}
.track{height:14px;background:#ecd9d4;border:1px solid var(--muted);margin:10px 0 6px;overflow:hidden}
.track i{display:block;height:100%;background:var(--pink)}
.sec{font-family:'Special Elite',monospace;font-size:.78rem;letter-spacing:.1em;border-bottom:1px solid var(--muted);margin:10px 0 6px;padding-bottom:3px}
.row{display:grid;grid-template-columns:minmax(80px,140px) 1fr auto;gap:10px;align-items:center;margin:7px 0;font-family:'Special Elite',monospace;font-size:.74rem}
.bar{height:13px;background:#ecd9d4;border:1px solid var(--muted)}
.bar i{display:block;height:100%;background:var(--pink)}
.row b{font-weight:400;white-space:nowrap;color:var(--red)}
.mchart{display:flex;align-items:flex-end;gap:5px;height:250px;border-bottom:2px solid var(--muted);margin-top:6px}
.mcol{flex:1;height:100%;display:flex;flex-direction:column;justify-content:flex-end;align-items:center}
.mcol span{font-family:'Special Elite',monospace;font-size:.75rem;color:var(--red)}
.mcol i{display:block;width:100%;background:var(--pink);border:1px solid var(--rose-dark);border-bottom:0;min-height:2px}
.mcol.max i{background:var(--red)}
.mlabels{display:flex;gap:5px;margin-top:4px}
.mlabels em{flex:1;text-align:center;font-style:normal;font-family:'Special Elite',monospace;font-size:.55rem;color:var(--muted)}
.entry{position:relative;border:1px dashed var(--muted);padding:16px 14px 12px;margin:16px 0 10px;background:rgba(255,255,255,.6)}
.tag{position:absolute;top:-11px;left:10px;background:var(--paper);padding:0 8px;font-family:'Special Elite',monospace;font-size:.62rem;letter-spacing:.1em;color:var(--red)}
.book{font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(1.9rem*var(--hs));line-height:1.1}
.by{font-family:'Special Elite',monospace;font-size:.72rem;color:var(--muted);margin-top:2px}
.stars{color:var(--pink);font-size:1.3rem;letter-spacing:3px;margin-top:4px}
.empty{font-family:var(--hand);font-size:calc(1.4rem*var(--hs));color:var(--muted)}
.bk{margin-top:10px}
.bl{display:grid;grid-template-columns:58px 1fr;gap:8px;align-items:center;padding:7px 0;border-bottom:1px solid #e3cfc8}.bl .d{font-family:'Special Elite',monospace;font-size:.68rem;color:var(--red)}
.bl .t{font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(1.3rem*var(--hs));line-height:1.1}
.bl .a{font-family:'Special Elite',monospace;font-size:.62rem;color:var(--muted);margin-top:1px}
.bl .r{font-family:'Special Elite',monospace;font-size:.8rem;color:var(--red);text-align:right;white-space:nowrap}
.phase-name{font-family:'Special Elite',monospace;font-size:clamp(1.4rem,6.5vw,1.9rem);color:var(--red);line-height:1.2;margin:2px 0 6px}
.quip{font-family:var(--hand);font-weight:var(--hand-w);font-size:calc(1.5rem*var(--hs));line-height:1.2;color:#5b3b4c;margin-top:8px}
.duebox{display:inline-block;border:4px double var(--red);color:var(--red);font-family:'Special Elite',monospace;letter-spacing:.1em;padding:8px 16px;transform:rotate(-4deg);margin:14px 0 8px;font-size:1.1rem}
@media (max-width:480px){.lc-cols,.lc-body{grid-template-columns:64px 1fr 28px}.st{font-size:.56rem}.lc-frame{padding:16px}.lc-rim{padding:10px}.lc-card{padding:14px 10px 10px}
  .nb{padding:7px 8px;font-size:.68rem}.lc-head{font-size:.5rem}.lc-head b{font-size:calc(1.35rem*var(--hs))}.lc-head span:last-child{font-size:1rem}}
@media (prefers-reduced-motion:reduce){.page.on{animation:none}.lc-slam span{animation-duration:.01s!important}}
@media (max-width:480px){.lc-head{grid-template-columns:1.3fr 1.3fr 1fr 1.3fr}.lc-head b{white-space:nowrap}}
/* phone: smaller intro text so the whole first page fits without scrolling */
@media (max-width:480px){.lc-ask{font-size:calc(1.6rem*var(--hs))}.btn{font-size:.82rem;padding:6px 10px;line-height:1.15;margin:4px 0 0 2px}.lc-note{font-size:calc(1.15rem*var(--hs))}.lc-body{overflow:hidden}}
"""

JS = """
(function(){
  var pages=[].slice.call(document.querySelectorAll('.page')),dots=[].slice.call(document.querySelectorAll('.dot')),
      prev=document.getElementById('prev'),next=document.getElementById('next'),
      slam=document.getElementById('slam'),slamTxt=document.getElementById('slamtxt'),
      cur=0,busy=false,n=pages.length,
      reduce=window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches,
      fwd=['CHECKED OUT','STAMPED','DUE SOON','RENEWED'],fi=0;
  show(0);
  function show(i,animate){
    pages.forEach(function(p,k){p.classList.toggle('on',k===i);p.classList.toggle('fade',k===i&&!!animate);p.setAttribute('aria-hidden',k===i?'false':'true');});
    dots.forEach(function(d,k){d.classList.toggle('on',k===i);});
    prev.disabled=(i===0);
    next.textContent=(i===n-1)?'START OVER \\u21BA':'NEXT \\u25B8';
    var b=pages[i].querySelector('.pg-body,.lc-body');if(b)b.scrollTop=0;
  }
  function go(to,dir){
    if(busy||to===cur||to<0||to>=n)return;
    if(reduce){cur=to;show(cur);return;}
    busy=true;
    slamTxt.textContent=dir>0?fwd[fi++%fwd.length]:'RETURNED';
    slam.style.setProperty('--rot',(-8-Math.floor(Math.random()*8))+'deg');
    slam.className='lc-slam hit';
    setTimeout(function(){cur=to;show(cur,true);slam.className='lc-slam out';},430);
    setTimeout(function(){slam.className='lc-slam';busy=false;},800);
  }
  function step(d){
    if(d>0)go(cur===n-1?0:cur+1,cur===n-1?-1:1);else go(cur-1,-1);
  }
  next.addEventListener('click',function(){step(1);});
  prev.addEventListener('click',function(){step(-1);});
  dots.forEach(function(d,k){d.addEventListener('click',function(){go(k,k>cur?1:-1);});});
  document.addEventListener('click',function(e){
    var b=e.target.closest&&e.target.closest('[data-go]');if(!b)return;
    var t=b.getAttribute('data-go');if(t==='next')step(1);else go(parseInt(t,10),-1);
  });
  document.addEventListener('keydown',function(e){
    if(e.key==='ArrowRight'||e.key==='PageDown')step(1);
    else if(e.key==='ArrowLeft'||e.key==='PageUp')step(-1);
  });
    var x0=null,y0=null;
  document.addEventListener('touchstart',function(e){x0=e.touches[0].clientX;y0=e.touches[0].clientY;},{passive:true});
  document.addEventListener('touchend',function(e){
    if(x0===null)return;
    var dx=e.changedTouches[0].clientX-x0,dy=e.changedTouches[0].clientY-y0;x0=null;
        if(Math.abs(dx)>60&&Math.abs(dx)>2*Math.abs(dy))step(dx<0?1:-1);
  },{passive:true});
  show(0);
})();
"""
THEME_CSS = """
:root{--bg:#f6b8cc;--line:#ecdcd5;--soft:#ecd9d4}
:root[data-theme="green"]{--bg:#c3dcc0;--rose-dark:#3f6b4a;--rose-mid:#9cc29f;--paper:#f8fbf3;--red:#2f6b45;--pink:#79ab7f;--muted:#56685a;--ink:#1d2b20;--line:#dbe6d6;--soft:#dde8d8}
:root[data-theme="blue"]{--bg:#bdd7ee;--rose-dark:#335c8a;--rose-mid:#93b9de;--paper:#f5f9fd;--red:#28598f;--pink:#6f9fd0;--muted:#536579;--ink:#18263a;--line:#d8e4ef;--soft:#dae6f1}
:root[data-theme="yellow"]{--bg:#f7e3a1;--rose-dark:#a9791c;--rose-mid:#efcb62;--paper:#fffaea;--red:#8a5d00;--pink:#e0ae35;--muted:#75643c;--ink:#332812;--line:#efe3bf;--soft:#f0e4c0}
body{background-color:var(--bg)}
.pg-body{background-image:repeating-linear-gradient(to bottom,transparent 0,transparent 35px,var(--line) 35px,var(--line) 36px)}
.lc-body{background-image:repeating-linear-gradient(to bottom,transparent 0,transparent calc(var(--row) - 1px),var(--line) calc(var(--row) - 1px),var(--line) var(--row))}
.track,.bar{background:var(--soft)}
.bl{border-bottom-color:var(--line)}
.themes{position:fixed;top:8px;right:10px;z-index:10;display:flex;align-items:center;gap:6px;font-family:'Special Elite',monospace;font-size:.68rem;color:var(--red)}
.themes button{width:40px;height:40px;padding:0;border:0;border-radius:50%;background:var(--paper);cursor:pointer;transform:rotate(-8deg)}
.themes button:nth-of-type(even){transform:rotate(7deg)}
.themes button.on{box-shadow:0 0 0 2.5px var(--red);transform:scale(1.1)}
.themes svg{display:block;width:100%;height:100%}
.stage{padding-top:64px}
.lc-card{height:calc(100vh - 158px);height:calc(100dvh - 158px)}
"""

ICONS = {
    "pink": ("#c4507a", '<circle cx="20" cy="20" r="6"/><path d="M14.5 18L8 14v12l6.5-4M25.5 18L32 14v12l-6.5-4M17 22q0-6 6-4"/>'),
    "green": ("#2f6b45", "".join(
        f'<path transform="rotate({a} 20 19)" d="M20 19C14 16 13 11 16.5 10.5Q19 10 20 12Q21 10 23.5 10.5C27 11 26 16 20 19Z"/>'
        for a in (45, 135, 225, 315)) + '<path d="M20 19Q20 26 23 31"/>'),
    "blue": ("#28598f", '<path d="M10 21Q11 11 20 11T30 21Q27.5 18.5 25 21Q22.5 18.5 20 21Q17.5 18.5 15 21Q12.5 18.5 10 21ZM20 21v7q0 3-2.5 3T15 29M13 24l-1 3M26 24l-1 3M29 27l-1 3"/>'),
    "yellow": ("#a87400", '<circle cx="20" cy="20" r="5"/><path d="M20 8v4M20 28v4M8 20h4M28 20h4M11.5 11.5l3 3M25.5 25.5l3 3M28.5 11.5l-3 3M14.5 25.5l-3 3"/>'),
}

THEME_HTML = ('<div class="themes"><span>swap stamps</span>'
    + "".join(
        f'<button type="button" data-theme-pick="{name}" aria-label="{name} theme" style="color:{colour}">'
        '<svg viewBox="0 0 40 40" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="20" cy="20" r="18.5"/><circle cx="20" cy="20" r="15.8" stroke-width=".8" stroke-dasharray="1 2.5"/>'
        f'{art}</svg></button>'
        for name, (colour, art) in ICONS.items())
    + '</div>')

THEME_JS = """
(function(){
  var btns=document.querySelectorAll('[data-theme-pick]');
  function set(name){
    document.documentElement.setAttribute('data-theme',name);
    btns.forEach(function(b){b.classList.toggle('on',b.getAttribute('data-theme-pick')===name);});
    try{localStorage.setItem('card-theme',name);}catch(e){}
  }
  btns.forEach(function(b){b.addEventListener('click',function(){set(b.getAttribute('data-theme-pick'));});});
  var saved='pink';
  try{saved=localStorage.getItem('card-theme')||'pink';}catch(e){}
  set(saved);
})();
"""

MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July",
               "August", "September", "October", "November", "December"]


def bars(rows):
    if not rows:
        return '<p class="empty">Nothing filed here yet. Check that column in your sheet.</p>'
    mx = max(r[1] for r in rows) or 1
    return "".join(
        f'<div class="row"><span>{escape(str(r[0]))}</span>'
        f'<div class="bar"><i style="width:{r[1] / mx * 100:.1f}%"></i></div>'
        f'<b>{r[1]} · {r[2]:.0f}%</b></div>' for r in rows)


def stars(r):
    full = max(0, min(5, int(round(float(r)))))
    return "★" * full + "☆" * (5 - full)


def entry(tag, books, rating):
    if not books:
        return f'<div class="entry"><span class="tag">{tag}</span><p class="empty">No rated books yet.</p></div>'
    items = "".join(
        f'<div class="bk"><div class="book">{escape(t)}</div><div class="by">by {escape(a)}</div></div>' for t, a in books)
    return (f'<div class="entry"><span class="tag">{tag}</span>'
            f'<div class="stars">{stars(rating)} <span class="by">{rating:g} / 5</span></div>{items}</div>')


def head_html(i, total):
    return (f'<div class="lc-head"><span>BORROWER<b>{escape(NAME)}</b></span><span>PAGE<b>{i + 1}/{total}</b></span>'
            f'<span>{YEAR} READING</span><span>{date.today():%m%d%y}</span></div>')


def intro_page(s, i, total):
    slots = [0, 1, 3, 5, 6]
    rows = [None] * 7
    for k, stamp in enumerate(s["stamps"][:len(slots)]):
        rows[slots[k]] = (stamp, "red" if k % 2 == 0 else "")
    left = "".join(f'<div class="st {r[1]}">{escape(r[0])}</div>' if r else '<div class="st"></div>' for r in rows)
    return ('<section class="page on"><h1 class="lc-title">LIBRARY CARD</h1>' + head_html(i, total) +
            '<div class="lc-cols"><span>DATE DUE</span><span>TITLE</span><span>BACK</span></div>'
            f'<div class="lc-body"><div>{left}</div><div class="lc-mid">'
            '<p class="lc-ask">Would you like to check out your library card?</p>'
            '<button class="btn" type="button" data-go="next">YES, CHECK ME OUT &#9825;</button>'
            '<p class="lc-note">no late fees, ever!</p></div><div></div></div></section>')


GENRE_NOUNS = {
    "sci-fi": "Starship Stowaway", "science fiction": "Starship Stowaway", "fantasy": "Realm-Hopper",
    "romantasy": "Dragon-Riding Romantic", "romance": "Hopeless Romantic", "thriller": "Plot-Twist Detective",
    "mystery": "Armchair Detective", "horror": "Fearless Night Reader", "historical": "Time Traveler",
    "contemporary": "Slice-of-Life Connoisseur", "literary": "Wandering Literary Soul", "dystopian": "Rebel in Waiting",
    "young adult": "Forever Young Reader", "non-fiction": "Fact Collector", "nonfiction": "Fact Collector",
    "classic": "Keeper of Classics", "memoir": "Collector of Real Lives", "lgbtq": "Pride Page-Turner",
    "mythology": "Myth Archaeologist",
}
TROPE_ADJS = {
    "academia": "Dark Academia", "enemies to lovers": "Enemies-to-Lovers", "friends to lovers": "Friends-to-Lovers",
    "found family": "Found-Family", "slow burn": "Slow-Burn", "second chance": "Second-Chance",
    "women in stem": "Brilliant-Women", "time travel": "Time-Bending", "heist": "Heist-Loving",
    "magic": "Spellbound", "grumpy sunshine": "Grumpy-Sunshine",
}


def _lookup(table, tag):
    t = tag.lower()
    if t in table:
        return table[t]
    for key in sorted(table, key=len, reverse=True):
        if key in t:
            return table[key]
    return None


def fmt_d(d):
    return f"{d:%b} {d.day}"


def personality_html(s):
    genre = s["genres"][0] if s["genres"] else None
    trope = s["tropes"][0] if s["tropes"] else None
    noun = (_lookup(GENRE_NOUNS, genre[0]) if genre else None) or "Bookworm"
    adj = (_lookup(TROPE_ADJS, trope[0]) if trope else None) or ""
    title = f"The {adj} {noun}".replace("  ", " ")
    bits = []
    if genre:
        bits.append(f"{escape(genre[0])} made up {genre[2]:.0f}% of your year.")
    if trope:
        bits.append(f"Your favourite theme was {escape(trope[0].lower())}.")
    main = (f'<div class="entry"><span class="tag">YOU ARE</span>'
            f'<div class="phase-name" style="font-size:clamp(1.5rem,7vw,2.1rem)">{escape(title)}</div>'
            f'<div class="by" style="font-size:.78rem;line-height:1.6">{" ".join(bits)}</div></div>')

    traits = []
    ppd, avg_len, rt = s["pages_per_day"], s["pages_avg"], s["rating_avg"]
    if ppd >= 60:
        traits.append(("PACE", "Speed demon", f"{ppd:g} pages a day"))
    elif ppd >= 25:
        traits.append(("PACE", "Steady page-turner", f"{ppd:g} pages a day"))
    elif ppd > 0:
        traits.append(("PACE", "Slow and savoury", f"{ppd:g} pages a day"))
    if avg_len >= 450:
        traits.append(("LENGTH", "Doorstopper devotee", f"{avg_len} pages on average"))
    elif avg_len >= 320:
        traits.append(("LENGTH", "Comfortably mid-sized", f"{avg_len} pages on average"))
    elif avg_len > 0:
        traits.append(("LENGTH", "Short and sweet", f"{avg_len} pages on average"))
    if rt is not None:
        if rt >= 4.2:
            traits.append(("VERDICT", "Generous with the stars", f"{rt:g} / 5 on average"))
        elif rt >= 3.5:
            traits.append(("VERDICT", "Fair-minded critic", f"{rt:g} / 5 on average"))
        else:
            traits.append(("VERDICT", "Tough critic", f"{rt:g} / 5 on average"))
    if s["rereads"]:
        traits.append(("LOYALTY", "Loyal rereader", f'{s["rereads"]} reread{"s" if s["rereads"] != 1 else ""}'))
    elif s["author_n"] >= 3 and s["top_authors"]:
        traits.append(("LOYALTY", "Author loyalist", f'{escape(str(s["top_authors"][0][0]))}, {s["author_n"]} books'))
    else:
        traits.append(("LOYALTY", "Always chasing something new", "no rereads this year"))
    grid = "".join(f'<div class="stat"><div class="k">{k}</div><div class="hand">{escape(v)}</div>'
                   f'<div class="by">{d}</div></div>' for k, v, d in traits)
    return main + f'<div class="stat-grid">{grid}</div>'


def stretch_html(s):
    st = s["stretch"]
    out = ""
    w = st["week"]
    if w:
        rng = fmt_d(w["from"]) if w["from"] == w["to"] else f'{fmt_d(w["from"])} to {fmt_d(w["to"])}'
        items = "".join(f'<div class="bk"><div class="book">{escape(t)}</div></div>' for t in w["titles"][:6])
        more = f'<div class="hand">and {len(w["titles"]) - 6} more</div>' if len(w["titles"]) > 6 else ""
        note = "" if w["count"] > 1 else '<div class="hand">No two books finished in the same week. Quality over quantity.</div>'
        out += (f'<div class="entry"><span class="tag">BUSIEST WEEK</span>'
                f'<div class="v">{w["count"]} <small>book{"s" if w["count"] != 1 else ""}</small></div>'
                f'<div class="by">finished {rng}</div>{items}{more}{note}</div>')
    else:
        out += '<p class="empty">No finished books to measure yet.</p>'
    if st["streak"]:
        t = st["streak"]
        out += (f'<div class="entry"><span class="tag">LONGEST STREAK</span>'
                f'<div class="v">{t["days"]} <small>day{"s" if t["days"] != 1 else ""}</small></div>'
                f'<div class="by">{fmt_d(t["from"])} to {fmt_d(t["to"])}</div>'
                f'<div class="hand">A book was always on the go.</div></div>')
        if st["dry"]:
            d = st["dry"]
            out += (f'<div class="entry"><span class="tag">LONGEST BREAK</span>'
                    f'<div class="v">{d["days"]} <small>day{"s" if d["days"] != 1 else ""}</small></div>'
                    f'<div class="by">{fmt_d(d["from"])} to {fmt_d(d["to"])}</div>'
                    f'<div class="hand">Finally remembered you had a life?</div></div>')
        else:
            out += '<div class="entry"><span class="tag">LONGEST BREAK</span><div class="hand">Not a single day without a book on the go.</div></div>'
    elif st["wait"]:
        t = st["wait"]
        out += (f'<div class="entry"><span class="tag">LONGEST WAIT</span>'
                f'<div class="v">{t["days"]} <small>day{"s" if t["days"] != 1 else ""}</small></div>'
                f'<div class="by">between finishing {escape(t["after"])} and {escape(t["before"])}</div></div>')
    return out


def hand_setup():
    fam, bold, scale = HAND_FONTS.get(HAND_FONT, (HAND_FONT.replace(" ", "+"), False, 0.9))
    css = (":root{--hand:'" + HAND_FONT + "','Comic Sans MS',cursive;--hand-w:" + ("700" if bold else "400") +
           ";--hs:" + str(scale) + "}"
           "@media (max-width:480px){:root{--hs:" + str(round(scale * PHONE_TEXT_SCALE, 3)) + "}}")
    link = "https://fonts.googleapis.com/css2?family=Special+Elite&family=" + fam + "&family=Literata:wght@400;600&display=swap"
    return css, link


def render(s):
    hand_css, hand_link = hand_setup()
    mx = max(s["months"]) or 1
    chart = "".join(
        f'<div class="mcol{" max" if v == mx and v else ""}"><span>{v}</span><i style="height:{v / mx * 78:.0f}%"></i></div>'
        for v in s["months"])
    labels = "".join(f"<em>{m[:3].upper()}</em>" for m in MONTH_NAMES)
    busy = (f'<p class="hand">Busiest month: {MONTH_NAMES[s["months"].index(mx)]}, with {mx} book{"s" if mx != 1 else ""}.</p>'
            if s["n"] else "")

    pct = min(100, s["n"] / s["goal"] * 100) if s["goal"] else 0
    goal_note = "Goal reached! Gold star for you." if s["n"] >= s["goal"] > 0 else f'{pct:.0f}% of your reading goal'
    avg = f'{s["rating_avg"]}' if s["rating_avg"] is not None else "–"
    rr = s["rereads"]


    def and_list(items):
        items = [escape(i) for i in items]
        return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]

    phase_html = ""
    for pi, w in enumerate(s["phases"], start=1):
        a_, b_ = MONTH_NAMES[w["start"] - 1], MONTH_NAMES[w["end"] - 1]
        span = a_ if w["start"] == w["end"] else f"{a_} to {b_}"
        phase_html += (
            f'<div class="entry"><span class="tag">PHASE {pi}</span>'
            f'<div class="k">{span} was your</div><div class="phase-name">{escape(w["tag"])} phase</div>'
            f'<div class="by">You were really into books like {and_list(w["titles"])}.</div>'
            f'<div class="quip">{escape(phase_comment(w["tag"]))}</div></div>')
    if not phase_html:
        phase_html = '<p class="empty">No phases yet. Add genres or tropes and read a few more books.</p>'

    list_html = ""
    for b in s["books"]:
        d = b["date"]
        when = f"{d:%b} {d.day}".upper() if pd.notna(d) else ""
        again = " &#8635;" if b["reread"] else ""
        list_html += (f'<div class="bl"><span class="d">{when}</span><div><div class="t">{escape(b["title"])}{again}</div>'
                      f'<div class="a">{escape(b["author"])}</div></div></div>')
    if not list_html:
        list_html = '<p class="empty">No finished books found for this year.</p>'
    else:
        list_html = f'<p class="hand">All {s["n"]} books, in the order you finished them.</p>' + list_html

    pages = []  # (title, body)
    pages.append(("CHECKOUT RECORD",
        f'<div class="stat"><div class="k">Books checked out</div><div class="v xl">{s["n"]} <small>of {s["goal"]}</small></div>'
        f'<div class="track"><i style="width:{pct:.0f}%"></i></div><div class="hand">{goal_note}</div></div>'
        '<div class="stat-grid">'
        f'<div class="stat"><div class="k">Pages turned</div><div class="v">{s["pages_total"]:,}</div></div>'
        f'<div class="stat"><div class="k">Average book length</div><div class="v">{s["pages_avg"]} <small>pages</small></div></div>'
        f'<div class="stat"><div class="k">Pages per day</div><div class="v">{s["pages_per_day"]}</div><div class="hand">over {s["days"]} days</div></div>'
        '</div>'))
    pages.append(("BORROWED BOOKS", list_html))
    pages.append(("DATE DUE: BY MONTH",
        f'<div class="mchart">{chart}</div><div class="mlabels">{labels}</div>{busy}'))
    pages.append(("SUBJECT CATALOG",
        f'<div class="sec">GENRES</div>{bars(s["genres"])}<div class="sec">TROPES &amp; THEMES</div>{bars(s["tropes"])}'))
    pages.append(("READING PHASES", phase_html))
    pages.append(("RATINGS DESK",
        f'<div class="stat"><div class="k">Average rating</div><div class="v xl">{avg} <small>/ 5</small></div>'
        + (f'<div class="stars">{stars(s["rating_avg"])}</div>' if s["rating_avg"] is not None else "") + '</div>'
        + entry("HIGHEST RATED", s["top_books"], s["top_rating"]) + entry("LOWEST RATED", s["low_books"], s["low_rating"])))
    def speed_entry(tag, books, days):
        items = ""
        for t, a, pg in books:
            extra = f" &middot; {pg} pages" if pg else ""
            items += f'<div class="bk"><div class="book">{escape(t)}</div><div class="by">by {escape(a)}{extra}</div></div>'
        unit = "day" if days == 1 else "days"
        return f'<div class="entry"><span class="tag">{tag}</span><div class="v">{days} <small>{unit}</small></div>{items}</div>'

    sp = s["speed"]
    if sp["quick"]:
        speed_html = (
        speed_entry("QUICKEST RETURN", sp["quick"], sp["quick_days"])
        + speed_entry("LONGEST LOAN", sp["slow"], sp["slow_days"])
    )
    elif sp["has_start"]:
        speed_html = '<p class="empty">Found start dates, but none of them come before the finish dates. Check the columns.</p>'
    else:
        speed_html = '<p class="empty">To see this page, add a start date column to your sheet (like "Date Started") and run the script again.</p>'
    pages.append(("FASTEST &amp; SLOWEST", speed_html))
    pages.append(("BUSIEST STRETCH", stretch_html(s)))
    

    auth = s["top_authors"]
    if auth:
        heading = "AUTHOR OF THE YEAR" if len(auth) == 1 else f'AUTHORS TIED AT {s["author_n"]} BOOKS'
        author_html = ""
        for name, titles in auth:
            shown = ", ".join(escape(t) for t in titles[:6]) + (f" and {len(titles) - 6} more" if len(titles) > 6 else "")
            author_html += (f'<div class="bk"><div class="book" style="font-size:calc(2.1rem*var(--hs))">{escape(str(name))}</div>'
                            f'<div class="hand">{len(titles)} book{"s" if len(titles) != 1 else ""} this year: {shown}</div></div>')
    else:
        heading, author_html = "AUTHOR OF THE YEAR", '<p class="empty">No author data.</p>'
    pages.append(("AUTHORS IN STOCK", f'<div class="sec">{heading}</div>{author_html}'))
    pages.append(("OVERDUE &amp; RENEWED",
        '<div class="stat-grid">'
        f'<div class="stat"><div class="k">Returned unfinished (DNF)</div><div class="v xl">{s["dnf"]}</div>'
        f'<div class="hand">{"Not a single abandoned book." if not s["dnf"] else "Life is too short for books you are not feeling."}</div></div>'
        f'<div class="stat"><div class="k">Renewed (rereads)</div><div class="v xl">{rr}</div>'
        f'<div class="hand">{"Every book was a first date." if not rr else "Some stories deserve a second visit."}</div></div></div>'))
    pages.append(("YOUR READER TYPE", personality_html(s)))
    pages.append(("RETURN YOUR CARD",
        f'<p class="hand" style="font-size:calc(2.1rem*var(--hs))">see you next year, {escape(NAME)} &#9825;</p>'
        f'<p class="by" style="font-size:.85rem;line-height:1.7">{s["n"]} books &middot; {s["pages_total"]:,} pages &middot; average rating {avg}</p>'
        f'<div class="duebox">DUE BACK {YEAR + 1}</div>'
        '<p><button class="btn" type="button" data-go="0">START OVER &#8634;</button></p>'))

    total = len(pages) + 1
    html_pages = intro_page(s, 0, total)
    for i, (title, body) in enumerate(pages, start=1):
        html_pages += (f'<section class="page"><h1 class="lc-title">{title}</h1>{head_html(i, total)}'
                       f'<div class="pg-body">{body}</div></section>')
    dots = "".join(f'<button class="dot{" on" if k == 0 else ""}" type="button" data-go="{k}" aria-label="Go to page {k + 1}"></button>' for k in range(total))

    return ('<!doctype html><html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>{escape(NAME)}\'s {YEAR} Library Card</title>'
            '<link rel="preconnect" href="https://fonts.googleapis.com">'
            f'<link href="{hand_link}" rel="stylesheet">'
            f'<style>{hand_css}{CSS}{THEME_CSS}</style></head><body>{THEME_HTML}<div class="stage"><div class="lc-frame"><i class="lc-l"></i><i class="lc-r"></i>'
            '<div class="lc-rim"><div class="lc-card"><div class="lc-pages">' + html_pages + '</div>'
            '<div class="lc-nav"><button class="nb" id="prev" type="button" disabled>&#9666; PREV</button>'
            f'<div class="dots">{dots}</div><button class="nb" id="next" type="button">NEXT &#9656;</button></div>'
            '<div class="lc-slam" id="slam"><span id="slamtxt">CHECKED OUT</span></div>'
            '</div></div></div></div>'
            f'<script>{JS}{THEME_JS}</script></body></html>')


# ───────────────────────── 5. RUN ─────────────────────────
if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else SOURCE
    raw = load(path)
    print(f"Rows loaded: {len(raw)}")
    print("Columns found:  ", [c for c in raw.columns if raw[c].notna().any()])
    print("Columns missing:", [c for c in raw.columns if not raw[c].notna().any()])
    print("Start-date column found:", bool(raw["date_started"].notna().any()))
    print("First rows:")
    print(raw.head(3).to_string())
    data = prepare(raw)
    print(f"Rows with a readable date in {YEAR}: {int((data['date_read'].dt.year == YEAR).sum())}")
    stats = compute(data)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(render(stats))
    print(f"Done: {stats['n']} books, {stats['dnf']} DNF. Open {OUT} in your browser.")