"""
Reading Wrapped
---------------
Turns a spreadsheet (.csv / .xlsx) or a Goodreads export into reading_wrapped.html.

Usage:
    pip install pandas openpyxl
    python reading_wrapped.py                 # uses SOURCE below
    python reading_wrapped.py my_books.xlsx   # or pass a file
"""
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

# Column names are matched case-insensitively. Add your own header names
# to any list if your spreadsheet uses something different.
COLUMNS = {
    "title":       ["title", "book", "name"],
    "author":      ["author", "authors"],
    "rating":      ["my rating", "rating", "ratings", "stars", "star rating", "my stars"],
    "pages":       ["number of pages", "pages", "page count"],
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


def prepare(df):
    df = df.copy()
    df["date_read"] = pd.to_datetime(df["date_read"], errors="coerce")
    df["rating"] = pd.to_numeric(df["rating"], errors="coerce").replace(0, pd.NA)
    df["pages"] = pd.to_numeric(df["pages"], errors="coerce")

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


def compute(df):
    read = df[df["is_read"]]
    n = len(read)
    pages = read["pages"].dropna()
    today = date.today()
    days = (today - date(YEAR, 1, 1)).days + 1 if YEAR == today.year else (366 if YEAR % 4 == 0 else 365)

    rated = read.dropna(subset=["rating"])
    top = rated.sort_values(["rating", "pages"], ascending=[False, False]).head(1)
    low = rated.sort_values(["rating", "pages"], ascending=[True, False]).head(1)

    authors = Counter(a for a in read["author"].dropna())
    top_author = authors.most_common(1)[0] if authors else None
    author_books = list(read[read["author"] == top_author[0]]["title"]) if top_author else []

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

    return {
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
        "top": top.iloc[0] if len(top) else None,
        "top_ties": int((rated["rating"] == top.iloc[0]["rating"]).sum()) - 1 if len(top) else 0,
        "low": low.iloc[0] if len(low) else None,
        "low_ties": int((rated["rating"] == low.iloc[0]["rating"]).sum()) - 1 if len(low) else 0,
        "author": top_author,
        "author_books": author_books,
        "series": series_rows,
        "stamps": picks,
    }


# ───────────────────────── 4. HTML ─────────────────────────
CSS = """
:root{--bg:#ece8f5;--ink:#221f3b;--soft:#5d5a7a;--panel:#ffffff;--plum:#4b2e83;--coral:#e8567a;--teal:#1d8a8a;--gold:#e9b44c;--line:#d9d3ea;color-scheme:light}
@media (prefers-color-scheme:dark){:root{--bg:#17142a;--ink:#f1eefb;--soft:#a9a4c8;--panel:#231f40;--plum:#b79cf2;--coral:#ff7d9d;--teal:#4cc7c7;--gold:#f0c566;--line:#37325c;color-scheme:dark}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font-family:'Literata',Georgia,serif;line-height:1.55}
h1,h2,.big{font-family:'Bricolage Grotesque','Helvetica Neue',Arial,sans-serif;margin:0}
main{max-width:860px;margin:0 auto;padding:48px 20px 80px;display:grid;gap:20px}
.hero{padding:40px 0 12px}
.hero h1{font-size:clamp(2.6rem,9vw,5.2rem);line-height:.95;letter-spacing:-.03em;color:var(--plum)}
.hero p{color:var(--soft);font-size:1.1rem;margin:14px 0 0}
section{background:var(--panel);border:1px solid var(--line);border-radius:22px;padding:28px}
h2{font-size:1.15rem;color:var(--soft);font-weight:600;margin-bottom:14px}
.big{font-size:clamp(2.4rem,8vw,4rem);font-weight:800;line-height:1;letter-spacing:-.02em}
.sub{color:var(--soft);margin-top:6px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:20px}
.grid>section{padding:22px}
.progress{height:12px;background:var(--line);border-radius:99px;margin-top:16px;overflow:hidden}
.progress i{display:block;height:100%;background:var(--coral);border-radius:99px}
.row{display:grid;grid-template-columns:minmax(90px,170px) 1fr auto;gap:12px;align-items:center;margin:9px 0;font-size:.95rem}
.bar{height:14px;background:var(--line);border-radius:99px;overflow:hidden}
.bar i{display:block;height:100%;border-radius:99px;background:var(--teal)}
.row b{font-variant-numeric:tabular-nums;font-weight:600;white-space:nowrap}
.months{display:flex;align-items:flex-end;gap:8px;height:190px;margin-top:10px}
.months div{flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%;font-size:.8rem;color:var(--soft)}
.months i{width:100%;background:var(--plum);border-radius:8px 8px 3px 3px;min-height:3px}
.months span{margin-bottom:4px;color:var(--ink);font-weight:600}
.book{font-family:'Bricolage Grotesque',sans-serif;font-size:1.5rem;font-weight:700;line-height:1.2}
.stars{color:var(--gold);font-size:1.3rem;letter-spacing:2px}
.empty{color:var(--soft);font-style:italic}
"""


def bars(rows, colour="var(--teal)", pct=True):
    if not rows:
        return '<p class="empty">No data found for this one. Check the column in your spreadsheet.</p>'
    mx = max(r[1] for r in rows) or 1
    out = []
    for r in rows:
        label, n = r[0], r[1]
        txt = f"{n} · {r[2]:.0f}%" if pct and len(r) > 2 else f"{n}"
        out.append(
            f'<div class="row"><span>{escape(str(label))}</span>'
            f'<div class="bar"><i style="width:{n / mx * 100:.1f}%;background:{colour}"></i></div>'
            f"<b>{txt}</b></div>"
        )
    return "".join(out)


def stars(r):
    full = int(round(float(r)))
    return "★" * full + "☆" * (5 - full)


def book_card(title, row, ties):
    if row is None:
        return '<p class="empty">No rated books yet.</p>'
    extra = f'<div class="sub">+{ties} other book{"s" if ties != 1 else ""} tied at this rating</div>' if ties else ""
    return (f'<div class="book">{escape(str(row["title"]))}</div>'
            f'<div class="sub">{escape(str(row["author"]))}</div>'
            f'<div class="stars">{stars(row["rating"])}</div>{extra}')


LANDING_CSS = """
#wrapped{display:none}
#wrapped.show{display:block;animation:fadein .7s ease}
@keyframes fadein{from{opacity:0}to{opacity:1}}
.landing{--rose-dark:#a8325c;--rose-mid:#ee93b3;--paper:#fff7f1;--red:#c4284f;--ink:#2b1830;--row:54px;
  position:fixed;inset:0;z-index:50;overflow:auto;display:flex;padding:28px 14px;
  background:#f6b8cc;transition:opacity .6s ease,visibility .6s}
.landing.gone{opacity:0;visibility:hidden;pointer-events:none}
.lc-frame{position:relative;margin:auto;width:min(94vw,540px);background:var(--rose-dark);padding:18px;border-radius:6px;box-shadow:0 18px 40px rgba(120,30,70,.28)}
.lc-frame::before,.lc-frame::after{content:"";position:absolute;left:0;right:0;height:18px;
  background:radial-gradient(circle at 50% 0,var(--rose-mid) 0 8px,transparent 9px) 0 0/26px 18px repeat-x}
.lc-frame::before{top:0}
.lc-frame::after{bottom:0;transform:scaleY(-1)}
.lc-l,.lc-r{position:absolute;top:0;bottom:0;width:18px;
  background:radial-gradient(circle at 0 50%,var(--rose-mid) 0 8px,transparent 9px) 0 0/18px 26px repeat-y}
.lc-l{left:0}.lc-r{right:0;transform:scaleX(-1)}
.lc-rim{background:var(--rose-mid);padding:14px}
.lc-card{position:relative;overflow:hidden;background:var(--paper);color:var(--ink);padding:20px 18px 18px}
.lc-title{font-family:'Special Elite','Courier New',monospace;font-weight:400;font-size:clamp(1.8rem,8vw,2.7rem);letter-spacing:.08em;text-align:center;margin:0 0 14px;color:var(--ink)}
.lc-head{display:grid;grid-template-columns:1fr 1fr 2fr 2fr;height:56px;border:1px solid #7a5560;font-family:'Special Elite',monospace;font-size:.62rem;letter-spacing:.05em}
.lc-head span{padding:5px 6px;border-right:1px solid #7a5560}
.lc-head span:last-child{border-right:0;color:var(--red);font-size:1.4rem;display:flex;align-items:center;justify-content:center;letter-spacing:.04em}
.lc-head span:nth-child(3){display:flex;align-items:flex-end;justify-content:flex-end;font-size:.58rem;color:#7a5560}
.lc-cols,.lc-body{display:grid;grid-template-columns:88px 1fr 70px}
.lc-cols{font-family:'Special Elite',monospace;font-size:.62rem;letter-spacing:.05em;padding:8px 0 4px;border-bottom:1px solid #7a5560;text-align:center}
.lc-body{min-height:calc(var(--row) * 7);
  background:repeating-linear-gradient(to bottom,transparent 0,transparent calc(var(--row) - 1px),#c9b8b0 calc(var(--row) - 1px),#c9b8b0 var(--row))}
.lc-mid{border-left:1px solid #7a5560;border-right:1px solid #7a5560;padding:0 6px}
.st{height:var(--row);display:flex;align-items:center;justify-content:center;font-family:'Special Elite',monospace;font-size:.7rem;letter-spacing:.03em;color:#4a3a45}
.st.red{color:var(--red);font-weight:700;transform:rotate(-2deg)}
.lc-ask{font-family:'Caveat','Comic Sans MS',cursive;font-weight:700;font-size:clamp(1.9rem,8vw,2.5rem);line-height:var(--row);margin:0}
.lc-btn{font-family:'Special Elite',monospace;font-size:1rem;letter-spacing:.08em;color:var(--red);background:transparent;
  border:2.5px solid var(--red);border-radius:4px;padding:10px 16px;margin:6px 0 0 4px;cursor:pointer;transform:rotate(-2deg);transition:background .2s,color .2s}
.lc-btn:hover,.lc-btn:focus-visible{background:var(--red);color:var(--paper);outline:none}
.lc-note{font-family:'Caveat',cursive;font-size:1.4rem;line-height:var(--row);margin:0;color:#6b4a5c}
.lc-foot{margin-top:14px}
.lc-slam{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;pointer-events:none}
.lc-slam span{opacity:0;font-family:'Special Elite',monospace;font-size:clamp(2rem,10vw,3.3rem);letter-spacing:.06em;color:var(--red);
  border:5px solid var(--red);padding:6px 16px;border-radius:6px;background:rgba(255,247,241,.55);transform:rotate(-12deg)}
.stamped .lc-slam span{animation:slam .45s cubic-bezier(.2,1.4,.4,1) forwards}
@keyframes slam{from{opacity:0;transform:scale(2.4) rotate(-12deg)}to{opacity:.93;transform:scale(1) rotate(-12deg)}}
@media (max-width:480px){.lc-cols,.lc-body{grid-template-columns:64px 1fr 30px}.st{font-size:.58rem}.lc-cols{font-size:.5rem}.lc-frame{padding:16px}.lc-rim{padding:10px}.lc-card{padding:16px 12px 14px}}
@media (prefers-reduced-motion:reduce){.stamped .lc-slam span{animation-duration:.01s}.landing,#wrapped.show{transition:none;animation:none}}
"""

LANDING_JS = """<script>
(function(){
  var landing=document.getElementById('landing'),card=document.getElementById('lc-card'),
      btn=document.getElementById('lc-go'),wrapped=document.getElementById('wrapped');
  btn.addEventListener('click',function(){
    if(card.classList.contains('stamped'))return;
    card.classList.add('stamped');
    setTimeout(function(){wrapped.classList.add('show');window.scrollTo(0,0);landing.classList.add('gone');},900);
  });
})();
</script>"""


def landing_html(s):
    num = f"{date.today():%m%d%y}"
    slots = [0, 1, 3, 5, 6]
    rows = [""] * 7
    for i, stamp in enumerate(s["stamps"][:len(slots)]):
        rows[slots[i]] = (stamp, "red" if i % 2 == 0 else "")
    left = "".join(
        f'<div class="st {r[1]}">{escape(r[0])}</div>' if r else '<div class="st"></div>' for r in rows
    )
    head = f'<div class="lc-head"><span>DATE</span><span>ISSUED</span><span>{YEAR} READING</span><span>{num}</span></div>'
    return (
        '<div class="landing" id="landing"><div class="lc-frame"><i class="lc-l"></i><i class="lc-r"></i>'
        '<div class="lc-rim"><div class="lc-card" id="lc-card">'
        '<h1 class="lc-title">LIBRARY CARD</h1>' + head +
        '<div class="lc-cols"><span>DATE DUE</span><span>TITLE</span><span>DATE RETURNED</span></div>'
        f'<div class="lc-body"><div class="lc-left">{left}</div>'
        '<div class="lc-mid"><p class="lc-ask">Would you like to check out your library card?</p>'
        '<button class="lc-btn" id="lc-go" type="button">YES, CHECK ME OUT &#9825;</button>'
        '<p class="lc-note">no late fees, ever</p></div><div class="lc-right"></div></div>'
        '<div class="lc-foot">' + head + '</div>'
        '<div class="lc-slam"><span>CHECKED OUT</span></div>'
        '</div></div></div></div>'
        '<noscript><style>#wrapped{display:block}.landing{display:none}</style></noscript>'
    )


def render(s):
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    mx = max(s["months"]) or 1
    months = "".join(
        f'<div><span>{v}</span><i style="height:{v / mx * 80:.0f}%"></i>{m}</div>'
        for m, v in zip(month_names, s["months"])
    )
    goal_pct = min(100, s["n"] / s["goal"] * 100) if s["goal"] else 0
    author = (f'<div class="big">{escape(str(s["author"][0]))}</div>'
              f'<div class="sub">{s["author"][1]} book{"s" if s["author"][1] != 1 else ""} this year: '
              f'{escape(", ".join(map(str, s["author_books"][:4])))}</div>') if s["author"] else '<p class="empty">No author data.</p>'
    rr = s["rereads"]
    reread_txt = f'<div class="big">{"Yes" if rr else "No"}</div><div class="sub">{rr} reread{"s" if rr != 1 else ""} this year</div>'
    avg = f'{s["rating_avg"]}' if s["rating_avg"] is not None else "–"

    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>My {YEAR} Reading Wrapped</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:wght@600;700;800&family=Literata:wght@400;600&family=Special+Elite&family=Caveat:wght@600;700&display=swap" rel="stylesheet">
<style>{CSS}{LANDING_CSS}</style></head><body>{landing_html(s)}<div id="wrapped"><main>
<div class="hero"><h1>Your {YEAR}<br>in books</h1><p>{s["n"]} finished, {s["pages_total"]:,} pages turned.</p></div>

<section><h2>Books read</h2><div class="big">{s["n"]} <span style="font-size:.4em;color:var(--soft)">of {s["goal"]}</span></div>
<div class="sub">{goal_pct:.0f}% of your reading goal</div><div class="progress"><i style="width:{goal_pct:.0f}%"></i></div></section>

<div class="grid">
<section><h2>Pages read</h2><div class="big">{s["pages_total"]:,}</div></section>
<section><h2>Average book length</h2><div class="big">{s["pages_avg"]}</div><div class="sub">pages</div></section>
<section><h2>Pages per day</h2><div class="big">{s["pages_per_day"]}</div><div class="sub">over {s["days"]} days</div></section>
<section><h2>Average rating</h2><div class="big">{avg}</div><div class="sub">out of 5</div></section>
<section><h2>Did not finish</h2><div class="big">{s["dnf"]}</div></section>
<section><h2>Rereads</h2>{reread_txt}</section>
</div>

<section><h2>Books per month</h2><div class="months">{months}</div></section>
<section><h2>Genres</h2>{bars(s["genres"], "var(--teal)")}</section>
<section><h2>Tropes and themes</h2>{bars(s["tropes"], "var(--coral)")}</section>

<div class="grid">
<section><h2>Your top rated</h2>{book_card("top", s["top"], s["top_ties"])}</section>
<section><h2>Your lowest rated</h2>{book_card("low", s["low"], s["low_ties"])}</section>
</div>

<section><h2>Most read author</h2>{author}</section>
<section><h2>Standalones vs series</h2>{bars([(k, v, v / max(1, sum(x[1] for x in s["series"])) * 100) for k, v in s["series"]], "var(--plum)")}</section>
</main></div>{LANDING_JS}</body></html>"""


# ───────────────────────── 5. RUN ─────────────────────────
if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else SOURCE
    raw = load(path)
    print(f"Rows loaded: {len(raw)}")
    print("Columns found:  ", [c for c in raw.columns if raw[c].notna().any()])
    print("Columns missing:", [c for c in raw.columns if not raw[c].notna().any()])
    print("First rows:")
    print(raw.head(3).to_string())
    data = prepare(raw)
    print(f"Rows with a readable date in {YEAR}: {int((data['date_read'].dt.year == YEAR).sum())}")
    stats = compute(data)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(render(stats))
    print(f"Done: {stats['n']} books, {stats['dnf']} DNF. Open {OUT} in your browser.")