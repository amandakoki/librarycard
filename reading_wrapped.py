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
NAME = "koki"                # name shown on the library card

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
.page.on{display:flex;animation:pagein .35s ease}
@keyframes pagein{from{opacity:0}to{opacity:1}}
.lc-title{font-family:'Special Elite','Courier New',monospace;font-weight:400;font-size:clamp(1.5rem,6.5vw,2.3rem);letter-spacing:.08em;text-align:center;margin:0 0 12px}
.lc-head{display:grid;grid-template-columns:1.6fr .8fr 1.3fr 1.3fr;height:58px;flex:none;border:1px solid var(--muted);font-family:'Special Elite',monospace;font-size:.58rem;letter-spacing:.05em}
.lc-head span{padding:5px 7px;border-right:1px solid var(--muted);overflow:hidden}
.lc-head span:last-child{border-right:0;color:var(--red);font-size:1.3rem;display:flex;align-items:center;justify-content:center}
.lc-head span:nth-child(3){display:flex;align-items:flex-end;justify-content:flex-end;color:var(--muted)}
.lc-head b{display:block;font-family:'Caveat',cursive;font-weight:700;font-size:1.65rem;line-height:1.05;color:var(--ink);letter-spacing:0}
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
.lc-ask{font-family:'Caveat','Comic Sans MS',cursive;font-weight:700;font-size:clamp(1.8rem,7.5vw,2.4rem);line-height:var(--row);margin:0}
.lc-note{font-family:'Caveat',cursive;font-size:1.4rem;line-height:var(--row);margin:0;color:#6b4a5c}

/* buttons */
.btn,.nb{font-family:'Special Elite',monospace;letter-spacing:.08em;color:var(--red);background:transparent;border:2.5px solid var(--red);border-radius:4px;cursor:pointer;transition:background .2s,color .2s}
.btn{font-size:1rem;padding:10px 16px;margin:6px 0 0 4px;transform:rotate(-2deg)}
.nb{font-size:.78rem;padding:8px 12px;border-width:2px}
.btn:hover,.btn:focus-visible,.nb:hover:not(:disabled),.nb:focus-visible{background:var(--red);color:var(--paper);outline:none}
.nb:disabled{opacity:.28;cursor:default}
.lc-nav{flex:none;display:flex;align-items:center;justify-content:space-between;gap:8px;border-top:1px solid var(--muted);padding-top:10px;margin-top:8px}
.dots{display:flex;gap:7px;flex-wrap:wrap;justify-content:center}
.dot{width:14px;height:14px;border-radius:50%;border:2px solid var(--red);background:transparent;padding:0;cursor:pointer}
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
.hand{font-family:'Caveat',cursive;font-weight:700;font-size:1.45rem;line-height:1.2;color:#5b3b4c}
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
.book{font-family:'Caveat',cursive;font-weight:700;font-size:1.9rem;line-height:1.1}
.by{font-family:'Special Elite',monospace;font-size:.72rem;color:var(--muted);margin-top:2px}
.stars{color:var(--pink);font-size:1.3rem;letter-spacing:3px;margin-top:4px}
.empty{font-family:'Caveat',cursive;font-size:1.4rem;color:var(--muted)}
.duebox{display:inline-block;border:4px double var(--red);color:var(--red);font-family:'Special Elite',monospace;letter-spacing:.1em;padding:8px 16px;transform:rotate(-4deg);margin:14px 0 8px;font-size:1.1rem}
@media (max-width:480px){.lc-cols,.lc-body{grid-template-columns:64px 1fr 28px}.st{font-size:.56rem}.lc-frame{padding:16px}.lc-rim{padding:10px}.lc-card{padding:14px 10px 10px}
  .nb{padding:7px 8px;font-size:.68rem}.lc-head{font-size:.5rem}.lc-head b{font-size:1.35rem}.lc-head span:last-child{font-size:1rem}}
@media (prefers-reduced-motion:reduce){.page.on{animation:none}.lc-slam span{animation-duration:.01s!important}}
"""

JS = """
(function(){
  var pages=[].slice.call(document.querySelectorAll('.page')),dots=[].slice.call(document.querySelectorAll('.dot')),
      prev=document.getElementById('prev'),next=document.getElementById('next'),
      slam=document.getElementById('slam'),slamTxt=document.getElementById('slamtxt'),
      cur=0,busy=false,n=pages.length,
      reduce=window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches,
      fwd=['CHECKED OUT','STAMPED','DUE SOON','RENEWED'],fi=0;
  function show(i){
    pages.forEach(function(p,k){p.classList.toggle('on',k===i);p.setAttribute('aria-hidden',k===i?'false':'true');});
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
    setTimeout(function(){cur=to;show(cur);slam.className='lc-slam out';},430);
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
  var x0=null;
  document.addEventListener('touchstart',function(e){x0=e.touches[0].clientX;},{passive:true});
  document.addEventListener('touchend',function(e){
    if(x0===null)return;var dx=e.changedTouches[0].clientX-x0;x0=null;
    if(Math.abs(dx)>60)step(dx<0?1:-1);
  },{passive:true});
  show(0);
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


def entry(tag, row, ties):
    if row is None:
        return f'<div class="entry"><span class="tag">{tag}</span><p class="empty">No rated books yet.</p></div>'
    extra = (f'<div class="hand">+{ties} other book{"s" if ties != 1 else ""} tied at this rating</div>' if ties else "")
    return (f'<div class="entry"><span class="tag">{tag}</span><div class="book">{escape(str(row["title"]))}</div>'
            f'<div class="by">by {escape(str(row["author"]))}</div><div class="stars">{stars(row["rating"])}</div>{extra}</div>')


def head_html(i, total):
    return (f'<div class="lc-head"><span>BORROWER<b>{escape(NAME)}</b></span><span>PAGE<b>{i + 1}/{total}</b></span>'
            f'<span>{YEAR} READING</span><span>{date.today():%m%d%y}</span></div>')


def intro_page(s, i, total):
    slots = [0, 1, 3, 5, 6]
    rows = [None] * 7
    for k, stamp in enumerate(s["stamps"][:len(slots)]):
        rows[slots[k]] = (stamp, "red" if k % 2 == 0 else "")
    left = "".join(f'<div class="st {r[1]}">{escape(r[0])}</div>' if r else '<div class="st"></div>' for r in rows)
    return ('<section class="page"><h1 class="lc-title">LIBRARY CARD</h1>' + head_html(i, total) +
            '<div class="lc-cols"><span>DATE DUE</span><span>TITLE</span><span>BACK</span></div>'
            f'<div class="lc-body"><div>{left}</div><div class="lc-mid">'
            '<p class="lc-ask">Would you like to check out your library card?</p>'
            '<button class="btn" type="button" data-go="next">YES, CHECK ME OUT &#9825;</button>'
            '<p class="lc-note">no late fees, ever</p></div><div></div></div></section>')


def render(s):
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
    a = s["author"]

    pages = []  # (title, body)
    pages.append(("CHECKOUT RECORD",
        f'<div class="stat"><div class="k">Books checked out</div><div class="v xl">{s["n"]} <small>of {s["goal"]}</small></div>'
        f'<div class="track"><i style="width:{pct:.0f}%"></i></div><div class="hand">{goal_note}</div></div>'
        '<div class="stat-grid">'
        f'<div class="stat"><div class="k">Pages turned</div><div class="v">{s["pages_total"]:,}</div></div>'
        f'<div class="stat"><div class="k">Average book length</div><div class="v">{s["pages_avg"]} <small>pages</small></div></div>'
        f'<div class="stat"><div class="k">Pages per day</div><div class="v">{s["pages_per_day"]}</div><div class="hand">over {s["days"]} days</div></div>'
        '</div>'))
    pages.append(("DATE DUE: BY MONTH",
        f'<div class="mchart">{chart}</div><div class="mlabels">{labels}</div>{busy}'))
    pages.append(("SUBJECT CATALOG",
        f'<div class="sec">GENRES</div>{bars(s["genres"])}<div class="sec">TROPES &amp; THEMES</div>{bars(s["tropes"])}'))
    pages.append(("RATINGS DESK",
        f'<div class="stat"><div class="k">Average rating</div><div class="v xl">{avg} <small>/ 5</small></div>'
        + (f'<div class="stars">{stars(s["rating_avg"])}</div>' if s["rating_avg"] is not None else "") + '</div>'
        + entry("HIGHEST RATED", s["top"], s["top_ties"]) + entry("LOWEST RATED", s["low"], s["low_ties"])))
    pages.append(("MOST BORROWED",
        '<div class="sec">AUTHOR OF THE YEAR</div>'
        + (f'<div class="book" style="font-size:2.3rem">{escape(str(a[0]))}</div>'
           f'<div class="hand">{a[1]} book{"s" if a[1] != 1 else ""} this year: {escape(", ".join(map(str, s["author_books"][:4])))}</div>'
           if a else '<p class="empty">No author data.</p>')
        + '<div class="sec">STANDALONES VS SERIES</div>'
        + bars([(k, v, v / max(1, sum(x[1] for x in s["series"])) * 100) for k, v in s["series"]])))
    pages.append(("OVERDUE &amp; RENEWED",
        '<div class="stat-grid">'
        f'<div class="stat"><div class="k">Returned unfinished (DNF)</div><div class="v xl">{s["dnf"]}</div>'
        f'<div class="hand">{"Not a single abandoned book." if not s["dnf"] else "Life is too short for books you are not feeling."}</div></div>'
        f'<div class="stat"><div class="k">Renewed (rereads)</div><div class="v xl">{rr}</div>'
        f'<div class="hand">{"Every book was a first date." if not rr else "Some stories deserve a second visit."}</div></div></div>'))
    pages.append(("RETURN YOUR CARD",
        f'<p class="hand" style="font-size:2.1rem">see you next year, {escape(NAME)} &#9825;</p>'
        f'<p class="by" style="font-size:.85rem;line-height:1.7">{s["n"]} books &middot; {s["pages_total"]:,} pages &middot; average rating {avg}</p>'
        f'<div class="duebox">DUE BACK {YEAR + 1}</div>'
        '<p><button class="btn" type="button" data-go="0">START OVER &#8634;</button></p>'))

    total = len(pages) + 1
    html_pages = intro_page(s, 0, total)
    for i, (title, body) in enumerate(pages, start=1):
        html_pages += (f'<section class="page"><h1 class="lc-title">{title}</h1>{head_html(i, total)}'
                       f'<div class="pg-body">{body}</div></section>')
    dots = "".join(f'<button class="dot" type="button" data-go="{k}" aria-label="Go to page {k + 1}"></button>' for k in range(total))

    return ('<!doctype html><html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>{escape(NAME)}\'s {YEAR} Library Card</title>'
            '<link rel="preconnect" href="https://fonts.googleapis.com">'
            '<link href="https://fonts.googleapis.com/css2?family=Special+Elite&family=Caveat:wght@600;700&family=Literata:wght@400;600&display=swap" rel="stylesheet">'
            f'<style>{CSS}</style></head><body><div class="stage"><div class="lc-frame"><i class="lc-l"></i><i class="lc-r"></i>'
            '<div class="lc-rim"><div class="lc-card"><div class="lc-pages">' + html_pages + '</div>'
            '<div class="lc-nav"><button class="nb" id="prev" type="button">&#9666; PREV</button>'
            f'<div class="dots">{dots}</div><button class="nb" id="next" type="button">NEXT &#9656;</button></div>'
            '<div class="lc-slam" id="slam"><span id="slamtxt">CHECKED OUT</span></div>'
            '</div></div></div></div>'
            f'<script>{JS}</script></body></html>')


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