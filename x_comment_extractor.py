#!/usr/bin/env python3
"""
X Comment Profile Extractor
===========================
Simple GUI tool: give it an X (Twitter) post URL and it collects the accounts that
replied to it, then saves a Word (.docx) table in the same layout as Sample.docx
(plus a page of post statistics at the end):

    S.No | Account/URL | Account title | Platform | Post
    1    | reply URL   | Name @handle  | X        | screenshot of the reply

Two ways to collect (choose in the GUI):
  1. Browser login (FREE, no token)  - opens a real browser window, you log in to X
                                       once with your own account, the session is saved.
  2. API token (PAID X API access)   - paste a Bearer Token. No screenshots; the reply
                                       text is written in the Post column instead.

Setup (once):
    pip install playwright python-docx requests
    playwright install chromium        # skip if Google Chrome or Edge is installed

Run:
    python x_comment_extractor.py
"""
import io
import queue
import re
import threading
import time
import tkinter as tk
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

APP_DIR = Path.home() / ".x_comment_extractor"
PROFILE_DIR = APP_DIR / "browser_profile"

# ---- layout constants copied from Sample.docx (widths in DXA, 1440 = 1 inch) ----
COL_WIDTHS = [978, 3931, 2293, 1644, 2780]
HEADERS = ["S.No", "Account/URL", "Account title", "Platform", "Post"]
SCREENSHOT_WIDTH_IN = 1.7  # fits inside the "Post" column cell


# =====================================================================================
#  Helpers
# =====================================================================================
def parse_post_url(url: str):
    """Return (author_handle, post_id) from an x.com / twitter.com status URL."""
    m = re.search(r"(?:x|twitter)\.com/([^/?#]+)/status(?:es)?/(\d+)", url.strip())
    if not m:
        raise ValueError("That does not look like an X post URL "
                         "(expected https://x.com/<user>/status/<id>).")
    return m.group(1), m.group(2)



# =====================================================================================
#  Post statistics
# =====================================================================================
def _num(s):
    s = s.replace(",", "").strip()
    mult = 1
    if s and s[-1] in "KkMmBb":
        mult = {"k": 1e3, "m": 1e6, "b": 1e9}[s[-1].lower()]
        s = s[:-1]
    try:
        return int(float(s) * mult)
    except ValueError:
        return None


def parse_root_stats(raw):
    """Turn the post's aria-label ('3 replies, 15 reposts, 99 likes, ... views') into numbers."""
    out = {"posted_at": raw.get("dt", ""), "author": raw.get("name", "")}
    keys = {"repl": "replies", "repost": "reposts", "like": "likes",
            "bookmark": "bookmarks", "view": "views", "quote": "quotes"}
    for num, word in re.findall(r"(\d[\d,\.]*[KMBkmb]?)\s+(repl|repost|like|bookmark|view|quote)",
                                raw.get("label", "")):
        out[keys[word]] = _num(num)
    return out


PKT = timezone(timedelta(hours=5))  # Pakistan time, no DST


def _to_pkt(iso):
    try:
        return datetime.fromisoformat(iso.replace("Z", "+00:00")).astimezone(PKT)
    except Exception:  # noqa: BLE001
        return None


def compute_stats(rows, stats):
    """Return (post_rows, comment_rows, top_commenters, per_day) as lists of (label, value)."""
    def g(k):
        v = stats.get(k)
        return f"{v:,}" if isinstance(v, int) else "n/a"

    posted = _to_pkt(stats.get("posted_at", ""))
    nums = [stats.get(k) or 0 for k in ("likes", "reposts", "replies", "quotes", "bookmarks")]
    views = stats.get("views")
    eng = f"{sum(nums) / views * 100:.2f}%" if views else "n/a"
    post_rows = [
        ("Post URL", stats.get("url", "")),
        ("Posted by", stats.get("author", "") or "n/a"),
        ("Posted at (PKT)", posted.strftime("%d-%b-%Y %I:%M %p") if posted else "n/a"),
        ("Views", g("views")), ("Likes", g("likes")), ("Reposts", g("reposts")),
        ("Replies (as shown by X)", g("replies")), ("Quotes", g("quotes")),
        ("Bookmarks", g("bookmarks")), ("Engagement rate (interactions / views)", eng),
    ]
    handles = Counter(r["handle"].lower() for r in rows)
    comment_rows = [
        ("Comments collected", f"{len(rows):,}"),
        ("Unique commenting accounts", f"{len(handles):,}"),
        ("Accounts that commented more than once", f"{sum(1 for c in handles.values() if c > 1):,}"),
    ]
    if stats.get("reposters_collected") is not None:
        comment_rows.append(("Reposting accounts collected", f"{stats['reposters_collected']:,}"))
    top = [(f"@{h}", str(c)) for h, c in handles.most_common(10)]
    days = Counter()
    for r in rows:
        d = _to_pkt(r.get("dt", ""))
        if d:
            days[d.strftime("%Y-%m-%d")] += 1
    return post_rows, comment_rows, top, sorted((k, str(v)) for k, v in days.items())


def stats_text(rows, stats):
    post_rows, comment_rows, top, per_day = compute_stats(rows, stats)
    out = ["POST STATISTICS"] + [f"  {k}: {v}" for k, v in post_rows]
    out += ["COMMENT STATISTICS"] + [f"  {k}: {v}" for k, v in comment_rows]
    out += ["MOST ACTIVE COMMENTERS"] + [f"  {k}: {v}" for k, v in top]
    out += ["COMMENTS PER DAY (PKT)"] + [f"  {k}: {v}" for k, v in per_day]
    return "\n".join(out)


# =====================================================================================
#  Mode 1: Browser login (free)
# =====================================================================================
def _launch(pw, headless=False):
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    kw = dict(
        user_data_dir=str(PROFILE_DIR),
        headless=headless,
        viewport={"width": 1000, "height": 900},
        color_scheme="dark",
        locale="en-US",
        args=["--disable-blink-features=AutomationControlled"],
        ignore_default_args=["--enable-automation"],
    )
    last = None
    # Prefer an installed Chrome/Edge (no download needed), then Playwright's Chromium.
    for channel in ("chrome", "msedge", None):
        try:
            if channel:
                return pw.chromium.launch_persistent_context(channel=channel, **kw)
            return pw.chromium.launch_persistent_context(**kw)
        except Exception as e:  # noqa: BLE001
            last = e
    raise RuntimeError(
        "Could not start a browser. Install Chrome/Edge, or run: playwright install chromium\n"
        f"({last})")


def login_flow(log, stop):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        ctx = _launch(pw)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto("https://x.com/login")
        log("Browser opened. Log in to X in that window (it closes by itself when done).")
        deadline = time.time() + 600
        while time.time() < deadline and not stop.is_set():
            try:
                if any(c["name"] == "auth_token" for c in ctx.cookies("https://x.com")):
                    log("Login detected - session saved for next time.")
                    time.sleep(3)
                    break
                if not ctx.pages:
                    log("Browser window was closed.")
                    break
            except Exception:  # noqa: BLE001
                break
            time.sleep(2)
        try:
            ctx.close()
        except Exception:  # noqa: BLE001
            pass


_EXTRACT_JS = """
el => {
  const t = el.querySelector('time');
  const a = t ? t.closest('a') : null;
  const href = a ? a.getAttribute('href') : null;
  const un = el.querySelector('[data-testid="User-Name"]');
  let name = '';
  if (un) {
    const link = un.querySelector('a');
    name = (link ? link.innerText : un.innerText).split('\\n')[0].trim();
  }
  const tx = el.querySelector('[data-testid="tweetText"]');
  return {href: href, name: name, text: tx ? tx.innerText : '',
          dt: t ? t.getAttribute('datetime') : ''};
}
"""

_ROOT_JS = """
el => {
  const g = el.querySelector('div[role="group"][aria-label]');
  const t = el.querySelector('time');
  const un = el.querySelector('[data-testid="User-Name"]');
  return {label: g ? g.getAttribute('aria-label') : '',
          dt: t ? t.getAttribute('datetime') : '',
          name: un ? un.innerText.split('\\n').slice(0, 2).join(' ') : ''};
}
"""


def scrape_browser(post_url, max_replies, log, progress, stop):
    from playwright.sync_api import sync_playwright
    _, root_id = parse_post_url(post_url)
    results, seen = [], {root_id}
    stats = {"url": post_url}

    with sync_playwright() as pw:
        ctx = _launch(pw)
        try:
            if not any(c["name"] == "auth_token" for c in ctx.cookies("https://x.com")):
                raise RuntimeError("Not logged in. Click '1. Login to X' first.")
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            log("Opening post ...")
            page.goto(post_url, wait_until="domcontentloaded")
            page.wait_for_selector('article[data-testid="tweet"]', timeout=45000)
            page.add_style_tag(content=(
                '[data-testid="BottomBar"], header[role="banner"]{display:none!important}'))
            time.sleep(2)

            try:
                root = page.locator('article[data-testid="tweet"]').first
                stats.update(parse_root_stats(root.evaluate(_ROOT_JS)))
                try:
                    stats["png"] = root.screenshot(type="png")
                except Exception:  # noqa: BLE001
                    pass
                log(f"Post stats: {stats.get('views', 'n/a')} views, {stats.get('likes', 'n/a')} likes, "
                    f"{stats.get('reposts', 'n/a')} reposts, {stats.get('replies', 'n/a')} replies")
            except Exception:  # noqa: BLE001
                log("Could not read the post's statistics from the page.")

            stagnant = 0
            while len(results) < max_replies and stagnant < 8 and not stop.is_set():
                arts = page.locator('article[data-testid="tweet"]')
                new = 0
                for i in range(arts.count()):
                    if len(results) >= max_replies or stop.is_set():
                        break
                    art = arts.nth(i)
                    try:
                        info = art.evaluate(_EXTRACT_JS)
                        m = re.match(r"/([^/]+)/status/(\d+)", info.get("href") or "")
                        if not m or m.group(2) in seen:
                            continue
                        handle, sid = m.group(1), m.group(2)
                        seen.add(sid)
                        art.evaluate("e => e.scrollIntoView({block:'center'})")
                        time.sleep(0.5)
                        png = art.screenshot(type="png")
                    except Exception:  # noqa: BLE001  (element vanished while scrolling)
                        continue
                    results.append({
                        "id": sid,
                        "url": f"https://x.com/{handle}/status/{sid}",
                        "name": info.get("name") or handle,
                        "handle": handle,
                        "text": info.get("text", ""),
                        "dt": info.get("dt", ""),
                        "png": png,
                    })
                    new += 1
                    progress(len(results), max_replies)
                    log(f"  #{len(results)}  @{handle}")

                # expand collapsed reply groups if present
                try:
                    btn = page.get_by_text(
                        re.compile(r"^Show (more|additional) replies", re.I)).first
                    if btn.is_visible(timeout=300):
                        btn.click()
                        time.sleep(1.5)
                except Exception:  # noqa: BLE001
                    pass

                page.mouse.wheel(0, 900)
                time.sleep(1.6)
                stagnant = 0 if new else stagnant + 1
        finally:
            ctx.close()
    return results, stats


# =====================================================================================
#  Mode 2: X API (paid token)
# =====================================================================================
def scrape_api(post_url, token, max_replies, log, progress, stop):
    import requests
    _, root_id = parse_post_url(post_url)
    headers = {"Authorization": f"Bearer {token.strip()}"}
    params = {
        "query": f"conversation_id:{root_id} -is:retweet",
        "max_results": 100,
        "tweet.fields": "author_id,created_at",
        "expansions": "author_id",
        "user.fields": "name,username",
    }
    results = []
    stats = {"url": post_url}
    try:
        rr = requests.get(f"https://api.x.com/2/tweets/{root_id}", headers=headers, timeout=30, params={
            "tweet.fields": "public_metrics,created_at", "expansions": "author_id",
            "user.fields": "name,username"})
        if rr.status_code == 200 and "data" in rr.json():
            j = rr.json()
            pm = j["data"].get("public_metrics", {})
            au = (j.get("includes", {}).get("users") or [{}])[0]
            stats.update({"posted_at": j["data"].get("created_at", ""),
                          "author": f"{au.get('name', '')} @{au.get('username', '')}",
                          "views": pm.get("impression_count"), "likes": pm.get("like_count"),
                          "reposts": pm.get("retweet_count"), "replies": pm.get("reply_count"),
                          "quotes": pm.get("quote_count"), "bookmarks": pm.get("bookmark_count")})
    except Exception:  # noqa: BLE001
        log("Could not read the post's statistics from the API.")
    while len(results) < max_replies and not stop.is_set():
        r = requests.get("https://api.x.com/2/tweets/search/recent",
                         headers=headers, params=params, timeout=30)
        if r.status_code != 200:
            raise RuntimeError(f"X API error {r.status_code}: {r.text[:300]}\n"
                               "(Search needs a paid API tier; it only covers the last 7 days.)")
        data = r.json()
        users = {u["id"]: u for u in data.get("includes", {}).get("users", [])}
        for t in data.get("data", []):
            u = users.get(t["author_id"], {})
            handle = u.get("username", "")
            results.append({
                "id": t["id"],
                "url": f"https://x.com/{handle}/status/{t['id']}",
                "name": u.get("name", handle),
                "handle": handle,
                "text": t.get("text", ""),
                "dt": t.get("created_at", ""),
                "png": None,
            })
            if len(results) >= max_replies:
                break
        progress(len(results), max_replies)
        log(f"Fetched {len(results)} replies ...")
        nxt = data.get("meta", {}).get("next_token")
        if not nxt:
            break
        params["next_token"] = nxt
    return results, stats



# =====================================================================================
#  Reposters (users who reposted the post)
# =====================================================================================
_USERCELL_JS = """
el => {
  let handle = '';
  for (const a of el.querySelectorAll('a[href^="/"]')) {
    const m = (a.getAttribute('href') || '').match(/^\\/([A-Za-z0-9_]{1,15})$/);
    if (m) { handle = m[1]; break; }
  }
  const lines = el.innerText.split('\\n').map(x => x.trim()).filter(Boolean);
  return {handle: handle, lines: lines};
}
"""


def scrape_reposts_browser(post_url, max_n, log, stop):
    from playwright.sync_api import sync_playwright
    handle0, root_id = parse_post_url(post_url)
    out, seen = [], set()
    skip = {"follow", "following", "follows you", "pending"}
    with sync_playwright() as pw:
        ctx = _launch(pw)
        try:
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            log("Opening the reposts list ...")
            page.goto(f"https://x.com/{handle0}/status/{root_id}/retweets",
                      wait_until="domcontentloaded")
            try:
                page.wait_for_selector('[data-testid="UserCell"]', timeout=30000)
            except Exception:  # noqa: BLE001
                log("No reposters list appeared (no reposts, or X is not showing it).")
                return out
            stagnant = 0
            while len(out) < max_n and stagnant < 6 and not stop.is_set():
                cells = page.locator('[data-testid="UserCell"]')
                new = 0
                for i in range(cells.count()):
                    try:
                        info = cells.nth(i).evaluate(_USERCELL_JS)
                    except Exception:  # noqa: BLE001
                        continue
                    h = info.get("handle", "")
                    if not h or h.lower() in seen:
                        continue
                    seen.add(h.lower())
                    lines = info.get("lines", [])
                    name = lines[0] if lines else h
                    bio = " ".join(l for l in lines[1:]
                                   if l.lower() not in skip and l.lstrip("@").lower() != h.lower())
                    out.append({"handle": h, "name": name, "bio": bio})
                    new += 1
                    log(f"  reposter #{len(out)}  @{h}")
                    if len(out) >= max_n:
                        break
                page.mouse.wheel(0, 900)
                time.sleep(1.4)
                stagnant = 0 if new else stagnant + 1
        finally:
            ctx.close()
    return out


def scrape_reposts_api(post_url, token, max_n, log, stop):
    import requests
    _, root_id = parse_post_url(post_url)
    headers = {"Authorization": f"Bearer {token.strip()}"}
    params = {"max_results": 100,
              "user.fields": "name,username,description,location,created_at,verified,public_metrics"}
    out = []
    while len(out) < max_n and not stop.is_set():
        r = requests.get(f"https://api.x.com/2/tweets/{root_id}/retweeted_by",
                         headers=headers, params=params, timeout=30)
        if r.status_code != 200:
            log(f"Reposters: X API error {r.status_code}: {r.text[:200]}")
            break
        data = r.json()
        for u in data.get("data", []):
            pm = u.get("public_metrics", {})
            out.append({"handle": u.get("username", ""), "name": u.get("name", ""),
                        "bio": (u.get("description") or "").replace("\n", " "),
                        "location": u.get("location", ""),
                        "followers": pm.get("followers_count"),
                        "joined": (u.get("created_at") or "")[:10]})
            if len(out) >= max_n:
                break
        log(f"Fetched {len(out)} reposters ...")
        nxt = data.get("meta", {}).get("next_token")
        if not nxt:
            break
        params["pagination_token"] = nxt
    return out


# =====================================================================================
#  DOCX writer (same look as Sample.docx)
# =====================================================================================
def build_docx(rows, out_path, stats=None, reposts=None):
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, Twips

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Twips(12240), Twips(15840)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Twips(1440))

    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Arial", Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.paragraph_format.space_after = Pt(0)

    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    def fmt_cell(cell, width):
        cell.width = Twips(width)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    def add_text(par, text, bold=False):
        run = par.add_run(text)
        run.bold = bold
        run.font.name, run.font.size = "Arial", Pt(10)
        return run

    def add_link(par, url, text):
        r_id = par.part.relate_to(url, RT.HYPERLINK, is_external=True)
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), r_id)
        h.set(qn("w:history"), "1")
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        fonts = OxmlElement("w:rFonts")
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            fonts.set(qn(a), "Arial")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "20")
        for el in (fonts, color, sz, u):
            rpr.append(el)
        r.append(rpr)
        t = OxmlElement("w:t")
        t.text = text
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        h.append(r)
        par._p.append(h)

    # fixed layout + grid like the sample
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for gc, w in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), COL_WIDTHS):
        gc.set(qn("w:w"), str(w))

    # header row (bold) - repeats on every page
    for cell, text, w in zip(table.rows[0].cells, HEADERS, COL_WIDTHS):
        fmt_cell(cell, w)
        add_text(cell.paragraphs[0], text, bold=True)
    trPr = table.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    trPr.append(th)

    for n, row in enumerate(rows, 1):
        cells = table.add_row().cells
        for c, w in zip(cells, COL_WIDTHS):
            fmt_cell(c, w)
        add_text(cells[0].paragraphs[0], str(n), bold=True)
        add_text(cells[1].paragraphs[0], row["url"], bold=True)
        add_link(cells[2].paragraphs[0], f"https://x.com/{row['handle']}", row["name"])
        add_text(cells[2].paragraphs[0], f"  @{row['handle']}")
        add_text(cells[3].paragraphs[0], "X", bold=True)
        if row.get("png"):
            cells[4].paragraphs[0].add_run().add_picture(
                io.BytesIO(row["png"]), width=Inches(SCREENSHOT_WIDTH_IN))
        else:
            add_text(cells[4].paragraphs[0], row.get("text", ""))
        cant = OxmlElement("w:cantSplit")
        table.rows[-1]._tr.get_or_add_trPr().append(cant)

    if reposts:
        doc.add_page_break()
        add_text(doc.add_paragraph(), "Users who reposted this post", bold=True)
        rt = doc.add_table(rows=1, cols=5)
        rt.style = "Table Grid"
        rt.alignment = WD_TABLE_ALIGNMENT.CENTER
        rt.autofit = False
        for c, t_, w in zip(rt.rows[0].cells, HEADERS, COL_WIDTHS):
            fmt_cell(c, w)
            add_text(c.paragraphs[0], "Details" if t_ == "Post" else t_, bold=True)
        rt.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for n, u in enumerate(reposts, 1):
            cs = rt.add_row().cells
            for c, w in zip(cs, COL_WIDTHS):
                fmt_cell(c, w)
            prof = f"https://x.com/{u['handle']}"
            add_text(cs[0].paragraphs[0], str(n), bold=True)
            add_link(cs[1].paragraphs[0], prof, prof)
            add_link(cs[2].paragraphs[0], prof, u["name"])
            add_text(cs[2].paragraphs[0], f"  @{u['handle']}")
            add_text(cs[3].paragraphs[0], "X", bold=True)
            extra = [u.get("bio", "")]
            if u.get("location"):
                extra.append(f"Location: {u['location']}")
            if u.get("followers") is not None:
                extra.append(f"Followers: {u['followers']:,}")
            if u.get("joined"):
                extra.append(f"Joined: {u['joined']}")
            add_text(cs[4].paragraphs[0], " | ".join(x for x in extra if x))
            cs[4].width = Twips(COL_WIDTHS[4])

    if stats is not None:
        post_rows, comment_rows, top, per_day = compute_stats(rows, stats)
        doc.add_page_break()

        def block(title, items, head=("Item", "Value")):
            hp = doc.add_paragraph()
            add_text(hp, title, bold=True)
            tb = doc.add_table(rows=1, cols=2)
            tb.style = "Table Grid"
            tb.alignment = WD_TABLE_ALIGNMENT.CENTER
            tb.autofit = False
            for c, t_, w in zip(tb.rows[0].cells, head, (4500, 4500)):
                c.width = Twips(w)
                add_text(c.paragraphs[0], t_, bold=True)
            for k, v in items:
                cs = tb.add_row().cells
                for c, w in zip(cs, (4500, 4500)):
                    c.width = Twips(w)
                add_text(cs[0].paragraphs[0], str(k))
                add_text(cs[1].paragraphs[0], str(v))
            doc.add_paragraph()

        if stats.get("png"):
            add_text(doc.add_paragraph(), "Original post", bold=True)
            doc.add_paragraph().add_run().add_picture(io.BytesIO(stats["png"]), width=Inches(3.5))
        block("Post statistics", post_rows, ("Metric", "Value"))
        block("Comment statistics", comment_rows, ("Metric", "Value"))
        block("Most active commenters", top, ("Account", "Comments"))
        if per_day:
            block("Comments per day (PKT)", per_day, ("Date", "Comments"))

    doc.save(out_path)


# =====================================================================================
#  GUI
# =====================================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("X Comment Profile Extractor")
        self.geometry("720x560")
        self.q = queue.Queue()
        self.stop_evt = threading.Event()
        self.worker = None

        self.var_url = tk.StringVar()
        self.var_mode = tk.StringVar(value="browser")
        self.var_token = tk.StringVar()
        self.var_max = tk.IntVar(value=100)
        self.var_rep = tk.BooleanVar(value=True)
        default = Path.home() / "Documents"
        if not default.exists():
            default = Path.home()
        self.var_out = tk.StringVar(value=str(default / "X_comments.docx"))

        pad = {"padx": 8, "pady": 4}
        f = ttk.Frame(self)
        f.pack(fill="x", **pad)
        f.columnconfigure(1, weight=1)

        ttk.Label(f, text="X post URL:").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(f, textvariable=self.var_url).grid(row=0, column=1, columnspan=2,
                                                      sticky="ew", **pad)

        ttk.Label(f, text="Method:").grid(row=1, column=0, sticky="w", **pad)
        mf = ttk.Frame(f)
        mf.grid(row=1, column=1, columnspan=2, sticky="w", **pad)
        ttk.Radiobutton(mf, text="Browser login (free, with screenshots)",
                        variable=self.var_mode, value="browser",
                        command=self._toggle).pack(side="left")
        ttk.Radiobutton(mf, text="API token (paid)", variable=self.var_mode,
                        value="api", command=self._toggle).pack(side="left", padx=12)

        ttk.Label(f, text="Bearer token:").grid(row=2, column=0, sticky="w", **pad)
        self.ent_token = ttk.Entry(f, textvariable=self.var_token, show="*")
        self.ent_token.grid(row=2, column=1, columnspan=2, sticky="ew", **pad)

        ttk.Label(f, text="Max replies:").grid(row=3, column=0, sticky="w", **pad)
        ttk.Spinbox(f, from_=1, to=5000, textvariable=self.var_max, width=8).grid(
            row=3, column=1, sticky="w", **pad)

        ttk.Label(f, text="Save as:").grid(row=4, column=0, sticky="w", **pad)
        ttk.Entry(f, textvariable=self.var_out).grid(row=4, column=1, sticky="ew", **pad)
        ttk.Button(f, text="Browse...", command=self._browse).grid(row=4, column=2, **pad)
        ttk.Checkbutton(f, text="Also extract users who reposted the post",
                        variable=self.var_rep).grid(row=5, column=1, sticky="w", **pad)

        bf = ttk.Frame(self)
        bf.pack(fill="x", **pad)
        self.btn_login = ttk.Button(bf, text="1. Login to X", command=self._login)
        self.btn_login.pack(side="left", padx=4)
        self.btn_run = ttk.Button(bf, text="2. Extract & Save DOCX", command=self._run)
        self.btn_run.pack(side="left", padx=4)
        self.btn_stop = ttk.Button(bf, text="Stop (save what was found)",
                                   command=self.stop_evt.set, state="disabled")
        self.btn_stop.pack(side="left", padx=4)

        self.prog = ttk.Progressbar(self, mode="determinate")
        self.prog.pack(fill="x", **pad)
        self.logbox = scrolledtext.ScrolledText(self, height=14, state="disabled")
        self.logbox.pack(fill="both", expand=True, **pad)

        self._toggle()
        self.after(150, self._poll)
        self._log("Ready. Browser mode: click '1. Login to X' once, then paste a post URL "
                  "and click '2. Extract & Save DOCX'.")

    # ---- UI helpers
    def _toggle(self):
        api = self.var_mode.get() == "api"
        self.ent_token.configure(state="normal" if api else "disabled")
        self.btn_login.configure(state="disabled" if api else "normal")

    def _browse(self):
        p = filedialog.asksaveasfilename(defaultextension=".docx",
                                         filetypes=[("Word document", "*.docx")])
        if p:
            self.var_out.set(p)

    def _log(self, msg):
        self.logbox.configure(state="normal")
        self.logbox.insert("end", msg + "\n")
        self.logbox.see("end")
        self.logbox.configure(state="disabled")

    def _busy(self, busy):
        st = "disabled" if busy else "normal"
        self.btn_run.configure(state=st)
        self.btn_login.configure(state="disabled" if busy or self.var_mode.get() == "api"
                                 else "normal")
        self.btn_stop.configure(state="normal" if busy else "disabled")

    def _poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self._log(val)
                elif kind == "progress":
                    self.prog.configure(maximum=val[1], value=val[0])
                elif kind == "done":
                    self._busy(False)
                    if val:
                        self._log(f"Saved: {val}")
                        messagebox.showinfo("Done", f"Saved:\n{val}")
                elif kind == "error":
                    self._busy(False)
                    self._log("ERROR: " + val)
                    messagebox.showerror("Error", val)
        except queue.Empty:
            pass
        self.after(150, self._poll)

    def _start(self, target):
        if self.worker and self.worker.is_alive():
            return
        self.stop_evt.clear()
        self._busy(True)
        self.worker = threading.Thread(target=target, daemon=True)
        self.worker.start()

    # ---- actions
    def _login(self):
        def job():
            try:
                login_flow(lambda m: self.q.put(("log", m)), self.stop_evt)
                self.q.put(("done", None))
            except Exception as e:  # noqa: BLE001
                self.q.put(("error", str(e)))
        self._start(job)

    def _run(self):
        url, mode = self.var_url.get().strip(), self.var_mode.get()
        try:
            parse_post_url(url)
            max_n = int(self.var_max.get())
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Check input", str(e))
            return
        if mode == "api" and not self.var_token.get().strip():
            messagebox.showerror("Check input", "Paste your X API Bearer token.")
            return
        out, token = self.var_out.get().strip(), self.var_token.get()
        want_rep = bool(self.var_rep.get())

        def job():
            log = lambda m: self.q.put(("log", m))  # noqa: E731
            prog = lambda a, b: self.q.put(("progress", (a, b)))  # noqa: E731
            try:
                if mode == "browser":
                    rows, stats = scrape_browser(url, max_n, log, prog, self.stop_evt)
                else:
                    rows, stats = scrape_api(url, token, max_n, log, prog, self.stop_evt)
                reposts = []
                if want_rep and not self.stop_evt.is_set():
                    try:
                        if mode == "browser":
                            reposts = scrape_reposts_browser(url, max_n, log, self.stop_evt)
                        else:
                            reposts = scrape_reposts_api(url, token, max_n, log, self.stop_evt)
                    except Exception as e:  # noqa: BLE001
                        log(f"Could not collect reposters: {e}")
                    stats["reposters_collected"] = len(reposts)
                if not rows and not reposts:
                    raise RuntimeError("No replies or reposters found.")
                log(f"Building document with {len(rows)} commenters, {len(reposts)} reposters ...")
                log(stats_text(rows, stats))
                build_docx(rows, out, stats, reposts)
                self.q.put(("done", out))
            except Exception as e:  # noqa: BLE001
                self.q.put(("error", str(e)))
        self._start(job)


if __name__ == "__main__":
    App().mainloop()
