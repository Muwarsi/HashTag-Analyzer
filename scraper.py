"""Hashtag search on x.com by driving a real browser (Playwright).

No X API, no paid plan, no bearer token. You log in once in the browser
window the tool opens; the session is kept in a local profile folder.
"""
import datetime as dt
import os
import random
import re
import urllib.parse

from playwright.sync_api import sync_playwright

ARTICLE = 'article[data-testid="tweet"]'

# Runs inside the page for one tweet <article>. Text walker keeps emoji (<img alt>).
EXTRACT_JS = r"""
(el) => {
  const walk = (n) => {
    let s = '';
    n.childNodes.forEach(c => {
      if (c.nodeType === 3) s += c.nodeValue;
      else if (c.nodeName === 'IMG') s += (c.getAttribute('alt') || '');
      else if (c.nodeName === 'BR') s += '\n';
      else s += walk(c);
    });
    return s;
  };
  const un = el.querySelector('[data-testid="User-Name"]');
  let name = '', handle = '';
  if (un) {
    const links = un.querySelectorAll('a[role="link"]');
    if (links.length) {
      name = walk(links[0]).split('\n')[0].trim();
      const h = links[0].getAttribute('href') || '';
      handle = h.replace(/^\//, '').split('/')[0];
    }
  }
  const t = el.querySelector('time');
  const a = t ? t.closest('a') : null;
  const href = a ? (a.getAttribute('href') || '') : '';
  const txtEl = el.querySelector('[data-testid="tweetText"]');
  return {
    name: name, handle: handle, href: href,
    text: txtEl ? walk(txtEl).trim() : '',
    datetime: t ? (t.getAttribute('datetime') || '') : ''
  };
}
"""

HIDE_CSS = """
header[role="banner"], [data-testid="BottomBar"], [data-testid="sidebarColumn"] { display:none !important; }
"""

STATUS_RE = re.compile(r"^/([A-Za-z0-9_]+)/status/(\d+)")


class NeedLogin(Exception):
    pass


def _launch(p, profile_root, browser, headless, proxy, log):
    order = {"auto": ["chrome", "msedge", None], "chrome": ["chrome"],
             "edge": ["msedge"], "chromium": [None]}[browser]
    last = None
    for ch in order:
        kw = dict(
            user_data_dir=os.path.join(profile_root, ch or "chromium"),
            headless=headless,
            viewport={"width": 1100, "height": 1400},
            device_scale_factor=2,           # sharper screenshots
            color_scheme="light",
            locale="en-US",
            args=["--disable-blink-features=AutomationControlled"],
            ignore_default_args=["--enable-automation"],
        )
        if ch:
            kw["channel"] = ch
        if proxy:
            kw["proxy"] = {"server": proxy}
        try:
            ctx = p.chromium.launch_persistent_context(**kw)
            log(f"Browser started: {ch or 'bundled Chromium'}")
            return ctx
        except Exception as e:  # not installed -> try next
            last = e
    raise RuntimeError(
        "Could not start a browser. Install Google Chrome / Edge, or run:\n"
        "    python -m playwright install chromium\n\nDetails: " + str(last))


def login_session(profile_root, browser, proxy, log):
    """Open a visible browser on the X login page. Close the window when done."""
    with sync_playwright() as p:
        ctx = _launch(p, profile_root, browser, False, proxy, log)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            page.goto("https://x.com/login", timeout=60000)
        except Exception as e:
            log(f"Could not open x.com ({e}). Check your internet/proxy/VPN.")
        log("Log in to X in the browser window, then CLOSE that window.")
        while True:
            try:
                if not ctx.pages:
                    break
                ctx.pages[0].wait_for_timeout(700)
            except Exception:
                break
        try:
            ctx.close()
        except Exception:
            pass
    log("Login session saved locally.")


def _hashtag_regex(tag):
    return re.compile(r"(?<![\w])#" + re.escape(tag) + r"(?![\w])", re.IGNORECASE)


def run_search(cfg, log, on_row, on_progress, stop_event):
    """cfg keys: hashtag, max_posts, mode('live'|'top'), headless, strict,
    one_per_account, browser, proxy, scroll_delay, profile_root, shots_dir"""
    tag = cfg["hashtag"].lstrip("#").strip()
    pattern = _hashtag_regex(tag)
    q = urllib.parse.quote("#" + tag)
    url = f"https://x.com/search?q={q}&src=typed_query" + ("&f=live" if cfg["mode"] == "live" else "")
    os.makedirs(cfg["shots_dir"], exist_ok=True)

    seen_ids, seen_users = set(), set()
    count, stale, scrolls = 0, 0, 0

    with sync_playwright() as p:
        ctx = _launch(p, cfg["profile_root"], cfg["browser"], cfg["headless"], cfg["proxy"], log)
        try:
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            log(f"Opening search: #{tag} ({'Latest' if cfg['mode'] == 'live' else 'Top'})")
            page.goto(url, timeout=60000, wait_until="domcontentloaded")
            try:
                page.wait_for_selector(ARTICLE, timeout=30000)
            except Exception:
                cur = page.url
                body = ""
                try:
                    body = page.inner_text("body", timeout=3000)[:600].lower()
                except Exception:
                    pass
                if "login" in cur or "i/flow" in cur or "sign in" in body or "log in" in body:
                    raise NeedLogin("X asks for login. Click 'Login to X' first.")
                if "no results" in body:
                    log("X reports no results for this hashtag.")
                    return count
                raise RuntimeError("No posts appeared (page did not load or layout changed). "
                                   "Open the browser visibly (untick 'Hide browser') to see why.")
            page.add_style_tag(content=HIDE_CSS)

            while count < cfg["max_posts"] and not stop_event.is_set():
                new_this_round = 0
                for h in page.query_selector_all(ARTICLE):
                    if count >= cfg["max_posts"] or stop_event.is_set():
                        break
                    try:
                        d = h.evaluate(EXTRACT_JS)
                        m = STATUS_RE.match(d["href"] or "")
                        if not m:
                            continue            # ad / promoted / no permalink
                        user, sid = m.group(1), m.group(2)
                        if sid in seen_ids:
                            continue
                        seen_ids.add(sid)
                        if cfg["strict"] and not pattern.search(d["text"] or ""):
                            continue
                        if cfg["one_per_account"] and user.lower() in seen_users:
                            continue
                        seen_users.add(user.lower())

                        s_no = count + 1
                        shot = os.path.join(cfg["shots_dir"], f"{s_no:03d}_{user}_{sid}.png")
                        page.wait_for_timeout(250)
                        h.screenshot(path=shot, timeout=15000)

                        row = {
                            "s_no": s_no, "hashtag": "#" + tag,
                            "display_name": d["name"] or user, "username": user,
                            "profile_url": f"https://x.com/{user}",
                            "post_url": f"https://x.com/{user}/status/{sid}",
                            "platform": "X",
                            "posted_at_utc": d["datetime"],
                            "post_text": (d["text"] or "").replace("\r", ""),
                            "screenshot_file": os.path.relpath(
                                shot, os.path.dirname(cfg["shots_dir"])),
                            "screenshot_path": shot,
                            "collected_at": dt.datetime.now().isoformat(timespec="seconds"),
                        }
                        count += 1
                        new_this_round += 1
                        on_row(row)
                        on_progress(count, cfg["max_posts"])
                    except Exception as e:          # element detached while scrolling etc.
                        log(f"  skipped one post ({type(e).__name__})")
                        continue

                if count >= cfg["max_posts"] or stop_event.is_set():
                    break

                # rate-limit / error screens
                try:
                    body = page.inner_text("body", timeout=2000).lower()
                except Exception:
                    body = ""
                if "rate limit exceeded" in body:
                    log("X says 'Rate limit exceeded'. Stopping - wait 15+ minutes before retrying.")
                    break
                if new_this_round == 0:
                    stale += 1
                    retry = page.query_selector('[role="button"]:has-text("Retry")')
                    if retry:
                        try:
                            retry.click()
                            log("  clicked Retry")
                        except Exception:
                            pass
                    if stale >= 8:
                        log("No more new posts are loading - reached the end of results.")
                        break
                else:
                    stale = 0

                page.evaluate("window.scrollBy(0, Math.round(window.innerHeight * 0.85))")
                scrolls += 1
                page.wait_for_timeout(int(cfg["scroll_delay"] * 1000 * random.uniform(0.8, 1.4)))
        finally:
            try:
                ctx.close()
            except Exception:
                pass
    return count
