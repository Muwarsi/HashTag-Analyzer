# X Hashtag Profile Finder (free, open source, no API)

GUI tool that searches x.com for a hashtag, identifies the accounts posting it, and exports:

| Output | Content |
|---|---|
| `report_<tag>.docx` | Editable Word table in the layout of your sample: S.No / Account-URL (post link) / Account title (display name + @username, clickable) / Platform / Post (screenshot) |
| `results.csv` | display name, username, profile URL, post URL, post text, UTC time, screenshot file, hashtag, collection time (UTF-8 with BOM, opens correctly in Excel) |
| `screenshots/*.png` | One screenshot per post |

No X API, no paid plan, no bearer token. The tool drives a real browser (Playwright) and
reuses **your own X login**, saved only in the local `browser_profile/` folder.

## Setup (once)
1. Install Python 3.10+ (on Linux also: `sudo apt install python3-tk`).
2. Windows: double-click `run.bat`. Linux/macOS: `./run.sh`.
   (First run creates a virtual environment, installs packages and a browser. Manual route:
   `pip install -r requirements.txt` then `python -m playwright install chromium`, then `python app.py`.)

## Use
1. Click **1. Login to X**, sign in in the browser window that opens, then close that window.
2. Type the hashtag (with or without `#`), choose max posts, click **2. Start search**.
3. Watch rows appear live. Click **Stop** any time - what was collected is still exported.
4. Files are saved in `output/<hashtag>_<date-time>/`.

Options: Latest/Top tab, strict hashtag match, one row per account, post text under the screenshot,
screenshot width, hide browser, proxy, custom Word template (must contain the same table).

## Notes
- X requires a login to view search results; that is why step 1 exists. Use a dedicated account.
- Keep the scroll delay at 2 s or more. X rate-limits heavy scraping (the tool stops if it sees that).
- Only public posts are collected. Automated access is against X's Terms of Service, so use
  within your organisation's authority and rules.
- X changes its page layout from time to time. If extraction stops working, the selectors
  (`data-testid` values) are all at the top of `scraper.py`.
- If x.com does not open, that is a network block: use the Proxy field or a VPN.
