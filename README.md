# Web Scraper Toolkit

A general-purpose, **config-driven** scraper built on Playwright. You don't write code for each site. You paste the HTML you see in your browser's *Inspect* panel, get selector suggestions, put them in a small YAML file, and run it.

It can:

- Log in with credentials from a local `.env` file (and pause for 2FA / CAPTCHA that **you** complete by hand)
- Click through menus and close popups
- Scrape lists with **pagination**, **infinite scroll**, or **click-a-row-to-open-a-panel** pages
- Export to Excel (`.xlsx`) or `.csv`

> **Use responsibly.** Only automate sites and accounts where you have the right to, and check the site's terms of use and `robots.txt`. This tool does not bypass CAPTCHAs, paywalls or access controls, and it is not meant to. You are responsible for how you use it.

---

## 1. Install (one time)

Requires Python 3.9+.

```
python -m venv venv
venv\Scripts\activate            (Mac/Linux: source venv/bin/activate)
pip install -r requirements.txt
playwright install chromium
```

## 2. Try the demo

The demo uses a public practice site built for scraping (https://quotes.toscrape.com).

```
copy .env.example .env           (Mac/Linux: cp .env.example .env)
python generic_scraper.py run config.example.yaml
```

Any username/password works on that practice site. You'll get `quotes.xlsx`.

## 3. Point it at your own site

### Step A: Copy the HTML from your browser

1. Open the page in Chrome or Edge.
2. Right-click the thing you care about, for example **one row** of a list, then choose **Inspect**.
3. In the Elements panel, right-click the highlighted line, then **Copy → Copy outerHTML**.
4. Paste it into a file called `snippet.html`. You can paste several pieces into the same file: the email input, the password input, the Login button, and one row.

**Before sharing a snippet anywhere** (issues, forums), remove anything personal: names, emails, account numbers, tokens. The `suggest` command runs locally and uploads nothing.

### Step B: Get selector suggestions

```
python generic_scraper.py suggest snippet.html
```

It prints:

- likely `username_selector`, `password_selector` and `submit_selector`
- the repeated rows/cards it found, plus a ready-to-paste `list:` block with fields
- table columns, if your snippet has a table
- a hint if each row has a button you can use for click-to-open panels

Suggestions are heuristics. Class names that look auto-generated are skipped because they change between site updates. Always check a selector in the browser console with `document.querySelectorAll("your-selector")`.

### Step C: Write your config

Copy `config.example.yaml` (or `config.detail-example.yaml` for click-to-open panels) to a name like `my-site.yaml` and fill in your selectors. Files starting with `my-` are git-ignored.

### Step D: Put credentials in `.env`

```
SITE_USERNAME=you@example.com
SITE_PASSWORD=your_password
```

Never put credentials in the YAML file. Never commit `.env`.

### Step E: Run it

```
python generic_scraper.py run my-site.yaml
python generic_scraper.py run my-site.yaml --headless --output C:\Users\me\Downloads\data.xlsx
```

Keep the browser visible (`headless: false`) the first few runs so you can watch and fix selectors.

---

## Config reference

| Key | What it does |
|---|---|
| `name` | Used to name the saved-session folder |
| `start_url` | First page to open (the login page or the home page) |
| `output` | `.xlsx` or `.csv` file; overwritten each run |
| `headless` | `true` hides the browser |
| `keep_session` | Remember the login in `browser_profile/<name>` |
| `login.*` | `open_button` (optional), `username_selector`, `password_selector`, `submit_selector`, `success_selector`, `username_env`, `password_env`, `manual_step_timeout` |
| `steps` | Ordered list of `goto`, `click`, `wait_for`, `wait`, `press`, `fill` |
| `popup_close_selectors` | Buttons the tool should click to close popups |
| `click_through_css` | Selector of a dark modal backdrop to make click-through |
| `list.item_selector` | **One** repeated row/card |
| `list.fields` | Column name to field spec (see below) |
| `list.next_selector`, `list.max_pages` | Pagination button, page limit (default 10) |
| `list.infinite_scroll` | Keep scrolling until no new items appear |
| `detail.click_selector` | Button inside each row to click |
| `detail.panel_selector` | The panel that updates after the click |
| `detail.fields` | Fields read from the panel |
| `max_items`, `delay_between_items` | Safety limit and polite delay |

### Field spec

```yaml
Price: {selector: ".price", type: number}      # "1,475.50" becomes 1475.5
Link:  {selector: "a", attr: href}             # read an attribute instead of text
Tags:  {selector: "a.tag", all: true, join: ", "}
Third: {selector: ".cell", nth: 2}             # pick the 3rd match (0-based)
Name:  {selector: "", line: 0}                 # whole row, first line of text
Code:  {selector: ".id", regex: "ID-(\\d+)"}   # keep only the capture group
```

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `... not found - check the selector` | Test the selector in the browser console; re-run `suggest` on fresh HTML |
| Clicks time out with "intercepts pointer events" | Add the popup's close button to `popup_close_selectors`, or its backdrop to `click_through_css` |
| It thinks you're logged in but you aren't | Use a `success_selector` that only exists when logged in |
| Detail values repeat from the previous row | Raise `detail.timeout`; make sure `panel_selector` is the part that changes |
| `.env` values not found | File must be named exactly `.env` (not `.env.txt`) and sit where you run the command |
| Excel file didn't update | Close it in Excel; otherwise a timestamped copy is saved |
| Debug help | A screenshot is saved to `screenshots/` when a run fails |

## Security notes

- `.env` and `browser_profile/` (saved login cookies) are in `.gitignore`. Keep it that way.
- Keep your own site configs out of public repos if they reveal private URLs or account structure.
- Consider a throwaway or read-only account for sites you don't fully trust the tool with.

## Contributing

Issues and pull requests are welcome. Please only share sanitized HTML and example configs for sites that permit scraping.

## License

MIT, see `LICENSE`.
