#!/usr/bin/env python3
"""
Generic Web Scraper Toolkit
===========================
A config-driven Playwright scraper. You describe a site in a YAML file (selectors only,
no code) and the tool logs in, navigates, scrapes lists (with pagination, infinite scroll
or click-to-open detail panels) and exports to Excel or CSV.

  python generic_scraper.py suggest snippet.html     # paste HTML -> get selector suggestions
  python generic_scraper.py run config.yaml          # run a scrape from a config file

Credentials are NEVER stored in the config: put them in a local .env file.
Use only on sites/accounts where automated access is permitted by their terms.
"""

import argparse
import json
import os
import platform
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path


def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


# =============================================================================
# Browser helpers (search every tab + iframe, survive popups)
# =============================================================================
def find_visible(context, selector):
    """First visible match for `selector` across all open tabs and iframes."""
    for pg in context.pages:
        for fr in pg.frames:
            try:
                loc = fr.locator(selector)
                if loc.count() > 0 and loc.first.is_visible():
                    return loc.first
            except Exception:
                continue
    return None


def find_scope_with(context, selector):
    """The frame (page or iframe) that contains `selector`, or None."""
    for pg in context.pages:
        for fr in pg.frames:
            try:
                if fr.locator(selector).count() > 0:
                    return fr
            except Exception:
                continue
    return None


def wait_for(context, selector, timeout_s):
    end = time.time() + timeout_s
    while time.time() < end:
        loc = find_visible(context, selector)
        if loc:
            return loc
        time.sleep(0.4)
    return None


def dismiss_overlays(context, cfg):
    """Close popups listed in the config and make modal backdrops click-through."""
    for pg in context.pages:
        try:
            pg.keyboard.press("Escape")
        except Exception:
            pass
    for sel in cfg.get("popup_close_selectors") or []:
        loc = find_visible(context, sel)
        if loc:
            try:
                loc.click(timeout=1500)
                time.sleep(0.4)
            except Exception:
                pass
    css = cfg.get("click_through_css")
    if css:
        rule = f"{css}{{pointer-events:none !important;}}"
        for pg in context.pages:
            for fr in pg.frames:
                try:
                    fr.add_style_tag(content=rule)
                except Exception:
                    pass


def safe_click(context, cfg, loc):
    """Normal click; on interception dismiss popups and retry; finally a JS click."""
    for _ in range(2):
        try:
            loc.click(timeout=3000)
            return
        except Exception:
            dismiss_overlays(context, cfg)
    loc.evaluate("el => el.click()")


# =============================================================================
# Field extraction
# =============================================================================
def convert(val, typ):
    if val is None or val == "":
        return None
    if typ == "number":
        t = re.sub(r"[^\d.\-]", "", val.replace(",", ""))
        try:
            return float(t) if "." in t else int(t)
        except ValueError:
            return val
    return val


def extract_field(root, spec):
    """Read one field from `root` (a Locator or Frame).

    spec keys: selector, attr (text|html|<attribute>), all, join, nth, line, regex,
               type (text|number), default
    """
    if isinstance(spec, str):
        spec = {"selector": spec}
    sel = spec.get("selector", "")
    default = spec.get("default")
    try:
        loc = root.locator(sel) if sel else root
        if sel and loc.count() == 0:
            return default
        if spec.get("all"):
            els = loc.all()
        else:
            els = [loc.nth(int(spec["nth"])) if "nth" in spec else loc.first]
    except Exception:
        return default

    attr = spec.get("attr", "text")
    vals = []
    for el in els:
        try:
            if attr == "text":
                v = el.inner_text(timeout=2000)
            elif attr == "html":
                v = el.inner_html(timeout=2000)
            else:
                v = el.get_attribute(attr, timeout=2000)
        except Exception:
            v = None
        v = (v or "").strip()
        if spec.get("line") is not None:
            lines = [ln.strip() for ln in v.splitlines() if ln.strip()]
            idx = int(spec["line"])
            v = lines[idx] if len(lines) > idx else ""
        if spec.get("regex"):
            m = re.search(spec["regex"], v)
            v = (m.group(1) if m and m.groups() else m.group(0)) if m else ""
        if v:
            vals.append(v)
    if not vals:
        return default
    return convert(spec.get("join", " | ").join(vals), spec.get("type"))


# =============================================================================
# Config
# =============================================================================
def load_config(path):
    import yaml

    cfg = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
    if "start_url" not in cfg:
        sys.exit("Config error: 'start_url' is required.")
    lst = cfg.get("list") or {}
    if not lst.get("item_selector") or not lst.get("fields"):
        sys.exit("Config error: 'list.item_selector' and 'list.fields' are required.")
    return cfg


# =============================================================================
# Login, navigation steps
# =============================================================================
def login(context, page, cfg):
    lg = cfg.get("login")
    page.goto(cfg["start_url"], wait_until="domcontentloaded")
    time.sleep(2)
    dismiss_overlays(context, cfg)
    if not lg:
        return
    ok_sel = lg.get("success_selector")
    if ok_sel and wait_for(context, ok_sel, 3):
        log("Already logged in (saved session) - skipping login.")
        return

    user = os.getenv(lg.get("username_env", "SITE_USERNAME"))
    pw = os.getenv(lg.get("password_env", "SITE_PASSWORD"))
    if not user or not pw:
        sys.exit(f"Missing {lg.get('username_env', 'SITE_USERNAME')} / "
                 f"{lg.get('password_env', 'SITE_PASSWORD')} in your .env file.")

    if lg.get("open_button"):
        btn = wait_for(context, lg["open_button"], 15)
        if not btn:
            sys.exit("login.open_button not found.")
        safe_click(context, cfg, btn)

    for key, value in (("username_selector", user), ("password_selector", pw)):
        box = wait_for(context, lg.get(key, ""), 20) if lg.get(key) else None
        if not box:
            sys.exit(f"login.{key} not found - check the selector.")
        box.fill(value)
    submit = wait_for(context, lg.get("submit_selector", ""), 10) if lg.get("submit_selector") else None
    if submit:
        safe_click(context, cfg, submit)
    else:
        page.keyboard.press("Enter")

    timeout = int(lg.get("manual_step_timeout", 300))
    log(f"Login submitted. Complete any 2FA/CAPTCHA/extra step in the browser "
        f"(waiting up to {timeout}s)...")
    if ok_sel:
        if not wait_for(context, ok_sel, timeout):
            sys.exit("Timed out waiting for login.success_selector.")
    else:
        time.sleep(5)
    log("Logged in.")


def run_steps(context, page, cfg):
    for i, step in enumerate(cfg.get("steps") or [], 1):
        t = float(step.get("timeout", 20))
        if "goto" in step:
            page.goto(step["goto"], wait_until="domcontentloaded")
        elif "click" in step:
            loc = wait_for(context, step["click"], t)
            if not loc:
                sys.exit(f"Step {i}: click target not found: {step['click']}")
            safe_click(context, cfg, loc)
        elif "wait_for" in step:
            if not wait_for(context, step["wait_for"], t):
                sys.exit(f"Step {i}: never appeared: {step['wait_for']}")
        elif "wait" in step:
            time.sleep(float(step["wait"]))
        elif "press" in step:
            page.keyboard.press(step["press"])
        elif "fill" in step:
            box = wait_for(context, step["fill"], t)
            if not box:
                sys.exit(f"Step {i}: input not found: {step['fill']}")
            box.fill(os.getenv(step["value_env"], "") if "value_env" in step else str(step.get("value", "")))
        else:
            sys.exit(f"Step {i}: unknown step {step}. Use goto/click/wait_for/wait/press/fill.")
        dismiss_overlays(context, cfg)
        log(f"Step {i} done: {step}")


# =============================================================================
# Scraping
# =============================================================================
def panel_state(context, D):
    scope = find_scope_with(context, D["panel_selector"])
    if scope is None:
        return None, None
    panel = scope.locator(D["panel_selector"]).first
    try:
        return panel, panel.inner_text(timeout=2000)
    except Exception:
        return None, None


def read_detail(context, cfg, item, row, last_sig):
    """Click an item, wait for the detail panel to change, extract its fields into row."""
    D = cfg["detail"]
    target = item.locator(D["click_selector"]).first if D.get("click_selector") else item
    try:
        target.scroll_into_view_if_needed(timeout=3000)
    except Exception:
        pass
    safe_click(context, cfg, target)
    end = time.time() + float(D.get("timeout", 6))
    panel, sig = None, last_sig
    while time.time() < end:
        time.sleep(0.25)
        panel, sig = panel_state(context, D)
        if panel is not None and sig and sig != last_sig:
            break
    if panel is None or not sig:
        return False, last_sig
    if sig == last_sig:
        log("  ~ detail panel text did not change after the click (may be coincidence).")
    for name, spec in (D.get("fields") or {}).items():
        row[name] = extract_field(panel, spec)
    return True, sig


def scrape(context, cfg):
    L = cfg["list"]
    D = cfg.get("detail")
    delay = float(cfg.get("delay_between_items", 0.3))
    max_items = cfg.get("max_items")
    rows, seen = [], set()
    last_sig = panel_state(context, D)[1] if D else None
    page_no, stalled = 1, 0

    while True:
        scope = find_scope_with(context, L["item_selector"])
        if scope is None:
            break
        items = scope.locator(L["item_selector"])
        count, new = items.count(), 0

        for i in range(count):
            if max_items and len(rows) >= int(max_items):
                return rows
            item = items.nth(i)
            row = {name: extract_field(item, spec) for name, spec in L["fields"].items()}
            key = tuple(str(v) for v in row.values())
            if not any(v is not None for v in row.values()) or key in seen:
                continue
            seen.add(key)
            if D:
                ok, last_sig = read_detail(context, cfg, item, row, last_sig)
                if not ok:
                    log(f"  ! No detail panel for {key[:1]} - skipped.")
                    continue
            rows.append(row)
            new += 1
            log(f"  [{len(rows)}] {row}")
            time.sleep(delay)

        next_sel = L.get("next_selector")
        if next_sel:  # classic pagination
            nxt = find_visible(context, next_sel)
            if nxt is None or page_no >= int(L.get("max_pages", 10)):
                break
            try:
                if not nxt.is_enabled():
                    break
            except Exception:
                pass
            safe_click(context, cfg, nxt)
            time.sleep(float(L.get("page_wait", 2)))
            page_no += 1
        elif L.get("infinite_scroll"):  # lazy-loaded / virtual lists
            try:
                items.nth(items.count() - 1).scroll_into_view_if_needed(timeout=3000)
                scope.evaluate("window.scrollBy(0, window.innerHeight)")
            except Exception:
                pass
            time.sleep(float(L.get("scroll_pause", 1.0)))
            after = scope.locator(L["item_selector"]).count()
            stalled = stalled + 1 if (new == 0 and after <= count) else 0
            if stalled >= int(L.get("max_stalled_scrolls", 3)):
                break
        else:
            break
    return rows


# =============================================================================
# Export
# =============================================================================
def export(rows, cfg, out_override=None):
    import pandas as pd

    if not rows:
        log("No data collected - nothing to export.")
        return None
    cols = list(dict.fromkeys(list(cfg["list"]["fields"]) + list((cfg.get("detail") or {}).get("fields", {}))))
    df = pd.DataFrame(rows).reindex(columns=cols)
    if cfg.get("drop_duplicates", True):
        df = df.drop_duplicates().reset_index(drop=True)
    path = Path(out_override or cfg.get("output", "output.xlsx")).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)

    if path.suffix.lower() == ".csv":
        df.to_csv(path, index=False, encoding="utf-8-sig")
    else:
        try:
            _write_xlsx(df, path)
        except PermissionError:
            path = path.with_name(f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}")
            log(f"File is open elsewhere - saving as {path.name} instead.")
            _write_xlsx(df, path)
    log(f"Saved {len(df)} rows -> {path}")
    return path


def _write_xlsx(df, path):
    import pandas as pd

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Data")
        ws = writer.sheets["Data"]
        ws.freeze_panes = "A2"
        for cells in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in cells)
            ws.column_dimensions[cells[0].column_letter].width = min(width + 3, 60)


def open_file(path):
    try:
        if platform.system() == "Windows":
            os.startfile(path)  # type: ignore[attr-defined]
        elif platform.system() == "Darwin":
            subprocess.run(["open", str(path)], check=False)
        else:
            subprocess.run(["xdg-open", str(path)], check=False)
    except Exception as e:
        log(f"Could not auto-open the file ({e}).")


def cmd_run(args):
    from dotenv import load_dotenv
    from playwright.sync_api import sync_playwright

    load_dotenv()
    cfg = load_config(args.config)
    headless = args.headless or bool(cfg.get("headless", False))
    slug = re.sub(r"[^\w-]+", "_", str(cfg.get("name", "default")))
    rows = []
    with sync_playwright() as p:
        if cfg.get("keep_session", True):
            context = p.chromium.launch_persistent_context(
                str(Path("browser_profile") / slug), headless=headless,
                viewport={"width": 1400, "height": 900})
        else:
            context = p.chromium.launch(headless=headless).new_context(viewport={"width": 1400, "height": 900})
        page = context.pages[0] if context.pages else context.new_page()
        try:
            login(context, page, cfg)
            run_steps(context, page, cfg)
            rows = scrape(context, cfg)
        except BaseException:
            Path("screenshots").mkdir(exist_ok=True)
            shot = f"screenshots/error_{datetime.now():%Y%m%d_%H%M%S}.png"
            try:
                page.screenshot(path=shot)
                log(f"Saved debug screenshot: {shot}")
            except Exception:
                pass
            raise
        finally:
            context.close()
    path = export(rows, cfg, args.output)
    if path and cfg.get("open_when_done", False):
        open_file(path)
    log("Done.")


# =============================================================================
# `suggest`: paste HTML (from Inspect -> Copy outerHTML) -> get selectors
# =============================================================================
UNSTABLE = re.compile(r"(__[A-Za-z0-9_-]{4,}$)|(\d{3,})|(^(css|sc|jsx|svelte|ng)-)")


def _stable_classes(el):
    return [c for c in (el.get("class") or []) if not UNSTABLE.search(c)]


def _q(v):
    return str(v).replace("\\", "\\\\").replace('"', '\\"')


def css_for(el):
    """Best-effort stable CSS selector for one element."""
    tag, i = el.name, el.get("id")
    if i and not UNSTABLE.search(i):
        return f"#{i}" if re.fullmatch(r"[A-Za-z_][\w-]*", i) else f'{tag}[id="{_q(i)}"]'
    for a in ("data-testid", "data-test", "data-qa", "name", "aria-label", "placeholder"):
        if el.get(a):
            return f'{tag}[{a}="{_q(el.get(a))}"]'
    cls = _stable_classes(el)
    if cls:
        return tag + "".join("." + c for c in cls[:3])
    if tag == "input" and el.get("type"):
        return f'input[type="{_q(el.get("type"))}"]'
    return tag


def _item_css(el):
    cls = _stable_classes(el)
    if cls:
        return el.name + "".join("." + c for c in cls[:3])
    parent = el.parent
    if parent is not None and parent.name and parent.name != "[document]":
        return f"{css_for(parent)} > {el.name}"
    return el.name


def _own_text(el):
    return " ".join("".join(el.find_all(string=True, recursive=False)).split())


def _find_repeated(soup):
    skip = {"option", "br", "hr", "script", "style", "path", "source", "td", "th", "meta", "link"}
    found = []
    for parent in [soup] + soup.find_all(True):
        groups = {}
        for ch in parent.find_all(True, recursive=False):
            if ch.name in skip:
                continue
            groups.setdefault((ch.name, tuple(_stable_classes(ch))), []).append(ch)
        for els in groups.values():
            if len(els) >= 3:
                weight = sum(len(e.get_text(strip=True)) for e in els)
                found.append((weight, els))
    found.sort(key=lambda t: t[0], reverse=True)
    uniq, seen = [], set()
    for _, els in found:
        sel = _item_css(els[0])
        if sel not in seen:
            seen.add(sel)
            uniq.append((sel, els))
    return uniq[:3]


def _field_suggestions(item, limit=14):
    out, used = [], set()
    for d in [item] + item.find_all(True):
        cands = []
        own = _own_text(d)
        if own:
            cands.append(("text", own))
        if d.name == "a" and d.get("href"):
            cands.append(("href", d.get("href")))
        if d.name == "img" and d.get("src"):
            cands.append(("src", d.get("src")))
        for attr, sample in cands:
            sel = "" if d is item else css_for(d)
            nth = None
            if sel:
                try:
                    matches = item.select(sel)
                    if len(matches) > 1:
                        nth = matches.index(d)
                except Exception:
                    pass
            key = (sel, attr, nth)
            if key in used:
                continue
            used.add(key)
            base = (_stable_classes(d) or [d.name])[0] if d is not item else "item"
            name = re.sub(r"[^A-Za-z0-9]+", "_", base).strip("_").title() or "Field"
            if attr != "text":
                name += "_" + attr.title()
            base_name, k = name, 2
            while name in {o[0] for o in out}:
                name, k = f"{base_name}_{k}", k + 1
            out.append((name, sel, attr, nth, sample[:60]))
            if len(out) >= limit:
                return out
    return out


def _yaml_field(name, sel, attr, nth, sample, indent="    "):
    parts = [f"selector: {json.dumps(sel)}"]
    if attr != "text":
        parts.append(f"attr: {attr}")
    if nth is not None:
        parts.append(f"nth: {nth}")
    return f"{indent}{name}: {{{', '.join(parts)}}}   # e.g. {sample!r}"


def cmd_suggest(args):
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        sys.exit("Install the helper first:  pip install beautifulsoup4")

    html = sys.stdin.read() if args.file == "-" else Path(args.file).read_text(encoding="utf-8")
    soup = BeautifulSoup(html, "html.parser")
    print("=" * 70)
    print("SELECTOR SUGGESTIONS (heuristics - always test them in the browser)")
    print("Auto-generated-looking class names/ids were ignored because they often change.")
    print("=" * 70)

    inputs = [i for i in soup.find_all("input") if (i.get("type") or "text").lower() not in ("hidden", "submit", "button", "checkbox", "radio")]
    if inputs:
        print("\n-- INPUT FIELDS (for the login block) --")
        for el in inputs:
            typ = (el.get("type") or "text").lower()
            hint = " ".join(str(el.get(a, "")) for a in ("name", "id", "placeholder")).lower()
            role = ""
            if typ == "password":
                role = "  <- password_selector"
            elif any(k in hint for k in ("email", "user", "login", "phone")) or typ in ("email", "tel"):
                role = "  <- username_selector"
            print(f"  {css_for(el)}   (type={typ}){role}")

    buttons = soup.find_all("button") + soup.find_all("input", attrs={"type": ["submit", "button"]})
    if buttons:
        print("\n-- BUTTONS --")
        for el in buttons:
            text = el.get_text(strip=True) or el.get("value", "")
            likely = (el.get("type") == "submit") or re.search(r"log ?in|sign ?in|submit|continue", text, re.I)
            print(f"  {css_for(el)}   text={text!r}{'  <- likely submit_selector / click_selector' if likely else ''}")
            if text and css_for(el) == el.name:
                print(f"    alt: {el.name}:has-text({json.dumps(text)})")

    repeated = _find_repeated(soup)
    top = soup.find(True)
    print("\n-- REPEATED ITEMS (rows/cards for the 'list' block) --")
    if repeated:
        for n, (sel, els) in enumerate(repeated, 1):
            print(f"  #{n}: item_selector = {sel!r}   ({len(els)} items, first: {els[0].get_text(' ', strip=True)[:60]!r})")
        sel, els = repeated[0]
        item = els[0]
        print(f"\nReady-to-paste (based on candidate #1):\n\nlist:\n  item_selector: {json.dumps(sel)}\n  fields:")
    elif top is not None:
        item, sel = top, css_for(top)
        print("  No repeated group found (did you paste only ONE row?). Treating the pasted element as one item.")
        print(f"\nReady-to-paste:\n\nlist:\n  item_selector: {json.dumps(sel)}\n  fields:")
    else:
        print("  Nothing parsable found. Paste the element's outerHTML (right-click -> Inspect -> Copy -> Copy outerHTML).")
        return
    for name, fsel, attr, nth, sample in _field_suggestions(item):
        print(_yaml_field(name, fsel, attr, nth, sample))
    inner_btns = item.find_all("button") + item.find_all("a", href=True)
    if inner_btns and item.find("button"):
        print(f"\n  (This item has a button. For click-to-open panels use:  detail:\n"
              f"     click_selector: {json.dumps(css_for(item.find('button')))} )")

    for t in soup.find_all("table"):
        heads = [h.get_text(strip=True) for h in t.find_all("th")]
        if heads:
            print("\n-- TABLE DETECTED --\nlist:\n  item_selector: \"tbody tr\"\n  fields:")
            for n, h in enumerate(heads, 1):
                print(f"    {re.sub(r'[^A-Za-z0-9]+', '_', h).strip('_') or f'Col{n}'}: {{selector: \"td:nth-child({n})\"}}")
    print("\nTip: values with `type: number` strip commas/currency; use `all: true` for multi-element fields.")


# =============================================================================
def main():
    ap = argparse.ArgumentParser(description="Generic config-driven web scraper (Playwright).")
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run", help="run a scrape from a YAML config")
    r.add_argument("config")
    r.add_argument("--headless", action="store_true", help="hide the browser window")
    r.add_argument("--output", help="override the output file path (.xlsx or .csv)")
    r.set_defaults(func=cmd_run)
    s = sub.add_parser("suggest", help="suggest selectors from pasted HTML")
    s.add_argument("file", help="HTML file with your pasted snippet, or - for stdin")
    s.set_defaults(func=cmd_suggest)
    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
