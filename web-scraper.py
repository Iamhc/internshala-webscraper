import argparse, os, re, sys
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from dotenv import load_dotenv

load_dotenv()                      # reads .env -> INTERNSHALA_EMAIL / INTERNSHALA_PASSWORD

BASE = "https://internshala.com"
AUTH = "auth.json"

# JS run inside the page: find each card by its /internship/detail/ link, return the card's text lines
COLLECT_JS = r"""
() => {
  const seen = new Set(), out = [];
  const cardRe = /₹|unpaid|\d+\s*(month|week)s?/i;
  for (const a of document.querySelectorAll('a[href*="/internship/detail/"], a[href*="/job/detail/"]')) {
    const url = a.href.split('?')[0];
    const title = (a.innerText || '').trim();
    if (seen.has(url) || title.length < 3) continue;
    let c = a, block = '';
    for (let i = 0; i < 10 && c.parentElement; i++) {   // climb up to the card
      c = c.parentElement;
      const t = c.innerText || '';
      if (t.length > 2000) break;
      block = t;
      if (cardRe.test(t)) break;
    }
    seen.add(url);
    out.push({ title, url, lines: block.split('\n').map(s => s.trim()).filter(Boolean) });
  }
  return out;
}
"""

STIPEND_RE = re.compile(r"(₹\s?[\d,]+(?:\s*-\s*[\d,]+)?\s*(?:/\s*\w+)?|unpaid)", re.I)
DURATION_RE = re.compile(r"(\d+\s*(?:month|week)s?)", re.I)
POSTED_RE = re.compile(r"(\d+\s*(?:hour|day|week|month)s?\s*ago|today|just now|few hours ago)", re.I)
SKIP = re.compile(r"actively hiring|apply|view details|^\d+\s*applicants?|be an early applicant|job offer", re.I)


def find(rx, text):
    m = rx.search(text)
    return m.group(1).strip() if m else ""


def parse_card(card):
    lines, text = card["lines"], "\n".join(card["lines"])
    i = lines.index(card["title"]) if card["title"] in lines else 0
    rest = [l for l in lines[i + 1:] if not SKIP.search(l)]
    company = rest[0] if rest else ""
    # location = first line after company that isn't stipend/duration/posted
    location = next((l for l in rest[1:] if not (STIPEND_RE.search(l) or DURATION_RE.search(l)
                                                 or POSTED_RE.search(l))), "")
    return {"Title": card["title"], "Company": company, "Location": location,
            "Stipend": find(STIPEND_RE, text), "Duration": find(DURATION_RE, text),
            "Posted": find(POSTED_RE, text), "Link": card["url"]}


def login():
    """Auto-login with INTERNSHALA_EMAIL/PASSWORD from .env, else log in by hand. Saves session to auth.json."""
    email, password = os.getenv("INTERNSHALA_EMAIL"), os.getenv("INTERNSHALA_PASSWORD")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        ctx = browser.new_context()
        page = ctx.new_page()
        page.goto(BASE + "/login/user", wait_until="domcontentloaded")
        if email and password:
            page.locator('input[type="email"]:visible, input[name="email"]:visible').first.fill(email)
            page.locator('input[type="password"]:visible').first.fill(password)
            page.locator('button[type="submit"]:visible, input[type="submit"]:visible, '
                         'button:has-text("Login"):visible').first.click()
            try:
                page.wait_for_url(lambda u: "login" not in u, timeout=20000)
                print("Logged in automatically.")
            except Exception:
                input("Auto-login didn't finish (captcha/OTP?). Finish it in the browser, then press Enter...")
        else:
            input("No credentials in .env. Log in in the browser window, then press Enter here...")
        ctx.storage_state(path=AUTH)
        browser.close()
    print("Session saved to", AUTH, "(keep it private, add to .gitignore)")


def scrape(category, pages, wfh, headed):
    slug = f"work-from-home-{category}-internships" if wfh else f"{category}-internship"
    rows = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headed)
        ctx = browser.new_context(storage_state=AUTH if os.path.exists(AUTH) else None)
        page = ctx.new_page()
        for n in range(1, pages + 1):
            url = f"{BASE}/internships/{slug}/" + (f"page-{n}/" if n > 1 else "")
            print("Opening", url)
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            try:
                page.wait_for_selector('a[href*="/detail/"]', state="attached", timeout=15000)
            except Exception:
                print("No listings found on this page, stopping.")
                break
            cards = page.evaluate(COLLECT_JS)
            new = [parse_card(c) for c in cards if c["url"] not in {r["Link"] for r in rows}]
            print(f"  page {n}: {len(new)} internships")
            if not new:
                break
            rows += new
            page.wait_for_timeout(2000)          # be polite between pages
        browser.close()
    return rows


# ---------------- Messages (DMs from organisations) ----------------
# JS: find the open conversation's panel = biggest block around "Chatting with" that doesn't include the left list
CHAT_JS = r"""
() => {
  const hdr = [...document.querySelectorAll('body *')].find(
      e => e.children.length === 0 && /chatting with/i.test(e.textContent));
  if (!hdr) return null;
  let head = hdr, pane = hdr;
  const n = el => (el.innerText || '').split('\n').filter(s => s.trim()).length;
  for (let i = 0; i < 5 && head.parentElement; i++) {          // header block: company + job + recruiter
    if (n(head.parentElement) > 4) break;                      // don't swallow the messages
    head = head.parentElement;
    if (n(head) >= 2) break;
  }
  for (let c = hdr; c.parentElement; c = c.parentElement) {    // right panel, stop before the left list
    const t = c.parentElement.innerText || '';
    if (/all messages/i.test(t) || /unread\s*\(/i.test(t)) { pane = c; break; }
    pane = c.parentElement;
  }
  const lines = s => (s || '').split('\n').map(x => x.trim()).filter(Boolean);
  return { head: lines(head.innerText), body: lines(pane.innerText) };
}
"""
# JS: tag every conversation in the LEFT list (the panel with "All messages") with data-ff-idx, return count
LIST_JS = r"""
() => {
  const dateRe = /^(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}|today|yesterday|\d{1,2}:\d{2}\s*[ap]m|\d{1,2}\s+[a-z]{3}'?\s*\d{0,4})$/i;
  const leaves = [...document.querySelectorAll('body *')].filter(e => e.children.length === 0);
  const tab = leaves.find(e => /^all messages$/i.test(e.textContent.trim()));
  if (!tab) return 0;
  const isDate = e => dateRe.test(e.textContent.trim());
  // left panel = first ancestor of "All messages" that contains dates but not the open chat
  let panel = tab;
  while (panel.parentElement) {
    panel = panel.parentElement;
    if (/chatting with/i.test(panel.innerText || '')) return 0;
    if ([...panel.querySelectorAll('*')].some(e => e.children.length === 0 && isDate(e))) break;
  }
  const items = [];
  for (const d of [...panel.querySelectorAll('*')].filter(e => e.children.length === 0 && isDate(e))) {
    let c = d;   // climb to the conversation card (company + job + preview)
    for (let i = 0; i < 6 && c.parentElement && c.parentElement !== panel; i++) {
      c = c.parentElement;
      if ((c.innerText || '').split('\n').filter(s => s.trim()).length >= 3) break;
    }
    if (!items.includes(c)) items.push(c);
  }
  items.forEach((el, i) => el.setAttribute('data-ff-idx', i));
  return items.length;
}
"""
NOISE = re.compile(r"internshala pro|application feedback|please reply in a professional|unprofessional|"
                   r"language may lead|type a message|type your message|^send$|download app|attach", re.I)
DATE_RE = re.compile(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{1,2}\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\w*'?\s*\d{0,4})", re.I)


def scrape_messages(headed):
    if not os.path.exists(AUTH):
        sys.exit("Not logged in. Run with --login first.")
    rows = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headed)
        ctx = browser.new_context(storage_state=AUTH)
        page = ctx.new_page()
        page.goto(BASE + "/chat/?filter=all", wait_until="domcontentloaded", timeout=60000)
        if "login" in page.url:
            sys.exit("Session expired. Run with --login again.")
        try:
            page.get_by_text("All messages").first.wait_for(timeout=20000)
        except Exception:
            pass
        page.wait_for_timeout(3000)                         # let the list load
        count = page.evaluate(LIST_JS)
        print(f"Found {count} conversations")
        if not count:
            page.screenshot(path="chat_debug.png", full_page=True)
            sys.exit("No conversations found. Saved chat_debug.png - send it to fix the script.")
        for i in range(count):
            if page.evaluate(LIST_JS) <= i:                 # re-tag (page may re-render after a click)
                break
            page.click(f'[data-ff-idx="{i}"]')
            page.wait_for_timeout(3000)                     # let messages load
            url = page.url
            data = page.evaluate(CHAT_JS) or {"head": [], "body": []}
            head = data["head"]
            company = head[0] if head else ""
            job = next((l.split("|")[0].strip() for l in head if "|" in l or " job" in l.lower()
                        or "internship" in l.lower()), head[1] if len(head) > 1 else "")
            recruiter = next((re.sub(r"(?i).*chatting with\s*", "", l) for l in head
                              if "chatting with" in l.lower()), "")
            body = [l for l in data["body"] if l not in head and not NOISE.search(l)
                    and "chatting with" not in l.lower()]
            text = "\n".join(body)
            dates = DATE_RE.findall(text)
            rows.append({"Company": company, "Job": job, "Recruiter": recruiter,
                         "First Date": dates[0] if dates else "", "Last Date": dates[-1] if dates else "",
                         "Messages": text[:32000], "Link": url})
            print(f"[{i + 1}/{count}] {company} | {job} | {len(body)} lines")
            page.wait_for_timeout(1500)                     # be polite
        browser.close()
    return rows


def save_messages(rows, out):
    cols = ["Company", "Job", "Recruiter", "First Date", "Last Date", "Messages", "Link"]
    wb = Workbook(); ws = wb.active; ws.title = "Messages"; ws.append(cols)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
    for r in rows:
        ws.append([r[c] for c in cols])
        ws.cell(ws.max_row, 6).alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFG", [28, 35, 20, 12, 12, 90, 45]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(out)
    print(f"\nSaved {len(rows)} conversations -> {out}")


def save(rows, out):
    cols = ["Title", "Company", "Location", "Stipend", "Duration", "Posted", "Link"]
    wb = Workbook(); ws = wb.active; ws.title = "Internships"; ws.append(cols)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
    for r in rows:
        ws.append([r[c] for c in cols])
        ws.cell(ws.max_row, 1).hyperlink = r["Link"]
    for col, w in zip("ABCDEFG", [40, 32, 25, 22, 12, 14, 70]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes, ws.auto_filter.ref = "A2", ws.dimensions
    wb.save(out)
    print(f"\nSaved {len(rows)} internships -> {out}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Scrape Internshala internships to Excel")
    ap.add_argument("category", nargs="?", default="python", help="e.g. python, web-development, data-science")
    ap.add_argument("--pages", type=int, default=3)
    ap.add_argument("--wfh", action="store_true", help="work from home only")
    ap.add_argument("--headed", action="store_true", help="show the browser")
    ap.add_argument("--login", action="store_true", help="log in once and save session")
    ap.add_argument("--messages", action="store_true", help="export chat messages (needs --login first)")
    ap.add_argument("-o", "--out", default="internshala.xlsx")
    a = ap.parse_args()
    if a.login:
        login(); sys.exit()
    if a.messages:
        save_messages(scrape_messages(a.headed), "internshala_messages.xlsx"); sys.exit()
    save(scrape(a.category, a.pages, a.wfh, a.headed), a.out)