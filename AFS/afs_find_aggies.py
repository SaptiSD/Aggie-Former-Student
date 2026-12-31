"""Look up Texas A&M advisory board / council members on the AggieNetwork.com
"Find an Aggie" directory and enrich a copy of the source Excel workbook with
whatever contact detail each member's profile exposes (email, phones, home and
business addresses, job, company, degree, location).

This is a port of the aggienetwork/find_aggies.py lookup, adjusted so the input
and output live in an .xlsx workbook instead of CSVs:

  * reads the names straight out of the source workbook
    (columns: No., First Name, Last Name, Advisory Board / Council),
  * writes results into a NEW copy of the workbook, keeping the original four
    columns and adding one column per piece of scraped detail,
  * throttles the site politely: at most N (default 10) names are in flight at
    once, new searches are paced with --start-delay seconds between launches,
    and there is a short cooldown between the search and the profile requests,
  * saves the workbook after EVERY name, so a crash or Ctrl-C loses at most the
    name that was in flight, and rerunning skips names already filled in,
  * --batch stops after that many NEW names (default 30) so you can eyeball a
    slice of results before continuing; just rerun to carry on from where you
    left off.

The directory is behind a login. The browser runs with a persistent profile
(--profile) so you sign in once and later runs reuse the session. When the
session has expired the program signs in automatically using AGGIE_NETWORK_EMAIL
and AGGIE_NETWORK_PASSWORD if those are set, otherwise it waits for you to sign
in by hand in the browser window it opens. The Chrome "save password?" bubble
is disabled so it never asks to remember the password.

    python afs_find_aggies.py --input "Texas_AM_Advisory_Board_DA_Findings - Copy.xlsx" \
        --output Texas_AM_Advisory_Board_Contact_Research.xlsx --batch 30
"""

import argparse
import asyncio
import os
import random
import re
import sys
import time
import unicodedata
from urllib.parse import urlparse

import openpyxl
from openpyxl.styles import Font
from playwright.async_api import async_playwright

BASE_URL = "https://www.aggienetwork.com/findanaggie/"
SEARCH_BOX = ("#_dirSearch, input[aria-label='Find an Aggie search criteria'], "
              "input[placeholder^='Search. eg'], textarea[placeholder^='Search. eg']")
SEARCH_BUTTON = "#_dirSearchButton, button:has-text('Find Aggies')"
CARD = "div.findanaggieresultsentry"
CARD_FALLBACK = "div:has(> a[href^='/ag/'])"
PROFILE_LINK = "a[href^='/ag/']"

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+1[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}")
CITY_STATE_RE = re.compile(r"[A-Za-z][A-Za-z.\- ]+,\s*[A-Z]{2}(?:\s+\d{5}(?:-\d{4})?)?")
SUFFIXES = {"jr", "sr", "ii", "iii", "iv", "v", "md", "phd", "dds", "esq"}
ASSOCIATION_PHONE = "845-7514"
ASSOCIATION_CITY = "College Station, TX 77840"

# common first-name equivalences, so a directory listing under a formal name
# still matches the nickname in the roster (and vice versa). A token can sit in
# more than one group (e.g. "chris" belongs to christopher and christine).
NICKNAME_GROUPS = {
    "james": {"james", "jim", "jimmy", "jimmie", "jamie", "jem", "jimbo"},
    "robert": {"robert", "rob", "bob", "bobby", "robbie", "bert"},
    "william": {"william", "will", "bill", "billy", "willie", "willy", "liam"},
    "richard": {"richard", "rick", "ricky", "rich", "richie", "dick", "dickie"},
    "michael": {"michael", "mike", "mikey", "mick", "micky"},
    "thomas": {"thomas", "tom", "tommy", "tommie"},
    "daniel": {"daniel", "dan", "danny"},
    "david": {"david", "dave", "davey", "davie"},
    "joseph": {"joseph", "joe", "joey", "jos"},
    "gregory": {"gregory", "greg", "gregg"},
    "edward": {"edward", "ed", "eddie", "ted", "teddy", "ned"},
    "charles": {"charles", "chuck", "charlie", "chas"},
    "stephen": {"stephen", "steven", "steve", "stevie"},
    "jeffrey": {"jeffrey", "jeff", "jeffery", "geoffrey", "geoff"},
    "douglas": {"douglas", "doug"},
    "raymond": {"raymond", "ray"},
    "kenneth": {"kenneth", "ken", "kenny"},
    "lawrence": {"lawrence", "larry"},
    "frank": {"frank", "frankie", "francis", "franklyn"},
    "walter": {"walter", "walt", "wally"},
    "russell": {"russell", "russ", "rusty"},
    "timothy": {"timothy", "tim", "timmy"},
    "patrick": {"patrick", "pat", "paddy"},
    "anthony": {"anthony", "tony"},
    "nicholas": {"nicholas", "nick", "nicky", "nicky"},
    "christopher": {"christopher", "chris", "topher"},
    "christine": {"christine", "christina", "chris", "chrisy", "tina", "christy"},
    "elizabeth": {"elizabeth", "liz", "lizzie", "lizzy", "beth", "betsy", "betty",
                  "eliza", "libby", "lisa", "bess", "bessie"},
    "margaret": {"margaret", "maggie", "meg", "peggy", "peg", "marge", "margie"},
    "katherine": {"katherine", "kathryn", "kate", "katie", "kathy", "cathy",
                  "catherine", "kat", "kitty"},
    "mackenzie": {"mackenzie", "kenzie", "kenzi", "mac", "mack"},
    "madison": {"madison", "maddy", "maddie", "madi"},
    "madeline": {"madeline", "maddy", "maddie", "madi"},
    "patricia": {"patricia", "pat", "patty", "patti", "tricia", "trish"},
    "deborah": {"deborah", "deb", "debbie", "debra", "debby"},
    "jennifer": {"jennifer", "jen", "jenny", "jenn"},
    "susan": {"susan", "sue", "susie", "suzy"},
    "kimberly": {"kimberly", "kim", "kimmy"},
    "cynthia": {"cynthia", "cindy", "cyndi"},
    "barbara": {"barbara", "barb", "barbie"},
    "teresa": {"teresa", "theresa", "terri", "terry", "tess"},
    "victoria": {"victoria", "vicky", "vicki", "tori"},
    "rebecca": {"rebecca", "becky", "becca", "becki"},
    "alexander": {"alexander", "alex", "alec", "sandy"},
    "alexandra": {"alexandra", "alex", "lexi", "sandra"},
    "matthew": {"matthew", "matt", "matty"},
    "donald": {"donald", "don", "donnie", "donny"},
    "duane": {"duane", "dwain", "dwayne", "dwayn"},
    "cassandra": {"cassandra", "cassie", "cassy", "cass", "sandra"},
    "andrew": {"andrew", "andy", "drew"},
    "benjamin": {"benjamin", "ben", "benny", "bennie"},
    "bradley": {"bradley", "brad"},
    "frederick": {"frederick", "fred", "freddy", "freddie", "fredrick"},
    "gerald": {"gerald", "jerry", "gerry"},
    "harold": {"harold", "harry", "hal"},
    "henry": {"henry", "hank", "harry"},
    "john": {"john", "jack", "johnny", "jon", "johny"},
    "jonathan": {"jonathan", "jon", "jonny", "jonathon"},
    "leonard": {"leonard", "leo", "len", "lenny"},
    "martin": {"martin", "marty"},
    "nathaniel": {"nathaniel", "nathan", "nate"},
    "peter": {"peter", "pete"},
    "philip": {"philip", "phillip", "phil"},
    "randall": {"randall", "randy", "rand"},
    "ronald": {"ronald", "ron", "ronnie"},
    "samuel": {"samuel", "sam", "sammy"},
    "stanley": {"stanley", "stan"},
    "theodore": {"theodore", "ted", "teddy", "theo"},
    "vincent": {"vincent", "vince", "vinny"},
    "zachary": {"zachary", "zach", "zack", "zak"},
    "carol": {"carol", "carrie", "carolyn", "lyn"},
    "diane": {"diane", "diana", "di"},
    "janet": {"janet", "jan", "janice"},
    "judith": {"judith", "judy", "judi"},
    "mary": {"mary", "molly", "polly", "mae", "mamie"},
    "nancy": {"nancy", "nan", "nanci"},
    "pamela": {"pamela", "pam"},
    "sandra": {"sandra", "sandy", "sandi"},
    "stephanie": {"stephanie", "steph", "stephi"},
    "valerie": {"valerie", "val"},
    "samantha": {"samantha", "sam", "sammy"},
    "gabrielle": {"gabrielle", "gabby", "gabi"},
    "gabriel": {"gabriel", "gabe"},
}

_TOKEN_TO_GROUPS = {}
for _group, _members in NICKNAME_GROUPS.items():
    for _member in _members:
        _TOKEN_TO_GROUPS.setdefault(_member, set()).add(_group)


def canonicals(token):
    """The set of names a token may be equivalent to, including itself."""
    return _TOKEN_TO_GROUPS.get(token, set()) | {token}


def first_name_variants(token):
    """Alternative spellings to search for a first name (nickname <-> formal)."""
    out = []
    for group in sorted(_TOKEN_TO_GROUPS.get(token, set())):
        if group != token and group not in out:
            out.append(group)                 # nickname -> its formal spelling
    for group in sorted(_TOKEN_TO_GROUPS.get(token, set())):
        if token == group:                    # formal given -> try common nicknames
            for member in sorted(NICKNAME_GROUPS.get(group, set())):
                if member != token and member not in out:
                    out.append(member)
    return out

# new columns appended to the copy of the source workbook, from column E on
NEW_COLUMNS = ["Full Name", "Match Status", "Matched Name", "Class Year",
               "Email", "Phone", "Home Phone", "Business Phone",
               "Home Address", "Business Address", "Job Title", "Company",
               "Degree", "Location", "Searched For", "Profile URL", "Notes"]

# AggieNetwork caps directory lookups per account per day. Once the cap is hit
# the search page stops working, so stop the whole run instead of burning the
# rest of the list as errors.
LIMIT_RE = re.compile(r"(daily|lookup|search)[^.]{0,60}limit|limit[^.]{0,60}(reached|exceeded)"
                      r"|exceeded[^.]{0,40}(limit|searches|lookups)|too many (searches|requests|lookups)",
                      re.I)
MAX_CONSECUTIVE_ERRORS = 3


class LimitReached(Exception):
    pass


class RunState:
    stop = None              # asyncio.Event, created in amain
    consecutive_errors = 0
    reason = ""


BROWSER_ARGS = ["--password-store=basic",
                "--disable-features=SavePasswordBubble,DnsOverHttps"]


# ---------------------------------------------------------------- name utils

def strip_nicknames(name):
    """Andrew F. "Andy" Richardson -> Andrew F.  Richardson."""
    name = re.sub(r"[\"“”][^\"“”]*[\"“”]", " ", name)
    return re.sub(r"\([^)]*\)", " ", name)


def fold_ascii(text):
    """Román -> Roman, José -> Jose, so accents don't break search/matching."""
    return "".join(c for c in unicodedata.normalize("NFKD", text or "")
                   if not unicodedata.combining(c))


def name_tokens(name):
    """Significant lowercase words: drops initials, suffixes and the class year."""
    name = re.sub(r"'\d{2}\b", " ", strip_nicknames(fold_ascii(name)))
    words = re.findall(r"[A-Za-z][A-Za-z'\-]*", name)
    return [w.lower() for w in words if len(w) > 1 and w.lower() not in SUFFIXES]


def initials(name):
    """The middle initials in a name: `David Z. Fan` -> {'z'}."""
    name = re.sub(r"'\d{2}\b", " ", strip_nicknames(fold_ascii(name)))
    return set(w.lower() for w in re.findall(r"\b([A-Za-z])\.", name))


def search_query(name):
    """What gets typed into the directory box: first + last, no initials."""
    tokens = name_tokens(name)
    if len(tokens) >= 2:
        return tokens[0] + " " + tokens[-1]
    return " ".join(tokens) or name.strip()


def query_variants(name):
    """Search strings to try in order, widening only if nothing matches."""
    variants = [search_query(name)]
    tokens = name_tokens(name)

    full = re.sub(r"[^A-Za-z0-9 ]", " ", strip_nicknames(fold_ascii(name)))
    full = re.sub(r"\s+", " ", full).strip().lower()
    if full and full not in variants:
        variants.append(full)

    # nickname <-> formal first name, e.g. "jim patterson" <-> "james patterson"
    if tokens:
        for alt in first_name_variants(tokens[0])[:6]:
            variant = " ".join([alt] + tokens[1:])
            if variant not in variants:
                variants.append(variant)

    nicknames = re.findall(r"[\"“”]([^\"“”]+)[\"“”]", name)
    if nicknames and tokens:
        nick = (nicknames[0].strip() + " " + tokens[-1]).lower()
        if nick not in variants:
            variants.append(nick)
    return variants


def match_score(query_name, result_name):
    """How well a result matches the wanted name; 0 means not the same person.

    A match needs the first names to line up (exact or a known nickname) and the
    surnames to line up -- either exactly, or where the directory appends an
    extra surname (roster "Emiliano Roman" vs directory "Emiliano Roman Urcuyo")
    or the roster itself carries a compound surname.
    """
    want, got = name_tokens(query_name), name_tokens(result_name)
    if not want or not got:
        return 0
    # first name: exact, a known nickname, or the roster first name sitting in a
    # later position of the directory name (never fall back to surname-vs-first)
    first_ok = (want[0] == got[0]
                or bool(canonicals(want[0]) & canonicals(got[0]))
                or want[0] in got[1:])
    if not first_ok:
        return 0
    surname_ok = (want[-1] == got[-1]
                  or (want[0] == got[0] and (
                      (len(got) >= 2 and want[-1] == got[1])
                      or (len(want) >= 2 and got[-1] == want[1]))))
    if not surname_ok:
        return 0
    return (2 + len(set(want) & set(got))
            + len(initials(query_name) & initials(result_name)))


# ------------------------------------------------------------- workbook utils

def workbook_setup(src_xlsx, out_xlsx, force=False):
    """Create out_xlsx as a copy of src_xlsx with the extra contact columns.

    Returns the workbook object, the active sheet, and the column letters of
    the new columns. Idempotent: existing outputs are reused, not wiped.
    """
    fresh = (not os.path.exists(out_xlsx)) or force
    if fresh:
        wb = openpyxl.load_workbook(src_xlsx)
        wb.save(out_xlsx)
        print("[i] Created new workbook copy: %s" % out_xlsx)
    wb = openpyxl.load_workbook(out_xlsx)
    ws = wb.active

    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=5):
        vals = [c.value for c in row]
        if vals and str(vals[0]) == "No.":
            header_row = row[0].row
            break
    if header_row is None:
        sys.exit("Could not find the 'No.' header row in %s" % out_xlsx)

    # first data row follows the header; rows are No. == header_row + no
    first_data_row = header_row + 1

    # reuse columns that already exist (so repeated runs don't keep appending)
    existing = {}
    for cell in ws[header_row]:
        if cell.value is not None:
            existing.setdefault(str(cell.value).strip(), cell.column)

    col_letters = {}
    next_col = ws.max_column + 1
    for label in NEW_COLUMNS:
        if label in existing:
            col = existing[label]
        else:
            col = next_col
            next_col += 1
            cell = ws.cell(row=header_row, column=col)
            cell.value = label
            cell.font = Font(bold=True)
        col_letters[label] = openpyxl.utils.get_column_letter(col)
    wb.save(out_xlsx)

    # record the status of every name already attempted, so we can resume and
    # also retry the ones that found nothing
    statuses = {}
    for row in ws.iter_rows(min_row=first_data_row,
                            max_row=ws.max_row,
                            min_col=1, max_col=1):
        no = row[0].value
        if no is None:
            continue
        status_cell = ws["%s%s" % (col_letters["Match Status"], row[0].row)]
        if status_cell.value not in (None, ""):
            statuses[no] = str(status_cell.value)

    return wb, ws, header_row, first_data_row, col_letters, statuses


def read_names(ws, first_data_row):
    """Return [(no, full_name, first, last, board, years), ...] from the sheet.

    years is the set of two-digit class years from an optional
    "Person Class Years" column, used to break ties between same-name Aggies.
    """
    year_col = None
    for cell in ws[first_data_row - 1]:
        if str(cell.value or "").strip() == "Person Class Years":
            year_col = cell.column
    names = []
    for row in ws.iter_rows(min_row=first_data_row,
                            max_row=ws.max_row,
                            max_col=4):
        no, first, last, board = [c.value for c in row]
        if no is None or not str(first or "").strip() or not str(last or "").strip():
            continue
        years = set()
        if year_col:
            years = set(re.findall(r"\d{2}", str(ws.cell(row=row[0].row,
                                                         column=year_col).value or "")))
        names.append((no, "%s %s" % (str(first).strip(), str(last).strip()),
                      str(first).strip(), str(last).strip(), board or "", years))
    return names


# --------------------------------------------------------------------- login

async def logged_in(page):
    return await page.query_selector(SEARCH_BOX) is not None


def ask_credentials():
    """Environment first, then an interactive prompt. Never persisted."""
    email = os.environ.get("AGGIE_NETWORK_EMAIL", "").strip()
    password = os.environ.get("AGGIE_NETWORK_PASSWORD", "")
    if email and password:
        print("[i] Using AGGIE_NETWORK_EMAIL / AGGIE_NETWORK_PASSWORD.")
        return email, password
    return "", ""


async def submit_login(page, email, password):
    fields = [f for f in await page.query_selector_all("input") if await f.is_visible()]
    email_field = pw_field = None
    for field in fields:
        kind = ((await field.get_attribute("type")) or "text").lower()
        ident = " ".join([await field.get_attribute("name") or "",
                          await field.get_attribute("id") or "",
                          await field.get_attribute("placeholder") or ""]).lower()
        if kind == "password" and pw_field is None:
            pw_field = field
        elif email_field is None and (kind in ("email", "text")
                                      or "user" in ident or "email" in ident):
            email_field = field
    if not (email_field and pw_field):
        print("[!] Could not find the sign-in fields; sign in by hand.")
        return False
    await email_field.fill(email)
    await pw_field.fill(password)
    button = await page.query_selector(
        "button:has-text('SIGN IN'), input[type='submit'], button[type='submit']")
    if button:
        await button.click()
    else:
        await pw_field.press("Enter")
    return True


async def click_remember_no(page, timeout=4000):
    """On the post-login 'May AggieNetwork.com remember you?' page, click No.

    The user wants the site to NOT remember the login, so the browse session
    ends up needing a fresh sign-in on the next browser launch (which the
    script then does automatically with the credentials env vars).
    """
    try:
        if "auth/welcome" not in page.url.lower():
            return False
        try:
            await page.wait_for_selector("button:text-is('No')",
                                         timeout=timeout, state="attached")
        except Exception:
            return False
        btn = await page.query_selector("button:text-is('No')")
        if not btn:
            return False
        await btn.click()
        await asyncio.sleep(2)
        print("[i] Declined 'remember you?' (clicked No).")
        return True
    except Exception:
        return False


async def ensure_logged_in(context, wait_minutes=15):
    page = context.pages[0] if context.pages else await context.new_page()
    try:
        await page.goto(BASE_URL, wait_until="domcontentloaded")
        await asyncio.sleep(3)
        if await logged_in(page):
            print("[i] Existing session is still good.")
            return True

        email, password = ask_credentials()
        if email and password:
            try:
                await submit_login(page, email, password)
                print("[i] Submitted. Finish any 2FA / terms page if it asks.")
            except Exception as exc:
                print("[!] Sign-in attempt failed (%s); sign in by hand." % exc)
        else:
            print("[i] Sign in in the browser window that just opened, including "
                  "any 2FA or terms page.")

        print("[i] Waiting up to %d minutes for the directory to come up..." % wait_minutes)
        deadline = time.time() + wait_minutes * 60
        last_url, ticks = "", 0
        while time.time() < deadline:
            await asyncio.sleep(4)
            ticks += 1
            try:
                if await logged_in(page):
                    print("[i] Signed in.")
                    await asyncio.sleep(2)
                    return True
                if await click_remember_no(page):
                    await page.goto(BASE_URL, wait_until="domcontentloaded")
                    await asyncio.sleep(2)
                    continue
                url = page.url
                if url != last_url:
                    print("    at: %s" % url)
                    last_url = url
                on_directory = urlparse(url).path.rstrip("/").lower().endswith("findanaggie")
                if ticks % 6 == 0 and not on_directory:
                    print("    (returning to the directory)")
                    await page.goto(BASE_URL, wait_until="domcontentloaded")
            except Exception as exc:
                print("    (poll: %s)" % str(exc).splitlines()[0][:120])
        print("[!] Timed out waiting for sign-in.")
        return False
    finally:
        # Closing the last page of a persistent context quits the whole browser,
        # so make sure a keepalive page exists before closing this one.
        if page in context.pages:
            if len(context.pages) == 1:
                await context.new_page()
            await page.close()


def browser_launch_args(headless=False):
    return {"headless": headless, "viewport": {"width": 1280, "height": 950},
            "args": BROWSER_ARGS}


# The directory periodically throws up a "support Find an Aggie" modal (buttons
# such as "Maybe Later"). It overlays the page and silently swallows the search
# click, so a name that really exists gets recorded as "no results". Dismiss any
# visible modal before interacting.
DISMISS_JS = """
() => {
  const visible = (el) => {
    if (!el) return false;
    const r = el.getBoundingClientRect();
    const s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
  };
  let acted = 0;
  const modals = [...document.querySelectorAll('.modal, .modal-dialog, [role=dialog]')].filter(visible);
  for (const m of modals) {
    const ctrls = [...m.querySelectorAll('button, a, [data-dismiss="modal"]')];
    const pick = ctrls.find(b => /maybe later|no thanks|not now|remind me|later|dismiss|skip|close/i.test((b.textContent || '').trim()))
      || ctrls.find(b => b.getAttribute('data-dismiss') === 'modal');
    if (pick) { try { pick.click(); acted++; } catch (e) {} }
    else { m.style.display = 'none'; acted++; }
  }
  document.querySelectorAll('.modal-backdrop').forEach(b => b.remove());
  document.body.classList.remove('modal-open');
  document.body.style.overflow = '';
  return acted;
}
"""


async def dismiss_popups(page):
    """Close the support/help modal if it is blocking the page."""
    try:
        return await page.evaluate(DISMISS_JS)
    except Exception:
        return 0


# ------------------------------------------------------------------ scraping

async def check_limit(page):
    """Raise LimitReached if the page is showing the daily lookup-cap message."""
    try:
        body = await page.inner_text("body")
    except Exception:
        return
    hit = LIMIT_RE.search(body)
    if hit:
        start = max(0, hit.start() - 80)
        raise LimitReached(re.sub(r"\s+", " ", body[start:hit.end() + 80]).strip())


async def run_search(page, query, timeout=25):
    if not await logged_in(page):
        await page.goto(BASE_URL, wait_until="domcontentloaded")
        await asyncio.sleep(2)
    await dismiss_popups(page)
    box = await page.query_selector(SEARCH_BOX)
    if not box:
        await check_limit(page)
        raise RuntimeError("no search box on %s (session may have expired)" % page.url)

    try:
        await box.click(timeout=5000)
    except Exception:
        try:
            await page.evaluate("(el) => el.focus()", box)
        except Exception:
            pass
    await page.keyboard.press("Control+A")
    await page.keyboard.press("Delete")
    await page.keyboard.type(query, delay=40)

    async def _submit():
        await dismiss_popups(page)
        await asyncio.sleep(0.5)
        button = await page.query_selector(SEARCH_BUTTON)
        if button and await button.is_visible():
            try:
                await button.click(timeout=8000)
                return
            except Exception:
                try:
                    await page.evaluate("(el) => el.click()", button)
                    return
                except Exception:
                    pass
        await page.keyboard.press("Enter")

    wanted = set(re.findall(r"[a-z]+", query.lower()))
    await _submit()
    cards = []
    for attempt in range(2):
        await check_limit(page)
        banner_seen = False
        deadline = time.time() + timeout
        while time.time() < deadline:
            await asyncio.sleep(1)
            banner = re.search(r"(.{0,80}?)found\s+([\d,]+)\s+Aggie",
                               await page.inner_text("body"))
            if banner and set(re.findall(r"[a-z]+", banner.group(1).lower())) <= wanted:
                await asyncio.sleep(1.5)
                banner_seen = True
                break
        cards = await page.query_selector_all(CARD)
        if not cards:
            cards = await page.query_selector_all(CARD_FALLBACK)
        if cards or banner_seen or attempt == 1:
            break
        # No banner and no cards: the modal probably ate the search click. Retry.
        await dismiss_popups(page)
        await asyncio.sleep(1)
        await _submit()
    return cards



async def text_of(el, selector):
    found = await el.query_selector(selector) if el else None
    return (await found.inner_text()).strip() if found else ""


async def labelled_value(card, label):
    """Card fields look like <span title="Company"></span> Acme Inc."""
    el = await card.query_selector("p:has([title='%s']), p:has([aria-label='%s'])"
                                   % (label, label))
    if not el:
        return ""
    value = re.sub(r"\s+", " ", await el.inner_text()).strip()
    return re.sub(r"^%s\s*:?\s*" % re.escape(label), "", value).strip(" :")


async def parse_card(card):
    link = await card.query_selector(PROFILE_LINK)
    url = await link.get_attribute("href") if link else ""
    if url and not url.startswith("http"):
        url = "https://www.aggienetwork.com" + url

    name = await text_of(card, ".findanaggiename")
    if not name:
        name = await text_of(card, "p")
    job = await text_of(card, ".findanaggiejobtitle")
    if not job:
        paragraphs = [(await p.inner_text()).strip()
                      for p in await card.query_selector_all("p")]
        job = paragraphs[1] if len(paragraphs) > 1 else ""

    year = re.search(r"'(\d{2})\b", name)
    return {
        "name": re.sub(r"\s*'\d{2}\s*$", "", name).strip(),
        "class_year": "'" + year.group(1) if year else "",
        "job_title": job,
        "company": await labelled_value(card, "Company"),
        "degree": await labelled_value(card, "A&M Degree(s)"),
        "location": await labelled_value(card, "Location"),
        "profile_url": url,
    }


async def parse_profile(page, url, debug_dir=None):
    """Copy the contact detail off an /ag/<id>/ profile page."""
    info = {"email": "", "phone": "", "home_phone": "", "business_phone": "",
            "home_address": "", "business_address": ""}
    await page.goto(url, wait_until="domcontentloaded")
    await asyncio.sleep(3)
    try:
        await page.wait_for_selector("#addresses", timeout=8000, state="attached")
    except Exception:
        pass

    if debug_dir:
        os.makedirs(debug_dir, exist_ok=True)
        slug = re.sub(r"\W+", "_", url.rstrip("/").rsplit("/", 1)[-1])
        with open(os.path.join(debug_dir, slug + ".html"), "w", encoding="utf-8") as f:
            f.write(await page.content())

    for block_id, addr_key, phone_key in (
            ("#homeaddress", "home_address", "home_phone"),
            ("#businessaddress", "business_address", "business_phone")):
        block = await page.query_selector(block_id)
        if not block:
            continue
        text = await block.inner_text()
        phone = PHONE_RE.search(text)
        if phone and ASSOCIATION_PHONE not in phone.group(0):
            info[phone_key] = phone.group(0).strip()
        address = re.sub(r"\s*\n\s*", ", ", PHONE_RE.sub("", text))
        address = re.sub(r"(,\s*)+", ", ", address).strip(" ,")
        if address and ASSOCIATION_CITY not in address:
            info[addr_key] = address

    contact = await page.query_selector("#addresses")
    mail = await contact.query_selector("a[href^='mailto:']") if contact else None
    if mail:
        address = (await mail.get_attribute("href")).split("mailto:", 1)[-1].split("?")[0]
        if "aggienetwork.com" not in address.lower():
            info["email"] = address

    info["phone"] = info["home_phone"] or info["business_phone"]
    return info


# ------------------------------------------------------------------ pipeline

async def scrape_name(context, sem, item, wb, ws, col_letters, out_path,
                      first_data_row, debug_dir):
    """Search + profile scrape for one member. Saves to the workbook when done."""
    no, full_name, first, last, board, years = item
    row_idx = first_data_row + no - 1
    status_col = col_letters["Match Status"]
    notes_col = col_letters["Notes"]

    page = None
    try:
        async with sem:
            if RunState.stop.is_set():
                return no, full_name, "skipped (limit reached)"
            page = await context.new_page()
            # be polite between the search and the profile hit
            await asyncio.sleep(random.uniform(0.5, 1.5))

            scored, used_query, seen, failed = [], "", 0, None
            for query in query_variants(full_name):
                used_query = query
                try:
                    parsed = [await parse_card(c) for c
                              in await run_search(page, query)]
                except Exception as exc:
                    failed = exc
                    break
                seen = max(seen, len(parsed))
                scored = []
                for e in parsed:
                    if not e.get("profile_url"):
                        continue
                    score = match_score(full_name, e["name"])
                    # same class year as the donor listing: strong tiebreak
                    if score and years and e["class_year"].lstrip("'") in years:
                        score += 5
                    scored.append((score, e))
                scored.sort(key=lambda pair: pair[0], reverse=True)
                if scored and scored[0][0] > 0:
                    break

            if isinstance(failed, LimitReached):
                # leave the row untouched so the next run picks it up
                RunState.reason = str(failed)
                RunState.stop.set()
                return no, full_name, "LIMIT REACHED: %s" % failed
            if failed is not None:
                RunState.consecutive_errors += 1
                if RunState.consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
                    RunState.reason = ("%d errors in a row (last: %s)"
                                       % (RunState.consecutive_errors, failed))
                    RunState.stop.set()
                ws["%s%s" % (status_col, row_idx)] = "error: %s" % failed
                ws["%s%s" % (col_letters["Searched For"], row_idx)] = used_query
            elif not scored or scored[0][0] == 0:
                ws["%s%s" % (status_col, row_idx)] = "no match" if seen else "no results"
                ws["%s%s" % (col_letters["Searched For"], row_idx)] = used_query
            else:
                score, entry = scored[0]
                ambiguous = len([s for s, _ in scored if s == score]) > 1
                try:
                    contact = await parse_profile(page, entry["profile_url"],
                                                  debug_dir or None)
                except Exception as exc:
                    contact = {}

                ws["%s%s" % (status_col, row_idx)] = "ambiguous" if ambiguous else "matched"
                ws["%s%s" % (col_letters["Matched Name"], row_idx)] = entry["name"]
                ws["%s%s" % (col_letters["Class Year"], row_idx)] = entry["class_year"]
                ws["%s%s" % (col_letters["Email"], row_idx)] = contact.get("email", "")
                ws["%s%s" % (col_letters["Phone"], row_idx)] = contact.get("phone", "")
                ws["%s%s" % (col_letters["Home Phone"], row_idx)] = contact.get("home_phone", "")
                ws["%s%s" % (col_letters["Business Phone"], row_idx)] = contact.get("business_phone", "")
                ws["%s%s" % (col_letters["Home Address"], row_idx)] = contact.get("home_address", "")
                ws["%s%s" % (col_letters["Business Address"], row_idx)] = contact.get("business_address", "")
                ws["%s%s" % (col_letters["Job Title"], row_idx)] = entry["job_title"]
                ws["%s%s" % (col_letters["Company"], row_idx)] = entry["company"]
                ws["%s%s" % (col_letters["Degree"], row_idx)] = entry["degree"]
                ws["%s%s" % (col_letters["Location"], row_idx)] = entry["location"]
                ws["%s%s" % (col_letters["Profile URL"], row_idx)] = entry["profile_url"]
                ws["%s%s" % (col_letters["Searched For"], row_idx)] = used_query
                if ambiguous:
                    ws["%s%s" % (notes_col, row_idx)] = "multiple equal matches"

            if failed is None:
                RunState.consecutive_errors = 0
            ws["%s%s" % (col_letters["Full Name"], row_idx)] = full_name
            wb.save(out_path)
            return no, full_name, ws["%s%s" % (status_col, row_idx)].value
    except Exception as exc:
        if page is not None:
            try:
                ws["%s%s" % (status_col, row_idx)] = "error: %s" % exc
                wb.save(out_path)
            except Exception:
                pass
        return no, full_name, "error: %s" % exc
    finally:
        if page is not None:
            try:
                await page.close()
            except Exception:
                pass


async def launch_context(p, profile, headless=False):
    return await p.chromium.launch_persistent_context(
        user_data_dir=profile, **browser_launch_args(headless))


async def amain(args):
    wb, ws, header_row, first_data_row, col_letters, statuses = workbook_setup(
        args.input, args.output, force=args.force)
    all_names = read_names(ws, first_data_row)

    if args.retry:
        failed_states = ({"error"} if args.errors_only
                         else {"no match", "no results", "error"})
        todo = [n for n in all_names
                if str(statuses.get(n[0], "")).split(":")[0].strip() in failed_states]
    elif args.resume:
        # rows that errored (e.g. after the daily cap) plus rows never tried,
        # in sheet order -- i.e. pick up exactly where the last run broke off
        todo = [n for n in all_names
                if n[0] not in statuses
                or str(statuses[n[0]]).startswith("error")]
    elif args.from_no:
        todo = [n for n in all_names if n[0] >= args.from_no]
    else:
        todo = [n for n in all_names if n[0] not in statuses]
    done_count = len(all_names) - len(todo)

    if args.check_login:
        async with async_playwright() as p:
            context = await launch_context(p, args.profile, args.headless)
            try:
                ok = await ensure_logged_in(context, args.login_wait)
                print("[i] Login %s" % ("OK" if ok else "FAILED"))
            finally:
                await context.close()
        return

    if not todo:
        print("[i] Nothing to do -- all %d name(s) in %s are already filled in."
              % (len(all_names), args.output))
        return

    batch = todo[: args.batch] if args.batch else todo
    print("[i] %d name(s) total, %d already done, processing %d in this run "
          "(workers=%d, start-delay=%.1fs, retry=%s)." %
          (len(all_names), done_count, len(batch), args.workers,
           args.start_delay, args.retry))
    print("[i] Workbook will be saved after every name: %s" % args.output)

    RunState.stop = asyncio.Event()
    sem = asyncio.Semaphore(args.workers)
    tasks = []
    async with async_playwright() as p:
        context = await launch_context(p, args.profile, args.headless)
        try:
            if not await ensure_logged_in(context, args.login_wait):
                print("[!] Login failed; %d name(s) left unfilled." % len(batch))
                return
            for item in batch:
                if RunState.stop.is_set():
                    break
                await asyncio.sleep(args.start_delay)
                tasks.append(asyncio.create_task(
                    scrape_name(context, sem, item, wb, ws, col_letters,
                                args.output, first_data_row, args.debug_dir)))
            done_count = 0
            for task in asyncio.as_completed(tasks):
                no, name, status = await task
                done_count += 1
                print("[%d/%d] %s -> %s" % (done_count, len(batch), name, status))
        finally:
            await context.close()

    if RunState.stop.is_set():
        print("\n[STOPPED] Lookup limit reached -- stopped early.")
        print("          %s" % RunState.reason[:300])
        print("          Rerun with --resume tomorrow to carry on from here.")

    remaining = sum(
        1 for item in all_names
        if ws["%s%s" % (col_letters["Match Status"],
                        first_data_row + item[0] - 1)].value in (None, ""))
    attempted = len(all_names) - remaining
    failed_states = {"no match", "no results", "error"}
    retryable = sum(
        1 for item in all_names
        if str(ws["%s%s" % (col_letters["Match Status"],
                            first_data_row + item[0] - 1)].value or ""
               ).split(":")[0].strip() in failed_states)
    print("\n[done] This run finished %d name(s). %d/%d attempted, %d unfilled." %
          (len(batch), attempted, len(all_names), remaining))
    if remaining > 0:
        print("       Rerun to continue; already-filled rows are skipped.")
    if retryable:
        print("       %d row(s) are 'no match'/'no results'/error and can be "
              "retried with --retry." % retryable)


def main():
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input",
                        default="Texas_AM_Advisory_Board_DA_Findings - Copy.xlsx")
    parser.add_argument("--output",
                        default="Texas_AM_Advisory_Board_Contact_Research.xlsx")
    parser.add_argument("--batch", type=int, default=30,
                        help="look up at most this many NEW names, then stop (0 = all)")
    parser.add_argument("--workers", type=int, default=10,
                        help="how many names may be in flight at once (default 10)")
    parser.add_argument("--start-delay", type=float, default=1.0,
                        help="seconds of pacing between launching each search")
    parser.add_argument("--profile", default=(
        r"C:\Users\sapta\Dropbox\Saptarishi\Aggies\aggienetwork\playwright-profile"),
        help="persistent browser profile, so the login sticks")
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--debug-dir", default="",
                        help="save each profile's HTML here")
    parser.add_argument("--login-wait", type=int, default=15,
                        help="minutes to wait for sign-in")
    parser.add_argument("--force", action="store_true",
                        help="rebuild the output workbook from the input first")
    parser.add_argument("--retry", action="store_true",
                        help="re-attempt only rows with status no match/no results/error")
    parser.add_argument("--resume", action="store_true",
                        help="redo error rows and continue with untried rows, "
                             "stopping when the daily lookup limit is hit")
    parser.add_argument("--errors-only", action="store_true",
                        help="with --retry, re-attempt only rows with status error")
    parser.add_argument("--from-no", type=int, default=0,
                        help="force re-scrape every row with No. >= this value "
                             "(overwrites existing results)")
    parser.add_argument("--check-login", action="store_true",
                        help="only check that the session works, then exit")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        sys.exit("Input workbook not found: " + args.input)
    asyncio.run(amain(args))


if __name__ == "__main__":
    main()