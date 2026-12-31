"""Apply the hand-reviewed picks in ambiguous_decisions.py to the results
workbook.

  * pick == the script's original guess -> status "matched (reviewed)"
  * a different candidate picked        -> fetch that profile, replace the row
  * no candidate fits                   -> status "no match (reviewed)", the
                                           wrong person's details are cleared
The reason and confidence go into Notes. A backup of the workbook is made first.

    python afs_apply_ambiguous.py
"""

import asyncio
import json
import shutil

import openpyxl
from playwright.async_api import async_playwright

import afs_find_aggies as afs
from ambiguous_decisions import DECISIONS

WORKBOOK = "Remote_Donors_Contact_Research.xlsx"
CANDIDATES = "ambiguous_candidates.json"
PROFILE = r"C:\Users\sapta\Dropbox\Saptarishi\Aggies\aggienetwork\playwright-profile"
DETAIL_COLS = ["Matched Name", "Class Year", "Email", "Phone", "Home Phone",
               "Business Phone", "Home Address", "Business Address", "Job Title",
               "Company", "Degree", "Location", "Profile URL"]


async def fetch_profiles(urls):
    out = {}
    async with async_playwright() as p:
        context = await afs.launch_context(p, PROFILE)
        try:
            if not await afs.ensure_logged_in(context, 15):
                raise SystemExit("Login failed; nothing changed.")
            page = await context.new_page()
            for n, url in enumerate(urls, 1):
                await afs.check_limit(page)
                out[url] = await afs.parse_profile(page, url)
                print("[%d/%d] fetched %s" % (n, len(urls), url))
                await asyncio.sleep(1.5)
        finally:
            await context.close()
    return out


def main():
    cands = json.load(open(CANDIDATES, encoding="utf-8"))
    wb = openpyxl.load_workbook(WORKBOOK)
    ws = wb.active
    col = {str(c.value): c.column for c in ws[1] if c.value}
    rows = {ws.cell(row=r, column=1).value: r for r in range(2, ws.max_row + 1)}

    changed = {}
    for no, (idx, _, _) in DECISIONS.items():
        if idx is not None:
            e = cands[str(no)]["candidates"][idx]
            if e["name"] != cands[str(no)]["Matched Name"]:
                changed[no] = e
    profiles = asyncio.run(fetch_profiles([e["profile_url"] for e in changed.values()])) \
        if changed else {}

    backup = WORKBOOK.replace(".xlsx", " (before ambiguous review).xlsx")
    shutil.copyfile(WORKBOOK, backup)
    print("[i] Backup: %s" % backup)

    def put(r, name, value):
        ws.cell(row=r, column=col[name]).value = value

    counts = {"kept": 0, "changed": 0, "none": 0}
    for no, (idx, conf, reason) in DECISIONS.items():
        r = rows[no]
        if idx is None:
            for name in DETAIL_COLS:
                put(r, name, None)
            put(r, "Match Status", "no match (reviewed)")
            put(r, "Notes", "Reviewed: " + reason)
            counts["none"] += 1
            continue
        if no in changed:
            e = changed[no]
            contact = profiles.get(e["profile_url"], {})
            for name in DETAIL_COLS:
                put(r, name, None)
            put(r, "Matched Name", e["name"])
            put(r, "Class Year", e["class_year"])
            put(r, "Job Title", e["job_title"])
            put(r, "Company", e["company"])
            put(r, "Degree", e["degree"])
            put(r, "Location", e["location"])
            put(r, "Profile URL", e["profile_url"])
            for key, name in (("email", "Email"), ("phone", "Phone"),
                              ("home_phone", "Home Phone"),
                              ("business_phone", "Business Phone"),
                              ("home_address", "Home Address"),
                              ("business_address", "Business Address")):
                put(r, name, contact.get(key, ""))
            counts["changed"] += 1
        else:
            counts["kept"] += 1
        put(r, "Match Status", "matched (reviewed)")
        put(r, "Notes", "Reviewed (%s confidence): %s" % (conf, reason))

    wb.save(WORKBOOK)
    print("[done] %d confirmed, %d switched to a different person, %d no match."
          % (counts["kept"], counts["changed"], counts["none"]))


if __name__ == "__main__":
    main()
