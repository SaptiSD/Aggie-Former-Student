"""Look up the Titan Briefs people in the AggieNetwork directory.

Reuses the browser/search/parsing code in ../AFS/afs_find_aggies.py but decides
matches more strictly: the name must match AND the class/degree year must be
plausible. A profile is opened only when exactly one candidate stands out;
otherwise the row is marked "ambiguous" with no personal details filled in.

One name at a time, saved after every name, rerun to resume. Stops at the
site's daily lookup limit. Sign in by hand in the browser window.

    python titan_lookup.py [--batch N]
"""
import argparse
import asyncio
import json
import os
import re
import sys

import openpyxl
from playwright.async_api import async_playwright

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "AFS"))
import afs_find_aggies as afs  # noqa: E402

BOOK = os.path.join(HERE, "Titan_Briefs_AFS_Contact_Research.xlsx")
CANDS = os.path.join(HERE, "Titan_Briefs_AFS_Candidates.json")
PROFILE = os.path.join(HERE, "..", "aggienetwork", "playwright-profile")
STOP = {"the", "and", "inc", "llc", "llp", "company", "corporation", "group", "of",
        "university", "texas", "services", "capital", "partners", "management",
        "international", "bank", "a&m", "energy", "consulting", "school", "office"}


def full_year(yy):
    yy = int(yy)
    return 2000 + yy if yy <= 40 else 1900 + yy


def words(text):
    return {w for w in re.findall(r"[a-z&]{3,}", (text or "").lower())} - STOP


def evaluate(person, entry):
    """(score, reasons); score 0 = not this person."""
    name = afs.match_score(person["name"], entry["name"])
    if not name:
        return 0, []
    years = {full_year(y) for y in re.findall(r"\d{2}", person["years"] or "")}
    degree_years = {full_year(y) for y in re.findall(r"'(\d{2})\b", entry["degree"])}
    class_year = {full_year(y) for y in re.findall(r"\d{2}", entry["class_year"])}
    listed = degree_years | class_year
    low, high = (min(years) - 3, max(years) + 3) if years else (2013, 2029)
    if listed and not any(low <= y <= high for y in listed):
        return 0, []
    score, why = name, []
    if not listed:
        score -= 2
        why.append("no class year listed")
    elif years & listed:
        score += 4
        why.append("year matches resume")
    elif years and min(abs(a - b) for a in years for b in listed) <= 1:
        score += 2
        why.append("year within 1 of resume")
    else:
        why.append("year plausible")
    if words(person["work"]) & words(entry["company"]):
        score += 4
        why.append("employer on resume")
    if words(person["major"]) & words(entry["degree"]):
        score += 2
        why.append("major matches")
    return score, why


async def find(page, person):
    best, used = {}, ""
    for query in afs.query_variants(person["name"]):
        used = query
        for card in await afs.run_search(page, query):
            e = await afs.parse_card(card)
            if not e["profile_url"]:
                continue
            score, why = evaluate(person, e)
            if score:
                best[e["profile_url"]] = dict(e, score=score, why=why)
        if best:
            break
        await asyncio.sleep(2)
    return used, sorted(best.values(), key=lambda e: -e["score"])


async def amain(batch):
    wb = openpyxl.load_workbook(BOOK)
    ws = wb.active
    col = {c.value: c.column for c in ws[1] if c.value}
    saved = json.load(open(CANDS, encoding="utf-8")) if os.path.exists(CANDS) else {}

    def get(r, name):
        return ws.cell(r, col[name]).value or ""

    todo = [r for r in range(2, ws.max_row + 1)
            if not get(r, "Match Status") or str(get(r, "Match Status")).startswith("error")]
    todo = todo[:batch] if batch else todo
    print("[i] %d to look up" % len(todo))
    async with async_playwright() as p:
        context = await afs.launch_context(p, PROFILE)
        try:
            if not await afs.ensure_logged_in(context, 30):
                return
            page = await context.new_page()
            errors = 0
            for n, r in enumerate(todo, 1):
                person = {"name": "%s %s" % (get(r, "First Name"), get(r, "Last Name")),
                          "years": get(r, "Person Class Years"),
                          "work": get(r, "Titan Employers"),
                          "major": get(r, "Titan Major(s)")}
                values = {"Full Name": person["name"]}
                try:
                    used, cands = await find(page, person)
                    saved[get(r, "Titan Name")] = cands
                    values["Searched For"] = used
                    if not cands:
                        values["Match Status"] = "no match"
                    elif len(cands) > 1 and cands[0]["score"] - cands[1]["score"] < 2:
                        values["Match Status"] = "ambiguous"
                        values["Notes"] = "%d plausible people; none filled in" % len(cands)
                    else:
                        e = cands[0]
                        c = await afs.parse_profile(page, e["profile_url"])
                        await afs.check_limit(page)
                        values.update({
                            "Match Status": "matched", "Matched Name": e["name"],
                            "Class Year": e["class_year"], "Job Title": e["job_title"],
                            "Company": e["company"], "Degree": e["degree"],
                            "Location": e["location"], "Profile URL": e["profile_url"],
                            "Email": c["email"], "Phone": c["phone"],
                            "Home Phone": c["home_phone"],
                            "Business Phone": c["business_phone"],
                            "Home Address": c["home_address"],
                            "Business Address": c["business_address"],
                            "Notes": "; ".join(e["why"])})
                    errors = 0
                except afs.LimitReached as exc:
                    print("[STOPPED] lookup limit: %s" % str(exc)[:200])
                    break
                except Exception as exc:
                    errors += 1
                    values["Match Status"] = "error: %s" % str(exc).splitlines()[0][:120]
                for k, v in values.items():
                    ws.cell(r, col[k]).value = v
                wb.save(BOOK)
                with open(CANDS, "w", encoding="utf-8") as f:
                    json.dump(saved, f, ensure_ascii=False, indent=1)
                print("[%d/%d] %s -> %s | %s %s | %s" % (
                    n, len(todo), person["name"], values["Match Status"],
                    values.get("Matched Name", ""), values.get("Class Year", ""),
                    values.get("Notes", "")))
                if errors >= 3:
                    print("[STOPPED] 3 errors in a row")
                    break
                await asyncio.sleep(3)
        finally:
            await context.close()


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--batch", type=int, default=0)
    asyncio.run(amain(ap.parse_args().batch))
