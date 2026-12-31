"""Re-search every 'ambiguous' row of the results workbook and save ALL of the
equally-good directory candidates (name, class year, job, company, degree,
location, profile URL) to a JSON file, so each one can be picked by hand.

Stops on its own at the daily lookup limit; rerunning skips rows already saved.

    python afs_ambiguous_candidates.py --workbook Remote_Donors_Contact_Research.xlsx \
        --out ambiguous_candidates.json
"""

import argparse
import asyncio
import json
import os

import openpyxl
from playwright.async_api import async_playwright

import afs_find_aggies as afs


def ambiguous_rows(path):
    ws = openpyxl.load_workbook(path, read_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    h = list(rows[0])
    col = {k: h.index(k) for k in h if k}
    out = []
    for r in rows[1:]:
        if r[col["Match Status"]] != "ambiguous":
            continue
        out.append({k: r[col[k]] for k in (
            "No.", "Full Name", "Donor", "Person Class Years", "Donor Location",
            "Donor Occupation", "Searched For", "Matched Name")})
    return out


async def candidates_for(page, row):
    years = set(str(row["Person Class Years"] or "").replace("'", "").replace(",", " ").split())
    query = row["Searched For"] or afs.search_query(row["Full Name"])
    parsed = [await afs.parse_card(c) for c in await afs.run_search(page, query)]
    scored = []
    for e in parsed:
        if not e.get("profile_url"):
            continue
        score = afs.match_score(row["Full Name"], e["name"])
        if score and years and e["class_year"].lstrip("'") in years:
            score += 5
        if score:
            scored.append(dict(e, score=score))
    scored.sort(key=lambda e: e["score"], reverse=True)
    return query, scored


async def amain(args):
    rows = ambiguous_rows(args.workbook)
    saved = {}
    if os.path.exists(args.out):
        saved = json.load(open(args.out, encoding="utf-8"))
    todo = [r for r in rows if str(r["No."]) not in saved]
    print("[i] %d ambiguous rows, %d already saved, %d to search."
          % (len(rows), len(rows) - len(todo), len(todo)))
    if not todo:
        return
    async with async_playwright() as p:
        context = await afs.launch_context(p, args.profile)
        try:
            if not await afs.ensure_logged_in(context, args.login_wait):
                return
            page = await context.new_page()
            errors = 0
            for n, row in enumerate(todo, 1):
                try:
                    query, cands = await candidates_for(page, row)
                    errors = 0
                except afs.LimitReached as exc:
                    print("[STOPPED] daily lookup limit: %s" % str(exc)[:150])
                    break
                except Exception as exc:
                    errors += 1
                    print("[%d/%d] %s -> error: %s" % (n, len(todo), row["Full Name"],
                                                      str(exc).splitlines()[0][:120]))
                    if errors >= 3:
                        print("[STOPPED] 3 errors in a row")
                        break
                    continue
                saved[str(row["No."])] = dict(row, query=query, candidates=cands)
                with open(args.out, "w", encoding="utf-8") as f:
                    json.dump(saved, f, ensure_ascii=False, indent=1)
                print("[%d/%d] %s -> %d candidate(s)" % (n, len(todo), row["Full Name"],
                                                         len(cands)))
                await asyncio.sleep(args.delay)
        finally:
            await context.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", default="Remote_Donors_Contact_Research.xlsx")
    ap.add_argument("--out", default="ambiguous_candidates.json")
    ap.add_argument("--profile", default=(
        r"C:\Users\sapta\Dropbox\Saptarishi\Aggies\aggienetwork\playwright-profile"))
    ap.add_argument("--login-wait", type=int, default=15)
    ap.add_argument("--delay", type=float, default=1.5)
    asyncio.run(amain(ap.parse_args()))


if __name__ == "__main__":
    main()
