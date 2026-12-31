"""Cross-reference space-industry Aggies with the AggieNetwork "Find an Aggie" directory.

Reuses ../AFS/afs_find_aggies.py (browser, search, card/profile parsing) and the
signed-in persistent profile in ../aggienetwork/playwright-profile.

  python space_lookup.py people  in1.json [in2.json ...]   # match named people, open their profiles
  python space_lookup.py companies "SpaceX" "Axiom Space"  # list directory cards for company keywords
  python space_lookup.py profiles urls.json                # open given profile URLs

Results are cached in an.json after every lookup, so reruns resume. Stops at the
site's daily lookup limit.
"""
import asyncio, json, os, re, sys
from playwright.async_api import async_playwright

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "AFS"))
import afs_find_aggies as afs  # noqa: E402

PROFILE = os.path.join(HERE, "..", "aggienetwork", "playwright-profile")
CACHE = os.path.join(HERE, "an.json")
STOP = {"the", "and", "inc", "llc", "corp", "corporation", "company", "group", "of",
        "systems", "technologies", "technology", "services", "space", "aerospace", "center",
        "international", "co", "ltd", "national", "administration"}


def load():
    if os.path.exists(CACHE):
        return json.load(open(CACHE, encoding="utf-8"))
    return {"people": {}, "companies": {}, "profiles": {}}


def save(db):
    import time
    data = json.dumps(db, ensure_ascii=False, indent=1)
    for i in range(10):  # Dropbox can briefly lock the file while syncing
        try:
            with open(CACHE, "w", encoding="utf-8") as f:
                f.write(data)
            return
        except PermissionError:
            time.sleep(1 + i)


def words(t):
    return {w for w in re.findall(r"[a-z]{2,}", (t or "").lower())} - STOP


def full_year(yy):
    yy = int(yy)
    return 2000 + yy if yy <= 40 else 1900 + yy


def evaluate(person, e):
    s = afs.match_score(person["full_name"], e["name"])
    if not s:
        return 0, []
    why = []
    comp = words(person.get("company")) | ({"nasa"} if "nasa" in (person.get("company") or "").lower() else set())
    if comp & words(e["company"] + " " + e["job_title"]):
        s += 4; why.append("employer matches")
    gy = re.findall(r"(19|20)(\d{2})", str(person.get("grad_year") or ""))
    listed = {full_year(y) for y in re.findall(r"'(\d{2})\b", e["degree"] + " " + e["class_year"])}
    if gy and listed:
        want = {int(a + b) for a, b in gy}
        if want & listed:
            s += 4; why.append("year matches")
        elif min(abs(a - b) for a in want for b in listed) <= 2:
            s += 2; why.append("year within 2")
        else:
            s -= 4; why.append("year mismatch")
    if words(person.get("tamu_major")) & words(e["degree"]):
        s += 2; why.append("major matches")
    return s, why


async def open_profile(page, url, db):
    if url in db["profiles"]:
        return db["profiles"][url]
    c = await afs.parse_profile(page, url)
    await afs.check_limit(page)
    db["profiles"][url] = c
    save(db)
    return c


async def do_people(page, db, files):
    people = []
    for f in files:
        people += json.load(open(f, encoding="utf-8"))
    for n, person in enumerate(people, 1):
        key = person["full_name"]
        if key in db["people"] and not str(db["people"][key].get("status", "")).startswith("error"):
            continue
        rec = {"status": "no match", "candidates": []}
        try:
            cands = {}
            for q in afs.query_variants(re.sub(r"\(.*?\)", "", key)):
                for card in await afs.run_search(page, q):
                    e = await afs.parse_card(card)
                    if not e["profile_url"]:
                        continue
                    s, why = evaluate(person, e)
                    if s > 0:
                        cands[e["profile_url"]] = dict(e, score=s, why=why)
                if cands:
                    break
                await asyncio.sleep(2)
            cl = sorted(cands.values(), key=lambda e: -e["score"])
            rec["candidates"] = cl[:5]
            if cl:
                top = cl[0]
                clear = len(cl) == 1 or top["score"] - cl[1]["score"] >= 2
                strong = "employer matches" in top["why"] or "year matches" in top["why"]
                if clear and (strong or len(cl) == 1):
                    rec["status"] = "matched"
                    rec["match"] = top
                    rec["contact"] = await open_profile(page, top["profile_url"], db)
                else:
                    rec["status"] = "ambiguous"
        except afs.LimitReached as exc:
            print("[STOPPED] limit:", str(exc)[:200]); return
        except Exception as exc:
            rec["status"] = "error: " + str(exc).splitlines()[0][:120]
        db["people"][key] = rec
        save(db)
        m = rec.get("match") or {}
        print("[%d/%d] %s -> %s | %s %s | %s | email=%s" % (n, len(people), key, rec["status"],
              m.get("name", ""), m.get("class_year", ""), m.get("company", ""),
              (rec.get("contact") or {}).get("email", "")), flush=True)
        await asyncio.sleep(3)


async def do_companies(page, db, names):
    for q in names:
        if q in db["companies"]:
            continue
        try:
            cards = [await afs.parse_card(c) for c in await afs.run_search(page, q)]
        except afs.LimitReached as exc:
            print("[STOPPED] limit:", str(exc)[:200]); return
        db["companies"][q] = cards
        save(db)
        print("%s: %d cards" % (q, len(cards)), flush=True)
        await asyncio.sleep(4)


async def do_profiles(page, db, f):
    urls = json.load(open(f, encoding="utf-8"))
    for n, u in enumerate(urls, 1):
        if u in db["profiles"]:
            continue
        try:
            c = await open_profile(page, u, db)
        except afs.LimitReached as exc:
            print("[STOPPED] limit:", str(exc)[:200]); return
        print("[%d/%d] %s email=%s" % (n, len(urls), u, c.get("email")), flush=True)
        await asyncio.sleep(3)


async def main():
    mode, args = sys.argv[1], sys.argv[2:]
    db = load()
    async with async_playwright() as p:
        ctx = await afs.launch_context(p, PROFILE)
        try:
            if not await afs.ensure_logged_in(ctx, 20):
                return
            page = await ctx.new_page()
            if mode == "people":
                await do_people(page, db, args)
            elif mode == "companies":
                await do_companies(page, db, args)
            else:
                await do_profiles(page, db, args[0])
        finally:
            await ctx.close()

asyncio.run(main())
