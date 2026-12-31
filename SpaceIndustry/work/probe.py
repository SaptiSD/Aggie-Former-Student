"""Check the AggieNetwork session and whether company keywords work in Find an Aggie."""
import asyncio, os, sys, json
from playwright.async_api import async_playwright
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "AFS"))
import afs_find_aggies as afs
PROFILE = os.path.join(HERE, "..", "aggienetwork", "playwright-profile")

async def main(wait):
    async with async_playwright() as p:
        ctx = await afs.launch_context(p, PROFILE)
        try:
            if not await afs.ensure_logged_in(ctx, wait):
                print("NOT_LOGGED_IN"); return
            page = await ctx.new_page()
            for q in sys.argv[2:]:
                cards = await afs.run_search(page, q)
                body = await page.inner_text("body")
                import re
                m = re.search(r"found\s+([\d,]+)\s+Aggie", body)
                print("QUERY", q, "banner:", m.group(0) if m else None, "cards:", len(cards))
                for c in cards[:8]:
                    print("  ", json.dumps(await afs.parse_card(c)))
                await asyncio.sleep(3)
        finally:
            await ctx.close()
asyncio.run(main(float(sys.argv[1])))
