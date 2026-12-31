# Prompt: Aggies by Industry, a parallel contact research run

Copy everything below the line into a new Claude Code session started in
`C:\Users\sapta\Dropbox\Saptarishi\Aggies`.

---

Use a workflow (multi-agent orchestration). I authorize a large run: up to about 60 agents in total. Run one orchestration track per industry, all in parallel, and use as many agents per track as it needs.

## Goal

Find Texas A&M former students (Aggies) who work in, own, or founded companies in each of the 10 industries below. For each industry, produce:

1. One CSV with one row per person.
2. A one-page cover sheet PDF. It describes the problem, how it was solved, the results, and the CSV column headings (the schema).

Email is our primary contact method. At a minimum, every row needs name, company and email. Collect class year, major, business location and phone too, where available.

Industries (folder name in brackets):
1. Food and Beverage (FoodBeverage)
2. Mining and Minerals (MiningMinerals)
3. Medical Device (MedicalDevice)
4. Insurance (Insurance)
5. Energy (Energy)
6. Telecommunications (Telecom)
7. Construction (Construction)
8. Commercial Real Estate (CommercialRealEstate)
9. Residential Real Estate (ResidentialRealEstate)
10. Veterinary (Veterinary)

Output folder: `C:\Users\sapta\Dropbox\Saptarishi\Aggies\Industries\<Folder>\`, containing
`<Folder>_Aggies.csv`, `<Folder>_Cover.pdf`, and the build scripts and intermediate JSON.

## Reuse the finished Space Industry project. Read it first.

`C:\Users\sapta\Dropbox\Saptarishi\Aggies\SpaceIndustry\` is the template. It holds:
- `space_lookup.py`: Aggie Network lookups. It has `people`, `companies` and `profiles` modes, caches to `an.json`, resumes on rerun, and stops at the daily limit. It imports `..\AFS\afs_find_aggies.py` (browser, search, card and profile parsing).
- `build_report.py`: merges the data and writes the CSV (see the `CSV_COLS` and `category()` functions).
- `make_cover.py`: the one-page cover sheet.
- `likely_emails.py`: format-based "likely" emails.
- `Aggies_in_Space_Industry_Cover.pdf`: the cover sheet I approved. Match its look and its length (one page).

Copy and adapt these scripts per industry. Don't rewrite them from scratch.

## Pipeline for each industry

**A. Web research (parallel, 2 agents per industry)**
- **Agent 1, founders and owners:** Aggies who founded, own or are CEO/President of companies in the industry. Small and mid-size companies are the priority.
- **Agent 2, leaders:** Aggies who are VPs, directors, general managers, partners or principals at established companies in the industry.
- Keep a person only with evidence of Texas A&M attendance: a degree, class year, alumni award, university or company bio, or "Aggie" in a reputable source. Record the evidence URL.
- Target 40–80 solid people per industry. Prefer quality over quantity.
- Broad queries such as "Aggie founder <industry>" return the same few names. Mine specific sources instead:
  - Aggie 100 lists (aggie100.com, every year), Texas A&M Outstanding / Distinguished Alumni lists, department "former student" and advisory-board pages.
  - Company "leadership" pages that list education, state association boards, trade-press "40 under 40" lists.
- Industry-specific starting points (suggestions only; go beyond them):
  - **Food and Beverage:** AgriLife and Food Science & Technology alumni, Texas Restaurant Association, Texas wineries and breweries, Aggie-owned restaurant groups and CPG brands.
  - **Mining and Minerals:** geology, geophysics and mining-related alumni, SME (Society for Mining, Metallurgy & Exploration), aggregates and sand companies, lithium and critical-minerals startups.
  - **Medical Device:** Biomedical Engineering alumni, Texas Medical Center Innovation, TAMU Engineering Medicine (EnMed) spinouts, FDA 510(k) applicant founders, SBIR/NIH awards.
  - **Insurance:** Mays Business School finance alumni, Insurance Council of Texas, independent agency owners, insurtech founders, TDI-licensed agency principals.
  - **Energy:** a huge population. Focus on founders and C-suite of independents, oilfield services, midstream, and renewables/storage startups. Sources: Petroleum Engineering Distinguished Alumni, Aggie 100.
  - **Telecommunications:** EE/ECE alumni, rural telecom co-ops, fiber/ISP founders, tower companies, wireless executives.
  - **Construction:** Construction Science department alumni and its advisory council, AGC Texas, ENR Texas rankings, general-contractor owners.
  - **Commercial Real Estate:** Mays Master of Real Estate alumni, Texas A&M Real Estate Center, NAIOP and CCIM chapters, CRE brokerage and development principals.
  - **Residential Real Estate:** homebuilders (Texas Association of Builders), brokerage owners and team leads, TREC-licensed brokers, residential developers.
  - **Veterinary:** a huge population (the College of Veterinary Medicine). Focus on practice owners, veterinary-group executives, animal-health company founders and executives, and Texas VMA leaders.

**B. Aggie Network cross-check (runs one at a time; see the constraint below)**
1. Search the Find an Aggie directory by industry keyword. This found 25 extra people in the space project.
   - First, inspect the directory search page for an industry, occupation or employer filter or an advanced search. If one exists, use it; it is better than free text.
   - Otherwise run free-text searches for the industry's major company names and title keywords (e.g., "Veterinarian", "DVM", "Homebuilder", "Realtor", "Broker", "Insurance Agency", "Midstream", "Fiber").
   - Free text also matches city names (e.g., "Satellite" matched "Satellite Beach"), so filter the results by company and job title.
   - Keep founders, owners, executives, directors and managers. Drop junior staff and retirees unless they founded the company.
2. Search each web-found name with the same matching rules as `space_lookup.py`. A match needs the name to match plus agreement on employer or class year.
   - Review close calls by hand.
   - Mark unresolved ones "Ambiguous" and leave their details unfilled.
3. Open a profile only for people kept in the final list. Profile views count against a daily limit.

**C. Email deep dive (parallel, 1–2 agents per industry)**
The directory does not show emails, so search public sources person by person, with 6–10 searches each:
- SBIR.gov award pages (they print PI and business-contact emails).
- State licensing records and filings: TREC, TDI, TDLR and the Texas Board of Veterinary Medical Examiners, where these show emails.
- Papers and theses, patents, SEC filings, speaker pages, association officer lists (Aggie club officer pages list emails), company contact and team pages, capability statements, personal sites.

Rules:
- Report only addresses printed on a public page, with the source URL and year.
- No paid or login data brokers (RocketReach, ZoomInfo, Apollo, Lusha, ContactOut, Hunter).
- Don't sign in anywhere except the Aggie Network, don't submit forms, and don't contact anyone.
- Record each company's email-format evidence: other real addresses seen at the domain.

**D. Build (per industry)**
- Write the CSV with the schema below, sorted by Category, then Company.
- Write the one-page cover sheet.
- Render the cover to an image and check it before finishing: exactly 1 page, no overflow, "A&M" escaped correctly.

## CSV schema (same 22 columns for every industry)

Name, Category, Company, Title, Sector, Personal Email, Personal Email Status, Personal Email Source, Likely Email (Unconfirmed), Likely Email Confidence, Company Email, Class Year, Major / Degree, Business Location, Business Phone, Company Phone, Aggie Network Verified, Aggie Network Profile, TAMU Evidence, Website, LinkedIn, Notes

Column rules:
- **Category:** one of Founder, Owner, CEO / President / Chair, Executive, Director, Manager, Engineer / Professional, Other.
- **Sector:** the sub-sector within the industry, e.g., Energy: Upstream / Midstream / Oilfield Services / Renewables / Utilities; Veterinary: Small Animal / Large Animal / Equine / Animal Health Industry.
- **Personal Email:** the person's own address, printed on a public page. Never put company or press inboxes here.
- **Personal Email Status:** Current, or "Possibly outdated: <reason>" (old employer, or a source older than about 3 years).
- **Likely Email (Unconfirmed):** only where the current employer's format is evidenced by real addresses at that domain. Use the person's legal first name and middle initial from the Aggie Network listing. Confidence is medium or low. Never guess for very large employers with no evidenced format.
- **Company Email:** a general or press inbox, kept separate.
- **Notes:** all notes merged into one cell with labelled parts: "About: … | Research notes: … | Email search: … | Aggie Network match: … | Other emails seen: …".
- **Never include** home addresses or home phone numbers from the directory.

## Hard constraints

1. **The Aggie Network browser cannot run in parallel.**
   - All lookups share one signed-in Chromium profile: `C:\Users\sapta\Dropbox\Saptarishi\Aggies\aggienetwork\playwright-profile`. Two processes cannot open it at once.
   - The site enforces a daily lookup limit.
   - So run stage B in the main session as a single queue, one industry after another, never from parallel agents. Web research (A) and email search (C) can run in parallel at any time.
   - If the session has expired, the script opens a browser window and waits. Tell me to sign in; never enter my password.
   - If the daily limit is hit, save progress (the scripts already cache and resume). Finish the stages that don't need the directory, tell me what's left, and resume the next day.
2. **Dropbox can lock files while syncing.** Write JSON with retries; `space_lookup.py` already does this.
3. **Agent outputs go to files**, one JSON per agent per industry, in each industry's folder. Merging and deduplication happen in scripts, not in chat.
4. **Overlapping industries:** if a person fits two industries (e.g., Construction and Commercial Real Estate), list them in both, with a note.

## When finished

- Report a short table: industry, people found, verified in the Aggie Network, confirmed personal emails, likely emails.
- Give me the path to each cover sheet.
- Do not attach the CSVs. They only need to be saved in each industry folder.
- Don't start new industries or extra work beyond this list.
