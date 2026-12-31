# Prompt: Aggies by Industry, cloud run (stages A, C, D)

This is the cloud version of `Industry_Research_Prompt.md`. It runs in a cloud
session on a checkout of the private repo `SaptiSD/Aggie-Former-Student`. The
Aggie Network cross-check (stage B) is NOT part of this run. It runs later on
the user's laptop, because it needs the user's signed-in browser profile, which
never leaves the laptop.

---

Use a workflow (multi-agent orchestration). I authorize a large run: up to about 60 agents in total. Run one orchestration track per industry, all in parallel, and use as many agents per track as it needs.

## Goal

Find Texas A&M former students (Aggies) who work in, own, or founded companies in each of the 10 industries below. For each industry, produce:

1. One CSV with one row per person.
2. A one-page cover sheet PDF. It describes the problem, how it was solved, the results, and the CSV column headings (the schema).
3. A stage-B input file for the later Aggie Network cross-check (see "Hand-off to stage B").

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

Output folder (repo-relative): `Industries/<Folder>/`, containing
`<Folder>_Aggies.csv`, `<Folder>_Cover.pdf`, `<Folder>_stageB_input.json`, the build scripts, and the intermediate JSON (one JSON per agent).

## Repo and environment

- Work on a new branch named `industry-research`. Commit and push to it as each industry finishes, so progress survives an interruption. Never push to `main`. Don't open a pull request.
- All paths are repo-relative. There are no Windows or Dropbox paths in this environment.
- Install what the scripts need: `pip install reportlab openpyxl pymupdf`.
- Don't install Playwright and don't open the Aggie Network site. Don't sign in anywhere.

## Reuse the finished Space Industry project. Read it first.

`SpaceIndustry/` is the template. Only some of its files are in the repo:
- `build_report.py`: merges the data and writes the CSV (see `CSV_COLS` and `category()`). It loads `an.json` (Aggie Network cache) and a scratchpad path; neither exists here. Adapt it so that, when `an.json` is missing, the Aggie Network columns are filled as described below. It must also still work unchanged once an `an.json` is added later, so the laptop can rerun it after stage B.
- `make_cover.py`: the one-page cover sheet. Fix the hard-coded Windows "Data file" path to `Industries/<Folder>/<Folder>_Aggies.csv`.
- `likely_emails.py`: format-based "likely" emails.
- `space_lookup.py`: stage B only. Read it for the name-matching rules, but don't run it.
- `Aggies_in_Space_Industry_Cover.pdf`: the cover sheet I approved. Match its look and its length (one page).
- `AFS/afs_find_aggies.py`: name and nickname matching helpers you may reuse for deduplication. Its browser code is not used here.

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

**B. Aggie Network cross-check: skipped in this run.** Don't attempt it. Write the stage-B input file instead (below).

**C. Email deep dive (parallel, 1–2 agents per industry)**
Search public sources person by person, with 6–10 searches each:
- SBIR.gov award pages (they print PI and business-contact emails).
- State licensing records and filings: TREC, TDI, TDLR and the Texas Board of Veterinary Medical Examiners, where these show emails.
- Papers and theses, patents, SEC filings, speaker pages, association officer lists (Aggie club officer pages list emails), company contact and team pages, capability statements, personal sites.

Rules:
- Report only addresses printed on a public page, with the source URL and year.
- No paid or login data brokers (RocketReach, ZoomInfo, Apollo, Lusha, ContactOut, Hunter).
- Don't sign in anywhere, don't submit forms, and don't contact anyone.
- Record each company's email-format evidence: other real addresses seen at the domain.

**D. Build (per industry)**
- Write the CSV with the schema below, sorted by Category, then Company.
- Write the one-page cover sheet. Under results, say that the Aggie Network cross-check is pending and will be added in a later pass.
- Render the cover to an image (PyMuPDF) and check it before finishing: exactly 1 page, no overflow, "A&M" escaped correctly.

## CSV schema (same 22 columns for every industry)

Name, Category, Company, Title, Sector, Personal Email, Personal Email Status, Personal Email Source, Likely Email (Unconfirmed), Likely Email Confidence, Company Email, Class Year, Major / Degree, Business Location, Business Phone, Company Phone, Aggie Network Verified, Aggie Network Profile, TAMU Evidence, Website, LinkedIn, Notes

Column rules:
- **Category:** one of Founder, Owner, CEO / President / Chair, Executive, Director, Manager, Engineer / Professional, Other.
- **Sector:** the sub-sector within the industry, e.g., Energy: Upstream / Midstream / Oilfield Services / Renewables / Utilities; Veterinary: Small Animal / Large Animal / Equine / Animal Health Industry.
- **Personal Email:** the person's own address, printed on a public page. Never put company or press inboxes here.
- **Personal Email Status:** Current, or "Possibly outdated: <reason>" (old employer, or a source older than about 3 years).
- **Likely Email (Unconfirmed):** only where the current employer's format is evidenced by real addresses at that domain. Use the person's first name and middle initial as the web sources give them (the laptop pass will correct these from the Aggie Network listing). Confidence is medium or low. Never guess for very large employers with no evidenced format.
- **Company Email:** a general or press inbox, kept separate.
- **Aggie Network Verified:** "Pending" for everyone in this run. **Aggie Network Profile:** leave blank.
- **Notes:** all notes merged into one cell with labelled parts: "About: … | Research notes: … | Email search: … | Aggie Network match: pending | Other emails seen: …".
- **Never include** home addresses or home phone numbers.

## Hand-off to stage B

For each industry, write `Industries/<Folder>/<Folder>_stageB_input.json`: a list of objects with `name`, `company`, `title`, `class_year` (or null), `major` (or null), `location` (or null) and `evidence_url`, plus a top-level `directory_keywords` list: 15–30 company names and title keywords for searching the Find an Aggie directory for this industry (e.g. "Veterinarian", "DVM", "Homebuilder", "Midstream", "Fiber"). The laptop pass will feed this to an adapted `space_lookup.py`, then rerun the build.

## Hard constraints

1. **Agent outputs go to files**, one JSON per agent per industry, in each industry's folder. Merging and deduplication happen in scripts, not in chat.
2. **Overlapping industries:** if a person fits two industries (e.g., Construction and Commercial Real Estate), list them in both, with a note.
3. Commit and push to `industry-research` after each industry's build, not only at the end.

## When finished

- Report a short table: industry, people found, confirmed personal emails, likely emails.
- Give the repo path of each cover sheet and the final commit on `industry-research`.
- Don't start new industries or extra work beyond this list.
