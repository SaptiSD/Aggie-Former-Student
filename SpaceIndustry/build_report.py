"""Merge web research + AggieNetwork cross-reference + email search into an xlsx and a PDF."""
import json, os, re, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
SCR = r"C:\Users\sapta\AppData\Local\Temp\claude\s\293875581010\scratchpad"
web = json.load(open(os.path.join(HERE, "web_candidates.json"), encoding="utf-8"))
disc = json.load(open(os.path.join(HERE, "discovered_people.json"), encoding="utf-8"))
an = json.load(open(os.path.join(HERE, "an.json"), encoding="utf-8"))
ef = os.path.join(HERE, "emails.json")
if not os.path.exists(ef):
    ef = os.path.join(SCR, "emails.json")
emails = {e["name"]: e for e in json.load(open(ef, encoding="utf-8"))} if os.path.exists(ef) else {}

METHOD = [
 "<b>1. Background web research.</b> Two Claude research agents ran in parallel: one looked for Aggie founders and owners of space companies, and one for Aggies in senior roles at space companies and NASA. Each agent kept a person only if a source showed Texas A&amp;M attendance (degree, class year, alumni award, or a university or company biography).",
 "<b>2. Aggie Network cross-reference.</b> Each person was searched by name in the Association of Former Students' <i>Find an Aggie</i> directory (aggienetwork.com). A match was accepted only when the name matched and the employer or class year agreed. The matched profile then supplied class year, degree, location, and business phone and address. Close calls are marked <i>Ambiguous</i>, and no details were filled in for them. The directory was also searched by space-company keyword (SpaceX, Blue Origin, Axiom Space, Intuitive Machines, Firefly, ULA, Odyssey Space Research, ABL, Venus Aerospace, Nanoracks and others). Managers, directors and executives found that way were added; junior staff were left out.",
 "<b>3. Email search.</b> The Aggie Network directory does not display email addresses, so emails come from the public web: one agent did a first pass, then three more did a deeper search for each person, with 6 to 10 searches each, across SBIR and NASA TechPort awards, NASA NTRS and AIAA/IEEE papers, theses, patents and trademark filings, SEC filings, conference and speaker pages, alumni-chapter and society officer lists, capability statements and personal sites. Every address in the <i>Personal Email</i> column is printed on a public page whose URL is recorded in the spreadsheet; <b>none of those was guessed.</b> Personal and company emails are kept in separate columns: <i>Personal Email</i> is the individual's own address; <i>Company Email</i> is the company's general or press inbox, for reference only. <i>Likely Email</i> (in grey italics) is <b>not confirmed</b>: it is built from the company's address format, as shown by real addresses at that domain printed on public pages (for example Blue Origin uses first initial + last name; NASA uses first.middle-initial.last), plus the person's legal name and middle initial from the Aggie Network listing. It is marked medium or low confidence and may bounce. It is given only where the employer's format is known. <i>Not found</i> means no address for that person is published anywhere we could reach.",
 "<b>Columns.</b> AN = verified in the Aggie Network directory. Roles in the directory are self-reported and may be out of date. Confirm the current role before outreach. Home addresses and home phone numbers from the directory are deliberately not included. Full sources, profile links and notes are in the spreadsheet.",
]

# ---- manual review of AggieNetwork matches
ALIAS = {"Andrew Duggleby, PhD, PE": "Andrew Duggleby", "G. Allen Flynt": "Allen Flynt",
         "Dr. Amela Wilson": "Amela Wilson", "Dr. Christopher (Chris) Roscoe": "Chris Roscoe",
         "Gen. Joseph W. \"Joe\" Ashy (USAF, Ret.)": "Joseph Ashy", "Damaris Toepel": "Damaris Toepel",
         "Merri J. Sanchez, Ph.D.": "Merri Sanchez", "Paul Sean Hill": "Paul Hill", "Jacque Malota": "Jacqueline Malota",
         "Trey Perryman": "Trey Perryman", "Col. (Ret.) Michael E. Fossum": "Michael Fossum", "Mickey Mathew": "Mickey Mathew"}
for orig, alias in ALIAS.items():
    a = an["people"].get(alias)
    if a and a.get("status") == "matched" and an["people"].get(orig, {}).get("status") != "matched":
        an["people"][orig] = a
REJECT = {"Pete McGrath": "no match", "Ryan Wickham": "ambiguous"}  # '28 student / MBA '23 with no employer: not confirmed
for k, v in REJECT.items():
    an["people"][k] = {"status": v, "candidates": an["people"][k].get("candidates", [])}
def manual(key, card, why):
    an["people"][key] = {"status": "matched", "match": dict(card, why=[why]),
                         "contact": an["profiles"].get(card["profile_url"], {})}
manual('Robert H. "Bob" Smith, PhD', [c for c in an["companies"]["Blue Origin"] if c["name"] == "Robert H. Smith"][0],
       "manual: Blue Origin listed as employer, class of '86")
manual("David Strack", an["people"]["David Strack"]["candidates"][0], "manual: Aerospace Eng '88, Houston-area aerospace (LinCom); probable")
manual("John Shannon", an["people"]["John Shannon"]["candidates"][0], "manual: Aerospace Eng '87, NASA JSC")
manual("Dr. Christopher (Chris) Roscoe", an["people"]["Chris Roscoe"]["candidates"][1], "manual: Aerospace Eng PhD '12")
# a few NASA leaders matched with employer missing in directory: flag only, keep match

EXEC = re.compile(r"founder|owner|\bceo\b|chief|president|\bcoo\b|\bcfo\b|\bcto\b|chair|head of|principal owner", re.I)


def clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().replace("\ufffd", "ñ")


ACR = {"Coo": "COO", "Ceo": "CEO", "Hr": "HR", "Sme": "SME", "Rf": "RF", "Ehs": "EHS", "Ii": "II", "Gn&C": "GN&C", "Env": "Env.", "Of": "of", "And": "and", "&": "&"}
def nice_title(t):
    return " ".join(ACR.get(w, w) for w in clean(t).title().split())


def degree_parts(deg):
    m = re.findall(r"([A-Za-z&,.' /-]+?)\s*\((?:[A-Z]+)\s*'(\d{2})\)", deg or "")
    return "; ".join(x[0].strip() for x in m), "; ".join("'" + x[1] for x in m)


rows = []
for p in web:
    r = an["people"].get(p["full_name"], {})
    m, c = r.get("match") or {}, r.get("contact") or {}
    major, yrs = degree_parts(m.get("degree", ""))
    e = emails.get(p["full_name"], {})
    title = clean(p.get("title"))
    rows.append(dict(
        name=clean(m.get("name") or p["full_name"]), web_name=p["full_name"],
        company=clean(p["company"]), title=title,
        what=clean(p.get("company_description")),
        email=clean(e.get("email") or p.get("email")),
        email_src=clean(e.get("email_source_url") or p.get("email_source_url")),
        email_year=clean(e.get("email_source_year")),
        company_email=clean(e.get("company_email") or p.get("company_general_email")),
        company_email_src=clean(e.get("company_email_source_url")),
        class_year=clean(m.get("class_year")) or clean(p.get("grad_year")),
        major=major or clean(p.get("tamu_major") or p.get("tamu_degree")),
        degree=clean(m.get("degree")) or clean(p.get("tamu_degree")),
        location=clean(p.get("location")) or clean(m.get("location")),
        an_location=clean(m.get("location")), an_title=clean(m.get("job_title")), an_company=clean(m.get("company")),
        biz_phone=clean(c.get("business_phone")) or clean(p.get("phone")),
        company_phone=clean(e.get("company_phone")),
        biz_address=clean(c.get("business_address")),
        an_status=r.get("status", "not checked"), an_url=m.get("profile_url", ""),
        an_why="; ".join(m.get("why", [])),
        evidence=clean(p.get("tamu_evidence_url")), website=clean(p.get("website")),
        linkedin=clean(p.get("linkedin")), confidence=clean(p.get("confidence")),
        notes=clean(p.get("notes")), source="Web research (" + p.get("source", "") + ")"))

for d in disc:
    c = an["profiles"].get(d["profile_url"], {})
    major, yrs = degree_parts(d["degree"])
    e = emails.get(d["name"], {})
    rows.append(dict(
        name=clean(d["name"]), web_name=d["name"], company=clean(d["company"]),
        title=nice_title(d["job_title"]), what="", email=clean(e.get("email")),
        email_src=clean(e.get("email_source_url")), email_year=clean(e.get("email_source_year")),
        company_email=clean(e.get("company_email")), company_email_src=clean(e.get("company_email_source_url")),
        class_year=clean(d["class_year"]), major=major, degree=clean(d["degree"]),
        location=clean(d["location"]), an_location=clean(d["location"]), an_title=clean(d["job_title"]),
        an_company=clean(d["company"]), biz_phone=clean(c.get("business_phone")),
        company_phone=clean(e.get("company_phone")), biz_address=clean(c.get("business_address")),
        an_status="found in directory", an_url=d["profile_url"], an_why="company search: " + d["query"],
        evidence=d["profile_url"], website="", linkedin="", confidence="high (Aggie); role self-reported",
        notes=clean(e.get("notes")), source="Aggie Network company search"))

deep = {}
for k in "ABC":
    f = os.path.join(HERE, "deep_out_%s.json" % k)
    if not os.path.exists(f):
        f = os.path.join(SCR, "deep_out_%s.json" % k)
    if os.path.exists(f):
        for d in json.load(open(f, encoding="utf-8")):
            deep[clean(d["name"])] = d
for r in rows:
    d = deep.get(r["name"])
    r["email_conf"] = "confirmed page" if r["email"] else ""
    r["co_format"] = r["co_format_ev"] = ""
    if not d:
        continue
    if d.get("personal_email"):
        r["email"] = clean(d["personal_email"]); r["email_src"] = clean(d.get("personal_email_source_url"))
        r["email_year"] = clean(d.get("personal_email_source_year")); r["email_conf"] = clean(d.get("personal_email_confidence"))
    others = d.get("other_personal_emails") or []
    r["other_emails"] = "; ".join(clean(o if isinstance(o, str) else "%s (%s)" % (o.get("email"), o.get("source") or o.get("source_url") or "")) for o in others)
    if d.get("company_general_email"):
        r["company_email"] = clean(d["company_general_email"]); r["company_email_src"] = clean(d.get("company_general_email_source"))
    r["co_format"] = clean(d.get("company_email_format")); r["co_format_ev"] = clean(d.get("company_format_evidence"))
    if d.get("notes"):
        r["email_notes"] = clean(d["notes"])
for r in rows:
    r.setdefault("other_emails", ""); r.setdefault("email_notes", "")
OUTDATED = {"Samuel B. \"Sam\" Gunderson": "former employer (NASA, 2021)",
            "Jennifer B. (Brashares) Goodrum": "former employer (Michael Best Strategies, 2020-22)",
            "Mickey Mathew": "student address (c. 2018-20)", "David L. Strack": "last seen 2008",
            "Evan M. Loomis": "2019; now mainly at Overmatch Ventures"}
NOW = {"Meagan A. Roth": "Now at Firefly Aerospace", "Kevin A. Campbell": "Now Head of Operations, Freeform (metal 3D printing)",
       "Michael A. Venesky": "Now Senior Test Engineer, Venus Aerospace", "Hunter A. Lahasky": "Now Director, Alpha Funds",
       "J. B. \"Brock\" Howe": "Now at Qualified Technical Services", "Michael A. \"Mike\" Brieden": "Now runs Brieden KMA, LLC",
       "Evan M. Loomis": "Now General Partner, Overmatch Ventures", "Cody P. Kelly": "Based in Greenbelt, MD (2022)"}
for r in rows:
    r["email_status"] = ("Possibly outdated: " + OUTDATED[r["name"]]) if r["name"] in OUTDATED else ("Current" if r["email"] else "")
    if r["name"] in NOW:
        r["title"] = r["title"] + " | " + NOW[r["name"]]

from likely_emails import LIKELY
for r in rows:
    l = LIKELY.get(r["name"])
    r["likely"], r["likely_basis"], r["likely_conf"] = (l if l else ("", "", ""))
    if r["email"] and r["name"] not in OUTDATED:
        r["likely"] = r["likely_basis"] = r["likely_conf"] = ""

FOUNDER = re.compile(r"founder|owner|\bceo\b|(?<!vice )president|chairman|chair of|\bprincipal\b(?! (operations|engineer|systems|launch))", re.I)
EXECR = re.compile(r"chief (?!of staff)|\bcoo\b|\bcfo\b|\bcto\b|vice president|\bvp\b|head of|director|technical fellow|chief of staff|senior manager|general manager", re.I)
GOV = re.compile(r"^NASA|Jet Propulsion|Texas A&M University", re.I)
for r in rows:
    t = r["title"] + " " + r["an_title"]
    if GOV.search(r["company"]):
        r["group"] = "3. NASA, JPL & university leaders"
    elif FOUNDER.search(r["title"]):
        r["group"] = "1. Founders, owners & CEOs"
    elif EXECR.search(r["title"]):
        r["group"] = "2. Company executives & directors"
    else:
        r["group"] = "4. Managers & engineers at space companies"
    r["verified"] = {"matched": "Yes", "found in directory": "Yes"}.get(r["an_status"], "No" if r["an_status"] == "no match" else r["an_status"].title())
rows.sort(key=lambda r: (r["group"], r["company"].lower(), r["name"]))

stamp = datetime.date.today().isoformat()
# ---------------- single consolidated CSV
import csv
def category(r):
    t = r["title"].split(" | ")[0]
    if re.search(r"founder", t, re.I): return "Founder"
    if re.search(r"owner", t, re.I): return "Owner"
    if re.search(r"\bceo\b|(?<!vice )president|chairman", t, re.I): return "CEO / President / Chair"
    if re.search(r"\bprincipal\b(?! (operations|engineer|systems|launch))", t, re.I): return "Owner"
    if re.search(r"^director", t, re.I): return "Director"
    if re.search(r"chief \w+( \w+)? officer|\bcoo\b|\bcfo\b|\bcto\b|vice president|\bsvp\b|\bvp\b|head of", t, re.I): return "Executive"
    if re.search(r"director|fellow|chief engineer", t, re.I): return "Director"
    if re.search(r"manager|chief of staff|lead|flight director", t, re.I): return "Manager"
    if re.search(r"engineer|expert|sme", t, re.I): return "Engineer"
    return "Other"
def sector(r):
    c = r["company"]
    if re.search(r"^NASA|Jet Propulsion", c): return "NASA / Government"
    if re.search(r"University", c): return "University"
    return "Commercial"
def merged_notes(r):
    parts = []
    if r["what"]: parts.append("About: " + r["what"])
    if r["notes"]: parts.append("Research notes: " + r["notes"])
    if r["email_notes"]: parts.append("Email search: " + r["email_notes"])
    if r["email_status"].startswith("Possibly"): parts.append("Email status: " + r["email_status"])
    if r["an_why"]: parts.append("Aggie Network match: " + r["an_why"])
    if r["other_emails"]: parts.append("Other emails seen: " + r["other_emails"])
    return " | ".join(parts)
CSV_COLS = [("Name", lambda r: r["name"]), ("Category", category), ("Company", lambda r: r["company"]),
    ("Title", lambda r: r["title"]), ("Sector", sector),
    ("Personal Email", lambda r: r["email"]), ("Personal Email Status", lambda r: r["email_status"]),
    ("Personal Email Source", lambda r: r["email_src"]),
    ("Likely Email (Unconfirmed)", lambda r: r["likely"]), ("Likely Email Confidence", lambda r: r["likely_conf"]),
    ("Company Email", lambda r: r["company_email"]),
    ("Class Year", lambda r: r["class_year"]), ("Major / Degree", lambda r: r["degree"] or r["major"]),
    ("Business Location", lambda r: r["location"]), ("Business Phone", lambda r: r["biz_phone"]),
    ("Company Phone", lambda r: r["company_phone"]),
    ("Aggie Network Verified", lambda r: r["verified"]), ("Aggie Network Profile", lambda r: r["an_url"]),
    ("TAMU Evidence", lambda r: r["evidence"]), ("Website", lambda r: r["website"]), ("LinkedIn", lambda r: r["linkedin"]),
    ("Notes", merged_notes)]
CAT_ORDER = ["Founder", "Owner", "CEO / President / Chair", "Executive", "Director", "Manager", "Engineer", "Other"]
csv_rows = sorted(rows, key=lambda r: (CAT_ORDER.index(category(r)), r["company"].lower(), r["name"]))
csv_path = os.path.join(HERE, "Aggies_in_Space_Industry.csv")
with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow([c for c, _ in CSV_COLS])
    for r in csv_rows:
        w.writerow([fn(r) for _, fn in CSV_COLS])

# ---------------- xlsx
cols = [("Group", "group", 26), ("Name", "name", 28), ("Company", "company", 30), ("Title / Role", "title", 34),
        ("Personal Email", "email", 32), ("Personal Email Source", "email_src", 40), ("Source Year", "email_year", 10),
        ("How Confirmed", "email_conf", 14), ("Email Status", "email_status", 30), ("Other Personal Emails", "other_emails", 36),
        ("Likely Email (UNCONFIRMED)", "likely", 34), ("Likely Email Basis", "likely_basis", 40), ("Likely Confidence", "likely_conf", 12),
        ("Company Email (general)", "company_email", 28), ("Company Email Source", "company_email_src", 34),
        ("Company Email Format", "co_format", 18), ("Format Evidence", "co_format_ev", 40), ("Email Search Notes", "email_notes", 50),
        ("Class Year", "class_year", 10), ("Major / Degree", "degree", 34), ("Business Location", "location", 22),
        ("Business Phone (Aggie Network)", "biz_phone", 16), ("Company Phone", "company_phone", 16),
        ("Business Address (Aggie Network)", "biz_address", 40), ("Aggie Network Verified", "verified", 12),
        ("AN Job Title", "an_title", 30), ("AN Company", "an_company", 26), ("AN Match Basis", "an_why", 30),
        ("Aggie Network Profile", "an_url", 40), ("What They Do / Company", "what", 50),
        ("TAMU Evidence", "evidence", 40), ("Website", "website", 28), ("LinkedIn", "linkedin", 36),
        ("Confidence", "confidence", 14), ("Source", "source", 26), ("Notes", "notes", 60)]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Space Aggies"
ws.append([c[0] for c in cols])
for i, (_, _, w) in enumerate(cols, 1):
    ws.cell(1, i).font = Font(bold=True, color="FFFFFF"); ws.cell(1, i).fill = PatternFill("solid", fgColor="500000")
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
for r in rows:
    ws.append([r[k] for _, k, _ in cols])
ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
xlsx = os.path.join(HERE, "Aggies_in_Space_Industry.xlsx"); wb.save(xlsx)

# ---------------- PDF
MAROON = colors.HexColor("#500000")
ss = getSampleStyleSheet()
h1 = ParagraphStyle("h1", parent=ss["Title"], textColor=MAROON, fontSize=20, spaceAfter=4)
h2 = ParagraphStyle("h2", parent=ss["Heading2"], textColor=MAROON, spaceBefore=8)
body = ParagraphStyle("b", parent=ss["BodyText"], fontSize=9, leading=12)
cell = ParagraphStyle("c", parent=ss["BodyText"], fontSize=7, leading=8.6)
likely_st = ParagraphStyle("lk", parent=getSampleStyleSheet()["BodyText"], fontSize=7, leading=8.6, fontName="Helvetica-Oblique", textColor=colors.HexColor("#555555"))
cellb = ParagraphStyle("cb", parent=cell, fontName="Helvetica-Bold")
P = lambda t, s=cell: Paragraph(escape(t or ""), s)

n = len(rows); ne = sum(1 for r in rows if r["email"]); nce = sum(1 for r in rows if not r["email"] and r["company_email"])
nv = sum(1 for r in rows if r["verified"] == "Yes"); nph = sum(1 for r in rows if r["biz_phone"] or r["company_phone"])
story = [Paragraph("Texas Aggies in the Space Industry", h1),
         Paragraph("Contact research: founders, executives and leaders &nbsp;|&nbsp; prepared %s" % stamp, body), Spacer(1, 3),
         Paragraph("<b>Spreadsheet location (Dropbox):</b> Dropbox\\Saptarishi\\Aggies\\SpaceIndustry\\Aggies_in_Space_Industry.xlsx<br/>(on this computer: C:\\Users\\sapta\\Dropbox\\Saptarishi\\Aggies\\SpaceIndustry\\Aggies_in_Space_Industry.xlsx)", body), Spacer(1, 4)]
story.append(Paragraph("Summary", h2))
summ = [["People listed", str(n)], ["Verified as Aggies in the Aggie Network directory", str(nv)],
        ["Personal email found (published)", str(ne)],
        ["   of which possibly outdated (old employer / old source)", str(sum(1 for r in rows if r["email"] and r["name"] in OUTDATED))], ["Personal email not found", str(n - ne)],
        ["Likely email (unconfirmed, from company format)", str(sum(1 for r in rows if r["likely"]))],
        ["Company general email available", str(sum(1 for r in rows if r["company_email"]))],
        ["Phone found (business or company)", str(nph)]]
for g in sorted({r["group"] for r in rows}):
    summ.append([g[3:], str(sum(1 for r in rows if r["group"] == g))])
t = Table(summ, colWidths=[3.8 * inch, 0.8 * inch])
t.setStyle(TableStyle([("FONTSIZE", (0, 0), (-1, -1), 9), ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
                       ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#f3eded"))]))
story += [t, Spacer(1, 6)]
story.append(Paragraph("Method", h2))
for line in METHOD:
    story.append(Paragraph(line, body))
story.append(PageBreak())

hdr = ["Name / Class", "Company & Role", "Personal Email (confirmed)", "Likely Email (unconfirmed)", "Company Email", "Major / Degree", "Location", "Phone", "AN"]
widths = [1.2, 1.75, 1.45, 1.45, 1.1, 1.05, 0.85, 0.75, 0.4]
for g in sorted({r["group"] for r in rows}):
    story.append(Paragraph(g[3:], h2))
    data = [[P(h, ParagraphStyle("hw", parent=cellb, textColor=colors.white)) for h in hdr]]
    for r in [x for x in rows if x["group"] == g]:
        em = r["email"] if r["email"] else "not found"
        if r["email"] and r["name"] in OUTDATED:
            em += " (possibly outdated: %s)" % OUTDATED[r["name"]]
        elif r["email"] and r["email_conf"] == "search snippet":
            em += " (seen in search result, %s)" % r["email_year"][:4]
        ph = r["biz_phone"] or ((r["company_phone"] + " (main line)") if r["company_phone"] else "")
        data.append([P(r["name"] + ("  " + r["class_year"] if r["class_year"] else ""), cellb),
                     Paragraph("<b>%s</b><br/>%s" % (escape(r["company"]), escape(r["title"])), cell),
                     P(em, cellb if r["email"] else cell),
                     P((r["likely"] + " (%s)" % r["likely_conf"]) if r["likely"] else "", likely_st), P(r["company_email"]), P(r["degree"] or r["major"]), P(r["location"]), P(ph), P(r["verified"])])
    t = Table(data, colWidths=[w * inch for w in widths], repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), MAROON), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("VALIGN", (0, 0), (-1, -1), "TOP"), ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
                           ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f7f3f3")]),
                           ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
    # header text white
    story += [t, Spacer(1, 6)]

story.append(PageBreak()); story.append(Paragraph("Notes on individuals", h2))
for r in rows:
    bits = [x for x in [r["what"], r["notes"]] if x]
    if bits:
        story.append(Paragraph("<b>%s</b> (%s): %s" % (escape(r["name"]), escape(r["company"]), escape(" ".join(bits))[:700]), body))


def footer(c, d):
    c.saveState(); c.setFont("Helvetica", 7); c.setFillColor(colors.grey)
    c.drawString(0.5 * inch, 0.35 * inch, "Aggies in the Space Industry - contact research - %s" % stamp)
    c.drawRightString(10.5 * inch, 0.35 * inch, "Page %d" % d.page); c.restoreState()

pdf = os.path.join(HERE, "Aggies_in_Space_Industry.pdf")
SimpleDocTemplate(pdf, pagesize=landscape(letter), leftMargin=0.5 * inch, rightMargin=0.5 * inch,
                  topMargin=0.5 * inch, bottomMargin=0.55 * inch).build(story, onFirstPage=footer, onLaterPages=footer)
print(n, "rows;", ne, "emails;", nce, "company emails;", nv, "verified ->", pdf)
