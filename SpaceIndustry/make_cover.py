"""One-page cover sheet for the consolidated Aggies-in-Space CSV."""
import csv, os, collections, datetime
from xml.sax.saxutils import escape
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

HERE = os.path.dirname(os.path.abspath(__file__))
R = list(csv.DictReader(open(os.path.join(HERE, "Aggies_in_Space_Industry.csv"), encoding="utf-8-sig")))
cols = list(R[0].keys())
n = len(R)
pe = sum(1 for r in R if r["Personal Email"]); li = sum(1 for r in R if r["Likely Email (Unconfirmed)"])
ver = sum(1 for r in R if r["Aggie Network Verified"] == "Yes")
ph = sum(1 for r in R if r["Business Phone"] or r["Company Phone"])
cats = collections.Counter(r["Category"] for r in R)
order = ["Founder", "Owner", "CEO / President / Chair", "Executive", "Director", "Manager", "Engineer"]

DESC = {
 "Name": "Full name as listed in the Aggie Network (or web source)",
 "Category": "Role category: " + ", ".join(order),
 "Company": "Current (or most recent) employer",
 "Title": "Job title; job changes noted as \"Now ...\"",
 "Sector": "Commercial, NASA / Government, or University",
 "Personal Email": "Person's own address, printed on a public page",
 "Personal Email Status": "Current, or possibly outdated (old employer / old source)",
 "Personal Email Source": "URL of the page showing the email",
 "Likely Email (Unconfirmed)": "Built from the company's known email format; may bounce",
 "Likely Email Confidence": "Medium or low",
 "Company Email": "Company general / press inbox (reference only)",
 "Class Year": "Texas A&M class year",
 "Major / Degree": "Texas A&M degree(s) and year",
 "Business Location": "City, state",
 "Business Phone": "From the Aggie Network profile",
 "Company Phone": "Published company main line",
 "Aggie Network Verified": "Yes / No / Ambiguous match in Find an Aggie",
 "Aggie Network Profile": "Directory profile link",
 "TAMU Evidence": "Source showing Texas A&M attendance",
 "Website": "Company website",
 "LinkedIn": "LinkedIn URL, where seen",
 "Notes": "All research notes merged: company summary, background, email search, match basis",
}

MAROON = colors.HexColor("#500000")
ss = getSampleStyleSheet()
h1 = ParagraphStyle("h1", parent=ss["Title"], textColor=MAROON, fontSize=17, spaceAfter=2, leading=20)
h2 = ParagraphStyle("h2", parent=ss["Heading3"], textColor=MAROON, spaceBefore=5, spaceAfter=2, fontSize=10.5)
b = ParagraphStyle("b", parent=ss["BodyText"], fontSize=8.6, leading=11, spaceAfter=2)
c = ParagraphStyle("c", parent=b, fontSize=7.6, leading=9.2, spaceAfter=0)
cb = ParagraphStyle("cb", parent=c, fontName="Helvetica-Bold")

st = [Paragraph("Texas Aggies in the Space Industry: Cover Sheet", h1),
      Paragraph("Contact research deliverable &nbsp;|&nbsp; %s" % datetime.date.today().isoformat(), b)]
st.append(Paragraph("The problem", h2))
st.append(Paragraph(
    "Find Texas A&amp;M former students who work in, or have founded companies in, the space industry. "
    "The industry is young and small, and no ready-made list exists. For each person, collect at least name, company and "
    "email, since email is the main way to reach them, plus class year, major, business location and phone where available. "
    "Every finding had to be cross-checked against the Aggie Network directory.", b))
st.append(Paragraph("How it was solved", h2))
for t in [
    "<b>1. Background web research.</b> Two Claude research agents ran in parallel, one looking for founders and owners of space "
    "companies and one for senior leaders at space companies and NASA. A person was kept only if a source showed Texas A&amp;M attendance.",
    "<b>2. Aggie Network cross-check.</b> An automated browser searched each name in the Association of Former Students' "
    "<i>Find an Aggie</i> directory. A match was accepted only when the employer or class year also agreed; close calls were reviewed by hand. "
    "The directory was also searched by space-company keyword (SpaceX, Blue Origin, Axiom, Intuitive Machines and others), "
    "which surfaced 25 more managers and executives. Profiles supplied class year, degree, location and business phone.",
    "<b>3. Email deep dive.</b> The directory does not show email addresses, so four more agent passes searched public sources "
    "(SBIR awards, NASA reports, papers, patents, filings, speaker pages and company sites). Only addresses printed on a public page are "
    "listed as personal emails. Where a company's email format was evident from its real addresses, a separate, clearly labelled "
    "<i>likely</i> address was added. Company inboxes are kept in their own column.",
    "<b>4. Consolidation.</b> All results were merged into one CSV, one row per person, with a <i>Category</i> column instead of "
    "separate tables, and every note about a person combined into a single <i>Notes</i> column."]:
    st.append(Paragraph(t, b))
st.append(Paragraph("Results", h2))
st.append(Paragraph(
    "<b>%d people</b> &nbsp;·&nbsp; %d verified in the Aggie Network &nbsp;·&nbsp; <b>%d confirmed personal emails</b> &nbsp;·&nbsp; "
    "%d likely (unconfirmed) emails &nbsp;·&nbsp; %d with a phone number.<br/>By category: %s." % (
        n, ver, pe, li, ph, ", ".join("%s %d" % (k, cats[k]) for k in order if cats[k])), b))
st.append(Paragraph("Data file: <b>Dropbox\\Saptarishi\\Aggies\\SpaceIndustry\\Aggies_in_Space_Industry.csv</b> "
                    "(one table, UTF-8, opens in Excel).", b))
st.append(Paragraph("Schema: CSV column headings (%d attributes)" % len(cols), h2))
half = (len(cols) + 1) // 2
data = []
for i in range(half):
    row = []
    for j in (i, i + half):
        if j < len(cols):
            row += [Paragraph("%d. %s" % (j + 1, cols[j]), cb), Paragraph(escape(DESC.get(cols[j], "")), c)]
        else:
            row += ["", ""]
    data.append(row)
t = Table(data, colWidths=[1.45 * inch, 2.2 * inch, 1.45 * inch, 2.2 * inch])
t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#bbbbbb")),
                       ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#f3eded")), ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#f3eded")),
                       ("TOPPADDING", (0, 0), (-1, -1), 1.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5)]))
st.append(t)
out = os.path.join(HERE, "Aggies_in_Space_Industry_Cover.pdf")
SimpleDocTemplate(out, pagesize=letter, leftMargin=0.55 * inch, rightMargin=0.55 * inch,
                  topMargin=0.45 * inch, bottomMargin=0.4 * inch).build(st)
import fitz
print(out, "pages:", fitz.open(out).page_count)
