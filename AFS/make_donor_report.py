"""One-page PDF summary of the remote-donor AggieNetwork search."""

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

OUT = "Remote_Donors_Research_Summary.pdf"
MAROON = colors.HexColor("#500000")
GREY = colors.HexColor("#5b5b5b")
LIGHT = colors.HexColor("#f3eded")

title = ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=17, textColor=MAROON, leading=20)
sub = ParagraphStyle("s", fontName="Helvetica", fontSize=9, textColor=GREY, leading=12)
h2 = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=10.5, textColor=MAROON,
                    leading=13, spaceBefore=7, spaceAfter=3)
body = ParagraphStyle("b", fontName="Helvetica", fontSize=8.4, leading=10.6)
small = ParagraphStyle("sm", fontName="Helvetica", fontSize=7.3, textColor=GREY, leading=9)
big = ParagraphStyle("big", fontName="Helvetica-Bold", fontSize=17, textColor=MAROON,
                     alignment=1, leading=19)
lab = ParagraphStyle("lab", fontName="Helvetica", fontSize=7.3, textColor=GREY,
                     alignment=1, leading=8.8)


def tiles(items):
    row1 = [Paragraph(v, big) for v, _ in items]
    row2 = [Paragraph(l, lab) for _, l in items]
    t = Table([row1, row2], colWidths=[7.3 * inch / len(items)] * len(items))
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
        ("LINEAFTER", (0, 0), (-2, -1), 2, colors.white),
        ("TOPPADDING", (0, 0), (-1, 0), 6), ("BOTTOMPADDING", (0, -1), (-1, -1), 6),
        ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return t


def grid(rows, widths, header=True):
    data = [[Paragraph(str(c), body) for c in r] for r in rows]
    t = Table(data, colWidths=widths)
    style = [("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d9cccc")),
             ("VALIGN", (0, 0), (-1, -1), "TOP"),
             ("TOPPADDING", (0, 0), (-1, -1), 2.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2)]
    if header:
        style += [("BACKGROUND", (0, 0), (-1, 0), MAROON),
                  ("TEXTCOLOR", (0, 0), (-1, 0), colors.white)]
        data[0] = [Paragraph("<font color='white'><b>%s</b></font>" % c, body) for c in rows[0]]
        t = Table(data, colWidths=widths)
    t.setStyle(TableStyle(style))
    return t


story = [
    Paragraph("Remote Donors: AggieNetwork Contact Research", title),
    Paragraph("Source: remote-donors.csv (1,139 gift listings) &nbsp;|&nbsp; searched in the "
              "AggieNetwork \"Find an Aggie\" alumni directory, Oct 25&ndash;28, 2026", sub),
    Spacer(1, 7),
    tiles([("1,190", "people searched<br/>(from 925 personal listings)"),
           ("784", "found in directory<br/>(753 matched + 31 hand-reviewed)"),
           ("65.9%", "find rate"),
           ("406", "not in directory<br/>(mostly non-Aggie spouses)"),
           ("473", "found people with a<br/>phone or postal address")]),

    Paragraph("Contact data captured (772 found people with verified details)", h2),
    grid([["Field", "People", "Share", "Field", "People", "Share"],
          ["Postal address (home or business)", "464", "60%", "Phone (home or business)", "195", "25%"],
          ["Home address", "421", "55%", "Employer / company", "474", "61%"],
          ["Business address", "210", "27%", "Email", "0", "0% (not shown on profiles)"]],
         [1.95 * inch, 0.55 * inch, 0.55 * inch, 1.6 * inch, 0.55 * inch, 2.1 * inch]),
    Spacer(1, 2),
    Paragraph("Found donors are overwhelmingly Texans (427 of 517 with a known state) and mostly "
              "classes of the 1960s&ndash;1980s (375 of 784).", small),

    Paragraph("How it was done", h2),
    grid([["1. Prepare", "Split couples and families into individual people, gave first-name-only "
                         "spouses the partner's surname, merged people listed on several gifts, and "
                         "set aside 214 company/organization/foundation rows and 31 unusable names "
                         "(e.g. \"an anonymous donor couple\")."],
          ["2. Search", "Reused the earlier advisory-board scraper (afs_find_aggies.py): searches "
                        "each name plus nickname variants, scores candidates on first name and "
                        "surname, and pulls phone, address, employer and degree from the profile."],
          ["3. Class year", "New tiebreak: a candidate whose class year matches the donor listing "
                            "wins, so e.g. \"Jack Smith '64\" picks the right Jack Smith."],
          ["4. Daily limit", "AggieNetwork allows ~460 lookups per account per day (resets at midnight "
                             "Central; signing in again does not reset it). The script now detects the "
                             "limit message and stops cleanly, so the run took three sessions."],
          ["5. Hand review", "The 81 \"ambiguous\" rows were re-searched and judged one by one using "
                             "spouse's city, donor location, occupation and class year."]],
         [0.95 * inch, 6.35 * inch], header=False),

    Paragraph("Ambiguous-name review (81 rows)", h2),
    grid([["Outcome", "Rows", "Examples"],
          ["Confirmed original pick", "19", "Erle Nye '59 (Dallas, same as wife Alice); David Heath '76 "
                                           "(Wellborn); Joann Meyer Cox '76 (Todd, NC)"],
          ["Switched to a better candidate", "12", "Bob Carpenter '70 of Bryan, not a '55 grad; Rachel Gray "
                                                  "'12 in Gentry, AR, near Tyson Foods HQ (fits her job)"],
          ["No candidate fits", "50", "Common names (Charles Smith, Matthew Jones), class year not in "
                                      "directory (Bill Mason '94), non-Aggies (George R.R. Martin)"]],
         [1.8 * inch, 0.55 * inch, 4.95 * inch]),
    Spacer(1, 2),
    Paragraph("Confidence of the 31 picks: 23 high, 7 medium, 1 low (Joseph L. Cox Jr.).", small),

    Paragraph("Open items", h2),
    Paragraph("&bull; <b>Apply the review:</b> run <i>afs_apply_ambiguous.py</i> and sign in. It pulls "
              "the 12 switched people's profiles, marks the 31 picks \"matched (reviewed)\" and clears "
              "the wrong person's details from the 50 no-fit rows (a backup is saved first). Until then "
              "those 81 rows still show the script's first guess.", body),
    Paragraph("&bull; <b>Before outreach:</b> check the low-confidence Joseph L. Cox Jr. pick; note no "
              "emails are available from the directory, so mail and phone are the main channels.", body),
    Spacer(1, 8),
    Paragraph("Generated October 28, 2026 &nbsp;|&nbsp; files: Remote_Donors_Contact_Research.xlsx, "
              "Remote_Donors_Input.xlsx, prep_remote_donors.py, afs_find_aggies.py, "
              "afs_ambiguous_candidates.py, ambiguous_decisions.py, afs_apply_ambiguous.py", small),
]

SimpleDocTemplate(OUT, pagesize=letter, leftMargin=0.6 * inch, rightMargin=0.6 * inch,
                  topMargin=0.5 * inch, bottomMargin=0.45 * inch,
                  title="Remote Donors Research Summary").build(story)
print("wrote", OUT)
