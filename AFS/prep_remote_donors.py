"""Turn remote-donors.csv into a one-person-per-row workbook that
afs_find_aggies.py can read (columns: No., First Name, Last Name, Donor, ...).

Couples and families are split into their members, a member given only a first
name ("Sally") borrows the surname of the other member, companies /
organizations / foundations are skipped, and the same person listed under
several gifts is kept once with every donor line they appear on.

    python prep_remote_donors.py remote-donors.csv Remote_Donors_Input.xlsx
"""

import csv
import re
import sys

import openpyxl
from openpyxl.styles import Font

SKIP_TYPES = {"company", "organization", "foundation"}
TITLES = r"^(?:the late|late|dr|mr|mrs|ms|miss|gen|col|maj|capt|lt|rev|judge|hon|sen|rep)\.?\s+"
SUFFIXES = {"jr", "sr", "ii", "iii", "iv", "v", "md", "phd", "dds", "esq"}
YEAR_RE = re.compile(r"[’‘'`]\s?(\d{2})\b[’']?")
JUNK = re.compile(r"\b(family|children|parents|spouses|anonymous|friends|unnamed|"
                  r"memory|granddaughters?|grandparents|couple|siblings)\b", re.I)


def clean(person):
    """'Dr. Julie Lundy ’01' -> ('Julie Lundy', ['01'])."""
    years = YEAR_RE.findall(person)
    name = YEAR_RE.sub(" ", person)
    name = name.replace("“", '"').replace("”", '"')
    name = re.sub(r"\s+", " ", name).strip(" ,.")
    while True:
        new = re.sub(TITLES, "", name, flags=re.I)
        if new == name:
            break
        name = new
    return name.strip(), years


def split_members(row):
    members = [m.strip() for m in row["members"].split(";") if m.strip()]
    if members:
        return members
    if row["donor_type"] == "individual":
        return [row["name"]]
    # "Connie and Roy Kendall" -> ["Connie", "Roy Kendall"]
    return [p for p in re.split(r"\s+(?:and|&)\s+|,\s*", row["name"]) if p.strip()]


def first_last(name):
    words = [w for w in re.sub(r'"[^"]*"', " ", name).split()]
    core = [w for w in words if w.lower().strip(".,") not in SUFFIXES]
    if len(core) < 2:
        return (core[0] if core else ""), ""
    return core[0], core[-1]


def main(src, out):
    rows = list(csv.DictReader(open(src, encoding="utf-8-sig")))
    people, order = {}, []
    skipped_org = skipped_bad = 0
    for row in rows:
        if row["donor_type"] in SKIP_TYPES:
            skipped_org += 1
            continue
        parsed = [clean(m) for m in split_members(row)]
        surnames = [first_last(n)[1] for n, _ in parsed if first_last(n)[1]]
        for name, years in parsed:
            if not name or JUNK.search(name):
                skipped_bad += 1
                continue
            first, last = first_last(name)
            if not last and surnames:
                last = surnames[-1]
                name = "%s %s" % (name, last)
            if not first or not last or len(first) < 2 and "." not in first:
                skipped_bad += 1
                continue
            # keep the full given name (e.g. "Robert \"Bob\"") as the first name
            given = name[: name.rfind(last)].strip() if name.rfind(last) > 0 else first
            given = re.sub(r"\b(?:jr|sr|ii|iii|iv)\.?$", "", given, flags=re.I).strip(" ,")
            key = (given.lower(), last.lower())
            if key not in people:
                people[key] = {"first": given, "last": last, "donors": [],
                               "years": [], "types": [], "loc": [], "occ": []}
                order.append(key)
            p = people[key]
            for field, val in (("donors", row["name"]), ("types", row["donor_type"]),
                               ("loc", row["location"]), ("occ", row["occupation"])):
                if val and val not in p[field]:
                    p[field].append(val)
            for y in years:
                if y not in p["years"]:
                    p["years"].append(y)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Remote Donors"
    headers = ["No.", "First Name", "Last Name", "Donor", "Person Class Years",
               "Donor Type", "Donor Location", "Donor Occupation"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, key in enumerate(order, 1):
        p = people[key]
        ws.append([i, p["first"], p["last"], " | ".join(p["donors"]),
                   ", ".join("'" + y for y in p["years"]), ", ".join(p["types"]),
                   " | ".join(p["loc"]), " | ".join(p["occ"])])
    wb.save(out)
    print("%d CSV rows -> %d people (%d org rows skipped, %d unusable names)"
          % (len(rows), len(order), skipped_org, skipped_bad))


if __name__ == "__main__":
    main(*sys.argv[1:3])
