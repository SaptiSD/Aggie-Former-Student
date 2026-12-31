"""Likely (UNCONFIRMED) work emails, built from each company's email format as shown by
real addresses at that domain printed on public pages (see 'Format Evidence' in the xlsx).
Only for people with no confirmed personal email (or only an outdated one) whose current
employer's format is known. Legal first name + middle initial come from the Aggie Network listing."""
B = "first initial + last name (FLast@), seen on AIAA 2022 paper"
LIKELY = {
    # name: (likely email(s), format basis, confidence)
    'Stephanie N. (Muniz) Murphy': ("stephanie.murphy@aegisaero.com", "Aegis first.last@ (SBIR 2024)", "medium"),
    'John L. Albers': ("jalbers@albers.aero", "Albers flast@ (SBIR 2024)", "medium"),
    'Damaris Toepel': ("dtoepel@blueorigin.com", "Blue Origin " + B, "medium"),
    'Frederick A. "Fred" Ouellette': ("fouellette@blueorigin.com", "Blue Origin " + B, "medium"),
    'Samuel B. "Sam" Gunderson': ("sgunderson@blueorigin.com", "Blue Origin " + B, "medium"),
    'Michael A. Venesky': ("michael.venesky@venusaero.com", "Venus staff first.last@ (SBIR 2021-24); he moved to Venus", "medium"),
    'Aaron E. Smith': ("aaron.smith@venusaero.com", "Venus staff first.last@ (SBIR 2021-24)", "medium"),
    'Katie C. (Christian) Radcliffe': ("katie.radcliffe@venusaero.com", "Venus staff first.last@ (SBIR 2021-24); may be 'katherine'", "low"),
    'John P. Shannon': ("john.p.shannon@boeing.com", "Boeing first.m.last@", "medium"),
    'Steven J. Vontur': ("svontur@intuitivemachines.com", "Intuitive Machines flast@ (SBIR 2021)", "medium"),
    'Gary J. Crenek': ("gcrenek@intuitivemachines.com", "Intuitive Machines flast@ (SBIR 2021)", "medium"),
    'Steve M. Fitzgerald': ("sfitzgerald@intuitivemachines.com", "Intuitive Machines flast@ (SBIR 2021)", "low"),
    'Ryan M. Weisman': ("ryan.weisman@us.kbr.com", "KBR First.Last@us.kbr.com (search snippet only)", "low"),
    'Kirk A. Shireman': ("kirk.a.shireman@lmco.com", "Lockheed Martin first.m.last@ (NTRS 2026)", "medium"),
    'Derrick W. Day': ("derrick.day@ngc.com", "Northrop Grumman first.last@ (NTRS 2026)", "low"),
    'Mark L. Coleman': ("mark.coleman@ngc.com", "Northrop Grumman (acquired Orbital ATK) first.last@; common name", "low"),
    'Bryan C. Lunney': ("bryan.lunney@odysseysr.com; blunney@odysseysr.com", "Odyssey first.last@ (2020) / flast@ (2005-15)", "medium"),
    'Merri J. Sanchez': ("msanchez@aero.org", "Aerospace Corp flast@; common surname", "low"),
    'Holly E. Ridings': ("holly.e.ridings@nasa.gov", "NASA first.m.last@ (15+ examples)", "medium"),
    'Eddie Zavala': ("eddie.zavala@nasa.gov", "NASA first.m.last@; no middle initial listed", "low"),
    'Brian P. Lewis': ("brian.p.lewis@nasa.gov", "NASA first.m.last@; common name, may carry -1 suffix", "low"),
    'Dana J. Weigel': ("dana.j.weigel@nasa.gov", "NASA first.m.last@", "medium"),
    'Deborah W. "Debbie" (Whitis) Korth': ("deborah.w.korth@nasa.gov", "NASA first.m.last@", "medium"),
    'Diane M. (Pierce) Dailey': ("diane.m.dailey@nasa.gov", "NASA first.m.last@", "medium"),
    'Dina E. (Barclay) Contella': ("dina.e.contella@nasa.gov", "NASA first.m.last@", "medium"),
    'Jeffrey L. "Jeff" Fox': ("jeffrey.l.fox@nasa.gov", "NASA first.m.last@", "medium"),
    'Lara E. (Schneider) Kearney': ("lara.e.kearney@nasa.gov", "NASA first.m.last@", "medium"),
}
