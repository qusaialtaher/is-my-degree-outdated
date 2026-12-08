import os
import sys, json, csv, os, re, datetime, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from process import run, TODAY
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUT = '..'; os.makedirs(OUT, exist_ok=True)
rows, why = run(False)
COUNTRIES = ["Egypt", "Iraq", "Jordan", "Lebanon", "Oman", "Qatar", "Saudi Arabia", "Tunisia", "Turkey", "UAE"]
ROLES = ["Software developer", "Data analyst / BI", "Data / ML / AI engineer", "Cybersecurity", "Network / cloud / DevOps", "IT support", "Embedded / hardware"]
CATS = ["AI", "Machine Learning", "Data & Analytics", "Databases", "Cloud", "Cybersecurity", "IoT", "Robotics", "Web & Mobile",
        "Software Engineering", "Networking", "Hardware & Embedded", "Systems (OS / Parallel)", "Programming", "Math & Statistics",
        "ERP / Business systems", "Projects & Professional", "Language"]
from rules import SK
TOOLS = [t for _, t, _ in SK]

# ---------- order + ids
rows.sort(key=lambda r: (r['country'], r['level'] != 'Entry/Junior', r['date_posted'] or '', r['title']))
for i, r in enumerate(rows, 1):
    r['jid'] = f"J{i:04d}"

# ---------- text files + full csv
txtdir = os.path.join(OUT, 'Ads by Country'); os.makedirs(txtdir, exist_ok=True)
by_c = collections.defaultdict(list)
for r in rows: by_c[r['country']].append(r)
for c, rs in by_c.items():
    with open(os.path.join(txtdir, f"{c} ads.txt"), 'w', encoding='utf-8') as f:
        f.write(f"Job postings used in Step 2: {c}\nCollected 2026-11-20/21, 30 Nov to 1 Dec and 3 Dec. One block per posting. Text copied as published on the source page.\n\n")
        for r in rs:
            f.write("=" * 90 + "\n")
            f.write(f"ID: {r['jid']}\nTitle: {r['title']}\nCompany: {r['company']}\nCity: {r['city']}\nSource: {r['source']}\nLink: {r['url']}\n"
                    f"Date posted: {r['date_posted']}\nCollected: {r['collected']}\nRole: {r['role']}\nLevel: {r['level']} ({r['seniority_basis']})\n\n")
            f.write((r['description'] or '').strip() + "\n\n")
with open(os.path.join(OUT, 'All Job Ads.csv'), 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f)
    w.writerow(['ID', 'Country', 'Source', 'Title', 'Company', 'City', 'Date posted', 'Collected', 'Role', 'Level', 'Level basis', 'Skill areas', 'Specific skills', 'Link', 'Also listed on', 'Full text'])
    for r in rows:
        w.writerow([r['jid'], r['country'], r['source'], r['title'], r['company'], r['city'], r['date_posted'], r['collected'], r['role'], r['level'],
                    r['seniority_basis'], ', '.join(r['skill_categories']), ', '.join(r['skills']), r['url'], ', '.join(sorted(r['also_on'])), r['description']])

# ---------- styles (plain look shared by all three workbooks)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from clean_style import BODY as BF, BOLD as BB, TITLE as TF, NOTE, LINK, INPUT_FILL as YEL, HEAT_END, WRAP, TOP, as_table, finish
from clean_style import HLINE
H2 = BB; HF = BB; HFILL = PatternFill(fill_type=None)
BR = Border(); CEN = Alignment(horizontal="right", vertical="top")
NOFILL = PatternFill(fill_type=None)
GREEN = AMBER = RED = GREY = NOFILL

def header(ws, cols, widths, row=1, freeze=True):
    for j, (c, wd) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(row=row, column=j, value=c); cell.font = BB; cell.border = HLINE
        cell.alignment = Alignment(wrap_text=True, vertical="bottom", horizontal="left" if j == 1 else "right")
        if wd: ws.column_dimensions[L(j)].width = wd
    if freeze: ws.freeze_panes = ws.cell(row=row + 1, column=2)

wb = Workbook()
# ======================= Postings
P = wb.active; P.title = "Postings"
pcols = ['ID', 'Country', 'Source', 'Job title', 'Company', 'City', 'Date posted', 'Collected', 'Role', 'Level', 'Level basis',
         'Skill areas', 'Specific skills', 'Link', 'Also listed on'] + CATS
pw = [8, 12, 13, 42, 28, 14, 11, 11, 22, 12, 34, 40, 46, 12, 14] + [6] * len(CATS)
header(P, pcols, pw)
for j in range(16, 16 + len(CATS)):
    P.cell(row=1, column=j).alignment = Alignment(text_rotation=90, horizontal="center", vertical="bottom", wrap_text=True)
P.row_dimensions[1].height = 120
N = len(rows); LAST = N + 1
for i, r in enumerate(rows, 2):
    vals = [r['jid'], r['country'], r['source'], r['title'], r['company'], r['city'],
            datetime.date.fromisoformat(r['date_posted']) if r['date_posted'] else None,
            datetime.date.fromisoformat(r['collected']) if r['collected'] else None,
            r['role'], r['level'], r['seniority_basis'], ', '.join(r['skill_categories']),
            ('; ' + '; '.join(r['skills']) + ';') if r['skills'] else '', 'Open', ', '.join(sorted(r['also_on']))]
    vals += [1 if c in r['skill_categories'] else None for c in CATS]
    for j, v in enumerate(vals, 1):
        c = P.cell(row=i, column=j, value=v); c.font = BF; c.border = BR; c.alignment = TOP
        if j in (7, 8): c.number_format = 'yyyy-mm-dd'
        if j >= 16: c.alignment = CEN
    lk = P.cell(row=i, column=14); lk.hyperlink = r['url']; lk.font = LINK


P.cell(row=1, column=13).comment = None
FLAG = {c: L(16 + k) for k, c in enumerate(CATS)}
rng = lambda col: f"Postings!${col}$2:${col}${LAST}"

# ======================= Summary (dashboard)
S = wb.create_sheet("Summary", 0)
S.sheet_view.showGridLines = False
S['A1'] = "Summary"; S['A1'].font = TF
S['A2'] = "Ads counted:"; S['A2'].font = BB
S['C2'] = "Entry/Junior only"; S['C2'].fill = YEL; S['C2'].font = BB
dv = DataValidation(type="list", formula1='"Entry/Junior only,Entry/Junior + not stated"', allow_blank=False); S.add_data_validation(dv); dv.add('C2')
S['E2'] = "Change the yellow cell to also count ads that give no experience level. The Summary, Skill demand, Skills and tools, Gap and Roles tabs all follow it."; S['E2'].font = NOTE
LEVEL = "Summary!$C$2"
def cnt(country_ref, extra=""):
    base = f"COUNTIFS({rng('B')},{country_ref},{rng('J')},\"Entry/Junior\"{extra})"
    ns = f"COUNTIFS({rng('B')},{country_ref},{rng('J')},\"Not stated\"{extra})"
    return f"({base}+IF({LEVEL}=\"Entry/Junior + not stated\",{ns},0))"
def cnt_all(extra=""):
    base = f"COUNTIFS({rng('J')},\"Entry/Junior\"{extra})"; ns = f"COUNTIFS({rng('J')},\"Not stated\"{extra})"
    return f"({base}+IF({LEVEL}=\"Entry/Junior + not stated\",{ns},0))"
scols = ["Country", "Ads", "Sample size", "Job boards used"] + [f"% {r}" for r in ROLES] + ["Top skill area", "2nd skill area", "3rd skill area"]
header(S, scols, [14, 10, 20, 34] + [11] * len(ROLES) + [18, 18, 18], row=4, freeze=False)
S.freeze_panes = "B5"
for i, c in enumerate(COUNTRIES, 5):
    S.cell(row=i, column=1, value=c).font = BB
    S.cell(row=i, column=2, value=f"={cnt(f'$A{i}')}")
    S.cell(row=i, column=3, value=f'=IF(B{i}>=60,"Good",IF(B{i}>=30,"OK","Small"))')
    srcs = sorted({r['source'] for r in rows if r['country'] == c})
    S.cell(row=i, column=4, value=", ".join(srcs))
    for k, ro in enumerate(ROLES):
        col = 5 + k
        S.cell(row=i, column=col, value=f'=IFERROR({cnt(f"$A{i}", f",{rng("I")},\"{ro}\"")}/$B{i},0)').number_format = '0%'
    # top 3 skill areas (excluding Language, Projects & Professional) via Skill demand sheet
    hc = L(15 + COUNTRIES.index(c))
    for t in range(3):
        S.cell(row=i, column=5 + len(ROLES) + t, value=f"=INDEX('Skill demand'!$A$6:$A$21,MATCH(LARGE('Skill demand'!{hc}$6:{hc}$21,{t+1}),'Skill demand'!{hc}$6:{hc}$21,0))")
    for j in range(1, len(scols) + 1):
        cc = S.cell(row=i, column=j); cc.border = BR
        if j > 1: cc.font = BF
        if j > 1: cc.alignment = CEN if j != 4 else WRAP
r_all = 5 + len(COUNTRIES)
S.cell(row=r_all, column=1, value="All 10").font = BB
S.cell(row=r_all, column=2, value=f"=SUM(B5:B{r_all-1})").font = BB
for k, ro in enumerate(ROLES):
    S.cell(row=r_all, column=5 + k, value=f'=IFERROR({cnt_all(f",{rng("I")},\"{ro}\"")}/$B{r_all},0)').number_format = '0%'
for j in range(1, len(scols) + 1):
    S.cell(row=r_all, column=j).fill = GREY; S.cell(row=r_all, column=j).alignment = CEN if j > 1 else TOP
for j in range(1, len(scols) + 1): S.cell(row=r_all, column=j).font = BB
nr = r_all + 2
notes = ["Ads are entry-level job ads for the 7 tech roles, posted from 25 August to 3 December 2026, with duplicates removed.",
         "The role columns show the share of a country's ads in each role. Top skill area leaves out Language and Projects & Professional.",
         "Sample size is Good at 60 ads or more, OK at 30 to 59 and Small under 30. Iraq and Oman are small, so read their numbers as a hint only.",
         "An ad shows what an employer asks for; it says nothing about who gets hired. Each country's ads come from a different mix of job boards. This is one snapshot from late 2026."]
for k, t in enumerate(notes):
    S.cell(row=nr + k, column=1, value=t).font = NOTE

# ======================= Skill demand
D = wb.create_sheet("Skill demand", 1)
D['A1'] = "Skill demand"; D['A1'].font = TF
D['A2'] = "=\"Share of ads that mention each skill area. Ads counted: \"&Summary!$C$2&\" (set on the Summary tab).\""; D['A2'].font = NOTE
D['A3'] = "An ad can mention several areas, so a column does not add up to 100%."; D['A3'].font = NOTE
header(D, ["Skill area"] + COUNTRIES + ["All 10"], [26] + [11] * 11, row=5, freeze=False); D.freeze_panes = "B6"
SKILL_ROWS = [c for c in CATS if c not in ("Language", "Projects & Professional")] + ["Projects & Professional", "Language"]
# rows 6..21 = 16 core areas (used by Summary top-3), then 22..23 soft/language
for i, cat in enumerate(SKILL_ROWS, 6):
    D.cell(row=i, column=1, value=cat).font = BB
    for k, c in enumerate(COUNTRIES):
        col = 2 + k
        D.cell(row=i, column=col, value=f'=IFERROR({cnt(f"{L(col)}$5", f",{rng(FLAG[cat])},1")}/{cnt(f"{L(col)}$5")},0)').number_format = '0%'
    D.cell(row=i, column=12, value=f'=IFERROR({cnt_all(f",{rng(FLAG[cat])},1")}/{cnt_all()},0)').number_format = '0%'
    for j in range(1, 13): D.cell(row=i, column=j).border = BR; D.cell(row=i, column=j).alignment = CEN if j > 1 else TOP
last_sd = 5 + len(SKILL_ROWS)
# hidden helper: value + tiny row-based tie-breaker, so Summary's top-3 never repeats a name on ties
for i in range(6, 22):
    for k in range(len(COUNTRIES)):
        D.cell(row=i, column=15 + k, value=f"={L(2+k)}{i}+(100-ROW())/1000000")
for k in range(len(COUNTRIES)):
    D.column_dimensions[L(15 + k)].hidden = True
D.cell(row=last_sd + 1, column=1, value="Ads counted").font = BB
for k, c in enumerate(COUNTRIES):
    D.cell(row=last_sd + 1, column=2 + k, value=f"={cnt(f'{L(2+k)}$5')}").alignment = CEN
D.cell(row=last_sd + 1, column=12, value=f"={cnt_all()}").alignment = CEN
for j in range(1, 13): D.cell(row=last_sd + 1, column=j).font = BB
D.conditional_formatting.add(f"B6:K{last_sd}", ColorScaleRule(start_type='num', start_value=0, start_color='FFFFFF', end_type='num', end_value=0.7, end_color=HEAT_END))
D.cell(row=last_sd + 3, column=1, value="The skill areas have the same names as in the Step 1 course table, so the two can be compared. ERP has no course match. Language means the ad asks for English or Arabic.").font = NOTE

# ======================= Skill tools
T = wb.create_sheet("Skills and tools", 2)
T['A1'] = "Skills and tools"; T['A1'].font = TF
T['A2'] = "=\"Share of ads that name each skill or tool. Ads counted: \"&Summary!$C$2"; T['A2'].font = NOTE
header(T, ["Specific skill", "Skill area"] + COUNTRIES + ["All 10"], [28, 22] + [11] * 11, row=4, freeze=False); T.freeze_panes = "C5"
for i, (cat, tool, _) in enumerate(SK, 5):
    T.cell(row=i, column=1, value=tool).font = BB; T.cell(row=i, column=2, value=cat).font = BF
    crit = f',{rng("M")},"*; {tool};*"'
    for k, c in enumerate(COUNTRIES):
        col = 3 + k
        T.cell(row=i, column=col, value=f'=IFERROR({cnt(f"{L(col)}$4", crit)}/{cnt(f"{L(col)}$4")},0)').number_format = '0%'
    T.cell(row=i, column=13, value=f'=IFERROR({cnt_all(crit)}/{cnt_all()},0)').number_format = '0%'
    for j in range(1, 14): T.cell(row=i, column=j).border = BR; T.cell(row=i, column=j).alignment = CEN if j > 2 else TOP
lt = 4 + len(SK)

T.auto_filter.ref = f"A4:M{lt}"
T.cell(row=lt + 2, column=1, value="Sort the All 10 column to rank the skills. I matched them with keywords in English, Arabic, French and Turkish on the full ad text.").font = NOTE

# ======================= Courses (copy from Step 1)
src = load_workbook('../../1 University Plans/University Plans.xlsx', read_only=True)['Courses']
crs = list(src.iter_rows(min_row=2, values_only=True))
CO = wb.create_sheet("Step 1 courses")
ccols = ['ID', 'Country', 'University', 'Version', 'Plan year', 'Course code', 'Course title (English)', 'Credits', 'Type', 'Main skill', 'All skills', 'AI/Data?']
header(CO, ccols, [8, 12, 30, 9, 10, 11, 44, 8, 13, 20, 34, 9])
for i, r in enumerate(crs, 2):
    for j, v in enumerate(r[:12], 1):
        c = CO.cell(row=i, column=j, value=v); c.font = BF
CL = len(crs) + 1
as_table(CO, "Step1Courses", 1, CL, 12)
crng = lambda col: f"'Step 1 courses'!${col}$2:${col}${CL}"

# ======================= Gap vs curricula
G = wb.create_sheet("Gap", 3)
G['A1'] = "Gap between ads and courses"; G['A1'].font = TF
G['A2'] = "Country:"; G['A2'].font = BB; G['B2'] = "Jordan"; G['B2'].fill = YEL; G['B2'].font = BB
dv2 = DataValidation(type="list", formula1='"' + ",".join(COUNTRIES) + '"'); G.add_data_validation(dv2); dv2.add('B2')
G['D2'] = "Pick a country in the yellow cell. The ads counted follow the Summary tab."; G['D2'].font = NOTE
G['A3'] = "Ads % is the share of the country's ads that mention the area. Courses % is the share of all courses in the country's university plans (required and elective) that cover it."; G['A3'].font = NOTE
gcols = ["Skill area", "Ads %", "Courses %, current plans", "Courses %, old plans", "Change in courses (points)", "Rank in ads", "Rank in courses", "Signal"]
header(G, gcols, [26, 13, 15, 15, 15, 10, 12, 30], row=5, freeze=False); G.freeze_panes = "B6"
GAP = [c for c in CATS if c not in ("Language", "ERP / Business systems")]
g0 = 6; g1 = g0 + len(GAP) - 1
for i, cat in enumerate(GAP, g0):
    G.cell(row=i, column=1, value=cat).font = BB
    G.cell(row=i, column=2, value=f'=IFERROR({cnt("$B$2", f",{rng(FLAG[cat])},1")}/{cnt("$B$2")},0)').number_format = '0%'
    for col, ver in ((3, "Current"), (4, "Old")):
        G.cell(row=i, column=col, value=f'=IFERROR(COUNTIFS({crng("B")},$B$2,{crng("D")},"{ver}",{crng("K")},"*{cat}*")/COUNTIFS({crng("B")},$B$2,{crng("D")},"{ver}"),0)').number_format = '0.0%'
    G.cell(row=i, column=5, value=f"=(C{i}-D{i})*100").number_format = '+0.0;-0.0;0.0'
    G.cell(row=i, column=6, value=f"=RANK(B{i},$B${g0}:$B${g1})")
    G.cell(row=i, column=7, value=f"=RANK(C{i},$C${g0}:$C${g1})")
    G.cell(row=i, column=8, value=f'=IF(AND(B{i}>=0.25,C{i}<0.05),"Asked often, barely taught",IF(AND(B{i}>=0.25,E{i}>0),"Asked often, teaching grew",IF(AND(B{i}<0.05,C{i}>=0.1),"Taught a lot, rarely asked","")))')
    for j in range(1, 9): G.cell(row=i, column=j).border = BR; G.cell(row=i, column=j).alignment = CEN if j > 1 else TOP
from clean_style import HIGHLIGHT
G.conditional_formatting.add(f"H{g0}:H{g1}", FormulaRule(formula=[f'$H{g0}="Asked often, barely taught"'], fill=HIGHLIGHT))
G.cell(row=g1 + 1, column=1, value="Ads counted").font = BB
G.cell(row=g1 + 1, column=2, value=f"={cnt('$B$2')}").alignment = CEN
G.cell(row=g1 + 2, column=1, value="Courses counted (current, old)").font = BB
G.cell(row=g1 + 2, column=3, value=f'=COUNTIFS({crng("B")},$B$2,{crng("D")},"Current")').alignment = CEN
G.cell(row=g1 + 2, column=4, value=f'=COUNTIFS({crng("B")},$B$2,{crng("D")},"Old")').alignment = CEN

rules_txt = ["Asked often, barely taught: in at least 25% of ads but under 5% of current courses. Asked often, teaching grew: in at least 25% of ads, and the course share went up since the old plan.",
             "Taught a lot, rarely asked: in at least 10% of current courses but under 5% of ads. These are often theory, math or electrical topics that ads don't name. That doesn't make them useless.",
             "Ads and course titles are different kinds of text, so I read the ranks and signals as a direction (the exact size of the gap is less reliable)."]
for k, t in enumerate(rules_txt): G.cell(row=g1 + 4 + k, column=1, value=t).font = NOTE

# ======================= Roles
R = wb.create_sheet("Roles", 4)
R['A1'] = "Ads by role and country"; R['A1'].font = TF
R['A2'] = "=\"Number of ads. Ads counted: \"&Summary!$C$2"; R['A2'].font = NOTE
header(R, ["Role"] + COUNTRIES + ["All 10"], [26] + [11] * 11, row=4, freeze=False)
for i, ro in enumerate(ROLES, 5):
    R.cell(row=i, column=1, value=ro).font = BB
    for k, c in enumerate(COUNTRIES):
        R.cell(row=i, column=2 + k, value=f'={cnt(f"{L(2+k)}$4", f",{rng("I")},\"{ro}\"")}').alignment = CEN
    R.cell(row=i, column=12, value=f"=SUM(B{i}:K{i})").alignment = CEN
tr = 5 + len(ROLES)
R.cell(row=tr, column=1, value="Total").font = BB
for j in range(2, 13):
    R.cell(row=tr, column=j, value=f"=SUM({L(j)}5:{L(j)}{tr-1})").font = BB; R.cell(row=tr, column=j).alignment = CEN



# ======================= Sources
SR = wb.create_sheet("Job boards")
SR['A1'] = "Job boards"; SR['A1'].font = TF
header(SR, ["Job board", "Website", "Countries", "Ads kept", "How I collected them", "Notes"], [16, 30, 30, 12, 50, 60], row=3, freeze=False)
SOURCES = [
 ("Naukrigulf", "naukrigulf.com", "Gulf, Jordan, Lebanon, Oman, Iraq, Egypt", "The site's public search, then the full ad from each job page.", "Has a min and max years of experience field. I used the minimum."),
 ("Bayt", "bayt.com", "Jordan, Lebanon, Iraq, Oman, Tunisia, Turkey, Qatar", "24 role keywords per country, then the full ad from each job page.", "Many Bayt ads keep an old posting date and renew themselves. I dropped ads posted before 25 August. I didn't collect Bayt for Egypt, Saudi Arabia and the UAE, because the other boards already had enough ads there."),
 ("GulfTalent", "gulftalent.com", "Gulf, Jordan, Lebanon, Egypt, Iraq, Oman", "Site search for ads marked student, fresh graduate or junior, then the job page.", "I used the site's own level, unless the ad asks for 3 or more years."),
 ("Techcareer.net", "techcareer.net", "Turkey", "Tech-only board from the Kariyer.net group, with an experience field.", "Collected in the first round, before I had a tool for Kariyer.net."),
 ("Indeed", "indeed.com", "All 10 (few tech ads in most)", "Apify Indeed scraper, 3 December, ads from the last 100 days, tech keywords per country.", "Most Gulf results were senior or not tech. I kept only ads that pass the same role and level rules."),
 ("Wuzzuf", "wuzzuf.net", "Egypt", "Apify Wuzzuf scraper, 3 December, three tech searches.", "Has a career level and a min years field. I used both."),
 ("LinkedIn", "linkedin.com", "Iraq, Oman", "Apify LinkedIn scraper (public job search, no login), 3 December, tech and junior searches, last 100 days.", "Used only for Iraq and Oman, the two countries short of ads. I left out Canonical, Global App Testing and SME Careers, which post the same home-based roles or paid test gigs in every country."),
 ("Kariyer.net", "kariyer.net", "Turkey", "Apify Kariyer.net scraper, 3 December, four Turkish tech searches.", "Search is loose, so many results were not tech. Level comes from the position level and experience fields."),
 ("Keejob", "keejob.com", "Tunisia", "French keyword searches, then the job page.", ""),
 ("Tanitjobs", "tanitjobs.com", "Tunisia", "French keyword searches, then the job page.", "The biggest job board in Tunisia."),
 ("Workable", "jobs.workable.com", "All 10", "Workable's public job search (company career pages).", "Mostly startups and international companies."),
 ("Built In", "builtin.com", "Jordan, Iraq, Oman, Qatar, Turkey", "Country search, then the job page.", "I kept only ads tied to one country and dropped remote ads open to many countries."),
 ("Jobs.KRD", "jobs.krd", "Iraq (Kurdistan Region)", "Public API of the Kurdistan Region job portal.", "Most ads give no experience level."),
]
for i, (s, wsite, cov, how, note) in enumerate(SOURCES, 4):
    vals = [s, wsite, cov, f'=COUNTIF({rng("C")},A{i})', how, note]
    for j, v in enumerate(vals, 1):
        c = SR.cell(row=i, column=j, value=v); c.font = BB if j == 1 else BF; c.alignment = WRAP; c.border = BR
se = 4 + len(SOURCES)
SR.cell(row=se, column=1, value="Total").font = BB; SR.cell(row=se, column=4, value=f"=SUM(D4:D{se-1})").font = BB
sk0 = se + 2
SR.cell(row=sk0, column=1, value="Boards I tried and did not use").font = H2
SKIP = [("Akhtaboot", "Almost no live ads (about 46 in total)."),
        ("Tanqeeb", "Copies Bayt and Naukrigulf ads, and limits how fast you can open pages."),
        ("ReliefWeb", "Its old API is closed and the new one needs an approved app. Only about 15 Iraq ads, mostly consultancies."),
        ("NGOsJobs-Bids (Iraq)", "Shows only about 30 open ads and keeps no archive."), ("Youthall", "Mostly student internships, which I left out."),
        ("WhatJobs", "Copies ads from other boards."),
        ("Firecrawl web search", "Tried on 3 December for the local boards. Few results, and the posting dates were not reliable, so I used none of them.")]
for k, (s, why_) in enumerate(SKIP, sk0 + 1):
    SR.cell(row=k, column=1, value=s).font = BB; SR.cell(row=k, column=2, value=why_).font = BF
    SR.merge_cells(start_row=k, start_column=2, end_row=k, end_column=6)

# ======================= Exclusions (computed by script)
EX = wb.create_sheet("Removed")
EX['A1'] = "Ads I removed"; EX['A1'].font = TF
EX['A2'] = "How many collected ads I removed, and why. The removed ads are not in this file."; EX['A2'].font = NOTE
header(EX, ["Reason", "Ads removed"], [60, 14], row=4, freeze=False)
order = sorted(why.items(), key=lambda x: -x[1])
for i, (k, v) in enumerate(order, 5):
    EX.cell(row=i, column=1, value=k[0].upper() + k[1:]).font = BF; EX.cell(row=i, column=2, value=v).font = BF
    EX.cell(row=i, column=2).alignment = CEN
EX.cell(row=5 + len(order), column=1, value="Total removed").font = BB
EX.cell(row=5 + len(order), column=2, value=f"=SUM(B5:B{4+len(order)})").font = BB

# ======================= Read Me
RM = wb.create_sheet("Read me", 0); RM.sheet_view.showGridLines = False
RM.column_dimensions['A'].width = 24; RM.column_dimensions['B'].width = 120
lines = [
 ("t", "Step 2. Entry-level tech job ads"),
 ("", "Part of my project Is my degree already outdated? Collected on 20 and 21 November 2026, plus a second round on 30 November and 1 December for the five countries with the fewest ads (Iraq, Oman, Jordan, Qatar, Lebanon), and a third round on 3 December using Indeed, Wuzzuf and Kariyer.net for all countries, plus LinkedIn for Iraq and Oman. " + f"{N} ads after cleaning, from the same 10 countries as Step 1."),
 ("h", "Tabs"),
 ("Summary", "One row per country: number of ads, sample size, role mix and top 3 skill areas. The yellow cell changes which ads are counted in the whole file."),
 ("Skill demand", "Share of ads that mention each skill area, by country. The areas have the same names as in the Step 1 course table."),
 ("Skills and tools", "Share of ads that name each skill or tool, like Python, SQL, Power BI or Docker."),
 ("Gap", "Pick a country to see what its ads ask for next to what its universities teach, now and before."),
 ("Roles", "Number of ads per role and country."),
 ("Postings", "One row per ad: country, job board, title, company, dates, role, level, skills and link. A 1 means the ad mentions that skill area."),
 ("Job boards", "Every job board I used and how many ads it gave, plus the boards I tried and why I didn't use them."),
 ("Removed", "How many collected ads I removed, and why."),
 ("Step 1 courses", "A copy of the Step 1 course table. The Gap tab uses it."),
 ("h", "Rules"),
 ("Countries", "Egypt, Iraq, Jordan, Lebanon, Oman, Qatar, Saudi Arabia, Tunisia, Turkey and the UAE. An ad counts for a country only if the job is there."),
 ("Time", "Posted from 25 August to 3 December 2026 (the last 100 days). I removed older ads, including old ads that a site keeps renewing."),
 ("Roles", "Software developer, Data analyst / BI, Data / ML / AI engineer, Cybersecurity, Network / cloud / DevOps, IT support, Embedded / hardware. I decided the role from the job title, with keywords in English, Arabic, French and Turkish. Non-tech titles that share words, like security guard or QA/QC in construction, are left out."),
 ("Entry/junior", "An ad counts as entry/junior if the site's experience field asks for 2 years or less, or the site marks it fresh graduate or junior, or the title says junior, graduate or trainee, or the text asks for 2 years or less, or the text welcomes fresh graduates. It must also not ask for 3 or more years or have a senior title (senior, lead, manager, head, principal, architect, consultant)."),
 ("Level not stated", "The ad gives no experience level and has nothing senior in it. These are in the Postings tab but only counted if you change the yellow cell on Summary. Common in Iraq and Qatar."),
 ("Left out", "Student internships, senior roles, ads asking for 3 or more years, and duplicates. Graduate programs and trainee schemes are kept."),
 ("Duplicates", "Same country, company and job title counts as one ad. When an ad is on several boards I kept one copy and listed the others in Also listed on."),
 ("Skill areas", "Keyword matching on the full ad text in 4 languages. An ad can have several. Good for patterns across many ads, but a single row can be wrong."),
 ("h", "Limits"),
 ("1", "An ad shows what an employer asks for. It does not tell us who got the job."),
 ("2", "This is one snapshot from late 2026. It can't show change over time on its own."),
 ("3", "Each country's ads come from a different mix of boards (see Summary). I used LinkedIn only for Iraq and Oman, in the last round."),
 ("4", "Iraq and Oman have few entry-level ads even after trying every board I could reach. One ad moves their numbers a lot."),
 ("5", "Gulf boards have many recruiter ads for the same client. I merged them only when the company and title matched exactly."),
 ("6", "I used the minimum years asked, so an ad asking for 2 to 7 years counts as open to juniors."),
 ("7", "Keyword tagging can miss skills written in odd ways. I checked 90 and then 70 random ads by hand, fixed every wrong pattern I found, and ran it again."),
 ("8", "An ad that mentions a skill doesn't always require it. A line such as 'we use AI to work smarter' still counts as an AI mention, so the AI share tells you how often ads talk about AI."),
 ("9", "Some Bayt ads from French companies were wrongly placed in Oman. I removed every non-Tunisian ad with the French F/H marker."),
 ("h", "Files that go with this workbook"),
 ("All Job Ads.csv", "Every ad with its full text."),
 ("Ads by Country", "One text file per country with every ad, its link, dates and full text."),
 ("Publishing", "If I publish this, I'll share counts and percentages only; the raw ad texts belong to the employers and job boards."),
]
r_ = 1
for k, v in lines:
    if k == "t": RM.cell(row=r_, column=1, value=v).font = TF
    elif k == "h": r_ += 1; RM.cell(row=r_, column=1, value=v).font = H2
    elif k == "": RM.cell(row=r_, column=1, value=v).font = NOTE
    else:
        a_ = RM.cell(row=r_, column=1, value=k); a_.font = BF; a_.alignment = TOP; c = RM.cell(row=r_, column=2, value=v); c.font = BF; c.alignment = WRAP
    r_ += 1

# text columns read left to right
for rr in range(4, r_all + 1):
    for cc in [1, 3, 4] + [5 + len(ROLES) + t for t in range(3)]:
        S.cell(row=rr, column=cc).alignment = Alignment(horizontal="left", vertical="bottom" if rr == 4 else "top", wrap_text=(cc == 4 or rr == 4), indent=1 if cc == 3 else 0)
for k in range(len(ROLES)): S.column_dimensions[L(5 + k)].width = 12
S.row_dimensions[4].height = 48
for rr in range(5, g1 + 1): G.cell(row=rr, column=8).alignment = Alignment(horizontal="left", vertical="top")
G.cell(row=5, column=8).alignment = Alignment(horizontal="left", vertical="bottom")
order_tabs = ["Read me", "Summary", "Skill demand", "Skills and tools", "Gap", "Roles", "Job boards", "Removed", "Postings", "Step 1 courses"]
wb._sheets = [wb[n] for n in order_tabs]
as_table(P, "Postings", 1, LAST, len(pcols))
P.freeze_panes = "E2"
finish(wb, data_tabs=("Postings", "Step 1 courses"))
wb.active = 1
fn = os.path.join(OUT, 'Job Ads.xlsx'); wb.save(fn)
print("saved", fn, N, "rows")
print(collections.Counter((r['country'], r['level']) for r in rows))
