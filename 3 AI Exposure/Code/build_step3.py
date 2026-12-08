import os
"""Builds AI Exposure.xlsx from the results of a1-a4 (out/*.pkl).
Roles, Skills and Checks use live formulas."""
import re, sys, numpy as np, pandas as pd
from scipy.stats import percentileofscore
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment
sys.path.insert(0, '../../2 Job Ads/Code'); sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from rules import SK
from clean_style import *
from openpyxl.styles import Alignment

D = '../Raw Data/'; OUT = 'out/'
P1 = pd.read_pickle(OUT + 'part1.pkl'); P2 = pd.read_pickle(OUT + 'part2.pkl')
FIT = pd.read_pickle(OUT + 'part3_fit.pkl'); P4 = pd.read_pickle(OUT + 'part4.pkl')
HC = pd.read_pickle(OUT + 'handcheck_links.pkl')
COUNTRIES = ["Egypt", "Iraq", "Jordan", "Lebanon", "Oman", "Qatar", "Saudi Arabia", "Tunisia", "Turkey", "UAE"]
ROLES = list(P1['role'].index)
AREAS = list(P4['area_d'].index)
PCT, P1F, N0, N2 = '0%', '0.0%', '0', '0.00'
f = lambda v: None if v is None or (isinstance(v, float) and np.isnan(v)) else (float(v) if isinstance(v, (np.floating, float)) else (int(v) if isinstance(v, np.integer) else v))

wb = Workbook()
RM = wb.active; RM.title = "Read me"
SC = wb.create_sheet("Scorecard_v1"); LN = wb.create_sheet("Learn next"); RO = wb.create_sheet("Roles")
SKS = wb.create_sheet("Skills"); CK = wb.create_sheet("Checks"); TC = wb.create_sheet("Trend and countries")
SR = wb.create_sheet("Sources"); IN = wb.create_sheet("Inputs"); ST = wb.create_sheet("Stress runs")
RJ = wb.create_sheet("Role job types"); LK = wb.create_sheet("Skill links"); FS = wb.create_sheet("Fit sentences")
DATA_TABS = ("Role job types", "Skill links", "Fit sentences")

# ============================================================ SKILLS
sk = P2['skills']; no_task = P2['no_task']
title(SKS, "AI exposure by skill", "The 35 skills from Step 2, matched to O*NET tasks. AI score = 100 x task coverage x automation share. These scores are rough (see Checks).")
header(SKS, 4, ['Skill', 'Skill area', 'O*NET tasks matched', 'Task coverage', 'Automation share', 'AI score (0-100)', 'Claude usage %',
                'GPTs-are-GPTs score', 'Microsoft score', 'Rank', 'Note'], [26, 22, 11, 10, 11, 10, 10, 12, 10, 7, 40])
r = 5; S1 = r
for s, x in sk.sort_values('ai_score', ascending=False).iterrows():
    cell(SKS, r, 1, s); cell(SKS, r, 2, x.area); cell(SKS, r, 3, int(x.n_tasks), N0)
    cell(SKS, r, 4, f(x.claude_task_coverage), PCT); cell(SKS, r, 5, f(x.claude_automation_share), PCT)
    cell(SKS, r, 6, f'=100*D{r}*E{r}', N0); cell(SKS, r, 7, f(x.claude_usage_pct), N2)
    cell(SKS, r, 8, f(x.gpt_beta), N2); cell(SKS, r, 9, f(x.ms_score), N2); r += 1
S2 = r - 1
MED_R, Q75_R = S2 + 15, S2 + 16
for rr in range(S1, S2 + 1):
    cell(SKS, rr, 10, f'=RANK(F{rr},$F${S1}:$F${S2})', N0)
    cell(SKS, rr, 11, f'=IF(F{rr}>=$C${Q75_R},"AI does a lot of this",IF(F{rr}<$C${MED_R},"Below the median",""))', align=TOP)
area_of = {t: a for a, t, _ in SK}
for s, why in no_task.items():
    cell(SKS, r, 1, s); cell(SKS, r, 2, area_of[s]); cell(SKS, r, 3, int(re.search(r'\d+', why).group()), N0)
    for c in range(4, 11): cell(SKS, r, c, 'n/a', align=RIGHT)
    cell(SKS, r, 11, 'No score. Fewer than 3 O*NET tasks match it.'); r += 1
for s in ['English required', 'Arabic required']:
    cell(SKS, r, 1, s); cell(SKS, r, 2, 'Language'); cell(SKS, r, 3, 0, N0)
    for c in range(4, 11): cell(SKS, r, c, 'n/a', align=RIGHT)
    cell(SKS, r, 11, 'Not a work task, so no score.'); r += 1
SKS.freeze_panes = 'B5'
b = S2 + 14
cell(SKS, b, 1, 'Cut-offs for the Learn next tab', font=BOLD)
cell(SKS, b + 1, 1, 'Median AI score'); cell(SKS, b + 1, 3, f'=MEDIAN(F{S1}:F{S2})', '0.0')
cell(SKS, b + 2, 1, 'Top quarter starts at'); cell(SKS, b + 2, 3, f'=PERCENTILE(F{S1}:F{S2},0.75)', '0.0')
cell(SKS, b + 3, 1, 'Skills with a score'); cell(SKS, b + 3, 3, f'=COUNT(F{S1}:F{S2})', N0)
cell(SKS, b + 4, 1, 'Skills without a score'); cell(SKS, b + 4, 3, f'=COUNTIF(F{S1}:F{S2 + 11},"n/a")', N0)
cell(SKS, b + 6, 1, 'Hand check of the matches', font=BOLD)
cell(SKS, b + 7, 1, 'Matches I checked (random 100)'); cell(SKS, b + 7, 3, "=COUNTA('Skill links'!O2:O300)", N0)
cell(SKS, b + 8, 1, 'Correct'); cell(SKS, b + 8, 3, "=COUNTIF('Skill links'!O2:O300,\"Correct\")", N0)
cell(SKS, b + 9, 1, 'Accuracy'); cell(SKS, b + 9, 3, f'=C{b+8}/C{b+7}', PCT)
cell(SKS, b + 11, 1, "Java and C# / .NET match the same programming tasks, so they get the same score.", font=NOTE)
cell(SKS, b + 12, 1, "Agile / Scrum gets 0 because its 4 tasks have no automation in the data. That is a gap in the data; it doesn't prove the skill is safe.", font=NOTE)
ACC = dict(checked=f"Skills!C{b+7}", correct=f"Skills!C{b+8}", acc=f"Skills!C{b+9}")

# ============================================================ SKILL LINKS (data)
lk = P2['links'].copy(); lk['check'] = None
lk.loc[HC.link_index.values, 'check'] = HC.verdict.values
title_row = 1
header(LK, 1, ['Skill', 'Skill area', 'Task ID', 'O*NET task', 'Job type', 'O*NET-SOC', 'Similarity', 'Matched by', 'In Claude data',
               'Claude share %', 'Automation %', 'Augmentation %', 'GPTs-are-GPTs score', 'Microsoft score', 'Hand check'],
       [24, 18, 9, 70, 30, 12, 10, 12, 9, 10, 10, 11, 12, 10, 10])
for i, (_, x) in enumerate(lk.iterrows(), 2):
    vals = [x.skill, x.area, x.task_id, x.task, x.occupation, x.soc, f(x.similarity), x.matched_by, 'Yes' if x.claude_seen else 'No',
            f(x.claude_pct), f(x.claude_auto), f(x.claude_aug), f(x.gpt_beta), f(x.ms_score), x.check]
    fm = [None, None, None, None, None, None, N2, None, None, '0.0000', '0.0', '0.0', N2, N2, None]
    for j, (v, fmt) in enumerate(zip(vals, fm), 1): cell(LK, i, j, v, fmt, align=WRAP if j in (4, 5) else None)
as_table(LK, "SkillLinks", 1, 1 + len(lk), 15)

# ============================================================ INPUTS (data)
title(IN, "Inputs for the Scorecard", "Demand from Step 2 (entry/junior ads), teaching from Step 1, AI scores from the Skills tab.")
def block(r0, name, df, extra=False):
    cell(IN, r0 - 1, 1, name, font=BOLD)
    header(IN, r0, ['Skill area'] + COUNTRIES + (['Area AI score', 'Has a score', 'Score or 0'] if extra else []),
           [24] + [11] * 10 + ([11, 9, 10] if extra else []))
    for i, a in enumerate(AREAS, r0 + 1):
        cell(IN, i, 1, a)
        for j, c in enumerate(COUNTRIES, 2): cell(IN, i, j, f(df.loc[a, c]), PCT)
        if extra:
            cell(IN, i, 12, f'=IFERROR(AVERAGEIF(Skills!$B${S1}:$B${S2},A{i},Skills!$F${S1}:$F${S2}),"")', N0)
            cell(IN, i, 13, f'=IF(L{i}="",0,1)', N0); cell(IN, i, 14, f'=IF(L{i}="",0,L{i})', N0)
    return r0 + 1, r0 + len(AREAS)
D1, D2 = block(5, "Share of entry/junior ads that ask for each area", P4['area_d'], extra=True)
IN.conditional_formatting.add(f'B{D1}:K{D2}', ColorScaleRule(start_type='num', start_value=0, start_color='FFFFFF', end_type='max', end_color=HEAT_END))
C1, C2 = block(D2 + 4, "Share of current courses that cover each area", P4['cur'])
O1, O2 = block(C2 + 4, "Share of old courses that cover each area (for reference)", P4['old'])
A0 = O2 + 4
cell(IN, A0 - 1, 1, "Adaptation score per university (from the Step 1 verdict)", font=BOLD)
header(IN, A0, ['Country', 'University', 'Step 1 verdict', 'Score'])
for i, (_, x) in enumerate(P4['verd'].iterrows(), A0 + 1):
    cell(IN, i, 1, x.Country); cell(IN, i, 2, x.University); cell(IN, i, 3, x.Verdict)
    cell(IN, i, 4, f'=IF(C{i}="Big change",100,IF(C{i}="Some change",50,IF(C{i}="No change",0,"")))', N0)
A1, A2 = A0 + 1, A0 + len(P4['verd'])
cell(IN, A2 + 2, 1, "Language and ERP are left out. Universities don't teach language as CS courses, and ERP is not part of a CS degree.", font=NOTE)
IN.freeze_panes = 'B6'
DEM = lambda c: f"INDEX(Inputs!$B${D1}:$K${D2},0,MATCH({c},Inputs!$B${D1-1}:$K${D1-1},0))"
CRS = lambda c: f"INDEX(Inputs!$B${C1}:$K${C2},0,MATCH({c},Inputs!$B${C1-1}:$K${C1-1},0))"

# ============================================================ SCORECARD
title(SC, "Scorecard (version 1, 20 universities)", "Kept for the record. The dashboard now uses the Scorecard v3 tab. One row per country. Change the yellow cells and everything updates.")
cell(SC, 4, 1, 'Settings', font=BOLD)
sets = [('Asked for: share of ads at least', 0.25, PCT), ('Barely taught: share of courses under', 0.05, PCT),
        ('Outdated: teaching gap at least', 50, N0), ('Outdated: adaptation at most', 25, N0),
        ('Keeping up: teaching gap under', 30, N0), ('Keeping up: adaptation at least', 50, N0),
        ('Small sample: ads fewer than', 20, N0)]
for i, (t, v, fm) in enumerate(sets, 5):
    cell(SC, i, 1, t); cell(SC, i, 5, v, fm, font=SETTING, fill=INPUT_FILL)
TH_D, TH_C, OG, OA, KG, KA, SMALL = [f'$E${i}' for i in range(5, 12)]
H = 14
header(SC, H, ['Country', 'Entry/junior ads', 'Sample', 'Areas asked for', 'Barely taught', 'Teaching gap (0-100)', 'AI pressure (0-100)',
               'Adaptation (0-100)', 'Label', 'Stress test', 'Same label in (of 18)', 'Labels across the 18 runs', 'Barely taught areas (default settings)'],
       [14, 10, 13, 9, 9, 10, 10, 11, 15, 11, 10, 34, 50])
base = P4['base']
for i, c in enumerate(COUNTRIES, H + 1):
    bb = base.loc[c]
    cell(SC, i, 1, c, font=BOLD); cell(SC, i, 2, int(bb.n_ads), N0)
    cell(SC, i, 3, f'=IF(B{i}<{SMALL},"Small sample","")', align=TOP)
    cell(SC, i, 4, f'=COUNTIF({DEM(f"$A{i}")},">="&{TH_D})', N0)
    cell(SC, i, 5, f'=SUMPRODUCT(({DEM(f"$A{i}")}>={TH_D})*({CRS(f"$A{i}")}<{TH_C}))', N0)
    cell(SC, i, 6, f'=IF(D{i}=0,"n/a",100*E{i}/D{i})', N0, font=BOLD)
    cell(SC, i, 7, f'=SUMPRODUCT({DEM(f"$A{i}")},Inputs!$N${D1}:$N${D2})/SUMPRODUCT({DEM(f"$A{i}")},Inputs!$M${D1}:$M${D2})', N0)
    cell(SC, i, 8, f'=AVERAGEIF(Inputs!$A${A1}:$A${A2},A{i},Inputs!$D${A1}:$D${A2})', N0)
    cell(SC, i, 9, f'=IF(F{i}="n/a","n/a",IF(AND(F{i}>={OG},H{i}<={OA}),"Outdated",IF(AND(F{i}<{KG},H{i}>={KA}),"Keeping up","Partly outdated")))', font=BOLD, align=TOP)
    cell(SC, i, 11, f"=COUNTIFS('Stress runs'!$A$2:$A$181,A{i},'Stress runs'!$G$2:$G$181,I{i})", N0)
    cell(SC, i, 10, f'=IF(K{i}=18,"Stable","Close call")', align=TOP)
    lab = P4['stab'].loc[c, 'labels_seen']
    cell(SC, i, 12, lab, align=WRAP); cell(SC, i, 13, bb.barely_taught_list or 'none', align=WRAP)
SL = H + len(COUNTRIES)
from openpyxl.styles import Alignment
for rr in range(H, SL + 1):
    for cc in (3, 9, 10, 12, 13): SC.cell(rr, cc).alignment = Alignment(indent=1, vertical='top', wrap_text=cc in (12, 13) or rr == H)
SC.conditional_formatting.add(f'I{H+1}:I{SL}', CellIsRule(operator='equal', formula=['"Outdated"'], fill=HIGHLIGHT))
r = SL + 2
for k, t in enumerate([
    "Teaching gap: of the skill areas employers ask for, the share that current courses barely teach.",
    "AI pressure: how much AI already does the skills these ads ask for. It is not part of the label.",
    "Adaptation: how much the two universities changed their degree since ChatGPT came out in November 2022 (Step 1). Big change is 100, some change 50, no change 0.",
    "Stable means the label stayed the same in all 18 runs of the stress test. Close call means it changed in at least one run.",
    f"AI pressure is between {base.ai_pressure.min():.0f} and {base.ai_pressure.max():.0f} in every country, so the countries differ in what they teach, not in AI.",
    "Columns L and M use the default settings and don't update."]):
    cell(SC, r + k, 1, t, font=NOTE)
SC.freeze_panes = f'B{H+1}'

# ============================================================ STRESS RUNS (data)
header(ST, 1, ['Country', 'Demand cut-off', 'Course cut-off', 'Ads counted', 'Teaching gap', 'Adaptation', 'Label', 'Label from script', 'Same?'],
       [14, 10, 10, 30, 10, 10, 15, 15, 8])
runs = P4['runs'].sort_values(['country', 'levels', 'demand_threshold', 'course_threshold'])
for i, (_, x) in enumerate(runs.iterrows(), 2):
    cell(ST, i, 1, x.country); cell(ST, i, 2, f(x.demand_threshold), PCT); cell(ST, i, 3, f(x.course_threshold), PCT)
    cell(ST, i, 4, x.levels.replace('Entry/Junior + Not stated', 'Entry/junior and not stated').replace('Entry/Junior', 'Entry/junior'))
    cell(ST, i, 5, f(x.teaching_gap), N0)
    cell(ST, i, 6, f'=INDEX(Scorecard!$H${H+1}:$H${SL},MATCH(A{i},Scorecard!$A${H+1}:$A${SL},0))', N0)
    cell(ST, i, 7, f'=IF(E{i}="","n/a",IF(AND(E{i}>=Scorecard!{OG},F{i}<=Scorecard!{OA}),"Outdated",IF(AND(E{i}<Scorecard!{KG},F{i}>=Scorecard!{KA}),"Keeping up","Partly outdated")))', align=TOP)
    cell(ST, i, 8, x.label); cell(ST, i, 9, f'=IF(G{i}=H{i},"Yes","No")', align=TOP)
as_table(ST, "StressRuns", 1, 1 + len(runs), 9)

# ============================================================ LEARN NEXT
title(LN, "What to learn next", "Skills employers ask for a lot that the universities barely teach, by country.")
cell(LN, 4, 1, 'Learn these', font=BOLD)
cell(LN, 5, 1, "Asked for in at least 20% of entry/junior ads, taught in under 5% of current courses, and AI does less of it (AI score below the median) or it has no score.", font=NOTE)
header(LN, 7, ['Country', 'Skill', 'Skill area', 'Share of ads', 'Share of current courses', 'AI score', 'Note'], [14, 24, 22, 10, 12, 9, 40])
r = 8
for _, x in P4['learn'].sort_values(['country', 'share_of_ads'], ascending=[True, False]).iterrows():
    cell(LN, r, 1, x.country); cell(LN, r, 2, x.skill); cell(LN, r, 3, x.area); cell(LN, r, 4, f(x.share_of_ads), PCT)
    cell(LN, r, 5, f(x.course_share_current), PCT); cell(LN, r, 6, f(x.ai_score) if pd.notna(x.ai_score) else 'n/a', N0, align=RIGHT)
    cell(LN, r, 7, 'No AI score (no matching O*NET task)' if x.note else None, align=Alignment(indent=1, vertical='top')); r += 1
cell(LN, r, 1, "Tunisia has nothing on this list. Iraq (5 ads) and Oman (17) are small samples.", font=NOTE)
r += 3
cell(LN, r, 1, 'Learn to do these with AI', font=BOLD)
cell(LN, r + 1, 1, f"Asked for often, and AI already does a lot of it (top quarter of AI scores, {P4['q75']:.0f} and up).", font=NOTE)
header(LN, r + 3, ['Country', 'Skill', 'Skill area', 'Share of ads', '', 'AI score'])
for k, (_, x) in enumerate(P4['useai'].iterrows(), r + 4):
    cell(LN, k, 1, x.country); cell(LN, k, 2, x.skill); cell(LN, k, 3, x.area); cell(LN, k, 4, f(x.share_of_ads), PCT); cell(LN, k, 6, f(x.ai_score), N0)
cell(LN, k + 2, 1, "These two lists use the default settings and don't update.", font=NOTE)
LN.freeze_panes = 'A8'

# ============================================================ ROLES
occ = P1['occ']; ilo_t = P1['ilo_t']
title(RO, "AI exposure by role", "Each role is matched to U.S. job types (O*NET) and to ISCO codes for the ILO index. The four sources use different scales, so compare the ranks (the raw values don't line up).")
header(RO, 4, ['Role', 'Claude usage %', 'Task coverage', 'Automation share', 'Autonomy (1-5)', 'Anthropic exposure', 'Microsoft score',
               'GPTs-are-GPTs (human)', 'GPTs-are-GPTs (GPT-4)', 'ILO 2025', 'Average rank (1 = most exposed)'],
       [26, 10, 10, 11, 10, 11, 10, 12, 12, 9, 13])
OR0 = 1; OR1, OR2 = OR0 + 1, OR0 + len(occ)
IR0 = OR2 + 3; IR1, IR2 = IR0 + 1, IR0 + len(ilo_t)
RJN = "'Role job types'!"
colmap = {3: 'E', 4: 'F', 5: 'G', 6: 'H', 7: 'I', 8: 'J', 9: 'K'}
fm = {2: N2, 3: PCT, 4: PCT, 5: '0.0', 6: N2, 7: N2, 8: N2, 9: N2, 10: N2}
for i, rl in enumerate(ROLES, 5):
    cell(RO, i, 1, rl)
    cell(RO, i, 2, f'=SUMIFS({RJN}$D${OR1}:$D${OR2},{RJN}$A${OR1}:$A${OR2},$A{i})', fm[2])
    for c in range(3, 10): cell(RO, i, c, f'=AVERAGEIFS({RJN}${colmap[c]}${OR1}:${colmap[c]}${OR2},{RJN}$A${OR1}:$A${OR2},$A{i})', fm[c])
    cell(RO, i, 10, f'=AVERAGEIFS({RJN}$D${IR1}:$D${IR2},{RJN}$A${IR1}:$A${IR2},$A{i})', fm[10])
    cell(RO, i, 11, f'=AVERAGE(RANK(F{i},$F$5:$F$11),RANK(G{i},$G$5:$G$11),RANK(H{i},$H$5:$H$11),RANK(J{i},$J$5:$J$11))', '0.0', font=BOLD)
for k, t in enumerate(["Claude usage % is the role's share of all Claude.ai conversations in April and May 2026. Data analyst and Data / ML both include the Data Scientists job type.",
                       "Task coverage is the share of the job's O*NET tasks that show up in Claude conversations at all.",
                       "Automation share is the share of conversations where the AI did the task itself instead of helping a person do it.",
                       "Software and data roles rank as the most exposed. Embedded / hardware is the least exposed on average, and lowest on three of the four sources.",
                       "The job types behind each role are on the Role job types tab."], 13):
    cell(RO, k, 1, t, font=NOTE)
RO.freeze_panes = 'B5'
header(RJ, OR0, ['Role', 'O*NET-SOC', 'Job type', 'Claude usage %', 'Task coverage', 'Automation share', 'Autonomy',
                 'Anthropic exposure', 'Microsoft score', 'GPTs-are-GPTs (human)', 'GPTs-are-GPTs (GPT-4)', 'O*NET tasks'],
       [26, 12, 44, 10, 10, 11, 10, 11, 10, 12, 12, 9])
for i, (_, x) in enumerate(occ.iterrows(), OR1):
    vals = [x.role, x.onet_soc, x.title, f(x.claude_usage_pct), f(x.claude_task_coverage), f(x.claude_automation_share), f(x.claude_autonomy),
            f(x.anthropic_observed_exposure), f(x.ms_applicability), f(x.gpt_beta_human), f(x.gpt_beta_gpt4), int(x.n_tasks)]
    for j, (v, fmt) in enumerate(zip(vals, [None, None, None, '0.000', PCT, PCT, '0.0', N2, N2, N2, N2, N0]), 1):
        cell(RJ, i, j, v, fmt, align=TOP if j <= 3 else None)
from openpyxl.worksheet.table import Table, TableStyleInfo
t1 = Table(displayName="OnetJobTypes", ref=f"A{OR0}:L{OR2}"); t1.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False); RJ.add_table(t1)
header(RJ, IR0, ['Role', 'ISCO-08', 'Job type', 'ILO 2025 score', 'ILO 2025 spread (SD)', 'ILO group'])
for i, (_, x) in enumerate(ilo_t.iterrows(), IR1):
    for j, (v, fmt) in enumerate(zip([x.role, int(x.isco), x.title, f(x.ilo_mean_2025), f(x.ilo_sd_2025), x.ilo_category], [None, '0', None, N2, N2, None]), 1):
        cell(RJ, i, j, v, fmt, align=TOP if j <= 3 or j == 6 else None)
t2 = Table(displayName="IscoJobTypes", ref=f"A{IR0}:F{IR2}"); t2.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False); RJ.add_table(t2)
RJ.column_dimensions['F'].width = 22

# ============================================================ CHECKS
title(CK, "Checks", "How far the results can be trusted.")
# --- 1 agreement
cell(CK, 4, 1, "Do the four sources agree?", font=BOLD)
cell(CK, 5, 1, "Spearman rank correlation. 1 means the same order, 0 means no relation. 0.6 and up is strong, 0.4 to 0.6 moderate, under 0.4 weak.", font=NOTE)
header(CK, 7, ['Compared over', 'Sources compared', 'Spearman', 'p-value', 'n', 'Agreement'], [30, 58, 10, 10, 8, 12])
ag = pd.concat([P1['agree'], P2['agree']], ignore_index=True)
nice = {'anthropic': 'Anthropic exposure', 'microsoft': 'Microsoft score', 'gpt_human': 'GPTs-are-GPTs',
        'anthropic_observed_exposure': 'Anthropic exposure', 'claude_task_coverage': 'Claude task coverage', 'ms_applicability': 'Microsoft score',
        'gpt_beta_human': 'GPTs-are-GPTs', 'ilo_mean_2025': 'ILO 2025', 'ai_score': 'Claude AI score', 'gpt_beta': 'GPTs-are-GPTs', 'ms_score': 'Microsoft score'}
scope = {'All occupations': 'All 756 U.S. job types', 'Computer & math occupations': '22 computer and math job types', 'Our 7 roles': 'Our 7 roles', 'Skills (task level)': 'Our 24 scored skills'}
for i, (_, x) in enumerate(ag.iterrows(), 8):
    a, bq = x.pair.split(' vs ')
    cell(CK, i, 1, scope[x.scope]); cell(CK, i, 2, f"{nice.get(a, a)} and {nice.get(bq, bq)}"); cell(CK, i, 3, f(x.spearman), N2)
    cell(CK, i, 4, f(x.p_value), '0.000'); cell(CK, i, 5, int(x.n), N0)
    cell(CK, i, 6, f'=IF(ABS(C{i})>=0.6,"Strong",IF(ABS(C{i})>=0.4,"Moderate","Weak"))', align=TOP)
AE = 7 + len(ag)
cell(CK, AE + 1, 1, "With only 7 roles, one swap changes the number a lot. The next table is the better test for the roles.", font=NOTE)
# --- 2 percentiles
jobexp = pd.read_csv(D + 'aei/labor_market_impacts__job_exposure.csv').set_index('occ_code')['observed_exposure']
ms = pd.read_csv(D + 'ms/ai_applicability_scores.csv').set_index('SOC Code')['ai_applicability_score']
gpt = pd.read_csv(D + 'gpt/occ_level.csv'); gpt['soc6'] = gpt['O*NET-SOC Code'].str[:7]
g6 = gpt.groupby('soc6')['human_rating_beta'].mean()
ilo = pd.read_excel(D + 'ilo/Final_Scores_ISCO08_Gmyrek_et_al_2025.xlsx').groupby('ISCO_08')['mean_score_2025'].first()
pc = lambda s, v: percentileofscore(s.dropna(), v, kind='weak') / 100
p0 = AE + 4
cell(CK, p0 - 1, 1, "Where our job types sit among all job types (1.00 = most exposed in that source)", font=BOLD)
header(CK, p0, ['Our job type (SOC)', 'Name', f'Anthropic (of {jobexp.notna().sum()})', f'Microsoft (of {ms.notna().sum()})', f'GPTs-are-GPTs (of {g6.notna().sum()})'])
ours6 = sorted({c[:7] for c in occ.onet_soc}); ttl = dict(zip(occ.onet_soc.str[:7], occ.title))
for i, c in enumerate(ours6, p0 + 1):
    cell(CK, i, 1, c); cell(CK, i, 2, ttl[c], align=WRAP)
    for j, s in enumerate([jobexp, ms, g6], 3): cell(CK, i, j, pc(s, s[c]) if c in s.index else None, N2)
pe = p0 + len(ours6)
cell(CK, pe + 1, 1, 'Median', font=BOLD)
for j in range(3, 6): cell(CK, pe + 1, j, f'=MEDIAN({L(j)}{p0+1}:{L(j)}{pe})', N2, font=BOLD)
i0 = pe + 3
header(CK, i0, ['Our job type (ISCO)', 'Name', f'ILO 2025 (of {ilo.notna().sum()})'])
ttlI = dict(zip(ilo_t.isco, ilo_t.title)); oursI = sorted(ilo_t.isco.unique())
for i, c in enumerate(oursI, i0 + 1):
    cell(CK, i, 1, str(int(c))); cell(CK, i, 2, ttlI[c], align=WRAP); cell(CK, i, 3, pc(ilo, ilo[c]), N2)
ie = i0 + len(oursI)
cell(CK, ie + 1, 1, 'Median', font=BOLD); cell(CK, ie + 1, 3, f'=MEDIAN(C{i0+1}:C{ie})', N2, font=BOLD)
cell(CK, ie + 2, 1, "All four sources put these jobs in about the top 10% for AI exposure. They agree less on the order inside tech.", font=NOTE)
MED = dict(a=f"Checks!C{pe+1}", m=f"Checks!D{pe+1}", g=f"Checks!E{pe+1}", i=f"Checks!C{ie+1}")
# --- 3 fit test
MOD = re.compile(r"\b(?:cloud|aws|azure|gcp|docker|kubernetes|k8s|ci/cd|devops|mlops|llms?|genai|generative|gpt|chatgpt|machine learning|deep learning|ai|react|angular|vue|node\.?js|flutter|react native|microservices?|terraform|power ?bi|tableau|spark|kafka|apis?|saas|serverless|langchain|pytorch|tensorflow)\b", re.I)
fit = FIT.sort_values(['country', 'similarity'], ascending=[True, False]).reset_index(drop=True)
fit['modern'] = fit.sentence.str.contains(MOD).astype(int)
FE = 1 + len(fit)
f0 = ie + 5
cell(CK, f0, 1, "Does the U.S. task list (O*NET) fit our job ads?", font=BOLD)
cell(CK, f0 + 1, 1, f"I took {len(fit)} English duty sentences from the entry/junior ads and found the closest O*NET task for each one.", font=NOTE)
cell(CK, f0 + 3, 1, 'Partial match from similarity'); cell(CK, f0 + 3, 3, 0.55, N2, font=SETTING, fill=INPUT_FILL)
cell(CK, f0 + 4, 1, 'Clear match from similarity'); cell(CK, f0 + 4, 3, 0.65, N2, font=SETTING, fill=INPUT_FILL)
FIT_P, FIT_C = f"Checks!$C${f0+3}", f"Checks!$C${f0+4}"
h = f0 + 6
header(CK, h, ['Country', 'Note', 'Duty sentences', 'Clear match', 'Partial match', 'No clear match', 'Median similarity'])
FR = "'Fit sentences'!"
for i, c in enumerate(COUNTRIES + ['All countries'], h + 1):
    cell(CK, i, 1, c, font=BOLD if c == 'All countries' else None)
    if c == 'All countries':
        cell(CK, i, 3, f'=SUM(C{h+1}:C{h+10})', N0, font=BOLD)
        for j, band in zip((4, 5, 6), ('Clear', 'Partial', 'No clear match')):
            cell(CK, i, j, f'=COUNTIF({FR}$G$2:$G${FE},"{band}")/C{i}', PCT, font=BOLD)
        cell(CK, i, 7, f'=MEDIAN({FR}$F$2:$F${FE})', N2, font=BOLD)
    else:
        cell(CK, i, 2, f'=IF(C{i}<30,"Few English duty lines","")', align=TOP)
        cell(CK, i, 3, f'=COUNTIF({FR}$A$2:$A${FE},A{i})', N0)
        for j, band in zip((4, 5, 6), ('Clear', 'Partial', 'No clear match')):
            cell(CK, i, j, f'=IF(C{i}=0,"",COUNTIFS({FR}$A$2:$A${FE},A{i},{FR}$G$2:$G${FE},"{band}")/C{i})', PCT)
        cell(CK, i, 7, float(fit[fit.country == c].similarity.median()), N2)
FALL = h + 11
m0 = FALL + 3
cell(CK, m0 - 1, 1, "Which duties have no match", font=BOLD)
header(CK, m0, ['Match', 'Similarity', 'Sentences', 'Name a modern tool'])
for i, (band, rng_) in enumerate((('Clear', '0.65 and up'), ('Partial', '0.55 to 0.65'), ('No clear match', 'under 0.55')), m0 + 1):
    cell(CK, i, 1, band); cell(CK, i, 2, rng_); cell(CK, i, 3, f'=COUNTIF({FR}$G$2:$G${FE},A{i})', N0)
    cell(CK, i, 4, f'=SUMIF({FR}$G$2:$G${FE},A{i},{FR}$H$2:$H${FE})/C{i}', PCT)
cell(CK, m0 + 4, 1, "Modern tool means cloud, Docker, Kubernetes, CI/CD, DevOps, AI, ML, LLMs, React, Angular, Node, Flutter, Power BI, Tableau, Spark, Kafka, APIs and similar.", font=NOTE)
c0 = m0 + 7
cell(CK, c0 - 1, 1, "My hand check of the matches", font=BOLD)
header(CK, c0, ['Match', 'Similarity', 'Pairs checked', 'Real matches', 'Share'])
for i, (bd, rg, n, k) in enumerate([('Clear', '0.65 and up', 22, 18), ('Partial', '0.55 to 0.65', 28, 15)], c0 + 1):
    cell(CK, i, 1, bd); cell(CK, i, 2, rg); cell(CK, i, 3, n, N0); cell(CK, i, 4, k, N0); cell(CK, i, 5, f'=D{i}/C{i}', PCT)
cell(CK, c0 + 4, 1, "About a third of the duties match a U.S. task clearly and 39% match partly. Most misses are about modern tools like cloud, DevOps and GenAI, which O*NET doesn't describe yet.", font=NOTE)
CK.column_dimensions['A'].width = 32; CK.column_dimensions['B'].width = 46
for c in 'CDEFG': CK.column_dimensions[c].width = 13
# --- weak points (own tab)
WP = wb.create_sheet("Weak points", wb.sheetnames.index("Checks") + 1)
title(WP, "Weak points", "What could be wrong with the results, and what I did about it.")
header(WP, 4, ['Weak point', 'What I did', 'Result', 'What it means'], [32, 50, 34, 50])
rows = [
    ("Claude.ai is only one AI product", "Checked it against three other sources: Microsoft Copilot data, GPTs-are-GPTs and the ILO 2025 index.",
     f'="Our jobs, median percentile: Anthropic "&TEXT({MED["a"]},"0.00")&", Microsoft "&TEXT({MED["m"]},"0.00")&", GPTs "&TEXT({MED["g"]},"0.00")&", ILO "&TEXT({MED["i"]},"0.00")',
     "All four put tech jobs near the top. They agree less on the order inside tech."),
    ("O*NET is a U.S. task list", "Compared every English duty sentence in our ads with all O*NET tasks.",
     f'=TEXT(Checks!D{FALL},"0%")&" clear, "&TEXT(Checks!E{FALL},"0%")&" partial, "&TEXT(Checks!F{FALL},"0%")&" no match"',
     "Most duties have a U.S. match, so the AI data applies. The misses are modern tools, and I left those skills without a score."),
    ("The skill to task matches are automatic", "Matched by meaning plus keywords with a strict cut-off, then checked 100 random matches by hand.",
     f'={ACC["correct"]}&" of "&{ACC["checked"]}&" correct"', "Good enough to rank skills. 9 skills could not be matched at all."),
    ("Skill scores disagree between sources", "Compared the Claude skill score with GPTs-are-GPTs and Microsoft.",
     "Spearman 0.06 to 0.25 (weak)", "I only use skill scores to split skills into below and above the median."),
    ("Results depend on the cut-offs", "Set the rules before seeing results, then ran them 18 ways (three demand cut-offs, three versions of the required rule, and with or without ads that state no level).",
     "Same result in all 18 runs for Turkey only", "Saudi Arabia holds in 14 of 18 runs. Egypt, Jordan, Lebanon, Qatar, Tunisia and the UAE change in 5 or more runs, so they are close calls. The UAE came out Partly outdated in 7 runs and Nearly keeping up in 6."),
    ("Small samples", "Searched every board I could reach, then LinkedIn and company career pages, for Iraq and Oman.", "Iraq 11 ads, Oman 26",
     "Iraq gets no result. Oman's result is shown as a hint (a rule I added after seeing the numbers)."),
    ("The trend could partly be a method change", "Only compared numbers that both releases measure the same way. Dropped the usage trend.",
     "=TEXT('Trend and countries'!D12,\"+0.0\")&\" points overall, up for \"&COUNTIF('Trend and countries'!E5:E11,\"Up\")&\" of 7 roles\"",
     "The direction is clear. The size of the jump is less certain."),
    ("Course coverage uses course titles", "Used the same title-based tags for all 36 universities. No course descriptions.", "Same method everywhere",
     "A cloud topic hidden inside a course with another name is missed, so the gap may be a little too big."),
    ("Tunisia and Iraq in the fit test", "Kept them, and marked them on the Checks tab.", "18 and 19 English duty lines",
     "Their ads are mostly in French or Arabic, or short, so their fit numbers are thin."),
]
for i, rw in enumerate(rows, 5):
    for j, v in enumerate(rw, 1): cell(WP, i, j, v, align=WRAP)

# ============================================================ FIT SENTENCES (data)
header(FS, 1, ['Country', 'Ad ID', 'Duty sentence from the ad', 'Closest O*NET task', 'Its job type', 'Similarity', 'Match', 'Names a modern tool'],
       [14, 9, 60, 60, 28, 10, 14, 10])
for i, (_, x) in enumerate(fit.iterrows(), 2):
    cell(FS, i, 1, x.country); cell(FS, i, 2, x.ad); cell(FS, i, 3, x.sentence, align=WRAP); cell(FS, i, 4, x.best_task, align=WRAP)
    cell(FS, i, 5, x.best_occupation, align=WRAP); cell(FS, i, 6, float(x.similarity), N2)
    cell(FS, i, 7, f'=IF(F{i}>={FIT_C},"Clear",IF(F{i}>={FIT_P},"Partial","No clear match"))', align=TOP)
    cell(FS, i, 8, int(x.modern), N0)
as_table(FS, "FitSentences", 1, FE, 8)

# ============================================================ TREND AND COUNTRIES
tr = P1['trend']
title(TC, "Trend and countries", "Both tables use the Anthropic Economic Index.")
cell(TC, 3, 1, "Automation share, March 2025 and April to May 2026", font=BOLD)
header(TC, 4, ['Role', 'March 2025', 'April to May 2026', 'Change (points)', 'Direction'], [26, 12, 14, 12, 10])
for i, rl in enumerate(ROLES, 5):
    cell(TC, i, 1, rl); cell(TC, i, 2, f(tr.loc[rl, 'automation_share_2025_03']), PCT)
    cell(TC, i, 3, f"=Roles!D{5+ROLES.index(rl)}", PCT)
    cell(TC, i, 4, f'=100*(C{i}-B{i})', '+0;-0;0'); cell(TC, i, 5, f'=IF(D{i}>0,"Up",IF(D{i}<0,"Down","Same"))', align=TOP)
cell(TC, 12, 1, 'All Claude.ai conversations', font=BOLD)
cell(TC, 12, 2, '=(29.420541+12.245084)/(29.420541+12.245084+27.080406+24.038561+3.97296)', PCT, font=BOLD)
TC['B12'].comment = Comment("March 2025 release, automation_vs_augmentation_v2.csv: (directive + feedback loop) / (directive + feedback loop + learning + task iteration + validation).", "Qusai")
cell(TC, 12, 3, '=48.8/(48.8+51.2)', PCT, font=BOLD)
TC['C12'].comment = Comment("June 2026 release, global overall: automation 48.8, augmentation 51.2.", "Qusai")
cell(TC, 12, 4, '=100*(C12-B12)', '+0;-0;0', font=BOLD); cell(TC, 12, 5, '=IF(D12>0,"Up","Down")', align=TOP)
for k, t in enumerate([
    "Automation share is the share of conversations where the AI did the task itself instead of helping a person do it.",
    "Anthropic changed how it sorts conversations between the two releases, so part of the rise could come from that. All roles going up is the part I trust.",
    "I didn't compare usage share over time, because the two releases count it in different ways."], 14):
    cell(TC, k, 1, t, font=NOTE)
ct = P1['ctry']; c0 = 19
cell(TC, c0 - 1, 1, "Claude use by country, April to May 2026", font=BOLD)
header(TC, c0, ['Country', 'Use per working-age person (1 = world average)', 'Rank of 121', 'Share of world use %', 'Computer and math share %',
                'Automation share', 'Used for work %', 'Used for coursework %'])
for i, (_, x) in enumerate(ct.iterrows(), c0 + 1):
    vals = [x.country, f(x.usage_per_capita_index), int(x.rank_of.split()[0]), f(x.share_of_global_usage_pct), f(x.computer_math_share_pct),
            f(x.automation_share), f(x.work_use_pct), f(x.coursework_use_pct)]
    for j, (v, fmt) in enumerate(zip(vals, [None, N2, N0, N2, '0', PCT, '0', '0']), 1): cell(TC, i, j, v, fmt)
cl = c0 + 10
cell(TC, cl + 1, 1, 'World'); cell(TC, cl + 1, 5, float(P1['global_comp_share']), '0')
cell(TC, cl + 3, 1, 'Countries with data'); cell(TC, cl + 3, 2, f'=COUNT(B{c0+1}:B{cl})&" of 10"', align=RIGHT)
cell(TC, cl + 4, 1, 'Used in the project?'); cell(TC, cl + 4, 2, f'=IF(COUNT(B{c0+1}:B{cl})>=8,"Yes","No")', align=RIGHT)
for k, t in enumerate(["I planned to use the country data only if at least 8 of the 10 countries had it.",
                       "The UAE uses Claude the most per person (rank 23) and Iraq the least (rank 106).",
                       "Coursework use is highest in Tunisia (47%) and lowest in the UAE (10%).",
                       "This is Claude only. ChatGPT and Gemini are bigger in this region."], cl + 6):
    cell(TC, k, 1, t, font=NOTE)
for c, w in zip('BCDEFGH', [16, 10, 12, 13, 12, 11, 13]): TC.column_dimensions[c].width = w
TC.row_dimensions[c0].height = 45

# ============================================================ SOURCES
title(SR, "Sources", "I downloaded every file in full on 21 and 22 November 2026. Copies are in the Raw Data folder next to this workbook.")
header(SR, 4, ['Source', 'What I used', 'Version', 'Licence', 'Link', 'Cite as'], [28, 46, 22, 22, 8, 60])
srcs = [
    ("Anthropic Economic Index", "Claude.ai use by task, job type and country; automation and augmentation", "June 2026 release (April to May 2026 data). February and March 2025 releases for the trend.", "CC-BY", "https://huggingface.co/datasets/Anthropic/EconomicIndex", "Anthropic (2026). Anthropic Economic Index. Hugging Face dataset."),
    ("Anthropic labor market file", "Observed exposure per job type", "labor_market_impacts/job_exposure.csv", "CC-BY", "https://huggingface.co/datasets/Anthropic/EconomicIndex", "Anthropic (2026). Anthropic Economic Index, labor market impacts."),
    ("Microsoft, Working with AI", "AI applicability score per job type and per work activity", "v1.1", "No licence file in the repo. Link to it, don't re-upload it.", "https://github.com/microsoft/working-with-ai", "Tomlinson, Jaffe, Wang, Counts and Suri (2025). Working with AI: Measuring the Applicability of Generative AI to Occupations. arXiv:2507.07935."),
    ("GPTs-are-GPTs (OpenAI)", "Exposure ratings per job type and task, by people and by GPT-4", "GitHub, 2024", "MIT", "https://github.com/openai/GPTs-are-GPTs", "Eloundou, Manning, Mishkin and Rock (2024). GPTs are GPTs. Science 384(6702)."),
    ("ILO global GenAI exposure index", "2025 exposure score per ISCO-08 job type", "Working Paper 140, 2025", "CC BY 4.0", "https://doi.org/10.54394/HETP0387", "Gmyrek, P. et al. (2025). Generative AI and Jobs: A Refined Global Index of Occupational Exposure. ILO Working Paper 140."),
    ("O*NET 31.0", "Task statements", "31.0", "CC BY 4.0", "https://www.onetcenter.org/database.html", "O*NET 31.0 Database, U.S. Department of Labor, Employment and Training Administration (USDOL/ETA)."),
    ("O*NET 29.0", "Links from tasks to work activities (the version Microsoft used)", "29.0", "CC BY 4.0", "https://www.onetcenter.org/database.html", "O*NET 29.0 Database, USDOL/ETA."),
    ("all-MiniLM-L6-v2", "Sentence embeddings for matching by meaning", "sentence-transformers", "Apache 2.0", "https://huggingface.co/sentence-transformers/all-MiniLM-L6-v2", "Reimers and Gurevych (2019). Sentence-BERT."),
    ("Step 1 of this project", "Old and current courses of 36 universities, and the change verdicts", "University Plans.xlsx", "My own work", None, ""),
    ("Step 2 of this project", "965 tech job ads (781 entry/junior) with roles, levels and skills", "Job Ads.xlsx", "My own work", None, ""),
]
for i, s in enumerate(srcs, 5):
    for j, v in enumerate(s, 1):
        if j == 5 and v:
            x = cell(SR, i, 5, 'Open', font=LINK); x.hyperlink = v
        else: cell(SR, i, j, v, align=WRAP)
cell(SR, 16, 1, "O*NET is a trademark of USDOL/ETA. I used O*NET 29.0 and 31.0 under CC BY 4.0 and changed the data. USDOL/ETA has not approved this work.", font=NOTE)
cell(SR, 17, 1, "The ILO data is adapted here. The ILO has not prepared, reviewed or endorsed this work.", font=NOTE)

# ============================================================ READ ME
title(RM, "Step 3. AI exposure of entry-level tech jobs", "Part of my project Is my degree already outdated?")
lines = [
    ("", "Step 1 looked at what the universities in 10 countries teach. Step 2 looked at what entry-level job ads ask for (965 ads in the end, 781 of them entry/junior). In this step I checked how much of that work AI can already do, and put the three steps together."),
    ("h", "What I found"),
    ("", "Tech jobs are some of the most AI-exposed jobs there are. All four sources I used put them in about the top 10% of all jobs."),
    ("", "Software and data jobs are the most exposed. Embedded and hardware jobs are the least."),
    ("", "AI is doing more of the work by itself. In March 2025, AI did the task itself in 43% of Claude conversations. By mid-2026 it was 49%, and it went up for all 7 roles."),
    ("", "The result (Scorecard tab, 36 universities, three tests, points rule): the UAE, Tunisia and Lebanon are nearly keeping up; Egypt, Turkey, Saudi Arabia, Jordan and Qatar are partly outdated; Oman leans outdated; Iraq has too few ads. No country passes all three tests."),
    ("h", "Tabs"),
    ("Scorecard", "The result the dashboard shows: 36 universities, the December 2026 ads, and three tests (skills, change since ChatGPT, AI)."),
    ("Roles", "AI exposure for each of the 7 roles, from four sources."),
    ("Skills", "AI exposure for each of the 35 skills, plus the cut-offs and my hand check."),
    ("Checks", "Do the sources agree, and does the U.S. data fit our ads."),
    ("Weak points", "What could be wrong with the results, and what I did about it."),
    ("Trend and countries", "Automation share over time, and Claude use in the 10 countries."),
    ("Sources", "Every dataset, its version, licence and how to cite it."),
    ("Data tabs", "Role job types, Skill links and Fit sentences hold the data behind the tabs above."),
    ("h", "Words I use"),
    ("AI exposure", "AI can do or help with the tasks of a job. It does not mean the job will disappear."),
    ("Automation share", "The share of conversations where the AI did the task itself instead of helping a person do it."),
    ("Teaching gap", "Of the skill areas employers ask for, the share that current courses barely teach."),
    ("AI pressure", "How much AI already does the skills a country's ads ask for."),
    ("Adaptation", "How much the country's universities changed their degree since ChatGPT came out in November 2022 (from Step 1)."),
    ("h", "Be careful with"),
    ("", "Skill scores are rough, because the sources don't agree at skill level. Role and country results are the solid part."),
    ("", "Iraq has only 11 entry/junior ads and Oman 26."),
    ("", "Claude.ai is one AI product. I checked it against three other sources, but it is not the whole picture."),
]
r = 4
for k, v in lines:
    if k == "h": r += 1; cell(RM, r, 1, v, font=BOLD)
    elif k == "": cell(RM, r, 1, v, align=TOP)
    else: cell(RM, r, 1, k); cell(RM, r, 2, v, align=WRAP)
    r += 1
RM.column_dimensions['A'].width = 22; RM.column_dimensions['B'].width = 110


# ============================================================ SCORECARD (final values, copied from the dashboard data)
S2 = wb.create_sheet("Scorecard", 1)
CV = pd.read_csv('../../4 Dashboard/Dashboard Data/Country.csv')
title(S2, "Scorecard (36 universities, three tests)", "The result the dashboard shows. I wrote the rules before computing any result (see How I did it in the README). The cells hold values because the coverage rule needs every course.")
cols2 = ["Country", "Entry/junior ads", "Wanted areas", "Wanted but not required", "Gap %", "Skills test", "Change (0-100)", "Change test",
         "Universities requiring AI", "Universities", "Wanted areas required and low AI score", "AI test", "Result", "Result before the AI test", "How sure",
         "Same result in (of 18 runs)", "Results seen in the 18 runs", "Areas wanted but not required", "Result without Naukrigulf", "AI use index (Anthropic)",
         "AI used for coursework %", "Wanted, required and low AI score (list)"]
header(S2, 4, cols2, [13, 10, 9, 10, 8, 9, 10, 9, 11, 10, 12, 9, 16, 16, 11, 11, 34, 34, 16, 10, 11, 34])
def sv(v): return '' if not isinstance(v, str) else v
for k, r in CV.iterrows():
    i = 5 + k
    vals = [r.Country, r['Ads entry/junior'], r['Wanted areas'], r['Not required areas'], None if pd.isna(r.Gap) else r.Gap, sv(r['Skills test']),
            None if pd.isna(r.Adaptation) else r.Adaptation, sv(r['Change test']), r['Universities requiring AI'], r['Universities'], r['Safer areas wanted'],
            sv(r['AI test']), r.Label, r['Label before AI test'], sv(r['How sure']), r['Same label runs'], r['Labels seen'],
            r['Not required list'] if isinstance(r['Not required list'], str) else 'none', r['Label without Naukrigulf'], r['Claude use index'],
            r['Claude used for coursework %'], r['Future-proof areas']]
    for j, v in enumerate(vals, 1):
        cell(S2, i, j, v, fmt='0.0' if j in (5, 7) else ('0.00' if j == 20 else None), align=WRAP if j in (17, 18, 22) else None)
r0 = 5 + len(CV) + 1
for k, t in enumerate([
    "Wanted: at least 25% of the country's entry/junior ads ask for the area (concept skills only; tools like AWS, Docker and Power BI are left out).",
    "Required: at least half of the country's universities have a required course in the area. Gap % is wanted but not required, over wanted.",
    "Skills test: gap under 30% passes, 30% to under 50% is partial, 50% or more fails.",
    "Change: average over universities with a dated old plan. Big change 100, some change 50, no change 0. Change test: 50 or more passes, over 25 is partial, 25 or less fails.",
    "AI test: (1) at least half the universities require an AI course, (2) at least half the wanted areas are required and have an AI score below the median skill score (40.9). Both: pass. One: partial. Neither: fail.",
    "Result: Pass is 2 points, Partial 1, Fail 0. 6 is Keeping up, 5 Nearly keeping up, 3 to 4 Partly outdated, 0 to 2 Outdated. This points rule replaced the earlier one on 6 December, after the results were seen. 20 to 29 entry/junior ads: the same result marked (hint). Under 20: Not enough ads.",
    "How sure: Sure is the same result in all 18 runs, Fairly sure in 14 to 17, Close call in fewer. The AI test is recomputed in every run.",
    "Result before the AI test: the version 2 rule (gap and change only) on the same December ads, for comparison.",
    "AI use comes from the Anthropic Economic Index (Claude.ai, June 2026). It is shown for context and is not part of the result."]):
    cell(S2, r0 + k, 1, t, font=NOTE)
S2.freeze_panes = 'B5'
for _t in ('Scorecard_v1', 'Learn next', 'Inputs', 'Stress runs'): wb.remove(wb[_t])
finish(wb, DATA_TABS)
wb.active = 0
wb.save(OUT + 'AI Exposure.xlsx'); print('saved')
