"""Step 3 part 4: scorecard per country (rules written before the results), stress test, learn-next lists."""
import pandas as pd, numpy as np, itertools, sys
sys.path.insert(0, '../../2 Job Ads/Code'); from rules import SK
from openpyxl import load_workbook
OUT = 'out/'
COUNTRIES = ["Egypt", "Iraq", "Jordan", "Lebanon", "Oman", "Qatar", "Saudi Arabia", "Tunisia", "Turkey", "UAE"]
AREAS = ["AI", "Machine Learning", "Data & Analytics", "Databases", "Cloud", "Cybersecurity", "IoT", "Robotics", "Web & Mobile",
         "Software Engineering", "Networking", "Hardware & Embedded", "Systems (OS / Parallel)", "Programming", "Math & Statistics", "Projects & Professional"]
# ---- Step 2 demand
ads = pd.read_csv('../../2 Job Ads/All Job Ads.csv')
ads['areas'] = ads['Skill areas'].fillna('').str.split(', ')
ads['tools'] = ads['Specific skills'].fillna('').str.split(', ')
def demand(level_set):
    a = ads[ads.Level.isin(level_set)]
    area = pd.DataFrame({c: {k: a[a.Country == c]['areas'].apply(lambda x: k in x).mean() for k in AREAS} for c in COUNTRIES})
    tools = pd.DataFrame({c: {t: a[a.Country == c]['tools'].apply(lambda x: t in x).mean() for _, t, _ in SK} for c in COUNTRIES})
    n = a.groupby('Country').size()
    return area, tools, n
# ---- Step 1 courses + verdicts
wb = load_workbook('../../1 University Plans/University Plans.xlsx', data_only=True, read_only=True)
cr = pd.DataFrame(list(wb['Courses'].iter_rows(min_row=2, values_only=True)), columns=[c.value for c in next(wb['Courses'].iter_rows(max_row=1))])
def course_share(ver):
    out = {}
    for c in COUNTRIES:
        x = cr[(cr.Country == c) & (cr.Version == ver)]
        out[c] = {k: x['All skills'].fillna('').str.contains(k, regex=False).mean() for k in AREAS}
    return pd.DataFrame(out)
cur, old = course_share('Current'), course_share('Old')
summ = pd.DataFrame(list(wb['Summary'].iter_rows(min_row=2, max_row=21, values_only=True)))
verd = summ[[1, 2, 13]].rename(columns={1: 'Country', 2: 'University', 13: 'Verdict'})
ADAPT = {'Big change': 100, 'Some change': 50, 'No change': 0}
adapt = verd.assign(s=verd.Verdict.map(ADAPT)).groupby('Country')['s'].mean()
# ---- Step 3 AI scores per skill / area
P2 = pd.read_pickle(OUT + 'part2.pkl'); sk = P2['skills']
area_ai = sk.groupby('area')['ai_score'].mean()

def scorecard(dem_th=0.25, crs_th=0.05, levels=('Entry/Junior',)):
    area_d, tool_d, n = demand(set(levels))
    rows = []
    for c in COUNTRIES:
        asked = [k for k in AREAS if area_d.loc[k, c] >= dem_th]
        barely = [k for k in asked if cur.loc[k, c] < crs_th]
        gap = 100 * len(barely) / len(asked) if asked else np.nan
        w = {k: area_d.loc[k, c] for k in AREAS if k in area_ai.index}
        press = sum(area_ai[k] * w[k] for k in w) / sum(w.values()) if sum(w.values()) > 0 else np.nan
        ad = adapt[c]
        if gap >= 50 and ad <= 25: lab = 'Outdated'
        elif gap < 30 and ad >= 50: lab = 'Keeping up'
        else: lab = 'Partly outdated'
        rows.append(dict(country=c, n_ads=int(n.get(c, 0)), areas_asked=len(asked), areas_barely_taught=len(barely),
                         barely_taught_list=', '.join(barely), teaching_gap=gap, ai_pressure=press, adaptation=ad, label=lab))
    return pd.DataFrame(rows).set_index('country')

base = scorecard()
# ---- stress test: 3 demand thresholds x 3 course thresholds x 2 level sets = 18 runs
runs = []
for d, ct, lv in itertools.product([0.20, 0.25, 0.30], [0.03, 0.05, 0.08], [('Entry/Junior',), ('Entry/Junior', 'Not stated')]):
    s = scorecard(d, ct, lv)
    for c in COUNTRIES:
        runs.append(dict(country=c, demand_threshold=d, course_threshold=ct, levels=' + '.join(lv), teaching_gap=s.loc[c, 'teaching_gap'], label=s.loc[c, 'label']))
runs = pd.DataFrame(runs)
stab = runs.groupby('country').apply(lambda g: pd.Series(dict(
    same_as_main=(g.label == base.loc[g.name, 'label']).mean(),
    labels_seen=', '.join(f"{k} ({v})" for k, v in g.label.value_counts().items()))))
base['stress_test'] = [('Robust' if stab.loc[c, 'same_as_main'] == 1 else 'Borderline') for c in base.index]
base['same_label_in'] = [f"{int(round(stab.loc[c, 'same_as_main'] * 18))} of 18" for c in base.index]

# ---- learn-next lists (entry/junior ads)
area_d, tool_d, n = demand({'Entry/Junior'})
scored = sk['ai_score']; med, q75 = scored.median(), scored.quantile(0.75)
tool_area = {t: a for a, t, _ in SK}
learn, useai = [], []
for c in COUNTRIES:
    for _, t, _ in SK:
        d = tool_d.loc[t, c]; a = tool_area[t]
        if d < 0.20 or t in ('English required', 'Arabic required'): continue
        csh = cur.loc[a, c] if a in cur.index else np.nan
        ai = scored.get(t, np.nan)
        if (pd.isna(csh) or csh < 0.05) and (pd.isna(ai) or ai < med):
            learn.append(dict(country=c, skill=t, area=a, share_of_ads=d, course_share_current=csh, ai_score=ai,
                              note='No O*NET task match, so no AI score' if pd.isna(ai) else ''))
        if pd.notna(ai) and ai >= q75:
            useai.append(dict(country=c, skill=t, area=a, share_of_ads=d, ai_score=ai))
learn, useai = pd.DataFrame(learn), pd.DataFrame(useai)
pd.to_pickle(dict(base=base, runs=runs, stab=stab, cur=cur, old=old, verd=verd, adapt=adapt, area_ai=area_ai, area_d=area_d, tool_d=tool_d,
                  n=n, learn=learn, useai=useai, med=med, q75=q75), OUT + 'part4.pkl')
pd.set_option('display.width', 250); pd.set_option('display.max_colwidth', 80)
print(base.round(1).to_string()); print(stab.to_string()); print(area_ai.round(1).to_string())
print('median', med, 'q75', q75); print(learn.round(2).to_string()); print(useai.round(2).to_string())
