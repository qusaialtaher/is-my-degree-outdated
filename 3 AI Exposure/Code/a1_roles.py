"""Step 3 part 1: AI exposure by role (4 sources), source agreement, trend, country adoption."""
import pandas as pd, numpy as np, json, re
from scipy.stats import spearmanr
D = '../Raw Data/'
OUT = 'out/'; import os; os.makedirs(OUT, exist_ok=True)

ROLE_SOC = {  # O*NET-SOC codes I matched to each role
    "Software developer": ["15-1252.00", "15-1253.00", "15-1254.00"],
    "Data analyst / BI": ["15-2051.01", "15-2051.00"],
    "Data / ML / AI engineer": ["15-2051.00", "15-1221.00"],
    "Cybersecurity": ["15-1212.00"],
    "Network / cloud / DevOps": ["15-1244.00", "15-1241.00"],
    "IT support": ["15-1232.00", "15-1231.00"],
    "Embedded / hardware": ["17-2061.00"],
}
ROLE_ISCO = {  # ISCO-08 4-digit, for the ILO index (standard SOC to ISCO correspondences)
    "Software developer": [2512, 2513, 2514, 2519],
    "Data analyst / BI": [2511, 2120],
    "Data / ML / AI engineer": [2120, 2521],
    "Cybersecurity": [2529],
    "Network / cloud / DevOps": [2522, 2523],
    "IT support": [3512, 3513],
    "Embedded / hardware": [2152],
}
ROLES = list(ROLE_SOC)
soc6 = lambda c: c[:7]

# ---------- load
aei = pd.read_csv(D + 'aei/aei_2026_06_26_claude_ai_EXTRACT.csv', dtype={'node_external_id': str})
glob = aei[aei.geo_level == 'global']
socg = glob[(glob.category_name == 'soc_occupation') & (glob.hierarchy_level == 0)]
socp = socg.pivot_table(index='node_external_id', columns='metric_id', values='value', aggfunc='mean')  # mean of Apr+May
taskg = glob[(glob.category_name == 'onet') & (glob.hierarchy_level == 0)]
taskp = taskg.pivot_table(index='node_external_id', columns='metric_id', values='value', aggfunc='mean')
ts31 = pd.read_csv(D + 'onet/task_statements_31_0.csv')
ts31['Task ID'] = ts31['Task ID'].astype(str)
jobexp = pd.read_csv(D + 'aei/labor_market_impacts__job_exposure.csv').set_index('occ_code')['observed_exposure']
ms = pd.read_csv(D + 'ms/ai_applicability_scores.csv').set_index('SOC Code')['ai_applicability_score']
gpt = pd.read_csv(D + 'gpt/occ_level.csv').set_index('O*NET-SOC Code')
ilo = pd.read_excel(D + 'ilo/Final_Scores_ISCO08_Gmyrek_et_al_2025.xlsx')
ilo_occ = ilo.groupby('ISCO_08').agg(title=('Title', 'first'), mean25=('mean_score_2025', 'first'), sd25=('SD_2025', 'first'), cat=('potential25', 'first'))

def auto_share(row):
    a, b = row.get('collaboration_bucket_automation_pct', np.nan), row.get('collaboration_bucket_augmentation_pct', np.nan)
    return a / (a + b) if (a + b) > 0 else np.nan

# ---------- occupation-level table (detail rows behind each role)
occ_rows = []
for r, codes in ROLE_SOC.items():
    for c in codes:
        t = ts31[ts31['O*NET-SOC Code'] == c]
        seen = t['Task ID'].isin(taskp.index)
        s = socp.loc[c] if c in socp.index else pd.Series(dtype=float)
        occ_rows.append(dict(role=r, onet_soc=c, title=t['Title'].iloc[0] if len(t) else '',
            claude_usage_pct=s.get('pct', np.nan),
            claude_task_coverage=seen.mean() if len(t) else np.nan, n_tasks=len(t),
            claude_automation_share=auto_share(s) if len(s) else np.nan,
            claude_autonomy=s.get('ai_autonomy_mean', np.nan),
            anthropic_observed_exposure=jobexp.get(soc6(c), np.nan),
            ms_applicability=ms.get(soc6(c), np.nan),
            gpt_beta_human=gpt['human_rating_beta'].get(c, np.nan), gpt_beta_gpt4=gpt['dv_rating_beta'].get(c, np.nan)))
occ = pd.DataFrame(occ_rows)
for r, isc in ROLE_ISCO.items():
    pass
ilo_rows = []
for r, isc in ROLE_ISCO.items():
    for i in isc:
        ilo_rows.append(dict(role=r, isco=i, title=ilo_occ.title.get(i), ilo_mean_2025=ilo_occ.mean25.get(i), ilo_sd_2025=ilo_occ.sd25.get(i), ilo_category=ilo_occ.cat.get(i)))
ilo_t = pd.DataFrame(ilo_rows)

role = occ.groupby('role').agg({k: 'mean' for k in ['claude_usage_pct', 'claude_task_coverage', 'claude_automation_share', 'claude_autonomy',
                                                   'anthropic_observed_exposure', 'ms_applicability', 'gpt_beta_human', 'gpt_beta_gpt4']})
role['claude_usage_pct'] = occ.groupby('role')['claude_usage_pct'].sum()  # usage share is additive
role['ilo_mean_2025'] = ilo_t.groupby('role')['ilo_mean_2025'].mean()
role = role.loc[ROLES]

# ---------- agreement between sources
# (1) all US occupations at 6-digit SOC: Anthropic observed exposure vs Microsoft vs GPTs-are-GPTs
g6 = gpt.copy(); g6['soc6'] = [soc6(c) for c in g6.index]; g6 = g6.groupby('soc6')[['human_rating_beta', 'dv_rating_beta']].mean()
allocc = pd.concat([jobexp.rename('anthropic'), ms.rename('microsoft'), g6['human_rating_beta'].rename('gpt_human')], axis=1).dropna()
tech = allocc[[i.startswith('15-') or i.startswith('17-206') for i in allocc.index]]
def sp(df, a, b):
    rho, p = spearmanr(df[a], df[b]); return round(rho, 2), p, len(df)
agree = []
for name, df in [('All occupations', allocc), ('Computer & math occupations', tech)]:
    for a, b in [('anthropic', 'microsoft'), ('anthropic', 'gpt_human'), ('microsoft', 'gpt_human')]:
        rho, p, n = sp(df, a, b); agree.append(dict(scope=name, pair=f'{a} vs {b}', spearman=rho, p_value=p, n=n))
# (2) our 7 roles: rank agreement of every source pair
src = ['anthropic_observed_exposure', 'claude_task_coverage', 'ms_applicability', 'gpt_beta_human', 'ilo_mean_2025']
for i in range(len(src)):
    for j in range(i + 1, len(src)):
        rho, p = spearmanr(role[src[i]], role[src[j]]); agree.append(dict(scope='Our 7 roles', pair=f'{src[i]} vs {src[j]}', spearman=round(rho, 2), p_value=p, n=7))
agree = pd.DataFrame(agree)

# ---------- trend: Feb 2025 (task shares) and Mar 2025 (automation by task) vs Apr-May 2026
feb = pd.read_csv(D + 'aei/release_2025_02_10__onet_task_mappings.csv')
mar = pd.read_csv(D + 'aei/release_2025_03_27__automation_vs_augmentation_by_task.csv')
marpct = pd.read_csv(D + 'aei/release_2025_03_27__task_pct_v2.csv')
ts_old = ts31.copy()  # match the 2025 task texts against current O*NET task texts (2025 files use older SOC codes)
ts_old['key'] = ts_old['Task'].str.lower().str.strip()
trend = []
for r, codes in ROLE_SOC.items():
    keys = set(ts_old[ts_old['O*NET-SOC Code'].isin(codes)]['key'])
    f = feb[feb.task_name.str.strip().isin(keys)]
    m = mar[mar.task_name.str.strip().isin(keys)].merge(marpct, on='task_name')
    m = m[m.filtered < 1]
    auto = ((m.directive + m.feedback_loop) * m.pct).sum(); aug = ((m.task_iteration + m.validation + m.learning) * m.pct).sum()
    trend.append(dict(role=r, usage_pct_2025_02=f.pct.sum(), usage_pct_2026_05=role.loc[r, 'claude_usage_pct'],
                      automation_share_2025_03=auto / (auto + aug) if auto + aug > 0 else np.nan,
                      automation_share_2026_05=role.loc[r, 'claude_automation_share']))
trend = pd.DataFrame(trend).set_index('role')
# overall automation share, both periods (sanity)
ov = glob[(glob.category_name == 'overall')].pivot_table(index='node_name', columns='metric_id', values='value', aggfunc='mean')

# ---------- countries
ISO = {'EGY': 'Egypt', 'IRQ': 'Iraq', 'JOR': 'Jordan', 'LBN': 'Lebanon', 'OMN': 'Oman', 'QAT': 'Qatar', 'SAU': 'Saudi Arabia', 'TUN': 'Tunisia', 'TUR': 'Turkey', 'ARE': 'UAE'}
co = aei[(aei.geo_level == 'country') & (aei.category_name == 'overall')]
cop = co.pivot_table(index='geo_id', columns='metric_id', values='value', aggfunc='mean')
cop['rank_per_capita'] = cop['usage_per_capita_index'].rank(ascending=False)
ncountries = cop['usage_per_capita_index'].notna().sum()
csoc = aei[(aei.geo_level == 'country') & (aei.category_name == 'soc_occupation') & (aei.hierarchy_level == 1) & (aei.metric_id == 'pct')]
comp = csoc[csoc.node_external_id == '15'].groupby('geo_id')['value'].mean()
gcomp = glob[(glob.category_name == 'soc_occupation') & (glob.hierarchy_level == 1) & (glob.metric_id == 'pct') & (glob.node_external_id == '15')]['value'].mean()
ctry = pd.DataFrame([dict(country=n, iso=i, usage_per_capita_index=cop.loc[i, 'usage_per_capita_index'] if i in cop.index else np.nan,
                         rank_of=f"{int(cop.loc[i,'rank_per_capita'])} of {ncountries}" if i in cop.index and pd.notna(cop.loc[i,'rank_per_capita']) else '',
                         share_of_global_usage_pct=cop.loc[i, 'usage_pct'] if i in cop.index else np.nan,
                         computer_math_share_pct=comp.get(i, np.nan),
                         automation_share=auto_share(cop.loc[i]) if i in cop.index else np.nan,
                         work_use_pct=cop.loc[i].get('use_case_work_pct', np.nan) if i in cop.index else np.nan,
                         coursework_use_pct=cop.loc[i].get('use_case_coursework_pct', np.nan) if i in cop.index else np.nan)
                    for i, n in ISO.items()])

pd.to_pickle(dict(occ=occ, ilo_t=ilo_t, role=role, agree=agree, trend=trend, ctry=ctry, global_comp_share=gcomp,
                  overall=ov, ncountries=ncountries), OUT + 'part1.pkl')
pd.set_option('display.width', 250); pd.set_option('display.max_columns', 20)
print(occ.round(3).to_string()); print(ilo_t.to_string()); print(role.round(3).to_string()); print(agree.round(3).to_string())
print(trend.round(3).to_string()); print(ctry.round(2).to_string()); print('global comp share', gcomp, 'ncountries', ncountries)
print(ov.T.loc[['collaboration_bucket_automation_pct', 'collaboration_bucket_augmentation_pct']] if 'collaboration_bucket_automation_pct' in ov.columns else ov.columns[:20])
