"""Step 3 part 2: link Step 2 skills to O*NET tasks (meaning + keywords), score each skill's AI exposure."""
import os, sys, re, json, numpy as np, pandas as pd
os.environ['HF_HUB_OFFLINE'] = '1'
from sentence_transformers import SentenceTransformer, util
from scipy.stats import spearmanr
sys.path.insert(0, '../../2 Job Ads/Code'); from rules import SK
D = '../Raw Data/'; OUT = 'out/'

# what work each skill stands for (written once, before looking at results)
Q = {
 'Generative AI / LLMs': 'Build applications using large language models, generative AI, prompt engineering and chatbots',
 'AI (general)': 'Develop artificial intelligence systems such as computer vision or natural language processing',
 'Machine learning': 'Train, evaluate and deploy machine learning and deep learning models on data',
 'Data analysis / BI': 'Analyze business data, build reports and dashboards to support decisions',
 'Power BI': 'Create interactive dashboards and business intelligence reports with data visualization tools',
 'Tableau': 'Design data visualizations and dashboards to present findings',
 'Big data / ETL': 'Build data pipelines to extract, transform and load large datasets into data warehouses',
 'Excel': 'Use spreadsheets to organize, calculate and analyze data',
 'SQL / databases': 'Write SQL queries and design, administer or optimize relational databases',
 'Cloud (AWS/Azure/GCP)': 'Deploy and manage applications and infrastructure on cloud computing platforms',
 'Docker / Kubernetes': 'Package software in containers and manage deployment and orchestration of services',
 'Cybersecurity': 'Protect computer systems and networks from security threats, monitor and respond to incidents',
 'IoT': 'Develop internet of things devices, sensors and connected embedded systems',
 'Robotics': 'Design and program robots and automated control systems',
 'Web (front/back-end)': 'Develop websites and web applications, front-end interfaces and back-end services and APIs',
 'Mobile apps': 'Develop mobile applications for smartphones and tablets',
 'Git / version control': 'Manage source code changes using version control systems',
 'Agile / Scrum': 'Work in agile development teams, plan sprints and coordinate software project tasks',
 'Testing / QA': 'Test software, write test cases, find and report defects to ensure quality',
 'CI/CD / DevOps': 'Automate software build, integration and deployment pipelines',
 'OOP / design': 'Design software architecture, object-oriented components and system design',
 'Networking': 'Install, configure and troubleshoot computer networks, routers, switches and connectivity',
 'Embedded / hardware': 'Design and test computer hardware, circuits, microcontrollers and embedded firmware',
 'Linux / OS': 'Install, configure and maintain operating systems and servers, such as Linux and Windows',
 'Python': 'Write, debug and maintain computer programs and scripts',
 'Java': 'Write, debug and maintain computer programs and applications',
 'C# / .NET': 'Write, debug and maintain computer programs and applications',
 'C / C++': 'Write, debug and maintain low-level computer programs and system software',
 'JavaScript / TypeScript': 'Write code for interactive web pages and web applications',
 'Other languages': 'Write, debug and maintain computer programs',
 'Statistics / math': 'Apply statistical methods and mathematical models to analyze data',
 'ERP (SAP/Odoo/Oracle)': 'Implement, configure and support enterprise resource planning business software systems',
 'Communication / teamwork': 'Communicate with users, clients and team members, explain technical information and coordinate work',
}
NOT_TASK = {'English required', 'Arabic required'}   # language requirements: not work tasks
TECH = r'^(15-12|15-2051|17-2061|17-2072)'
SIM_MIN, KW_SIM_MIN, TOPK, CAP, MIN_LINKS = 0.46, 0.35, 10, 15, 3

ts = pd.read_csv(D + 'onet/task_statements_31_0.csv'); ts['Task ID'] = ts['Task ID'].astype(str)
cand = ts[ts['O*NET-SOC Code'].str.match(TECH)].drop_duplicates('Task ID').reset_index(drop=True)
m = SentenceTransformer('sentence-transformers/all-MiniLM-L6-v2')
E_t = m.encode(cand['Task'].tolist(), normalize_embeddings=True, batch_size=64)
links = []; NO_TASK = {}
for cat, tool, rx in SK:
    if tool in NOT_TASK: continue
    e_q = m.encode([Q[tool]], normalize_embeddings=True)
    sim = (E_t @ e_q.T).ravel()
    kw = cand['Task'].apply(lambda t: bool(rx.search(t)))
    pick = [(i, sim[i], 'meaning') for i in np.argsort(-sim)[:TOPK] if sim[i] >= SIM_MIN]
    have = {i for i, _, _ in pick}
    pick += [(i, sim[i], 'keyword+meaning') for i in np.where(kw)[0] if i not in have and sim[i] >= KW_SIM_MIN]
    pick = sorted(pick, key=lambda x: -x[1])[:CAP]
    if len(pick) < MIN_LINKS:
        NO_TASK[tool] = f'only {len(pick)} O*NET task(s) reach the similarity floor'; continue
    for i, s, how in pick:
        links.append(dict(skill=tool, area=cat, task_id=cand.loc[i, 'Task ID'], task=cand.loc[i, 'Task'],
                          occupation=cand.loc[i, 'Title'], soc=cand.loc[i, 'O*NET-SOC Code'], similarity=round(float(s), 3), matched_by=how))
L = pd.DataFrame(links)

# ---------- per-task AI measures
aei = pd.read_csv(D + 'aei/aei_2026_06_26_claude_ai_EXTRACT.csv', dtype={'node_external_id': str})
tg = aei[(aei.geo_level == 'global') & (aei.category_name == 'onet') & (aei.hierarchy_level == 0)]
tp = tg.pivot_table(index='node_external_id', columns='metric_id', values='value', aggfunc='mean')
L['claude_seen'] = L.task_id.isin(tp.index)
L['claude_pct'] = L.task_id.map(tp['pct'])
L['claude_auto'] = L.task_id.map(tp['collaboration_bucket_automation_pct'])
L['claude_aug'] = L.task_id.map(tp['collaboration_bucket_augmentation_pct'])
gl = pd.read_csv(D + 'gpt/full_labelset.tsv', sep='\t'); gl['Task ID'] = gl['Task ID'].dropna().astype(int).astype(str)
L['gpt_beta'] = L.task_id.map(gl.drop_duplicates('Task ID').set_index('Task ID')['beta'])
t2d = pd.read_csv(D + 'onet/tasks_to_dwas_29_0.txt', sep='\t'); t2d['Task ID'] = t2d['Task ID'].astype(str)  # O*NET 29.0 = version used by Microsoft
dref = pd.read_csv(D + 'onet/dwa_reference_29_0.txt', sep='\t').set_index('DWA ID')['IWA ID']
t2d['IWA'] = t2d['DWA ID'].map(dref)
iwa = pd.read_csv(D + 'ms/iwa_metrics.csv').set_index('IWA')
iwa['ms_score'] = 0.5 * iwa['completion_x_scope_x_coverage_user'] + 0.5 * iwa['completion_x_scope_x_coverage_ai']
task_ms = t2d.assign(ms=t2d.IWA.map(iwa['ms_score'])).groupby('Task ID')['ms'].mean()
L['ms_score'] = L.task_id.map(task_ms)

def agg(g):
    seen = g[g.claude_seen]
    a, b = (seen.claude_auto * seen.claude_pct).sum(), (seen.claude_aug * seen.claude_pct).sum()
    auto = a / (a + b) if a + b > 0 else 0.0
    cov = g.claude_seen.mean()
    return pd.Series(dict(area=g.area.iloc[0], n_tasks=len(g), claude_task_coverage=cov, claude_automation_share=auto,
                          ai_score=100 * cov * auto, claude_usage_pct=seen.claude_pct.sum(),
                          gpt_beta=g.gpt_beta.mean(), ms_score=g.ms_score.mean()))
S = L.groupby('skill', sort=False).apply(agg)
agree = []
for a, b in [('ai_score', 'gpt_beta'), ('ai_score', 'ms_score'), ('gpt_beta', 'ms_score'), ('claude_task_coverage', 'ms_score')]:
    x = S[[a, b]].dropna(); rho, p = spearmanr(x[a], x[b]); agree.append(dict(scope='Skills (task level)', pair=f'{a} vs {b}', spearman=round(rho, 2), p_value=p, n=len(x)))
agree = pd.DataFrame(agree)
pd.to_pickle(dict(links=L, skills=S, agree=agree, queries=Q, no_task=NO_TASK, params=dict(SIM_MIN=SIM_MIN, KW_SIM_MIN=KW_SIM_MIN, TOPK=TOPK, CAP=CAP, MIN_LINKS=MIN_LINKS, n_candidate_tasks=len(cand))), OUT + 'part2.pkl')
pd.set_option('display.width', 250)
print(len(cand), 'candidate tasks;', len(L), 'links')
print(NO_TASK); print(S.round(3).sort_values('ai_score').to_string()); print(agree.to_string())
