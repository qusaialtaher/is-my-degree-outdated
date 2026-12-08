"""Step 3 part 3: does the U.S. O*NET task list describe what Middle East employers ask for?
Each duty sentence from the Step 2 ads is matched to its most similar O*NET task (all 18,838 tasks)."""
import os, re, random, numpy as np, pandas as pd
os.environ['HF_HUB_OFFLINE'] = '1'
from sentence_transformers import SentenceTransformer
D = '../Raw Data/'; OUT = 'out/'
ads = pd.read_csv('../../2 Job Ads/All Job Ads.csv')
ads = ads[ads.Level == 'Entry/Junior']
REQ = re.compile(r"\b(years?|degree|bachelor|master|diploma|experience|knowledge of|proficien|familiar|understanding of|salary|benefit|apply|we offer|insurance|visa|nationality|gender|location|about us|company|equal opportunity|must have|required|preferred|qualification|skills?:|languages?)\b", re.I)
EN = set("the and to of for in with on a an or as by be is are will you our your this that from".split())
def english(s):
    w = re.findall(r"[A-Za-z']+", s.lower());
    return len(w) >= 6 and sum(x in EN for x in w) / len(w) >= 0.12 and len(re.findall(r'[^\x00-\x7F]', s)) / max(len(s), 1) < 0.05
VERB = re.compile(r"^(develop|design|build|maintain|implement|support|troubleshoot|install|configure|monitor|test|write|creat|analy[sz]|manag|assist|provid|collaborat|work|participat|perform|ensur|document|prepar|review|deploy|integrat|optimi[sz]|conduct|coordinat|research|identif|resolv|automat|operat|administer|respond|investigat|updat|train|help|contribut|plan|gather|clean|visuali[sz]|report|communicat|handl|set up|migrat|debug|diagnos|evaluat|defin|translat|track|extract|transform|load|model|code|program|secur|protect|detect|audit|patch|upgrad|back up|backup|recommend|propos|present|explain|answer|guid|onboard|onboard)\w*\b", re.I)
rows = []
for _, a in ads.iterrows():
    for line in re.split(r'[\n•●▪■◦·]|(?<=[.;])\s+(?=[A-Z])', str(a['Full text'])):
        s = re.sub(r'^[\s\-\*\d\.\)•]+', '', line).strip()
        n = len(s.split())
        if 6 <= n <= 35 and english(s) and not REQ.search(s) and VERB.search(s):
            rows.append(dict(country=a.Country, ad=a.ID, sentence=s))
S = pd.DataFrame(rows).drop_duplicates(['country', 'sentence'])
random.seed(7)
S = pd.concat([g.sample(min(len(g), 150), random_state=7) for _, g in S.groupby('country')]).reset_index(drop=True)
ts = pd.read_csv(D + 'onet/task_statements_31_0.csv').drop_duplicates('Task')
m = SentenceTransformer('sentence-transformers/all-MiniLM-L6-v2')
Et = m.encode(ts['Task'].tolist(), normalize_embeddings=True, batch_size=128)
Es = m.encode(S['sentence'].tolist(), normalize_embeddings=True, batch_size=128)
sim = Es @ Et.T
best = sim.argmax(1)
S['best_task'] = ts['Task'].values[best]; S['best_occupation'] = ts['Title'].values[best]; S['similarity'] = sim.max(1)
pd.to_pickle(S, OUT + 'part3_fit.pkl')
print(S.groupby('country').size().to_string())
print(S.similarity.describe())
# calibration sample across the similarity range
cal = S.sample(60, random_state=5).sort_values('similarity').reset_index()
for i, r in cal.iterrows():
    print(f"{i:2d}|{r.similarity:.2f}| AD: {r.sentence[:90]}\n            ONET: {r.best_task[:90]}")
