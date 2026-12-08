import json,glob,re,collections,sys,datetime,os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); from rules import *
TODAY=datetime.date(2026,12,3)  # window: 25 Aug - 3 Dec 2026 (100 days), third round added 3 Dec
def country_of(j):
    if j['source']=='Workable': return NAME2.get((j.get('country_label') or '').lower())
    if j['source']=='GulfTalent':
        c=COUNTRIES.get(j.get('country_iso','')) or NAME2.get((j.get('country_label') or '').lower()); return c
    if j['source'] in ('Naukrigulf','Techcareer.net','Built In','Jobs.KRD','Tanitjobs','Indeed','Wuzzuf','Kariyer.net','LinkedIn','Company career page','Local boards (web search)'): return country_name(j.get('country_label'))
    return COUNTRIES.get((j.get('country_iso') or '').upper()) or NAME2.get((j.get('country_page') or '').replace('-',' '))
import html as _html
def strip_html(h):
    h=re.sub(r'(?i)<br\s*/?>|</p>|</li>|</h\d>|</div>','\n',h or '')
    h=re.sub(r'(?i)<li[^>]*>','- ',h); h=re.sub(r'<[^>]+>',' ',h); h=_html.unescape(h)
    h=re.sub(r'[ \t\xa0]+',' ',h); return re.sub(r'\n\s*\n+','\n',h).strip()
def country_name(txt):
    t=(txt or '').lower()
    for k,v in NAME2.items():
        if k in t: return v
    return None
def from_naukri(j):
    L=j['listing']; D=j.get('detail') or {}
    exp=(D.get('DesiredCandidate') or {}).get('Experience') or {}
    mn=exp.get('MinExperience') or (L.get('Experience') or {}).get('Min')
    ctry=(D.get('Compensation') or {}).get('Country') or L.get('Location','')
    ts=int((D.get('Compensation') or {}).get('LatestPostedDate') or L.get('LatestPostedDate') or 0)
    loc=L.get('Location','')
    return dict(source='Naukrigulf',id=L['JobId'],url=L.get('JdURL'),title=L.get('Designation'),company=(L.get('Company') or {}).get('Name',''),
        city=loc.split(' - ')[0],country_label=ctry,date_posted=datetime.datetime.fromtimestamp(ts,datetime.timezone.utc).date().isoformat() if ts else '',
        description=strip_html(D.get('Description','')),site_min_years=int(mn) if str(mn).isdigit() else None,
        site_experience=f"{exp.get('MinExperience','?')}-{exp.get('MaxExperience','?')} years",education=(D.get('DesiredCandidate') or {}).get('Education',''),
        collected_at=j.get('collected_at',''))
def tc_min(exps):
    t=' '.join(exps or [])
    if re.search(r'deneyimsiz|tecrübesiz|yeni mezun',t,re.I): return 0
    m=re.findall(r'(\d+)',t); return min(int(x) for x in m) if m else None
def from_techcareer(j):
    loc=j.get('location') or ''
    return dict(source='Techcareer.net',id=j['url'].rsplit('-',1)[-1],url=j['url'],title=j.get('title'),company=j.get('company') or '',
        city=loc.split('/')[0].strip(),country_label=loc,date_posted=(j.get('startDate') or '')[:10],
        description=strip_html(j.get('description_html',''))+'\nSkills listed: '+', '.join(j.get('skills') or []),
        site_min_years=tc_min(j.get('exp')),site_experience='; '.join(j.get('exp') or []),collected_at=j.get('collected_at',''),status=j.get('status'))
ISO3={"JOR":"Jordan","LBN":"Lebanon","IRQ":"Iraq","OMN":"Oman","TUN":"Tunisia","TUR":"Turkey","EGY":"Egypt","QAT":"Qatar","SAU":"Saudi Arabia","ARE":"UAE"}
def from_builtin(j):
    locs=j.get('jobLocation') or []
    if isinstance(locs,dict): locs=[locs]
    cs={(l.get('address') or {}).get('addressCountry') for l in locs}
    c=ISO3.get(list(cs)[0]) if len(cs)==1 else None   # single-country postings only
    city=(locs[0].get('address') or {}).get('addressLocality','') if locs else ''
    return dict(source='Built In',id=j['url'].rsplit('/',1)[-1],url=j['url'],title=j.get('title'),company=j.get('company') or '',city=city,
        country_label=c or '',date_posted=(j.get('date_posted') or '')[:10],description=strip_html(j.get('description_html','')),collected_at=j.get('collected_at',''))
def load():
    R=[]
    for f in sorted(glob.glob('raw/*.json')):
        d=json.load(open(f))
        if isinstance(d,dict): d=d.get('items',[])
        for j in d:
            if j.get('source')=='Naukrigulf': j=from_naukri(j)
            elif j.get('source')=='Techcareer.net': j=from_techcareer(j)
            elif j.get('source')=='Built In': j=from_builtin(j)
            elif j.get('source')=='Tanitjobs':
                m=re.search(r'Experience\s*:\s*\n?\s*([^\n]+)',(j.get('exp_field') or j.get('meta_text') or ''))
                ev=m.group(1).strip() if m else ''
                mn=0 if re.search(r'd[ée]butant',ev,re.I) else (int(re.search(r'\d+',ev).group()) if re.search(r'\d+',ev) else None)
                j=dict(j,country_label='Tunisia',date_posted=(j.get('date_posted') or '')[:10],description=strip_html(j.get('description') or ''),site_min_years=mn,site_experience=ev)
            elif j.get('source')=='Jobs.KRD': j=dict(j,country_label='Iraq',date_posted=j['date_posted'][:10],description=strip_html(j.get('description_html','')),company=j.get('company') or '')
            j['_file']=f.split('/')[-1]; R.append(j)
    R+=load_v3()
    return R
def load_v3():
    import os
    out=[]; seen=set(); V='raw_round3/'
    for f in sorted(glob.glob(V+'*')):
        b=os.path.basename(f)
        if b.endswith('.wz'):
            t=json.load(open(f))[0]['text']; body=json.loads(json.loads(t)['body'])
            for r in body.get('results',[]):
                k=('Wuzzuf',r['jobId'])
                if k in seen: continue
                seen.add(k); ey=r.get('experienceYears') or {}
                out.append(dict(source='Wuzzuf',id=r['jobId'],url=r['url'],title=r.get('title'),company=r.get('company') or '',city=r.get('city') or '',
                    country_label=r.get('country') or '',date_posted=(r.get('postedAt') or '')[:10],
                    description=(r.get('description') or '')+'\n'+(r.get('requirements') or '')+'\nSkills listed: '+', '.join(r.get('skills') or []),
                    site_min_years=ey.get('min'),site_seniority='Junior Professional' if (r.get('careerLevel') in ('Entry Level','Student') and ey.get('min') is None) else '',
                    site_experience=f"{r.get('careerLevel')}; {ey.get('min')}-{ey.get('max')} years",collected_at='2026-12-03',_file=b))
        elif b.startswith('fc_'):
            d=json.load(open(f)); ctry=d['country']
            for r in d.get('jobs',[]):
                k=('Local',r.get('url'))
                if k in seen or not r.get('url'): continue
                seen.add(k)
                out.append(dict(source='Local boards (web search)',id=r['url'],url=r['url'],title=r.get('title'),company=r.get('company') or '',city=r.get('city') or '',
                    country_label=ctry,date_posted=(r.get('date_posted') or '')[:10],description=(r.get('description') or '')+'\nExperience: '+(r.get('experience_required') or ''),
                    collected_at='2026-12-03',_file=b))
        elif b.endswith('.json'):
            d=json.load(open(f))['data']
            for it in d.get('items',[]):
                if 'key' in it:   # Indeed
                    k=('Indeed',it['key'])
                    if k in seen: continue
                    seen.add(k)
                    out.append(dict(source='Indeed',id=it['key'],url=it.get('jobUrl'),title=it.get('title'),company=it.get('employer.name') or '',city=it.get('location.city') or '',
                        country_label=COUNTRIES.get((it.get('location.countryCode') or '').upper(),''),date_posted=(it.get('datePublished') or '')[:10],
                        description=it.get('description.text') or '',collected_at='2026-12-03',_file=b))
                elif 'applyType' in it or ('experienceLevel' in it and 'companyName' in it):   # LinkedIn
                    k=('LinkedIn',str(it.get('id')))
                    if k in seen: continue
                    if re.match(r'(canonical|global app testing|sme careers)\b',(it.get('companyName') or ''),re.I): continue  # same home-based roles or paid test gigs posted in every country
                    seen.add(k)
                    loc=it.get('location') or ''
                    ctry=next((v for v in COUNTRIES.values() if v and v.lower() in loc.lower()),'')
                    if not ctry and re.search(r'kurdistan|erbil|baghdad|basra|sulaymaniyah|duhok',loc,re.I): ctry='Iraq'
                    if not ctry and re.search(r'muscat|sohar|salalah|nizwa',loc,re.I): ctry='Oman'
                    lvl=it.get('experienceLevel') or ''
                    out.append(dict(source='LinkedIn',id=str(it.get('id')),url=it.get('url'),title=it.get('title'),company=it.get('companyName') or '',city=loc,
                        country_label=ctry,date_posted=(it.get('postedDate') or '')[:10],description=it.get('description') or '',
                        site_seniority={'Entry level':'Junior Professional','Internship':'Internship'}.get(lvl,''),
                        site_experience=lvl,collected_at='2026-12-03',_file=b))
                elif 'positionLevel' in it or 'publishDateISO' in it:   # Kariyer.net
                    k=('Kariyer.net',it['id'])
                    if k in seen: continue
                    seen.add(k)
                    ex=(it.get('experienceLevel') or ''); pl=(it.get('positionLevel') or '')
                    mn=0 if re.search(r'tecrübesiz|deneyimsiz|yeni mezun',ex,re.I) else (int(re.search(r'\d+',ex).group()) if re.search(r'\d+',ex) else None)
                    out.append(dict(source='Kariyer.net',id=str(it['id']),url=it.get('url'),title=it.get('title'),company=it.get('company') or '',city=it.get('location') or '',
                        country_label='Turkey',date_posted=(it.get('publishDateISO') or '')[:10],description=it.get('descriptionText') or '',
                        site_min_years=mn,site_seniority='Junior Professional' if re.search(r'yeni başlayan|uzman yardımcısı|stajyer|giriş',pl,re.I) and mn is None else '',
                        site_experience=f"{pl}; {ex}",collected_at='2026-12-03',_file=b))
    return out
def norm(s): return re.sub(r'[^a-z0-9؀-ۿ]+',' ',(s or '').lower()).strip()
ALIAS={'pricewaterhousecoopers':'pwc'}
def cokey(c):
    # same employer written differently on two boards: drop 'Client of', compare the first word
    c=re.sub(r'^client of ','',norm(c)); w=(c.split() or [''])[0]
    return ALIAS.get(w,w)
def run(verbose=True):
    R=load(); rows=[]; why=collections.Counter()
    for j in R:
        c=country_of(j)
        if c is None: why['not one of the 10 countries']+=1; continue
        d=j.get('date_posted') or ''
        try: dp=datetime.date.fromisoformat(d[:10])
        except: dp=None
        win=100
        if dp and (TODAY-dp).days>win: why[f'older than window']+=1; continue
        ttl=j.get('title') or ''; desc=j.get('description') or ''
        if c!='Tunisia' and re.search(r'\b[FH]\s*/\s*[HF]\b',ttl): why['mislocated (French-market ad geotagged to another country)']+=1; continue
        if j['source']=='GulfTalent':  # drop the site's fixed header block (Job Type ... Company Industry) so 'Arabic Fluency: Not Specified' etc. is not read as a skill
            m=re.search(r'Company Industry\s*\n[^\n]*\n',desc)
            if m and m.start()<900: desc=desc[m.end():]
        sen_text=desc+('\n'+(j.get('page_text') or '') if j['source']=='Keejob' else '')
        r=role(ttl)
        if not r: why['not a tech role in scope']+=1; continue
        s,basis=seniority(ttl,sen_text,j.get('site_seniority',''),j.get('site_min_years'))
        if s=='Excluded': why['seniority: '+basis.split(' but')[0][:30]]+=1; continue
        cats,tools=skills(ttl+'\n'+desc)
        rows.append(dict(country=c,source=j['source'],id=j['id'],url=j['url'],title=ttl,company=j.get('company',''),city=j.get('city',''),date_posted=d[:10],
            collected=(j.get('collected_at') or '')[:10],role=r,level=s,seniority_basis=basis,skill_categories=cats,skills=tools,description=desc,raw=j))
    # dedupe: same country+company+title
    seen={};out=[]; dup=0
    pri={'Bayt':0,'Naukrigulf':1,'GulfTalent':2,'Techcareer.net':3,'Workable':4,'Keejob':5,'Tanitjobs':6,'Built In':7,'Jobs.KRD':8,'Indeed':9,'Wuzzuf':10,'Kariyer.net':11,'LinkedIn':13,'Company career page':14,'Local boards (web search)':12}
    for r in sorted(rows,key=lambda r:pri.get(r['source'],9)):
        k=(r['country'],cokey(r['company']),norm(r['title']))
        if k in seen: dup+=1; seen[k]['also_on'].add(r['source']); continue
        r['also_on']=set(); seen[k]=r; out.append(r)
    why['duplicate']=dup
    if verbose:
        cnt=collections.Counter(r['country'] for r in out if r['level']=='Entry/Junior')
        cnt2=collections.Counter(r['country'] for r in out if r['level']=='Not stated')
        print('ENTRY/JUNIOR per country:',dict(sorted(cnt.items(),key=lambda x:-x[1])))
        print('+ NOT STATED per country:',dict(cnt2))
        print('by source:',collections.Counter((r['country'],r['source']) for r in out).most_common(40))
        print('excluded reasons:',why.most_common(15))
    return out,why
if __name__=='__main__': run()
