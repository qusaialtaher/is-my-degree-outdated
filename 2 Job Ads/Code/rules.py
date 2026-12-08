import re
COUNTRIES={"JO":"Jordan","LB":"Lebanon","IQ":"Iraq","OM":"Oman","TN":"Tunisia","TR":"Turkey","EG":"Egypt","QA":"Qatar","SA":"Saudi Arabia","AE":"UAE"}
NAME2={"jordan":"Jordan","lebanon":"Lebanon","iraq":"Iraq","oman":"Oman","tunisia":"Tunisia","turkey":"Turkey","türkiye":"Turkey","turkiye":"Turkey","egypt":"Egypt","qatar":"Qatar",
 "saudi arabia":"Saudi Arabia","ksa":"Saudi Arabia","uae":"UAE","united arab emirates":"UAE"}
THIN={"Jordan","Lebanon","Iraq","Oman"}
# ---------- seniority
SENIOR_T=re.compile(r"\b(senior|snr|sr\.?|lead|leader|manager|head|principal|architect|director|chief|vp|vice president|expert|staff engineer|supervisor|team lead|tech lead|consultant|kıdemli|müdür|yönetici|responsable|directeur|chef|confirm[ée]e?|exp[ée]riment[ée]e?|mid[- ]level|intermediate)\b|مدير|رئيس|كبير|أول\b",re.I)
JUNIOR_T=re.compile(r"\b(junior|jr\.?|graduate|grad|trainee|entry[- ]level|fresh|fresher|associate|assistant|apprentice|débutant|junior|jeune diplômé|yeni mezun|uzman yardımcısı|yeni başlayan|management trainee)\b|حديث|متدرب|خريج",re.I)
INTERN_T=re.compile(r"\b(interns?|internships?|stage|stagiaire|stajyer\w*|staj|pfe|summer)\b|تدريب صيفي",re.I)
FRESH_D=re.compile(r"fresh graduates?|recent graduates?|no (prior )?experience (is )?required|0\s*[-–to]+\s*[12]\s*(years|yrs)|entry[- ]level|jeunes? diplômés?|débutants? accept|yeni mezun|deneyimsiz|حديثي? التخرج|بدون خبرة",re.I)
YRS=re.compile(r"(?<![\d.])(\d{1,2})\s*(?:\+|plus)?\s*(?:(?:-|–|to|à|ila|ile|إلى|الى)\s*(\d{1,2}))?\s*\+?\s*(?:years?|yrs?|ans|années?|yıl|sene|سنوات|سنة|سنين|أعوام)",re.I)
EXPWORD=re.compile(r"experi|expéri|deneyim|tecrübe|خبرة",re.I)
def years_required(text):
    """minimum years of experience mentioned near an experience word; None if none"""
    best=None
    for m in YRS.finditer(text):
        a=int(m.group(1))
        if a>25: continue
        ctx=text[max(0,m.start()-120):m.end()+120]
        if not EXPWORD.search(ctx): continue
        best=a if best is None else min(best,a)
    # arabic-digit-free "at least two years"
    for w,v in [("two years",2),("three years",3),("five years",5),("deux ans",2),("trois ans",3),("iki yıl",2),("üç yıl",3),("سنتين",2),("ثلاث سنوات",3)]:
        i=text.lower().find(w)
        if i>=0 and EXPWORD.search(text[max(0,i-100):i+100]): best=v if best is None else min(best,v)
    return best
def seniority(title,desc,site_sen="",site_min=None):
    t=title or ""
    if INTERN_T.search(t) and not re.search(r"graduate|trainee|program",t,re.I): return ("Excluded","Student internship")
    if site_sen=="Internship": return ("Excluded","Student internship")
    if SENIOR_T.search(t) and not JUNIOR_T.search(t): return ("Excluded","Senior title")
    y=years_required(desc or "")
    if site_min is not None:
        if site_min>=3: return ("Excluded",f"Site field asks {site_min}+ years")
        if y is not None and y>=3: return ("Excluded",f"Site field says {site_min} yrs but text asks {y}+ years")
        return ("Entry/Junior",f"Site experience field: min {site_min} yrs"+(f"; text asks {y} yrs" if y is not None else ""))
    if site_sen in ("Student/Fresh graduate","Junior Professional"):
        if y is not None and y>=3: return ("Excluded",f"Site says {site_sen} but asks {y}+ years")
        return ("Entry/Junior",f"Site label: {site_sen}"+(f"; asks {y} yrs" if y is not None else ""))
    if JUNIOR_T.search(t):
        if y is not None and y>=3: return ("Excluded",f"Junior title but asks {y}+ years")
        return ("Entry/Junior","Junior/graduate title"+(f"; asks {y} yrs" if y is not None else ""))
    if y is not None:
        return ("Entry/Junior",f"Asks {y} years") if y<=2 else ("Excluded",f"Asks {y}+ years")
    if FRESH_D.search(desc or ""): return ("Entry/Junior","Description welcomes fresh graduates")
    return ("Not stated","No experience level stated, no senior signal")
# ---------- roles
ROLES=[
("Data / ML / AI engineer", r"data engineer|data scien|machine learning|\bml\b|mlops|\bai\b|artificial intelligence|deep learning|computer vision|\bnlp\b|\bllm|gen(erative)? ?ai|ai engineer|data platform|big data|intelligence artificielle|\bia\b|yapay zeka|makine öğren|ذكاء اصطناعي|علم البيانات|مهندس بيانات"),
("Data analyst / BI", r"data analy|business intelligence|\bbi\b|power bi|reporting analyst|analytics|insights analyst|analyste (de )?donn|veri analist|محلل بيانات|تحليل البيانات"),
("Cybersecurity", r"cyber|information security|it security|network security|application security|cloud security|product security|security (analyst|engineer|operations|architect|specialist|consultant|researcher|tester)|\bsoc\b|penetration|pentest|infosec|\bgrc\b|sécurité (informatique|des systèmes|réseau)|siber|bilgi güvenliği|güvenlik (uzman|analist|mühendis)|الأمن السيبراني|أمن المعلومات"),
("Embedded / hardware", r"embedded|firmware|hardware|electronic|fpga|\bpcb\b|\biot\b|\bplc\b|scada|automation engineer|embarqu|électroni|electroni|gömülü|elektronik|donanım|إلكترون|مدمج"),
("Network / cloud / DevOps", r"network|cloud|devops|\bsre\b|site reliability|system(s)? admin|sysadmin|infrastructure|linux|platform engineer|noc\b|réseau|système|ağ |sistem|شبكات|بنية تحتية|telecom"),
("IT support", r"\bit services|\bit support|help ?desk|service desk|technical support|desktop support|system support|application support|\bit technician|\bit officer|\bit specialist|\bit administrator|\bit coordinator|\bit engineer|\bit executive|\bit analyst|support engineer|technicien (informatique|réseau|support|helpdesk|it)|maintenance informatique|en informatique|support technique|support informatique|informaticien|bilgi işlem|bilgi teknoloji|teknik destek|yardım masası|\bbt (uzman|destek|sorumlu)|دعم فني|تقنية المعلومات"),
("Software developer", r"(?<!business )(?<!people )(?<!learning )(?<!& )developer|software|programm(?!es?\b)|full[- ]?stack|front[- ]?end|back[- ]?end|web (developer|engineer|programmer|application)|mobile (app|application|developer|engineer|software)|android|\bios\b|flutter|react|angular|\.net|java|python|php|odoo|\bqa\b|quality assurance|tester|test engineer|testing|automation test|sdet|développeur|developpeur|logiciel|yazılım|geliştirici|مطور|مبرمج|برمجيات"),
]
ROLES=[(n,re.compile(p,re.I)) for n,p in ROLES]
NONTECH=re.compile(r"commercial|comptab|recrut|factur|chantier|nutrition|technicien(ne)? qualit|agent(e)? m[ée]thodes|postdoc|fellow|content (developer|creator|writer)|cnc|lathe|machinist|esim|customer (service|care)|call cent|t[ée]l[ée]conseill|t[ée]l[ée]vend|business development|\bbdr\b|supply chain|butler|telephone|car wash|marketer|artist|attendant|guard|loss prevention|people (and|&) development|learning (and|&) development|talent (acquisition|development)|real estate|recruit|contributor|code owners|founder|product owner|product manager|content auditor|graphic|designer(?!.*(software|hardware|chip|circuit))|solar|cctv|automotive|instructor|curriculum|lecturer|professor|tutor|trainer|data entry|qa ?/ ?qc|qa qc|quality control|civil|mechanical|biomedical|hvac|construction|sales|marketing|accountant|nurse|teacher|receptionist|cad design|architect(ural)? design|teaching assistant|food safety|supplier quality|oversight|technical data representative|security risk management|bakım ve onarım",re.I)
def main_title(t):
    t=t or ""
    return re.split(r"\s+[–—|]\s+|\s+-\s+(?=[A-ZÀ-Ý])|\((?:H/F|F/H|M/F|F/M)\)",t)[0].strip() or t
def role(title,desc=""):
    title=main_title(title)
    if NONTECH.search(title or ""): return None
    for n,rx in ROLES:
        if rx.search(title or ""): return n
    return None
# ---------- skills: (category, tool label, regex)
SK=[
("AI","Generative AI / LLMs",r"generative ai|gen ?ai|\bllms?\b|large language model|chatgpt|gpt-?\d|prompt engineering|\brag\b|langchain|openai|copilot|ia générative|üretken yapay"),
("AI","AI (general)",r"artificial intelligence|(?-i:\bAI\b|\bIA\b)|ai[- ](powered|driven|tools|agents?|models?|solutions?|based|native|first|forward)|intelligence artificielle|yapay zeka|الذكاء الاصطناعي|computer vision|\bnlp\b|natural language"),
("Machine Learning","Machine learning",r"machine learning|deep learning|neural network|tensorflow|pytorch|scikit|keras|(?-i:\bML\b)|mlops|apprentissage automatique|makine öğren|تعلم الآلة"),
("Data & Analytics","Data analysis / BI",r"data analy|analytics|business intelligence|\bbi\b|dashboard|reporting tools|data visuali|veri analiz|تحليل البيانات|analyse de données"),
("Data & Analytics","Power BI",r"power ?bi"),("Data & Analytics","Tableau",r"tableau"),
("Data & Analytics","Big data / ETL",r"big data|spark|hadoop|\betl\b|data pipeline|data warehouse|databricks|snowflake|airflow|kafka"),
("Data & Analytics","Excel",r"\bexcel\b"),
("Databases","SQL / databases",r"\bsql\b|mysql|postgres|oracle|sql server|mongodb|nosql|database|base de données|veritaban|قواعد البيانات"),
("Cloud","Cloud (AWS/Azure/GCP)",r"\baws\b|amazon web services|azure|\bgcp\b|google cloud|cloud"),
("Cloud","Docker / Kubernetes",r"docker|kubernetes|\bk8s\b|container|openshift"),
("Cybersecurity","Cybersecurity",r"cyber|information security|network security|application security|security (analyst|engineer|operations|specialist|officer|testing|audit)|infosec|firewall|siem|\bsoc\b|penetration|pentest|vulnerab|iso ?27001|owasp|\biam\b|sécurité (informatique|des systèmes|réseau)|siber|bilgi güvenliği|الأمن السيبراني|أمن المعلومات"),
("IoT","IoT",r"\biot\b|internet of things|internet des objets|nesnelerin interneti"),
("Robotics","Robotics",r"robot"),
("Web & Mobile","Web (front/back-end)",r"\bweb\b|html|css|javascript|typescript|react|angular|vue\.?js|node\.?js|php|laravel|django|asp\.net|rest api|\bapi\b"),
("Web & Mobile","Mobile apps",r"mobile app|android|\bios\b|flutter|kotlin|swift|react native"),
("Software Engineering","Git / version control",r"\bgit\b|github|gitlab|version control|bitbucket|gestion de versions?|versiyon kontrol"),
("Software Engineering","Agile / Scrum",r"agile|scrum|kanban|jira|çevik"),
("Software Engineering","Testing / QA",r"testing|\bqa\b|quality assurance|unit test|selenium|test automation|cypress|jest\b|tests? (unitaires?|fonctionnels?|automatis[ée]s?|d.int[ée]gration)|recette|birim test|test otomasyon|yazılım test"),
("Software Engineering","CI/CD / DevOps",r"ci/cd|devops|jenkins|ci ?pipeline|deployment pipeline|terraform|ansible|github actions|gitlab ci"),
("Software Engineering","OOP / design",r"object[- ]oriented|\boop\b|design pattern|solid principles|system design|microservice|orient[ée]e? objet|\bpoo\b|nesne yönelimli|conception (logicielle|uml)|\buml\b"),
("Networking","Networking",r"network|tcp/ip|routing|switching|\bccna\b|\bccnp\b|cisco|\blan\b|\bwan\b|vpn|réseau|شبكات|\bağ\b"),
("Hardware & Embedded","Embedded / hardware",r"embedded|firmware|microcontroller|fpga|vhdl|verilog|\bpcb\b|hardware (design|engineer|development|description)|electronic (design|circuit|engineer|system)|circuit design|arduino|raspberry pi|\bstm32|\bplc\b|scada|rtos|embarqu|gömülü|gömülü sistem"),
("Systems (OS / Parallel)","Linux / OS",r"linux|unix|windows server|operating system|bash|shell script|active directory|vmware|virtuali"),
("Programming","Python",r"python"),("Programming","Java",r"\bjava\b(?!script)"),("Programming","C# / .NET",r"c#|\.net|dotnet"),
("Programming","C / C++",r"c\+\+|\bc/c\+\+|\bembedded c\b|\bc language\b|programming in c\b"),
("Programming","JavaScript / TypeScript",r"javascript|typescript|\bjs\b|node\.?js"),
("Programming","Other languages",r"\bgolang\b|\bgo\b(?= language)|\brust\b|\bscala\b|\bruby\b|\bmatlab\b|\br programming|\brstudio"),
("Math & Statistics","Statistics / math",r"statistic|mathemat|probabilit|statistique|istatistik|إحصاء"),
("ERP / Business systems","ERP (SAP/Odoo/Oracle)",r"\bsap\b|odoo|\berp\b|dynamics 365|oracle ebs|salesforce|\bcrm\b"),
("Projects & Professional","Communication / teamwork",r"communication skills|teamwork|team player|interpersonal|problem[- ]solving|compétences en communication|iletişim"),
("Language","English required",r"english|anglais|ingilizce|الإنجليزية|الانجليزية"),
("Language","Arabic required",r"\barabic\b|arabe|arapça|العربية"),
]
SK=[(c,t,re.compile(p,re.I)) for c,t,p in SK]
def skills(text):
    cats=[];tools=[]
    for c,t,rx in SK:
        if rx.search(text):
            tools.append(t)
            if c not in cats: cats.append(c)
    return cats,tools
