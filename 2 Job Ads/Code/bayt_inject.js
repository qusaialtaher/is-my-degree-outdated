window.__jobs={}; window.__log=[]; window.__progress={};
window.SENIOR=/\b(senior|sr\.?|lead|leader|manager|head|principal|architect|director|chief|vp|vice president|expert|staff engineer|supervisor|team lead)\b/i;
window.QUERIES=["software-engineer","software-developer","web-developer","mobile-developer","qa-engineer","data-analyst","business-intelligence","data-engineer","data-scientist","machine-learning-engineer","ai-engineer","cyber-security","information-security","network-engineer","cloud-engineer","devops-engineer","system-administrator","embedded-software-engineer","hardware-engineer","electronics-engineer","it-support","help-desk","graduate-trainee","fresh-graduate-engineer"];
window.sleep=ms=>new Promise(r=>setTimeout(r,ms));
window.txt=function(h){const d=new DOMParser().parseFromString('<div>'+(h||'')+'</div>','text/html');d.querySelectorAll('br,li,p,div').forEach(e=>e.append('\n'));return d.body.innerText.replace(/\n{3,}/g,'\n\n').trim();};
window.__download=function(name,data){const blob=new Blob([JSON.stringify(data)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.addEventListener('click',e=>e.stopImmediatePropagation());document.body.appendChild(a);a.dispatchEvent(new MouseEvent('click',{bubbles:false}));return blob.size;};
window.listing=async function(c,q,mp){const f=[];for(let p=1;p<=mp;p++){const u=`/en/${c}/jobs/${q}-jobs/`+(p>1?`?page=${p}`:'');let h;try{h=await (await fetch(u)).text();}catch(e){__log.push(['ERR',u]);break;}
 const d=new DOMParser().parseFromString(h,'text/html');const cards=[...d.querySelectorAll('li[data-js-job]')];if(!cards.length)break;
 for(const cd of cards){const a=[...cd.querySelectorAll('a')].find(a=>/-\d{6,}\/?$/.test(a.href));if(!a)continue;f.push({url:a.href.split('?')[0],title:(cd.querySelector('h2')||a).innerText.trim(),card:cd.innerText.replace(/\s+/g,' ').slice(0,400)});}
 const m=h.match(/([\d,]+)\s+jobs? found/i);if(m&&p*30>=parseInt(m[1].replace(',','')))break;await sleep(700);}return f;};
window.detail=async function(it,c,q){const id=(it.url.match(/-(\d{6,})\/?$/)||[])[1];if(__jobs[id]){__jobs[id].queries.push(q);return 'dup';}
 let h;try{h=await (await fetch(it.url)).text();}catch(e){__log.push(['ERRD',it.url]);return 'err';}
 const d=new DOMParser().parseFromString(h,'text/html');const t=[...d.querySelectorAll('script[type="application/ld+json"]')].map(s=>s.textContent).find(t=>t.includes('JobPosting'));if(!t)return 'nold';
 let ld;try{ld=JSON.parse(t);}catch(e){return 'bad';}const loc=ld.jobLocation&&(ld.jobLocation.address||(ld.jobLocation[0]||{}).address)||{};
 __jobs[id]={source:'Bayt',id,url:it.url,country_page:c,queries:[q],title:ld.title,company:(ld.hiringOrganization||{}).name||'',city:loc.addressLocality||'',country_iso:loc.addressCountry||'',
  date_posted:ld.datePosted||'',valid_through:ld.validThrough||'',employment_type:[].concat(ld.employmentType||[]).join(','),card:it.card,description:txt(ld.description),collected_at:new Date().toISOString()};return 'ok';};
window.collectBayt=async function(c,mp){const s={listed:0,senior_skipped:0,ok:0,dup:0,other:0};for(const q of QUERIES){window.__progress.q=c+'/'+q;const items=await listing(c,q,mp);s.listed+=items.length;
 for(const it of items){if(SENIOR.test(it.title)){s.senior_skipped++;continue;}const r=await detail(it,c,q);s[r in s?r:'other']++;await sleep(500);}}return s;};
window.__runBayt=async function(list,mp){for(const c of list){window.__progress.current=c;const before=new Set(Object.keys(__jobs));
 try{window.__progress[c]=await collectBayt(c,mp);}catch(e){window.__progress[c]='ERR '+e;}
 const mine=Object.values(__jobs).filter(j=>!before.has(j.id));__download(`jobs_bayt_${c}.json`,mine);window.__progress[c+'_saved']=mine.length;}window.__progress.current='ALL DONE';};
