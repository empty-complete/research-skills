"""Инструменты авторесерча. Папка обзора: library/<key>.json, pdf/<key>.pdf, briefs/<key>.md, library.ris.
  search DIR "запрос" [--n 25]     OpenAlex -> DIR/candidates.jsonl
  snow DIR DOI [--n 50]            список литературы и цитирующие работы -> candidates.jsonl
  seen DIR ["кристалл"]            отмечает в candidates.jsonl уже просмотренное (карточки прошлых обзоров и amemo), печатает только новое
  verify DIR                       сверка каждой записи library/ с Crossref по DOI
  mark DIR                         выделяет цитаты в копии PDF (marked/), пишет, каких цитат в PDF нет
  ris DIR                          marked/library.ris: метаданные, бриф в заметке, ссылка на PDF с выделениями
  zotero DIR "коллекция"           записи, краткий бриф одной заметкой и PDF с выделениями сразу в открытый Zotero; коллекция уже должна быть
  digest LITERATURE                брифы всех обзоров проекта одним файлом LITERATURE/БРИФЫ.md; ошибка, если у прочитанной работы нет поля short
Ключ OpenAlex берётся из переменной OPENALEX_API_KEY, если она есть. Адрес почты никуда не передаётся.
seen читает amemo на этом компьютере: AMEMO_URL, по умолчанию http://127.0.0.1:8767; кристалл – аргумент или AMEMO_CRYSTAL.
"""
import argparse,difflib,json,os,re,sys,time,urllib.error,urllib.parse,urllib.request
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
def get(url):
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(url,headers={'User-Agent':'literature-search/1.0'}),timeout=40) as r: return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code==404: return None
            if e.code not in (429,500,502,503) or i==3: raise
        except urllib.error.URLError:
            if i==3: raise
        time.sleep(2*2**i)
def oa(path,**q):
    if os.environ.get('OPENALEX_API_KEY'): q['api_key']=os.environ['OPENALEX_API_KEY']
    return get('https://api.openalex.org/'+path+('?'+urllib.parse.urlencode(q) if q else ''))
FIELDS='id,doi,title,publication_year,cited_by_count,authorships,primary_location,open_access,language,abstract_inverted_index'
def row(w,via):
    inv=w.get('abstract_inverted_index') or {}; words=sorted((p,t) for t,ps in inv.items() for p in ps)
    src=((w.get('primary_location') or {}).get('source') or {})
    return dict(openalex=w['id'].rsplit('/',1)[-1],doi=(w.get('doi') or '').replace('https://doi.org/','').lower(),title=w.get('title') or '',year=w.get('publication_year'),
        cited=w.get('cited_by_count'),authors=[a['author']['display_name'] for a in w.get('authorships',[])],venue=src.get('display_name'),lang=w.get('language'),
        oa=(w.get('open_access') or {}).get('oa_url'),abstract=' '.join(t for _,t in words),via=[via])
def add(d,rows):
    f=d/'candidates.jsonl'; old=[json.loads(l) for l in f.read_text('utf-8').splitlines()] if f.exists() else []; by={r['openalex']:r for r in old}; new=0
    for r in rows:
        if r['openalex'] in by:
            v=by[r['openalex']]['via']; v+= [x for x in r['via'] if x not in v]
        else: by[r['openalex']]=r; new+=1
    f.write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in by.values()),'utf-8')
    print(f'получено {len(rows)}, новых {new}, всего {len(by)}')
    for r in rows: print(r['year'],r['cited'],r['doi'] or '-',r['title'][:110],sep=' | ')
def search(d,a):
    add(d,[row(w,'поиск: '+a.arg) for w in oa('works',search=a.arg,per_page=min(a.n,100),select=FIELDS)['results']])
def snow(d,a):
    w=oa('works/doi:'+a.arg)
    if not w: sys.exit('OpenAlex не знает DOI '+a.arg)
    refs=[x.rsplit('/',1)[-1] for x in w.get('referenced_works',[])]; R=[]
    for i in range(0,len(refs),50): R+=[row(x,'ссылка из '+a.arg) for x in oa('works',filter='openalex:'+'|'.join(refs[i:i+50]),per_page=50,select=FIELDS)['results']]
    C=[row(x,'цитирует '+a.arg) for x in oa('works',filter='cites:'+w['id'].rsplit('/',1)[-1],sort='cited_by_count:desc',per_page=min(a.n,100),select=FIELDS)['results']]
    print(f'в списке литературы {len(refs)}, цитируют {w["cited_by_count"]}, взято {len(R)}+{len(C)}'); add(d,R+C)
def lib(d):
    for f in sorted((d/'library').glob('*.json')): yield f,json.loads(f.read_text('utf-8'))
norm=lambda s:re.sub(r'\W+',' ',(s or '').lower()).strip()
def seen(d,a):
    """Прошлое = карточки library/ всех обзоров проекта, кроме этого, и записи document кристалла."""
    from concurrent.futures import ThreadPoolExecutor
    D={};T={}
    def known(doi,title,where):
        if doi: D.setdefault(doi.lower(),where)
        if len(norm(title))>15: T.setdefault(norm(title),where)
    for f in d.resolve().parent.glob('**/library/*.json'):
        if d.resolve() not in f.parents: r=json.loads(f.read_text('utf-8')); known(r.get('doi'),r.get('title'),'обзор '+f.stem)
    n=len(D); base=os.environ.get('AMEMO_URL','http://127.0.0.1:8767')+'/api/v1/'; name=a.arg or os.environ.get('AMEMO_CRYSTAL')
    try:
        def am(p):
            with urllib.request.urlopen(base+p,timeout=20) as r: return json.load(r)
        C=[c for c in am('crystals')['crystals'] if not name or c['name'].lower()==name.lower()]
        if not C: sys.exit(f'в amemo нет кристалла «{name}»')
        R=[]
        for c in C:
            cur=''
            while cur is not None:
                p=am('records?kind=document&limit=200&crystal='+c['id']+(('&cursor='+urllib.parse.quote(cur)) if cur else '')); R+=p['items']; cur=p.get('next_cursor')
        with ThreadPoolExecutor(8) as ex: F=list(ex.map(lambda x:am('records/'+x['ref'])['payload'],R))
        for p in F:
            lab=' '.join(p['label'].values())
            for x in p.get('codes',[]): 
                if x.startswith('10.'): known(x,'','amemo: '+lab)
            known('',lab.split('. ',1)[-1],'amemo: '+lab)
        print(f'amemo: работ {len(R)}')
    except urllib.error.URLError as e: print('ВНИМАНИЕ: amemo недоступна, сверка только с карточками:',e)
    f=d/'candidates.jsonl'; rows=[json.loads(l) for l in f.read_text('utf-8').splitlines()]; new=[]
    for r in rows:
        t=norm(r['title']); r['seen']=D.get(r['doi']) or T.get(t) or next((w for k,w in T.items() if len(k)>35 and t.startswith(k)),None)
        if not r['seen']: new.append(r)
    f.write_text(''.join(json.dumps(r,ensure_ascii=False)+'\n' for r in rows),'utf-8')
    print(f'найдено {len(rows)}, уже просмотрено {len(rows)-len(new)}, новых {len(new)}')
    for r in new: print(r['year'],r['cited'],r['doi'] or '-',r['title'][:110],sep=' | ')
def verify(d,a):
    bad=0
    for f,r in lib(d):
        if not r.get('doi'): st='нет DOI: проверить вручную по странице издателя'
        else:
            m=get('https://api.crossref.org/works/'+urllib.parse.quote(r['doi'])); m=m and m['message']
            if not m: st='ОШИБКА: DOI нет в Crossref'
            else:
                e=[]; t=(m.get('title') or [''])[0]; yrs={m[k]['date-parts'][0][0] for k in ('issued','published-print','published-online') if m.get(k) and m[k]['date-parts'][0][0]}
                if difflib.SequenceMatcher(None,norm(t),norm(r['title'])).ratio()<0.85: e.append('название: '+t)
                if r.get('year') not in yrs: e.append(f'год: {sorted(yrs)}')
                fam=norm((m.get('author') or [{}])[0].get('family'))
                if fam and r.get('authors') and fam not in norm(r['authors'][0]): e.append('первый автор: '+fam)
                st='ОШИБКА: '+'; '.join(e) if e else 'сверено с Crossref'
        r['verified']=st; f.write_text(json.dumps(r,ensure_ascii=False,indent=1),'utf-8'); bad+=not st.startswith('сверено'); print(f.stem,st,sep=': ')
    print('требуют внимания:',bad)
def by_words(pg,text):
    """Запасной поиск: слитные буквы (ﬁ, ﬂ), переносы и колонки, на которых search_for ошибается."""
    import unicodedata
    n=lambda t:re.sub(r'\W','',unicodedata.normalize('NFKC',t).lower()); W=[(n(w[4]),w[:4]) for w in pg.get_text('words')]; W=[w for w in W if w[0]]; goal=n(text)
    for i in range(len(W)):
        s='';j=i
        while j<len(W) and goal.startswith(s+W[j][0]):
            s+=W[j][0]; j+=1
            if s==goal: return [r for _,r in W[i:j]]
    return None
def mark(d,a):
    import pymupdf
    (d/'marked').mkdir(exist_ok=True); miss=0
    for f,r in lib(d):
        p=d/'pdf'/(f.stem+'.pdf')
        if not p.exists(): print(f.stem,'PDF нет',sep=': '); continue
        doc=pymupdf.open(p)
        for q in r.get('quotes',[]):
            hit=None; pages=[q['page']-1] if q.get('page') and 0<q['page']<=len(doc) else []
            for i in pages+[i for i in range(len(doc)) if i not in pages]:
                pg=doc[i]; z=pg.search_for(q['text'],quads=True,flags=pymupdf.TEXT_DEHYPHENATE|pymupdf.TEXT_PRESERVE_WHITESPACE|pymupdf.TEXT_PRESERVE_LIGATURES)
                z=z or by_words(pg,q['text'])
                if z: hit=i; an=pg.add_highlight_annot(z); an.set_info(title='autoresearch',content=q.get('why','')); an.update(); break
            q['found_page']=None if hit is None else hit+1
            if hit is None: miss+=1; print(f'{f.stem}: ЦИТАТЫ НЕТ В PDF: {q["text"][:90]}')
        doc.save(d/'marked'/p.name); f.write_text(json.dumps(r,ensure_ascii=False,indent=1),'utf-8')
    print('не найдено цитат:',miss)
def ris(d,a):
    (d/'marked').mkdir(exist_ok=True); out=[]; one=lambda s:re.sub(r'\s+',' ',str(s)).strip()
    for f,r in lib(d):
        L=[('TY',r.get('type','JOUR'))]+[('AU',x) for x in r.get('authors',[])]+[('TI',r['title']),('PY',r.get('year')),('T2',r.get('venue')),('VL',r.get('volume')),('IS',r.get('issue')),('SP',r.get('first_page')),('EP',r.get('last_page')),('DO',r.get('doi')),('UR',r.get('url')),('AB',r.get('abstract'))]
        L+=[('KW',k) for k in r.get('tags',[])]; b=d/'briefs'/(f.stem+'.md')
        if b.exists(): L.append(('N1','<br/>'.join(one(x) for x in b.read_text('utf-8').splitlines() if x.strip())))
        for q in r.get('quotes',[]):
            if 'found_page' in q and q['found_page'] is None: continue   # цитаты нет в PDF: в Zotero не отдаём
            L.append(('N1',f'с. {q.get("found_page") or q.get("page") or "?"}: «{one(q["text"])}» – {one(q.get("why",""))}'))
        if (d/'marked'/(f.stem+'.pdf')).exists(): L.append(('L1',f.stem+'.pdf'))
        out.append('\r\n'.join(f'{k}  - {one(v)}' for k,v in L if v not in (None,''))+'\r\nER  - \r\n')
    (d/'marked'/'library.ris').write_text('\r\n'.join(out),'utf-8',newline=''); print('записей',len(out),'->',d/'marked'/'library.ris')
SHORT=(('did','Что сделали'),('how','Как'),('result','Результат'),('use','Нам полезно'))
def digest(d,a):
    """Папки обзоров внутри d: сводная all/library, если она есть, иначе library. Одна работа попадает в файл один раз."""
    R={}; miss=[]
    for o in sorted(x for x in d.iterdir() if x.is_dir()):
        base=o/'all' if (o/'all'/'library').is_dir() else o
        for f,r in lib(base):
            if not all((r.get('short') or {}).get(k) for k,_ in SHORT): miss.append(f'{o.name}/{f.stem}'); continue
            R[(r.get('doi') or '').lower() or norm(r['title'])]=(base,f.stem,r)
    if miss: sys.exit('нет краткого брифа (поле short): '+', '.join(miss))
    G={}
    for v in R.values(): G.setdefault(v[2]['short'].get('group','Без раздела'),[]).append(v)
    rel=lambda p:'<'+p.relative_to(d).as_posix()+'>'; q=lambda s:s.rstrip('. ')
    out=['# Брифы прочитанных статей','',f'Работ: {len(R)}. В каждом разделе сначала самые близкие. Файл собирает `lit.py digest`, правки вносить в поле `short` карточки.','']
    out+=[f'- {g}: {len(v)}' for g,v in sorted(G.items())]+['']
    for g,v in sorted(G.items()):
        out+=['## '+g,'']
        for base,k,r in sorted(v,key=lambda x:(x[2]['short'].get('rank',999),x[1])):
            au=r.get('authors') or ['?']; name=au[0].split(',')[0]+(' и др.' if len(au)>2 else ' и '+au[1].split(',')[0] if len(au)==2 else '')
            url='https://doi.org/'+r['doi'] if r.get('doi') else r.get('url'); L=[f'[источник]({url})'] if url else []
            for p,t in ((base/'marked'/(k+'.pdf'),'PDF'),(base/'briefs'/(k+'.md'),'подробный разбор')):
                if p.exists(): L.append(f'[{t}]({rel(p)})')
            out+=[f'### {name}, {r.get("year")}. {q(r["title"])}','']+[f'- **{t}:** {r["short"][x]}' for x,t in SHORT]
            out+=[f'- **Прочитано:** {(r.get("read") or "не указано").split(" (")[0]}. '+' · '.join(L),'']
    p=d/'БРИФЫ.md'; p.write_text('\n'.join(out),'utf-8'); print('работ',len(R),'->',p)
def zotero(d,a):
    import html,uuid
    def post(p,data,ct='application/json',**h):
        with urllib.request.urlopen(urllib.request.Request('http://127.0.0.1:23119/connector/'+p,data=data,headers={'Content-Type':ct,'X-Zotero-Connector-API-Version':'3',**h}),timeout=120) as r: return r.read().decode('utf-8')
    js=lambda x:json.dumps(x).encode()
    try: T=json.loads(post('getSelectedCollection',b'{}'))['targets']
    except (urllib.error.URLError,ConnectionError): sys.exit('Zotero не запущен')
    t=[x['id'] for x in T if x['name']==a.arg and x['id'].startswith('C')]
    if len(t)!=1: sys.exit(f'коллекций с именем «{a.arg}» найдено {len(t)}, нужна ровно одна')
    kind=dict(JOUR='journalArticle',CONF='conferencePaper',CPAPER='conferencePaper',RPRT='report',THES='thesis',BOOK='book',CHAP='bookSection')
    log=d/'zotero_sent.json'; sent=json.loads(log.read_text('utf-8')) if log.exists() else {}; done=sent.setdefault(a.arg,[])
    for f,r in lib(d):
        if f.stem in done: print(f.stem,'уже отправлен, пропуск'); continue
        N=['Краткий бриф\n'+'\n'.join(f'{t}: {r["short"][k]}' for k,t in SHORT)] if r.get('short') else []   # цитаты уже выделены в PDF, отдельными заметками не дублируем
        C=[dict(lastName=x.split(',',1)[0].strip(),firstName=x.split(',',1)[1].strip(),creatorType='author') if ',' in x else dict(lastName=x,fieldMode=1,creatorType='author') for x in r.get('authors',[])]
        pages='-'.join(str(r[k]) for k in ('first_page','last_page') if r.get(k)); sid=uuid.uuid4().hex
        it=dict(id=f.stem,itemType=kind.get(r.get('type','JOUR'),'journalArticle'),title=r['title'],creators=C,date=str(r.get('year') or ''),publicationTitle=r.get('venue') or '',volume=str(r.get('volume') or ''),issue=str(r.get('issue') or ''),pages=pages,DOI=r.get('doi') or '',url=r.get('url') or '',abstractNote=r.get('abstract') or '',
            tags=[{'tag':x} for x in r.get('tags',[])],notes=[{'note':'<p>'+html.escape(x).replace('\n','<br/>')+'</p>'} for x in N],attachments=[])
        it={k:v for k,v in it.items() if v!=''}
        post('saveItems',js(dict(sessionID=sid,uri=it.get('url') or 'https://doi.org/'+it.get('DOI',''),items=[it]))); post('updateSession',js(dict(sessionID=sid,target=t[0],tags=[])))
        done.append(f.stem); log.write_text(json.dumps(sent,ensure_ascii=False,indent=1),'utf-8')
        pdf=d/'marked'/(f.stem+'.pdf')
        if pdf.exists(): post('saveAttachment?sessionID='+sid,pdf.read_bytes(),'application/pdf',**{'X-Metadata':json.dumps(dict(sessionID=sid,parentItemID=f.stem,title='PDF с выделениями',url=it.get('url','')))})
        print(f.stem,'отправлен','с PDF' if pdf.exists() else 'без PDF',f'заметок {len(N)}')
if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('cmd',choices=['search','snow','seen','verify','mark','ris','zotero','digest']); p.add_argument('dir',type=Path); p.add_argument('arg',nargs='?'); p.add_argument('--n',type=int,default=25)
    a=p.parse_args(); a.dir.mkdir(parents=True,exist_ok=True); globals()[a.cmd](a.dir,a)
