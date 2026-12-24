"""Собирает отчёт ревью: build_report.py ПАПКА [--pdf]
Берёт ПАПКА/issues.json и ПАПКА/work/*.md, пишет 01_Summary_Critical.md, 02_Noncritical.md, 03_Full_Report.md. С --pdf первые два ещё и в PDF.
issues.json: {"paper","version","date","partial":bool,"scope","limits":[..],"tough":[..до 5..],"issues":[{"id","domain","severity","state","confidence","title",
"where","problem","evidence","impact","fix","closed_when","new":bool,"card" (необязательно: короткий текст карточки),"history"}]}
"""
import html,json,re,sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
D=dict(theory='Теория и выводы',method='Метод и алгоритм',experiments='Расчёты, опыт и выводы из них',reproducibility='Воспроизводимость',literature='Литература и новизна',narrative='Структура и логика',notation='Обозначения',editorial='Язык и оформление')
def check(R):
    bad=[]; ids=[i['id'] for i in R['issues']]
    if len(set(ids))!=len(ids): bad.append('номера повторяются')
    if len(R['tough'])>5: bad.append('«Строгий рецензент»: больше пяти пунктов')
    for i in R['issues']:
        e=lambda t:bad.append(f'{i["id"]}: {t}')
        if i['domain'] not in D: e('нет такого направления')
        if i['severity'] not in('critical','noncritical'): e('важность')
        if i['state'] not in('open','unverified','resolved','accepted','dismissed'): e('состояние')
        if i['state']=='open' and i['severity']=='critical' and i['confidence']!='confirmed': e('критическое без прямого доказательства: перевести в unverified')
        if i['confidence']=='uncertain' and i['state']!='unverified': e('uncertain бывает только у unverified')
        for k in('title','where','problem','evidence','impact','fix','closed_when'):
            if not i.get(k): e('пустое поле '+k)
    known=set(ids); bad+=[f'ссылка на неизвестный {x}' for t in R['tough'] for x in re.findall(r'ISSUE-\d+',t) if x not in known]
    if bad: sys.exit('\n'.join(bad))
def mark(i):
    s='критическое' if i['severity']=='critical' else 'некритическое'
    if i['state']=='resolved': return '🟢 Исправлено'
    if i['state']=='unverified': return ('🟠 Новое, ' if i.get('new') else '')+'требует проверки'
    if i['state']!='open': return {'accepted':'оставлено автором','dismissed':'снято'}[i['state']]
    return '🟠 Новое, '+s if i.get('new') else ('🔴 ' if s[0]=='к' else '🟡 ')+s.capitalize()
def card(i,full):
    L=[f'### {i["id"]}. {i["title"]}','',f'**{mark(i)}** · {i["where"]}','']
    if full: L+=[f'**{t}:** {i[k]}\n' for k,t in(('problem','Что не так'),('evidence','Доказательство'),('impact','Последствие'),('fix','Что сделать'),('closed_when','Когда закрыто'),('history','История')) if i.get(k)]
    else: L+=[i.get('card') or f'{i["problem"]} {i["impact"]}','',f'**Что сделать:** {i["fix"]}','',f'Доказательство: `03_Full_Report.md`, {i["id"]}','']
    return L
def head(R,title): return [f'# {title}','',f'{R["paper"]}. Версия: {R["version"]}. {R["date"]}.'+(' **Частичная проверка.**' if R.get('partial') else ''),'',R['scope'],'']
def summary(R):
    I=R['issues']; L=['| Направление | Открыто | Критических | Вопросов | Исправлено |','|---|---|---|---|---|']; T=[0]*4
    for d,n in D.items():
        X=[i for i in I if i['domain']==d]; r=[sum(i['state']=='open' for i in X),sum(i['state']=='open' and i['severity']=='critical' for i in X),sum(i['state']=='unverified' for i in X),sum(i['state']=='resolved' for i in X)]
        T=[a+b for a,b in zip(T,r)]; L.append(f'| {n} | '+' | '.join(map(str,r))+' |')
    L+=['| **Всего** | '+' | '.join(f'**{x}**' for x in T)+' |','','Критические входят в открытые. Вопросы – подозрения без доказательства, ошибками не считаются.','','## Строгий рецензент','']
    L+=[f'{n}. {t}' for n,t in enumerate(R['tough'],1)] or ['Сильных доводов для отказа не найдено.']
    return L+['','## Чего не проверили','']+[f'- {x}' for x in R['limits']]+['']
def by(R,f,full,none):
    L=[]
    for d,n in D.items():
        X=[i for i in R['issues'] if i['domain']==d and f(i)]
        if X: L+=[f'## {n}','']+[x for i in X for x in card(i,full)]
    return L or [none,'']
def pdf(md,out):
    import pymupdf
    inl=lambda s:re.sub(r'`(.+?)`',r'<i>\1</i>',re.sub(r'\*\*(.+?)\*\*',r'<b>\1</b>',html.escape(s,quote=False)))
    H=[];L=md.splitlines();k=0
    for a,b in(('🔴',''),('🟡',''),('🟢',''),('🟠','')): L=[x.replace(a+' ',b) for x in L]
    while k<len(L):
        s=L[k]
        if s.startswith('|'):
            T=[]
            while k<len(L) and L[k].startswith('|'): T.append([c.strip() for c in L[k].strip('|').split('|')]); k+=1
            H.append('<table>'+''.join('<tr>'+''.join(f'<td>{"<b>"*(n==0)}{inl(c)}{"</b>"*(n==0)}</td>' for c in r)+'</tr>' for n,r in enumerate(T) if not set(''.join(r))<=set('-'))+'</table>'); continue
        m=re.match(r'(#+) (.*)',s); o=re.match(r'(\d+\.|-) (.*)',s)
        if m: H.append(f'<h{len(m[1])}>{inl(m[2])}</h{len(m[1])}>')
        elif o: H.append(f'<p class="li">{"•" if o[1]=="-" else o[1]} {inl(o[2])}</p>')
        elif s.strip(): H.append(f'<p>{inl(s)}</p>')
        k+=1
    css='body{font-family:sans-serif;font-size:10pt;line-height:1.35} h1{font-size:17pt} h2{font-size:13pt;margin-top:12pt} h3{font-size:11pt;margin-top:10pt;margin-bottom:2pt} p{margin:3pt 0} .li{margin-left:12pt} td{padding:2pt 8pt 2pt 0}'
    st=pymupdf.Story(html=''.join(H),user_css=css); w=pymupdf.DocumentWriter(str(out)); box=pymupdf.paper_rect('a4'); more=1
    while more: dev=w.begin_page(box); more,_=st.place(box+(50,50,-50,-50)); st.draw(dev); w.end_page()
    w.close()
def main(d,want_pdf):
    R=json.loads((d/'issues.json').read_text('utf-8')); check(R); op=lambda s:(lambda i:i['state']=='open' and i['severity']==s)
    a=head(R,'Сводка и критические замечания')+summary(R)+['# Критические замечания','']+by(R,op('critical'),False,'Критических замечаний в проверенном объёме нет.')
    b=head(R,'Некритические замечания')+by(R,op('noncritical'),False,'Некритических замечаний в проверенном объёме нет.')
    c=head(R,'Полный отчёт')+summary(R)+['# Открытые замечания','']+by(R,lambda i:i['state']=='open',True,'Нет.')+['# Вопросы, требующие проверки','']+by(R,lambda i:i['state']=='unverified',True,'Нет.')+['# Закрытые и снятые','']+by(R,lambda i:i['state'] in('resolved','accepted','dismissed'),True,'Нет.')+['# Подробные проверки','']
    for f in sorted((d/'work').glob('*.md')): c+=[f'## {f.stem}','',re.sub(r'^(#+) ',r'##\1 ',f.read_text('utf-8'),flags=re.M),'']
    for n,x in(('01_Summary_Critical',a),('02_Noncritical',b),('03_Full_Report',c)): (d/(n+'.md')).write_text('\n'.join(x),'utf-8')
    if want_pdf:
      for n,x in(('01_Summary_Critical',a),('02_Noncritical',b)): pdf('\n'.join(x),d/(n+'.pdf'))
    print('замечаний',len(R['issues']),'->',d)
if __name__=='__main__': A=sys.argv[1:]; main(Path(next(x for x in A if x!='--pdf')),'--pdf' in A)
