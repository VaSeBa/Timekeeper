import calendar, collections, re, os, tempfile
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from engine import open_book, text, ident, name, norm, detect

COLORS={'hours':'FCE2E2','marks':'F4AAAA','mixed':'E87979','conflict':'B84040','outside':'E5E7EB','missing':'FBE9C4'}

def dep_column(ws,m):
    r,t,n,d=m
    hits=[]
    for row in ws.iter_rows(min_row=max(1,r-3),max_row=r,max_col=min(d.values()),values_only=True):
        for i,v in enumerate(row):
            s=text(v).lower()
            if 'подразделени' in s or s in ('участок','подр.','подразделение'): hits.append(i)
    return hits[0] if len(set(hits))==1 else None

def metadata(ws,m):
    dc=dep_column(ws,m)
    if dc is None:return dc,[]
    r,t,n,d=m
    return dc,sorted({text(row[dc]) for row in ws.iter_rows(min_row=r+1,max_col=max(t,n,dc)+1,values_only=True) if ident(row[t]) and re.search(r'\d',ident(row[t])) and text(row[n]) and text(row[dc])})

def records(ws,m,days,dc,issues,source):
    r,t,n,cols=m
    for rn,row in enumerate(ws.iter_rows(min_row=r+1,max_col=max(t,n,*cols.values(),dc if dc is not None else 0)+1,values_only=True),r+1):
        tid=ident(row[t]); fio=text(row[n])
        if not tid or not fio or not re.search(r'\d',tid):
            if tid or fio: issues.append([source,ws.title,rn,'Не распознана строка сотрудника'])
            continue
        dep=text(row[dc]) if dc is not None else ''
        yield tid,fio,dep,{d:(norm(row[cols[d]]),f'{source} / {ws.title}!{get_column_letter(cols[d]+1)}{rn}') for d in days if d in cols}

def merge(items):
    vals={v for v,src in items if v}
    return (next(iter(vals),'') if len(vals)<=1 else ' / '.join(sorted(vals)),len(vals)>1)

def classify(a,b):
    codes={m.group(0) for v in (a,b) if (m:=re.match(r'^[А-ЯA-ZЁ]+',v))}
    return codes or {'Часы'}

def paint(a,b):
    def num(v):return bool(re.fullmatch(r'[+-]?\d+(?:\.\d+)?',v))
    return 'hours' if num(a) and num(b) else 'mixed' if num(a)!=num(b) else 'marks'

def calculate(base,inputs,year,month,department,passwords,log=lambda s:None):
    last=calendar.monthrange(year,month)[1]; days=list(range(1,last+1))
    path,sheet,m,a,b=base; period=set(range(a,b+1)); issues=[]; registry=[]
    refs=collections.defaultdict(list); facts=collections.defaultdict(list)
    w=open_book(path,passwords)
    try:
        ws=w[sheet]; dc=dep_column(ws,m)
        if dc is None and department:raise ValueError('Не найден столбец подразделения ЗУП')
        for tid,fio,dep,marks in records(ws,m,days,dc,issues,Path(path).name):refs[tid].append((fio,dep,marks))
    finally:w.close()
    registry.append([Path(path).name,sheet,a,b])
    for path,sheet,m,a,b in inputs:
        log('Чтение '+Path(path).name+' / '+sheet)
        w=open_book(path,passwords)
        try:
            for tid,fio,dep,marks in records(w[sheet],m,range(a,b+1),None,issues,Path(path).name):facts[tid].append((fio,dep,marks))
        finally:w.close()
        registry.append([Path(path).name,sheet,a,b])
    rows=[]; missing=[]; unknown=[]; other=[]; conflicts=[]; status=[]
    for tid,rr in refs.items():
        own=[x for x in rr if not department or x[1]==department]
        if not own:continue
        fr=facts.get(tid,[])
        fio=own[0][0]; row={'id':tid,'name':fio,'base':{},'fact':{},'colors':{},'cats':{},'notes':{}}
        expected=False; submitted=False
        for d in days:
            allv=[x[2][d] for x in rr if d in x[2]]
            local=[x[2][d] for x in own if d in x[2]]
            outside=[x[2][d] for x in rr if department and x[1]!=department and d in x[2] and x[2][d][0]]
            old,clash=merge(allv); ownval,ownclash=merge(local)
            row['base'][d]=old
            fv=[x[2][d] for x in fr if d in x[2]]
            new,fclash=merge(fv); row['fact'][d]=new
            if d not in period:row['colors'][d]='outside';continue
            if not ownval and outside:
                row['colors'][d]='outside'
                if any(v for v,s in fv):status.append([tid,fio,d,old,new,'Отметка техника за день другого подразделения'])
                continue
            if ownval:expected=True
            if fv:submitted=True
            if clash or ownclash or fclash or (fv and len({name(x[0]) for x in rr+fr})!=1) or (ownval and outside):
                row['colors'][d]='conflict'; conflicts.append([tid,fio,d,old,new,'Неоднозначные строки, ФИО или подразделение']);continue
            if not fv:
                if ownval:row['colors'][d]='missing'; row['notes'][d]='Нет сведений техника'
                continue
            if not old and new=='УВОЛ':
                status.append([tid,fio,d,old,new,'Проверка кадрового статуса']);continue
            if old!=new:
                row['colors'][d]=paint(old,new);row['cats'][d]=classify(old,new)
                row['notes'][d]='ЗУП: '+(old or 'пусто')+'; техник: '+(new or 'пусто')+'\n'+'; '.join(s for v,s in fv)
        if not fr:missing.append([tid,fio,'Нет сотрудника в выбранной первичке' if expected else 'Нет в первичке; в ЗУП дни периода пустые'])
        rows.append(row)
    for tid,fr in facts.items():
        if tid not in refs:unknown.append([tid,fr[0][0],'Не найден в ЗУП'])
        elif department and not any(x[1]==department for x in refs[tid]):other.append([tid,fr[0][0],'; '.join(sorted({x[1] for x in refs[tid]}))])
    rows.sort(key=lambda x:(x['name'],x['id']))
    return dict(rows=rows,days=days,period=period,department=department or 'Все строки предоставленного ЗУП',year=year,month=month,missing=missing,unknown=unknown,other=other,conflicts=conflicts,status=status,issues=issues,registry=registry,inputs=[base[0]]+[x[0] for x in inputs])

def export(result,output):
    w=Workbook();w.remove(w.active);days=result['days']
    def add(title,head,rows):
        s=w.create_sheet(title);s.append(head)
        for row in rows:
            s.append(row)
            for c in s[s.max_row]:
                if c.data_type=='f':c.data_type='s'
        for c in s[1]:c.fill=PatternFill('solid',fgColor='23466D');c.font=Font(color='FFFFFF',bold=True)
        s.freeze_panes='C2';s.auto_filter.ref=s.dimensions
        for i,h in enumerate(head,1):s.column_dimensions[get_column_letter(i)].width=14 if i==1 else 36 if i==2 else 18
        return s
    def matrix(title,mode='base',category=None):
        rr=[r for r in result['rows'] if category is None or any(category in x for x in r['cats'].values())]
        s=add(title,['Таб. №','ФИО']+days,[[r['id'],r['name']]+[r[mode].get(d,'') for d in days] for r in rr])
        for i,r in enumerate(rr,2):
            for j,d in enumerate(days,3):
                c=s.cell(i,j);c.alignment=Alignment(horizontal='center');s.column_dimensions[c.column_letter].width=5
                k=r['colors'].get(d)
                if k and (category is None or k=='outside' or category in r['cats'].get(d,set())):
                    c.fill=PatternFill('solid',fgColor=COLORS[k])
                    if k=='conflict':c.font=Font(color='FFFFFF')
                    if d in r['notes']:c.comment=Comment(r['notes'][d],'Timekeeper')
        return s
    matrix('Табель');matrix('Первичка','fact')
    for cat in sorted({c for r in result['rows'] for cs in r['cats'].values() for c in cs}):
        title=cat[:31];i=1
        while title.lower() in {s.lower() for s in w.sheetnames}:i+=1;title=cat[:26]+str(i)
        matrix(title,category=cat)
    add('Не подали',['ТН','ФИО','Причина'],result['missing'])
    add('Нет в ЗУП',['ТН','ФИО','Причина'],result['unknown'])
    if result['other']:add('Другое подразделение',['ТН','ФИО','Подразделение'],result['other'])
    for title,k in [('Конфликты','conflicts'),('Кадровый статус','status')]:add(title,['ТН','ФИО','День','ЗУП','Техник','Причина'],result[k])
    add('Ошибки импорта',['Файл','Лист','Строка','Причина'],result['issues'])
    add('Реестр',['Файл','Лист','С','По'],result['registry'])
    add('Сводная',['Показатель','Значение'],[['Подразделение',result['department']],['Период',f"{min(result['period'])}–{max(result['period'])}.{result['month']:02d}.{result['year']}"],['Расхождения',sum(len(r['cats']) for r in result['rows'])],['Не подали',len(result['missing'])],['Конфликты',len(result['conflicts'])],['Статус','Тестовый отчёт']]+[[k,v] for k,v in COLORS.items()])
    out=Path(output).resolve()
    if out in {Path(p).resolve() for p in result['inputs']} or out.exists():raise ValueError('Выберите новое имя отчёта')
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=out.parent);os.close(fd)
    try:
        w.save(tmp)
        if out.exists():raise FileExistsError('Отчёт уже существует')
        os.replace(tmp,out)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
