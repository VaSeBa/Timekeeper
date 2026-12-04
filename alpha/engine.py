import calendar, collections, datetime, io, re, unicodedata, decimal, os, tempfile
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

def text(v):
    return '' if v is None else unicodedata.normalize('NFKC',str(v)).strip()
def ident(v):
    s=text(v).upper().replace(' ',''); return re.sub(r'\.0+$','',s) if re.fullmatch(r'\d+\.0+',s) else s
def name(v): return ' '.join(text(v).upper().replace('Ё','Е').split())
def norm(v):
    s=' '.join(text(v).upper().split())
    if re.fullmatch(r'[+-]?\d+(?:[.,]\d+)?',s): return format(decimal.Decimal(s.replace(',','.')).normalize(),'f')
    return s

def open_book(path,passwords):
    with open(path,'rb') as f:
        if f.read(8).startswith(b'PK'): return load_workbook(path,read_only=True,data_only=True)
    if Path(path).suffix.lower()=='.xls':
        import xlrd
        book=xlrd.open_workbook(str(path),on_demand=True)
        try:
            w=Workbook();w.remove(w.active)
            for sheet in book.sheets():
                ws=w.create_sheet(sheet.name)
                for rn in range(sheet.nrows):
                    row=[]
                    for c in sheet.row(rn):
                        v=c.value
                        if c.ctype in (xlrd.XL_CELL_EMPTY,xlrd.XL_CELL_BLANK):v=None
                        elif c.ctype==xlrd.XL_CELL_DATE:
                            try:v=xlrd.xldate_as_datetime(v,book.datemode)
                            except ValueError:pass
                        elif c.ctype==xlrd.XL_CELL_ERROR:v=xlrd.error_text_from_code.get(v,'#ERROR')
                        row.append(v)
                    ws.append(row)
            return w
        finally:book.release_resources()
    if Path(path).suffix.lower() not in ('.xlsx','.xlsm'): raise ValueError('Поддерживаются XLS, XLSX и XLSM')
    import msoffcrypto
    from msoffcrypto.exceptions import InvalidKeyError
    for p in passwords:
        try:
            with open(path,'rb') as f:
                doc=msoffcrypto.OfficeFile(f); doc.load_key(password=p,verify_password=True)
                buf=io.BytesIO(); doc.decrypt(buf); buf.seek(0)
                return load_workbook(buf,read_only=True,data_only=True)
        except InvalidKeyError: continue
    raise ValueError('Не подошёл ни один пароль или формат не поддержан')

def detect(ws,known_ids=None):
    rows=list(ws.iter_rows(min_row=1,max_row=min(ws.max_row or 40,40),max_col=min(ws.max_column or 256,256),values_only=True))
    candidates=[]
    for i,row in enumerate(rows):
        days={}; dup=False
        for j,v in enumerate(row):
            s=text(v)
            if isinstance(v,(datetime.date,datetime.datetime)): d=v.day
            elif re.fullmatch(r'\d{1,2}(?:\.0)?',s): d=int(float(s))
            else: continue
            if 1<=d<=31:
                if d in days: dup=True
                days[d]=j
        ds=sorted(days)
        if dup or len(ds)<7 or ds!=list(range(ds[0],ds[-1]+1)) or any(days[b]<=days[a] for a,b in zip(ds,ds[1:])): continue
        ids=[]; names=[]
        for r in rows[max(0,i-3):i+1]:
            for j,v in enumerate(r[:min(days.values())]):
                s=re.sub(r'[^а-яa-z0-9]','',text(v).lower().replace('ё','е'))
                if s in ('таб','табno','табномер','табельныйno','табельный','табельныйномер','тн','id','табельныйном','табном') or s.startswith('табельныйномер'): ids.append(j)
                if s.startswith('фио') or s in ('фамилияимяотчество','фамилия','сотрудник'): names.append(j)
        if len(set(ids))==1 and len(set(names))==1:
            candidates.append((len(ds),i+1,ids[0],names[0],days))
    if candidates:
        _,r,t,n,d=max(candidates,key=lambda x:(x[0],-x[1])); return r,t,n,d
    # Headerless tables: find the longest consecutive calendar block.
    # Use exact full personnel IDs from ZUP, never infer numeric aliases.
    blocks=[]
    for i,row in enumerate(rows):
        for j,v in enumerate(row):
            if text(v) not in ('1','1.0','16','16.0'):continue
            first=int(float(text(v))); dd={}
            for k in range(j,len(row)):
                val=text(row[k])
                if not re.fullmatch(r'\d{1,2}(?:\.0)?',val) or int(float(val))!=first+k-j or first+k-j>31:break
                dd[first+k-j]=k
            if len(dd)>=15:blocks.append((len(dd),i+1,j,dd))
    for _,r,j,dd in sorted(blocks,key=lambda x:(-x[0],x[1])):
        sample=list(ws.iter_rows(min_row=r+1,max_row=min(ws.max_row or r+250,r+250),max_col=j,values_only=True))
        if not sample:continue
        ids=[];names=[]
        for col in range(j):
            vals=[ident(row[col]) for row in sample if text(row[col])]
            exact=sum(v in (known_ids or set()) for v in vals)
            full=sum(bool(re.fullmatch(r'[0-9A-ZА-ЯЁ]{2,12}[-–][0-9]{3,12}',v)) for v in vals)
            fio=sum(bool(re.fullmatch(r'[А-ЯЁа-яё-]+(?:\s+[А-ЯЁа-яё-]+){2,3}',text(row[col]))) for row in sample if text(row[col]))
            if exact>=3 or full>=5:ids.append((exact,full,col))
            if fio>=5:names.append((fio,col))
        if not ids or not names:continue
        ids.sort(reverse=True);names.sort(reverse=True)
        if len(ids)>1 and ids[0][:2]==ids[1][:2]:continue
        if len(names)>1 and names[0][0]==names[1][0]:continue
        t=ids[0][2];n=names[0][1]
        if t!=n:return r,t,n,dd
    return None

def read_rows(ws,mapping,start,end,year,month,issues,source):
    r,t,n,days=mapping; maxcol=max(t,n,*days.values())+1
    for rn,row in enumerate(ws.iter_rows(min_row=r+1,max_col=maxcol,values_only=True),r+1):
        tid=ident(row[t]); fio=text(row[n])
        if not tid and not fio: continue
        if not fio or not tid or not re.search(r'\d',tid):
            if any(text(row[j]) for j in days.values()): issues.append([source,ws.title,rn,'Строка не распознана как сотрудник'])
            continue
        for d,j in days.items():
            if d>calendar.monthrange(year,month)[1] and text(row[j]): issues.append([source,ws.title,rn,'Заполнен несуществующий день '+str(d)])
            if start<=d<=end:
                yield tid,fio,d,norm(row[j]),text(row[j]),f'{get_column_letter(j+1)}{rn}'

def compare(base,inputs,year,month,passwords,output,log=lambda s:None):
    issues=[]; refs=collections.defaultdict(list); facts=collections.defaultdict(list); registry=[]
    for isbase,path,sheet,mapping,a,b in [(True,*base)]+[(False,*x) for x in inputs]:
        log(f'Чтение: {Path(path).name} / {sheet}')
        w=open_book(path,passwords)
        try:
            target=refs if isbase else facts
            count=0
            for tid,fio,d,v,raw,cell in read_rows(w[sheet],mapping,a,b,year,month,issues,Path(path).name):
                target[tid,d].append((fio,v,raw,Path(path).name,sheet,cell)); count+=1
            registry.append([Path(path).name,sheet,a,b,count])
        finally: w.close()
    differences=[]; conflicts=[]; missing=[]
    baseids={k[0] for k in refs}
    for (tid,d),fr in facts.items():
        rr=refs.get((tid,d),[])
        if tid not in baseids:
            missing.append([tid,fr[0][0],d,fr[0][3],fr[0][4],fr[0][5]]); continue
        if not rr or len({name(x[0]) for x in rr+fr})!=1:
            conflicts.append([tid,d,'Нет однозначного соответствия ФИО/дня',str(rr),str(fr)]); continue
        bv={x[1] for x in rr if x[1]}; fv={x[1] for x in fr}
        if len(bv)>1 or len(fv)>1:
            conflicts.append([tid,d,'Противоречивые отметки',str(rr),str(fr)]); continue
        old=next(iter(bv),''); new=next(iter(fv),'')
        if old==new: continue
        cats=sorted({m.group(0) for v in (old,new) if (m:=re.match(r'^[А-ЯA-ZЁ]+',v))}) or ['Часы и пустые']
        differences.append([len(differences)+1,tid,rr[0][0],datetime.date(year,month,d),old,new,', '.join(cats),'; '.join(f'{x[3]} / {x[4]}!{x[5]}' for x in rr),'; '.join(f'{x[3]} / {x[4]}!{x[5]}' for x in fr),'; '.join(x[2] for x in rr),'; '.join(x[2] for x in fr)])
    w=Workbook(); w.remove(w.active)
    def add(title,head,rows):
        s=w.create_sheet(title); s.append(head)
        for row in rows:
            s.append(row)
            for c in s[s.max_row]:
                if c.data_type=='f': c.data_type='s'
        for c in s[1]: c.fill=PatternFill('solid',fgColor='23466D'); c.font=Font(color='FFFFFF',bold=True)
        s.freeze_panes='A2'; s.auto_filter.ref=s.dimensions
        for i,h in enumerate(head,1): s.column_dimensions[get_column_letter(i)].width=min(65,max(15,len(h)+3))
    add('Сводная',['Показатель','Значение'],[['Уникальные расхождения',len(differences)],['Конфликты',len(conflicts)],['Нет номера в ЗУП (дни)',len(missing)],['Замечания импорта',len(issues)],['Статус','ТЕСТОВЫЙ ОТЧЁТ — требуется проверка']])
    head=['ID','Табельный номер','ФИО','Дата','ЗУП','Техник','Категории','Источник ЗУП','Источник техника','Исходное ЗУП','Исходное техника']
    add('Все расхождения',head,differences)
    for cat in sorted({c for r in differences for c in r[6].split(', ')}):
        title=cat[:31]; i=1
        while title.lower() in {s.lower() for s in w.sheetnames}: i+=1; title=cat[:26]+f'_{i}'
        add(title,head,[r for r in differences if cat in r[6].split(', ')])
    add('Конфликты',['ТН','День','Причина','ЗУП','Техники'],conflicts)
    add('Нет в ЗУП',['ТН','ФИО','День','Файл','Лист','Ячейка'],missing)
    add('Ошибки импорта',['Файл','Лист','Строка','Причина'],issues)
    add('Реестр',['Файл','Лист','С','По','Ячеек'],registry)
    out=Path(output).resolve()
    if out in {Path(x[0]).resolve() for x in [base]+inputs}: raise ValueError('Нельзя перезаписывать исходный файл')
    if out.exists(): raise FileExistsError('Выберите новое имя отчёта')
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=out.parent); os.close(fd)
    try:
        w.save(tmp)
        if out.exists(): raise FileExistsError('Отчёт уже существует')
        os.replace(tmp,out)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)
    return len(differences),len(conflicts),len(missing)
