import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import calendar, datetime, threading, queue
from pathlib import Path
from engine import open_book, detect, compare

root=tk.Tk(); root.title('Timekeeper 2.0 | Тестовая версия'); root.geometry('1050x720'); root.minsize(750,550)
style=ttk.Style(); style.theme_use('clam'); style.configure('TButton',padding=8); style.configure('Treeview',rowheight=28); style.configure('Title.TLabel',font=('Segoe UI',21,'bold'))
frame=ttk.Frame(root,padding=20); frame.pack(fill='both',expand=True)
ttk.Label(frame,text='Timekeeper 2.0',style='Title.TLabel').pack(anchor='w'); ttk.Label(frame,text='Тестовая сверка табелей ЗУП · оригиналы не изменяются').pack(anchor='w',pady=(0,14))
base_path=tk.StringVar(); files=[]; mapping={}; jobs=queue.Queue(); busy=False
bar=ttk.Frame(frame); bar.pack(fill='x'); year=tk.IntVar(value=datetime.date.today().year); month=tk.IntVar(value=datetime.date.today().month)
ttk.Label(bar,text='Год').pack(side='left'); ttk.Spinbox(bar,from_=2000,to=2100,textvariable=year,width=7).pack(side='left',padx=5); ttk.Label(bar,text='Месяц').pack(side='left'); ttk.Spinbox(bar,from_=1,to=12,textvariable=month,width=4).pack(side='left',padx=5)
passwords=[]
def edit_passwords():
    if busy:return
    v=simpledialog.askstring('Пароли Excel','Введите возможные пароли через точку с запятой.\nХранятся только в памяти текущего сеанса.',show='*',parent=root)
    if v is not None: passwords[:]=[x for x in v.split(';') if x]; pw.configure(text=f'Пароли ({len(passwords)})')
pw=ttk.Button(bar,text='Пароли (0)',command=edit_passwords); pw.pack(side='right')
def invalidate():
    tree.delete(*tree.get_children()); mapping.clear()
def pick_base():
    if busy:return
    p=filedialog.askopenfilename(filetypes=[('Excel','*.xlsx *.xlsm')])
    if p: base_path.set(p); invalidate()
def pick_files():
    if busy:return
    for p in filedialog.askopenfilenames(filetypes=[('Excel','*.xlsx *.xlsm')]):
        if p not in files: files.append(p)
    count.configure(text=f'Файлов подразделений: {len(files)}'); invalidate()
def clear():
    if busy:return
    files.clear(); count.configure(text='Файлов подразделений: 0'); invalidate()
line=ttk.Frame(frame); line.pack(fill='x',pady=10); ttk.Button(line,text='Выбрать ЗУП',command=pick_base).pack(side='left'); ttk.Entry(line,textvariable=base_path,state='readonly').pack(side='left',fill='x',expand=True,padx=8)
line=ttk.Frame(frame); line.pack(fill='x'); ttk.Button(line,text='Добавить табели',command=pick_files).pack(side='left'); ttk.Button(line,text='Очистить',command=clear).pack(side='left',padx=6); count=ttk.Label(line,text='Файлов подразделений: 0'); count.pack(side='left',padx=8)
ttk.Label(frame,text='1. Анализ → 2. Выберите нужные листы двойным щелчком → 3. Сверка').pack(anchor='w',pady=10)
cols=('role','file','sheet','status','period'); tree=ttk.Treeview(frame,columns=cols,show='headings',height=12)
for k,h,w in zip(cols,['Источник','Файл','Лист','Статус','Период'],[80,250,230,180,90]): tree.heading(k,text=h); tree.column(k,width=w)
tree.pack(fill='both',expand=True)
log=tk.Text(frame,height=6,wrap='word',state='disabled'); log.pack(fill='x',pady=8)
def say(s): log.configure(state='normal'); log.insert('end',s+'\n'); log.see('end'); log.configure(state='disabled')
def setbusy(v):
    global busy; busy=v
    for b in (scan,run): b.configure(state='disabled' if v else 'normal')
def poll():
    try:
        while True:
            kind,p=jobs.get_nowait()
            if kind=='log': say(p)
            elif kind=='row':
                role,path,sheet,m,err=p; key=tree.insert('','end',values=(role,Path(path).name,sheet,err or 'Требует выбора','—')); mapping[key]=(role,path,sheet,m,None)
            elif kind=='error': messagebox.showerror('Ошибка',p); setbusy(False)
            elif kind=='done': setbusy(False); say(p)
    except queue.Empty: pass
    root.after(100,poll)
def scanfn():
    if busy:return
    if not base_path.get() or not files: return messagebox.showwarning('Файлы','Выберите ЗУП и табели подразделений')
    try:
        y,m=year.get(),month.get(); calendar.monthrange(y,m)
        if not 2000<=y<=2100: raise ValueError()
    except Exception:return messagebox.showerror('Период','Проверьте год и месяц')
    invalidate(); setbusy(True)
    sources=[('ЗУП',base_path.get())]+[('Техник',x) for x in files]; pwcopy=passwords[:]
    def work():
        for role,path in sources:
            try:
                w=open_book(path,pwcopy)
                try:
                    for s in w:
                        d=detect(s); jobs.put(('row',(role,path,s.title,d,'' if d else 'Не распознан')))
                finally:w.close()
            except Exception as e: jobs.put(('row',(role,path,'—',None,str(e))))
        jobs.put(('done','Анализ завершён. Подтвердите листы и даты; нераспознанные книги не участвуют.'))
    threading.Thread(target=work,daemon=True).start()
def select(event):
    if busy:return
    key=tree.identify_row(event.y)
    if not key:return
    role,p,s,m,old=mapping[key]
    if not m: return messagebox.showwarning('Лист','Структура не распознана; требуется настройка шаблона в будущей версии.')
    r,t,n,d=m
    from openpyxl.utils import get_column_letter
    v=simpledialog.askstring('Подтверждение листа',f'{Path(p).name} / {s}\nСтрока дат: {r}; ТН: {get_column_letter(t+1)}; ФИО: {get_column_letter(n+1)}\nДни: {min(d)}–{max(d)}. Проверьте месяц в оригинале.\nВведите диапазон (например 16-30), 0 — исключить.',parent=root)
    if v is None:return
    if v.strip()=='0': mapping[key]=(role,p,s,m,None); tree.set(key,'status','Исключён'); tree.set(key,'period','—'); return
    try:
        a,b=map(int,v.split('-')); assert 1<=a<=b<=calendar.monthrange(year.get(),month.get())[1] and all(x in d for x in range(a,b+1))
    except Exception:return messagebox.showerror('Период','Некорректный диапазон')
    mapping[key]=(role,p,s,m,(a,b)); tree.set(key,'status','Подтверждён'); tree.set(key,'period',f'{a}–{b}')
tree.bind('<Double-1>',select)
def runfn():
    if busy:return
    selected=[x for x in mapping.values() if x[-1]]; bs=[x for x in selected if x[0]=='ЗУП']; fs=[x for x in selected if x[0]=='Техник']
    if len(bs)!=1 or not fs:return messagebox.showwarning('Выбор','Подтвердите один лист ЗУП и хотя бы один лист техника')
    try:
        y,m=year.get(),month.get(); last=calendar.monthrange(y,m)[1]
        if not 2000<=y<=2100: raise ValueError()
    except Exception:return messagebox.showerror('Период','Проверьте год и месяц')
    if any(x[-1][1]>last for x in selected):return messagebox.showerror('Период','Повторно подтвердите диапазоны')
    if any(x[-1][0]<bs[0][-1][0] or x[-1][1]>bs[0][-1][1] for x in fs):return messagebox.showerror('Период','Диапазон ЗУП должен покрывать все выбранные табели')
    if not messagebox.askyesno('Подтверждение',f'Сверить {len(fs)} листов за {m:02d}.{y}? Неподтверждённые листы исключены. Пустая ячейка внутри периода считается значением.'):return
    out=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Timekeeper_отчёт.xlsx',filetypes=[('Excel','*.xlsx')])
    if not out:return
    def tup(x):return (*x[1:4],*x[4])
    pwcopy=passwords[:]; setbusy(True)
    def work():
        try:
            n,c,z=compare(tup(bs[0]),[tup(x) for x in fs],y,m,pwcopy,out,lambda s:jobs.put(('log',s)))
            jobs.put(('done',f'Отчёт: {out}\nРасхождения: {n}; конфликты: {c}; неизвестные номера (дни): {z}'))
        except Exception as e: jobs.put(('error',str(e)))
    threading.Thread(target=work,daemon=True).start()
bar=ttk.Frame(frame); bar.pack(fill='x'); scan=ttk.Button(bar,text='1. Анализ файлов',command=scanfn); scan.pack(side='left'); run=ttk.Button(bar,text='2. Сформировать отчёт',command=runfn); run.pack(side='right')
def close():
    if busy: messagebox.showwarning('Обработка','Дождитесь окончания операции'); return
    root.destroy()
root.protocol('WM_DELETE_WINDOW',close); poll(); root.mainloop()
