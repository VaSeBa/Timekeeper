import sys, calendar, datetime, traceback, json
import keyring
from keyring.backends.Windows import WinVaultKeyring
from pathlib import Path
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QAbstractTableModel, QModelIndex
from PyQt6.QtGui import QColor, QBrush, QPalette
from PyQt6.QtWidgets import (QApplication,QMainWindow,QWidget,QVBoxLayout,QHBoxLayout,QLabel,QPushButton,QComboBox,QSpinBox,QFileDialog,QMessageBox,QInputDialog,QLineEdit,QTableWidget,QTableWidgetItem,QTableView,QTabWidget,QHeaderView,QCheckBox,QProgressBar,QAbstractItemView)
from engine import open_book,detect
from calendar_engine import metadata,calculate,export,COLORS

class Worker(QThread):
    result=pyqtSignal(object); error=pyqtSignal(str); progress=pyqtSignal(str)
    def __init__(self,fn):super().__init__();self.fn=fn
    def run(self):
        try:self.result.emit(self.fn(self.progress.emit))
        except Exception as e:self.error.emit(str(e))

class CalendarModel(QAbstractTableModel):
    def __init__(self,rows,days,mode='base',cat=None):
        super().__init__();self.rows=rows;self.days=days;self.mode=mode;self.cat=cat
    def rowCount(self,parent=QModelIndex()):return 0 if parent.isValid() else len(self.rows)
    def columnCount(self,parent=QModelIndex()):return 0 if parent.isValid() else len(self.days)+2
    def headerData(self,section,orientation,role=Qt.ItemDataRole.DisplayRole):
        if role==Qt.ItemDataRole.DisplayRole:
            return (['Таб. №','ФИО']+[str(x) for x in self.days])[section] if orientation==Qt.Orientation.Horizontal else str(section+1)
    def data(self,index,role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():return None
        r=self.rows[index.row()];c=index.column()
        if c<2:return r['id' if c==0 else 'name'] if role==Qt.ItemDataRole.DisplayRole else None
        d=self.days[c-2];k=r['colors'].get(d)
        if role==Qt.ItemDataRole.DisplayRole:return r[self.mode].get(d,'')
        if role==Qt.ItemDataRole.TextAlignmentRole:return Qt.AlignmentFlag.AlignCenter
        if role==Qt.ItemDataRole.BackgroundRole and k and (not self.cat or k=='outside' or self.cat in r['cats'].get(d,set())):return QBrush(QColor('#'+COLORS[k]))
        if role==Qt.ItemDataRole.ForegroundRole and k=='conflict' and not self.cat:return QBrush(QColor('white'))
        if role==Qt.ItemDataRole.ToolTipRole:return f"ЗУП: {r['base'].get(d,'') or 'пусто'} | Техник: {r['fact'].get(d,'') or 'пусто'}\n{r['notes'].get(d,'')}"

class Window(QMainWindow):
    def __init__(self):
        super().__init__();self.setWindowTitle('Timekeeper 2.0 Alpha 0.3');self.resize(1080,680);self.setMinimumSize(620,390)
        self.base='';self.files=[];self.passwords=[];self.sources=[];self.report=None;self.worker=None
        self.vault=WinVaultKeyring()
        self.vault_error=''
        try:self.passwords=json.loads(self.vault.get_password('Timekeeper','ExcelPasswords') or '[]')
        except Exception as e:self.vault_error=str(e)
        body=QWidget();self.setCentralWidget(body);outer=QVBoxLayout(body);outer.setContentsMargins(16,12,16,12)
        title=QLabel('Timekeeper 2.0  /  Сверка табелей');title.setObjectName('title');outer.addWidget(title)
        self.tabs=QTabWidget();outer.addWidget(self.tabs,1)
        setup=QWidget();self.tabs.addTab(setup,'Подготовка');lay=QVBoxLayout(setup)
        def line():r=QHBoxLayout();lay.addLayout(r);return r
        r=line();self.year=QSpinBox();self.year.setRange(2000,2100);self.year.setValue(datetime.date.today().year);self.month=QComboBox();self.month.addItems(['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь']);self.month.setCurrentIndex(datetime.date.today().month-1);self.period=QComboBox();self.period.addItems(['01–15','16–конец месяца','Весь месяц']);self.period.setCurrentIndex(1)
        for label,w in [('Год',self.year),('Месяц',self.month),('Период',self.period)]:r.addWidget(QLabel(label));r.addWidget(w)
        r.addStretch();self.pw=QPushButton(f'Пароли ({len(self.passwords)})');self.pw.clicked.connect(self.edit_passwords);r.addWidget(self.pw)
        r=line();b=QPushButton('Выбрать ЗУП');b.clicked.connect(self.pick_base);r.addWidget(b);self.base_label=QLabel('Файл не выбран');r.addWidget(self.base_label,1)
        r=line();b=QPushButton('Добавить первичку');b.clicked.connect(self.pick_files);r.addWidget(b);b=QPushButton('Очистить');b.clicked.connect(self.clear_files);r.addWidget(b);self.file_label=QLabel('Файлов: 0');r.addWidget(self.file_label,1)
        r=line();r.addWidget(QLabel('Сравниваются все сотрудники выбранных файлов'));self.dep=QComboBox();self.dep.hide()
        self.table=QTableWidget(0,5);self.table.setHorizontalHeaderLabels(['Включить','Источник','Файл','Лист','Распознавание']);self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive);self.table.setColumnWidth(0,75);self.table.setColumnWidth(1,80);self.table.setColumnWidth(2,230);self.table.setColumnWidth(3,170);self.table.horizontalHeader().setStretchLastSection(True);self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers);lay.addWidget(self.table,1)
        hint=QLabel('Отметьте нужные листы. Период применяется ко всем выбранным листам; проверьте месяц по оригиналу.');hint.setWordWrap(True);lay.addWidget(hint)
        self.preview=QWidget();self.tabs.addTab(self.preview,'Результаты');pv=QVBoxLayout(self.preview)
        self.summary=QLabel('Сначала выполните сверку');self.summary.setWordWrap(True);pv.addWidget(self.summary)
        r=QHBoxLayout();pv.addLayout(r);self.mode=QComboBox();self.mode.addItems(['Наш табель','Первичка']);r.addWidget(self.mode);self.cat=QComboBox();r.addWidget(self.cat);self.search=QLineEdit();self.search.setPlaceholderText('Поиск ФИО / ТН');r.addWidget(self.search,1);self.only=QCheckBox('Только расхождения');r.addWidget(self.only)
        self.result_tabs=QTabWidget();pv.addWidget(self.result_tabs,1);self.view=QTableView();self.result_tabs.addTab(self.view,'Табель');self.extra={}
        for label,key,headers in [('Не подали','missing',['ТН','ФИО','Причина']),('Нет в ЗУП','unknown',['ТН','ФИО','Причина']),('Другое подразделение','other',['ТН','ФИО','Подразделение']),('Конфликты','conflicts',['ТН','ФИО','День','ЗУП','Техник','Причина']),('Кадровый статус','status',['ТН','ФИО','День','ЗУП','Техник','Причина']),('Ошибки импорта','issues',['Файл','Лист','Строка','Причина'])]:
            t=QTableWidget(0,len(headers));t.setHorizontalHeaderLabels(headers);t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers);t.horizontalHeader().setStretchLastSection(True);self.result_tabs.addTab(t,label);self.extra[key]=t
        self.detail=QLabel('Выберите ячейку для просмотра двух значений');pv.addWidget(self.detail);self.view.clicked.connect(self.cell_detail)
        legend=QLabel('Светло-красный — часы   |   Красный — отметки   |   Тёмно-красный — конфликт   |   Жёлтый — нет сведений   |   Серый — вне сверки');legend.setWordWrap(True);pv.addWidget(legend)
        for w in (self.mode,self.cat):w.currentIndexChanged.connect(self.refresh)
        self.search.textChanged.connect(self.refresh);self.only.toggled.connect(self.refresh)
        self.status=QLabel('Готов к работе');outer.addWidget(self.status)
        self.progress=QProgressBar();self.progress.setRange(0,0);self.progress.setMaximumHeight(5);self.progress.hide();outer.addWidget(self.progress)
        r=QHBoxLayout();outer.addLayout(r);self.scan=QPushButton('1. Анализ файлов');self.scan.clicked.connect(self.scan_files);r.addWidget(self.scan);self.run=QPushButton('2. Сверить и показать');self.run.clicked.connect(self.run_compare);r.addWidget(self.run);r.addStretch();self.save=QPushButton('3. Сохранить Excel');self.save.clicked.connect(self.save_report);r.addWidget(self.save);self.save.setEnabled(False)
        for w in (self.year,self.month,self.period,self.dep):w.currentIndexChanged.connect(self.invalidate_report) if isinstance(w,QComboBox) else w.valueChanged.connect(self.invalidate_report)
        self.table.itemChanged.connect(self.invalidate_report)
    def invalidate_report(self,*args):
        self.report=None;self.save.setEnabled(False);self.summary.setText('Параметры изменились — выполните сверку');self.view.setModel(None)
        for t in self.extra.values():t.setRowCount(0)
    def reset_scan(self):
        self.invalidate_report();self.sources=[];self.table.setRowCount(0);self.dep.clear()
    def edit_passwords(self):
        v,ok=QInputDialog.getText(self,'Пароли Excel','Пароли через точку с запятой. Хранение в Windows Credential Manager. Пустое поле — удалить.',QLineEdit.EchoMode.Password,';'.join(self.passwords))
        if ok:
            self.passwords=[x for x in v.split(';') if x]
            try:
                if self.passwords:self.vault.set_password('Timekeeper','ExcelPasswords',json.dumps(self.passwords,ensure_ascii=False))
                elif self.vault.get_password('Timekeeper','ExcelPasswords') is not None:self.vault.delete_password('Timekeeper','ExcelPasswords')
            except Exception:self.error('Хранилище Windows недоступно. Пароли действуют только в этом сеансе.')
            self.pw.setText(f'Пароли ({len(self.passwords)})');self.reset_scan()
    def pick_base(self):
        p,_=QFileDialog.getOpenFileName(self,'Выгрузка ЗУП','','Excel (*.xls *.xlsx *.xlsm)')
        if p:self.base=p;self.base_label.setText(Path(p).name);self.reset_scan()
    def pick_files(self):
        ps,_=QFileDialog.getOpenFileNames(self,'Табели подразделения','','Excel (*.xls *.xlsx *.xlsm)')
        if ps:self.files=list(dict.fromkeys(self.files+ps));self.file_label.setText(f'Файлов: {len(self.files)}');self.reset_scan()
    def clear_files(self):self.files=[];self.file_label.setText('Файлов: 0');self.reset_scan()
    def error(self,s):QMessageBox.warning(self,'Timekeeper',s)
    def task(self,fn,callback):
        if self.worker is not None:return
        self.tabs.setEnabled(False);self.scan.setEnabled(False);self.run.setEnabled(False);self.save.setEnabled(False);self.progress.show()
        self.worker=Worker(fn);self.worker.progress.connect(self.status.setText);self.worker.result.connect(callback);self.worker.error.connect(self.error);self.worker.finished.connect(self.finished);self.worker.start()
    def finished(self):
        self.worker.deleteLater();self.worker=None;self.tabs.setEnabled(True);self.scan.setEnabled(True);self.run.setEnabled(True);self.save.setEnabled(self.report is not None);self.progress.hide()
    def scan_files(self):
        if not self.base or not self.files:return self.error('Выберите ЗУП и первичку')
        self.reset_scan();base=self.base;files=self.files[:];pw=self.passwords[:]
        def work(log):
            sources=[];known_ids=set()
            for role,p in [('ЗУП',base)]+[('Техник',x) for x in files]:
                log('Анализ '+Path(p).name)
                try:
                    w=open_book(p,pw)
                    try:
                        for s in w:
                            m=detect(s,known_ids);deps=[]
                            if m and role=='ЗУП':
                                from engine import ident
                                rr,tt,nn,dd=m
                                known_ids.update(ident(row[tt]) for row in s.iter_rows(min_row=rr+1,max_col=tt+1,values_only=True) if row[tt] is not None)
                            sources.append((role,p,s.title,m,deps,'' if m else 'Не распознан'))
                    finally:w.close()
                except Exception as e:sources.append((role,p,'—',None,[],str(e)))
            return sources
        self.task(work,self.scanned)
    def scanned(self,src):
        self.sources=src;self.table.setRowCount(len(src));deps=set()
        for i,(role,p,s,m,ds,err) in enumerate(src):
            deps.update(ds);check=QTableWidgetItem();check.setFlags(Qt.ItemFlag.ItemIsEnabled|Qt.ItemFlag.ItemIsUserCheckable);check.setCheckState(Qt.CheckState.Checked if role=='ЗУП' and m and sum(bool(x[3]) and x[0]=='ЗУП' for x in src)==1 else Qt.CheckState.Unchecked)
            if not m:check.setFlags(Qt.ItemFlag.NoItemFlags)
            self.table.setItem(i,0,check)
            for j,v in enumerate([role,Path(p).name,s,err or 'Распознан'],1):self.table.setItem(i,j,QTableWidgetItem(v))
        self.dep.addItem('Выберите подразделение','')
        for d in sorted(deps):self.dep.addItem(d,d)
        self.status.setText('Анализ завершён. Отметьте листы первички. Сверяются все сотрудники выбранных файлов.')
    def run_compare(self):
        dep=None
        selected=[s for i,s in enumerate(self.sources) if self.table.item(i,0).checkState()==Qt.CheckState.Checked]
        bs=[s for s in selected if s[0]=='ЗУП'];fs=[s for s in selected if s[0]=='Техник']
        if len(bs)!=1 or not fs:return self.error('Отметьте один лист ЗУП и один или несколько листов первички')
        y=self.year.value();m=self.month.currentIndex()+1;last=calendar.monthrange(y,m)[1];a,b=[(1,15),(16,last),(1,last)][self.period.currentIndex()]
        if any(not all(d in s[3][3] for d in range(a,b+1)) for s in selected):return self.error('На одном из выбранных листов отсутствуют дни выбранного периода')
        if QMessageBox.question(self,'Подтверждение',f'Все сотрудники выбранных файлов\n{a:02d}–{b:02d}.{m:02d}.{y}\nЛистов первички: {len(fs)}\nПодтвердите месяц и состав файлов. Если ЗУП по всей организации, отсутствующие в первичке сотрудники попадут в замечания.')!=QMessageBox.StandardButton.Yes:return
        def spec(s):return (*s[1:4],a,b)
        pw=self.passwords[:];self.invalidate_report();self.task(lambda log:calculate(spec(bs[0]),[spec(s) for s in fs],y,m,dep,pw,log),self.compared)
    def compared(self,r):
        self.report=r;self.cat.blockSignals(True);self.cat.clear();self.cat.addItem('Все категории',None)
        for c in sorted({c for row in r['rows'] for cs in row['cats'].values() for c in cs}):self.cat.addItem(c,c)
        self.cat.blockSignals(False)
        self.summary.setText(f"{r['department']}  |  Сотрудников: {len(r['rows'])}  |  Расхождений: {sum(len(x['cats']) for x in r['rows'])}  |  Не подали: {len(r['missing'])}  |  Конфликты: {len(r['conflicts'])}")
        for k,t in self.extra.items():
            t.setRowCount(len(r[k]))
            for i,row in enumerate(r[k]):
                for j,v in enumerate(row):t.setItem(i,j,QTableWidgetItem(str(v)))
            t.resizeColumnsToContents()
        self.refresh();self.tabs.setCurrentIndex(1);self.status.setText('Предпросмотр готов. Проверьте результаты перед сохранением.')
    def refresh(self,*args):
        if not self.report:return
        q=self.search.text().casefold();cat=self.cat.currentData()
        rows=[r for r in self.report['rows'] if q in (r['id']+' '+r['name']).casefold() and (not self.only.isChecked() or r['cats']) and (not cat or any(cat in v for v in r['cats'].values()))]
        self.model=CalendarModel(rows,self.report['days'],'base' if self.mode.currentIndex()==0 else 'fact',cat);self.view.setModel(self.model);self.view.setColumnWidth(0,95);self.view.setColumnWidth(1,240)
        for i in range(2,self.model.columnCount()):self.view.setColumnWidth(i,42)
    def cell_detail(self,index):
        if index.column()<2:return
        self.detail.setText(self.model.data(index,Qt.ItemDataRole.ToolTipRole).split('\n')[0])
    def save_report(self):
        if not self.report:return
        p,_=QFileDialog.getSaveFileName(self,'Сохранить отчёт','Timekeeper_сверка.xlsx','Excel (*.xlsx)')
        if p:
            if not p.lower().endswith('.xlsx'):p+='.xlsx'
            r=self.report;self.task(lambda log:export(r,p),lambda _:self.status.setText('Сохранено: '+p))
    def closeEvent(self,e):
        if self.worker is not None:e.ignore();self.error('Идёт обработка')
        else:e.accept()

if __name__=='__main__':
    app=QApplication(sys.argv)
    app.setStyle('Fusion')
    p=QPalette()
    for role,color in [('Window','#f2f5fa'),('WindowText','#172b43'),('Base','#ffffff'),('AlternateBase','#edf2f8'),('Text','#172b43'),('Button','#ffffff'),('ButtonText','#172b43'),('Highlight','#245c9e'),('HighlightedText','#ffffff'),('ToolTipBase','#ffffff'),('ToolTipText','#172b43'),('PlaceholderText','#526478'),('Light','#ffffff'),('Mid','#aebed0'),('Dark','#8395aa'),('Shadow','#61748a')]:
        p.setColor(getattr(QPalette.ColorRole,role),QColor(color))
    for role in ('WindowText','Text','ButtonText'):
        p.setColor(QPalette.ColorGroup.Disabled,getattr(QPalette.ColorRole,role),QColor('#738094'))
    app.setPalette(p)
    app.setStyleSheet("""
        QWidget { font-family: Segoe UI; font-size: 10pt; }
        QMainWindow, QTabWidget::pane { background: #f2f5fa; }
        QLabel { color: #172b43; }
        QLabel#title { font-size: 18pt; font-weight: 600; color: #23466d; }
        QPushButton { color: #172b43; padding: 6px 10px; border: 1px solid #a9bbd1; border-radius: 5px; background: #ffffff; }
        QPushButton:hover { background: #e4edfa; }
        QPushButton:disabled { color: #738094; background: #e7edf4; }
        QLineEdit,QComboBox,QSpinBox { background: #ffffff; color: #172b43; border: 1px solid #a9bbd1; padding: 4px; }
        QComboBox QAbstractItemView { background: #ffffff; color: #172b43; selection-background-color: #245c9e; selection-color: #ffffff; }
        QHeaderView::section { background: #e4ebf5; color: #172b43; padding: 5px; border: 1px solid #cbd6e3; }
        QTabBar::tab { color: #172b43; background: #e2e9f2; padding: 6px 12px; }
        QTabBar::tab:selected { background: #ffffff; color: #23466d; }
        QTableView,QTableWidget { background: #ffffff; gridline-color: #d7e0eb; selection-background-color: #245c9e; selection-color: #ffffff; }
        QToolTip { background: #ffffff; color: #172b43; border: 1px solid #a9bbd1; }
        QCheckBox { color: #172b43; }
    """)
    w=Window();screen=app.primaryScreen().availableGeometry();w.resize(min(1080,screen.width()-40),min(680,screen.height()-60));w.show();sys.exit(app.exec())
