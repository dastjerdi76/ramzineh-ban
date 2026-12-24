import os,sys,queue,threading,time,collections,webbrowser,html
from pathlib import Path
from PySide6.QtCore import *
from PySide6.QtGui import *
from PySide6.QtWidgets import *
import checker as c
def fa(n):return (f'{n:,}' if isinstance(n,int) else str(n)).translate(str.maketrans('0123456789,.','۰۱۲۳۴۵۶۷۸۹٬٫'))
def icon(name,color):
    # Native Qt icons avoid shipping external artwork or fonts.
    names={'scan-line':QStyle.SP_FileDialogDetailedView,'moon':QStyle.SP_DesktopIcon,
           'sun':QStyle.SP_DesktopIcon,'folder-open':QStyle.SP_DirOpenIcon,
           'download':QStyle.SP_DialogSaveButton,'external-link':QStyle.SP_FileLinkIcon,
           'square':QStyle.SP_MediaStop,'play':QStyle.SP_MediaPlay,'eye':QStyle.SP_FileDialogContentsView,
           'check':QStyle.SP_DialogApplyButton,'x':QStyle.SP_DialogCancelButton}
    return QApplication.style().standardIcon(names.get(name,QStyle.SP_FileIcon))
def label(t='',name=''):
    w=QLabel(t);w.setTextFormat(Qt.PlainText);w.setObjectName(name);return w
def box(parent,vertical=False,card=False):
    w=QFrame();w.setObjectName('card' if card else 'wrap')
    l=(QVBoxLayout if vertical else QHBoxLayout)(w)
    l.setSpacing(10);l.setContentsMargins(*((16,12,16,12) if card else (0,0,0,0)))
    parent.addWidget(w);return l
WAIT='در انتظار'; SKIP='خارج از بررسی'
statuses=[WAIT,c.OK,c.BAD,c.UNKNOWN,SKIP]
colors=['#70849a','#0ba77e','#e85a68','#d89821','#8996ae']
class LinkDelegate(QStyledItemDelegate):
    def initStyleOption(self,opt,index):
        super().initStyleOption(opt,index);opt.direction=Qt.LeftToRight
class Rows(QAbstractTableModel):
    def __init__(self,win):
        super().__init__(win);self.win=win;self.keys=[]
    def rowCount(self,p=QModelIndex()):return len(self.keys)
    def columnCount(self,p=QModelIndex()):return 4
    def headerData(self,i,o,role):
        if role==Qt.DisplayRole and o==Qt.Horizontal:return ['ردیف','وضعیت','نشانی محتوا','نتیجهٔ بررسی'][i]
    def data(self,i,role):
        if not i.isValid():return
        k=self.keys[i.row()];s,r=self.win.results[k];u=self.win.wb.rows[k]['url'];j=i.column()
        if role==Qt.DisplayRole:return [fa(k[1]),s,'\u200e'+u,r][j]
        if role==Qt.ToolTipRole:return self.win.wb.rows[k]['name']+'\n'+u+'\n'+r
        if role==Qt.ForegroundRole and j==1:return QColor(colors[statuses.index(s)])
        if role==Qt.TextAlignmentRole:return int((Qt.AlignLeft if j==2 else Qt.AlignCenter)|Qt.AlignVCenter)
class Bar(QWidget):
    def __init__(self,w):
        super().__init__();self.w=w;self.setFixedHeight(8)
    def paintEvent(self,e):
        p=QPainter(self);x=self.width()
        for s,col in zip(statuses,colors):
            n=round(self.width()*self.w.counts[s]/max(1,len(self.w.results)))
            x-=n;p.fillRect(x,0,n,8,QColor(col))
        p.end()
class Window(QWidget):
    def button(self,l,t,ic,fn,name=''):
        b=QPushButton(t);b.clicked.connect(lambda:fn());b.setObjectName(name);b.setCursor(Qt.PointingHandCursor)
        l.addWidget(b);self.buttons[b]=ic;return b
    def __init__(self):
        super().__init__();self.setWindowTitle('رمزینه‌بان | Excel Link Checker');self.setWindowIcon(icon('scan-line','#168f84'))
        self.setAcceptDrops(True);self.resize(1120,790)
        self.wb=None;self.events=queue.Queue();self.stop=threading.Event();self.buttons={};self.dark=False
        self.results={};self.counts=collections.Counter();self.busy=False;self.output=None;self.updates={};self.total=self.done=0
        main=QVBoxLayout(self);main.setContentsMargins(22,16,22,18);main.setSpacing(12)
        top=box(main);logo=label('','logo');logo.setPixmap(icon('scan-line','#ffffff').pixmap(30,30));top.addWidget(logo)
        top.addWidget(label('رمزینه‌بان','brand'));top.addWidget(label('بررسی محتوای لینک‌ها | G → H','muted'));top.addStretch()
        top.addWidget(label('نسخهٔ عمومی ۱٫۰','muted'));self.theme=self.button(top,'حالت تیره','moon',self.toggle)
        f=box(main,True,True);line=box(f)
        self.pick=self.button(line,'انتخاب اکسل','folder-open',self.choose)
        self.filename=label('فایل اکسل را اینجا رها کنید','title');self.filename.setSizePolicy(QSizePolicy.Ignored,QSizePolicy.Preferred);line.addWidget(self.filename,1)
        self.dest=self.button(line,'مسیر ذخیره','download',self.saveas)
        self.openbtn=self.button(line,'باز کردن خروجی','external-link',self.openfile)
        row=box(f);self.mode=QComboBox();self.mode.addItems(['بررسی سریع','اول مرورگر']);self.mode.setCurrentIndex(1);row.addWidget(self.mode)
        row.addWidget(label('تک‌به‌تک  •  ۳ نوبت تکرار خودکار','muted'))
        self.again=QCheckBox('بازبینی نتایج قطعی');row.addWidget(self.again);row.addStretch()
        self.cancel=self.button(row,'توقف و ذخیره','square',self.halt)
        self.startbtn=self.button(row,'شروع بررسی','play',self.start,'primary')
        cards=box(main);self.metrics=[]
        for t,col in zip(['کل ردیف‌ها','تأیید شده','رد شده','نامشخص',SKIP],['#5086ff']+colors[1:]):
            card=box(cards,True,True);card.setSpacing(1);card.addWidget(label(t,'muted'))
            v=label('۰','metric');v.setAlignment(Qt.AlignRight);v.setStyleSheet('color:'+col);card.addWidget(v);self.metrics.append(v)
        prog=box(main,True,True);p=box(prog)
        self.stage=label('آمادهٔ دریافت فایل','title');p.addWidget(self.stage);p.addStretch()
        self.speed=label('','muted');p.addWidget(self.speed);self.pct=label('۰٪','title');p.addWidget(self.pct)
        self.bar=QProgressBar();self.bar.setRange(0,1000);self.bar.setTextVisible(False);self.bar.setFixedHeight(8);prog.addWidget(self.bar)
        live=box(prog)
        self.current=label('','muted');self.latest=label('','muted')
        for widget in [self.current,self.latest]:
            widget.setSizePolicy(QSizePolicy.Ignored,QSizePolicy.Preferred)
            live.addWidget(widget,1)
        self.transport='';self.active=None;self.saving=False;self.samples=collections.deque(maxlen=32)
        self.anim=QPropertyAnimation(self.bar,b'value',self);self.anim.setDuration(160)
        data=box(main,True,True);main.setStretch(main.count()-1,1)
        tools=box(data);tools.addWidget(label('گزارش ردیف‌ها','title'));self.matches=label('','muted');tools.addWidget(self.matches);tools.addStretch()
        self.search=QLineEdit();self.search.setPlaceholderText('جست‌وجوی لینک، ردیف یا دلیل');self.search.setMinimumWidth(245);self.search.setClearButtonEnabled(True);tools.addWidget(self.search)
        self.filter=QComboBox();self.filter.addItems(['همهٔ وضعیت‌ها']+statuses);tools.addWidget(self.filter)
        self.strip=Bar(self);data.addWidget(self.strip)
        self.table=QTableView();self.model=Rows(self);self.table.setModel(self.model);self.table.setItemDelegateForColumn(2,LinkDelegate(self.table));self.table.setSelectionBehavior(QAbstractItemView.SelectRows);self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.verticalHeader().hide();self.table.verticalHeader().setDefaultSectionSize(37);self.table.setShowGrid(False);self.table.setAlternatingRowColors(True)
        self.table.setColumnWidth(0,72);self.table.setColumnWidth(1,130)
        for j in [2,3]:self.table.horizontalHeader().setSectionResizeMode(j,QHeaderView.Stretch)
        data.addWidget(self.table,1);self.table.doubleClicked.connect(self.preview)
        actions=box(data);self.previewbtn=self.button(actions,'پیش‌نمایش','eye',self.preview);self.linkbtn=self.button(actions,'باز کردن لینک','external-link',self.link)
        actions.addStretch();self.yes=self.button(actions,'تأیید دستی','check',lambda:self.manual(c.OK),'good');self.no=self.button(actions,'رد دستی','x',lambda:self.manual(c.BAD),'bad')
        self.search.textChanged.connect(self.refresh);self.filter.currentIndexChanged.connect(self.refresh)
        self.table.selectionModel().selectionChanged.connect(self.enabled)
        self.paint_theme();self.enabled();self.timer=QTimer(self);self.timer.timeout.connect(self.poll);self.timer.start(180)
    def toggle(self):self.dark=not self.dark;self.paint_theme()
    def paint_theme(self):
        bg,card,fg,muted,line,sel=('#0d1728','#172439','#e4edf9','#a3b6cd','#30415a','#254762') if self.dark else ('#f2f6fa','#ffffff','#142c49','#5b7088','#dce5ee','#ddf3ef')
        self.theme.setText('حالت روشن' if self.dark else 'حالت تیره');self.buttons[self.theme]='sun' if self.dark else 'moon'
        for b,n in self.buttons.items():b.setIcon(icon(n,{'primary':'#ffffff','good':'#0ba77e','bad':'#e85a68'}.get(b.objectName(),fg)))
        self.setStyleSheet(f"""
        QWidget {{color:{fg};font-size:13px;background:{bg}}}
        QFrame#card {{background:{card};border:1px solid {line};border-radius:15px}}
        QLabel,QCheckBox,QFrame#wrap {{background:transparent}}
        QLabel#brand,QLabel#metric {{font-size:23px;font-weight:800}}
        QLabel#logo {{background:#0b9885;padding:8px;border-radius:13px}}
        QLabel#muted {{color:{muted}}} QLabel#title {{font-size:14px;font-weight:bold}}
        QPushButton,QLineEdit,QComboBox,QSpinBox {{border:1px solid {line};border-radius:8px;padding:5px 11px;background:{card};min-height:24px}}
        QPushButton:hover,QLineEdit:focus {{border-color:#0baa99;background:{sel}}}
        QPushButton#primary {{background:#098577;color:white;border:0;padding:7px 22px;font-weight:bold}}
        QPushButton#primary:hover {{background:#087469}}
        QPushButton#good {{color:#0ba77e}} QPushButton#bad {{color:#e85a68}}
        QPushButton:disabled,QPushButton#primary:disabled {{background:{bg};color:{muted}}}
        QProgressBar {{background:{line};border:0;border-radius:4px}} QProgressBar::chunk {{background:#12b49c;border-radius:4px}}
        QTableView {{background:{card};alternate-background-color:{bg};selection-background-color:{sel};selection-color:{fg};border:0;outline:0}}
        QTableView::item {{padding:0 6px;border:0}} QHeaderView::section {{background:{bg};color:{muted};border:0;padding:7px;font-weight:bold}}
        QToolTip {{background:{card};color:{fg}}}
        """)
    def selected(self):
        a=self.table.selectionModel().selectedRows()
        if a and a[0].row()<len(self.model.keys):return self.model.keys[a[0].row()]
    def enabled(self,*args):
        free=not self.busy
        for b in (self.mode,self.again,self.pick):b.setEnabled(free)
        self.dest.setEnabled(free and bool(self.wb));self.startbtn.setEnabled(free and bool(self.wb))
        self.cancel.setEnabled(self.busy=='run' and not self.stop.is_set())
        self.openbtn.setEnabled(free and bool(self.output and self.output.exists()))
        k=self.selected();ok=bool(k and self.results[k][0]!=SKIP)
        for b in [self.yes,self.no,self.linkbtn,self.previewbtn]:b.setEnabled(ok and free)
    def refresh(self,*args):
        k=self.selected();q=self.search.text().strip().translate(str.maketrans('۰۱۲۳۴۵۶۷۸۹','0123456789')).lower();s=self.filter.currentText()
        keys=[i for i,(v,r) in self.results.items() if (not self.filter.currentIndex() or v==s) and (not q or q in (str(i[1])+' '+self.wb.rows[i]['url']+' '+r).lower())]
        if keys!=self.model.keys:
            self.model.beginResetModel();self.model.keys=keys;self.model.endResetModel()
            if k in keys:self.table.setCurrentIndex(self.model.index(keys.index(k),0))
        else:self.table.viewport().update()
        self.matches.setText(fa(len(keys))+' ردیف');self.counts=collections.Counter(t[0] for t in self.results.values())
        for w,n in zip(self.metrics,[len(self.results)]+[self.counts[t] for t in statuses[1:]]):w.setText(fa(n))
        self.strip.update();self.enabled()
    def choose(self):
        p=QFileDialog.getOpenFileName(self,'انتخاب اکسل','','Excel (*.xlsx)')[0]
        if p:self.load(p)
    def dragEnterEvent(self,e):
        if not self.busy and e.mimeData().hasUrls() and e.mimeData().urls()[0].toLocalFile().lower().endswith('.xlsx'):e.acceptProposedAction()
    def dropEvent(self,e):
        if not self.busy:self.load(e.mimeData().urls()[0].toLocalFile())
    def job(self,kind,fn):
        self.busy=kind;self.enabled()
        def work():
            try:self.events.put((kind,fn()))
            except Exception as e:self.events.put(('error',str(e)))
        threading.Thread(target=work,daemon=True).start()
    def load(self,p):
        self.stage.setText('در حال خواندن اکسل…');self.job('load',lambda:c.Workbook(p))
    def loaded(self,w):
        self.latest.clear();self.current.clear()
        self.wb=w;self.updates={};self.results={};self.output=w.path.with_name(w.path.stem+' - نتیجه بررسی.xlsx');self.saved=False
        self.startbtn.setText('شروع بررسی');self.filename.setText('\u2066'+w.path.name+'\u2069');self.filename.setToolTip(str(w.path));self.dest.setToolTip(str(self.output))
        for k,d in w.rows.items():
            s=d['status']
            if c.skip_url(d['url']):self.results[k]=(SKIP,'لینک خالی')
            elif s in (c.OK,c.BAD):self.results[k]=(s,'ثبت‌شده در ورودی')
            else:self.results[k]=(WAIT,'')
        self.search.clear();self.filter.setCurrentIndex(0);self.again.setChecked(False);self.anim.stop();self.bar.setValue(0);self.pct.setText('۰٪');self.speed.clear()
        self.stage.setText(fa(sum(s==WAIT for s,r in self.results.values()))+' ردیف در انتظار بررسی')
    def saveas(self):
        p=QFileDialog.getSaveFileName(self,'مسیر خروجی',str(self.output),'Excel (*.xlsx)')[0]
        if p:
            if Path(p).resolve()==self.wb.path.resolve():return self.warn('فایل ورودی را انتخاب نکنید.')
            self.output=Path(p);self.saved=False;self.dest.setToolTip(p);self.stage.setText('مسیر خروجی انتخاب شد');self.enabled()
    def confirm(self):
        return self.saved or not self.output.exists() or QMessageBox.question(self,'فایل موجود','فایل خروجی موجود است. بازنویسی شود؟\nبرای ادامهٔ کار قبلی، فایل نتیجه را به‌عنوان ورودی باز کنید.')==QMessageBox.Yes
    def start(self):
        if not self.confirm():return
        again=self.again.isChecked()
        if again and QMessageBox.question(self,'بازبینی','نتایج قبلی دوباره بررسی شوند؟ موارد بدون شواهد قطعی با وضعیت نامشخص ثبت می‌شوند.')!=QMessageBox.Yes:return
        deep=bool(self.mode.currentIndex())
        self.latest.clear();self.current.clear();self.active=None;self.saving=False;self.samples.clear()
        self.stop.clear();self.phaseName='بررسی اولیه';self.waiting=False;self.done=0;self.total=len(c.pending_rows(self.wb.rows,{} if again else self.updates,again));self.started=time.monotonic()
        self.stage.setText('در حال بررسی');self.anim.stop();self.bar.setValue(0);self.pct.setText('۰٪');self.speed.clear()
        self.job('run',lambda:c.run(self.wb,self.output,dict(self.updates),deep,again,self.stop,self.events.put))
    def halt(self):self.stop.set();self.stage.setText('در حال توقف و ذخیره…');self.enabled()
    def warn(self,s):QMessageBox.warning(self,'رمزینه‌بان',s)
    def poll(self):
        changed=False
        for _ in range(1500):
            try:e=self.events.get_nowait()
            except queue.Empty:break
            t,v=e[:2];changed=True
            if t=='transport':
                self.transport=v
                continue
            if t=='active':
                self.transport=''
                self.active=(v,e[2],e[3]);self.waiting=False
                if not self.samples:self.samples.append((e[3],self.done))
                if not self.stop.is_set():self.stage.setText(self.phaseName+'  •  '+fa(self.done)+' از '+fa(self.total))
                continue
            elif t in ('saving','saved'):
                self.saving=t=='saving'
                self.current.setText('در حال ذخیرهٔ اکسل…' if self.saving else 'تغییرات ذخیره شد')
                continue
            elif t=='phase':
                self.samples.clear();self.active=None
                self.phaseName='بررسی اولیه' if v==0 else 'تکرار '+fa(v)+' از ۳'
                self.total=e[2];self.done=0;self.started=time.monotonic();self.waiting=False
                self.anim.stop();self.bar.setValue(0);self.pct.setText('۰٪');self.speed.clear()
                self.stage.setText(self.phaseName+'  •  '+fa(self.total)+' ردیف')
            elif t=='pause':
                if not self.stop.is_set():
                    self.active=None;self.samples.clear();self.current.setText('وقفهٔ موقت • ادامه خودکار')
                    self.waiting=True;self.stage.setText(self.phaseName+'  •  انتظار برای اتصال')
                    self.speed.setText(fa(v)+' ثانیه تا ادامهٔ خودکار')
                continue
            elif t in ('row','pending'):
                self.active=None
                self.current.setText('در حال ادامهٔ بررسی…')
                why=e[3]
                if 'مرورگر آماده نیست' in why:why='مرورگر آماده نیست، جزئیات در جدول'
                elif 'SSL' in why or 'TLS' in why:why='خطای اتصال امن'
                elif 'timeout' in why.lower() or 'timed out' in why.lower():why='پایان مهلت پاسخ'
                self.latest.setText('آخرین نتیجه • ردیف '+fa(v[-1][1])+' • '+e[2]+' • '+why[:36])
                self.latest.setToolTip(e[3])
                if self.waiting and not self.done:self.started=time.monotonic()
                self.waiting=False
                for k in v:
                    self.results[k]=e[2:];self.done+=1
                    if t=='row' and e[2] in (c.OK,c.BAD,c.UNKNOWN):self.updates[k]=e[2]
                self.samples.append((time.monotonic(),self.done))
                if not self.stop.is_set():self.stage.setText(self.phaseName+'  •  '+fa(self.done)+' از '+fa(self.total))
            elif t=='preview':
                self.busy=False;self.showpreview(v)
            else:
                self.busy=False;self.active=None;self.saving=False;self.current.clear()
                if t=='load':self.loaded(v)
                elif t=='error':
                    self.stage.setText('عملیات کامل نشد');self.warn(v+'\nاگر خروجی باز است آن را ببندید و دوباره تلاش کنید.')
                else:
                    self.saved=True
                    if t=='manual':
                        k,s=v;self.results[k]=(s,'بازبینی دستی');self.updates[k]=s;self.stage.setText('نظر دستی ذخیره شد')
                    else:
                        self.again.setChecked(False);self.startbtn.setText('ادامهٔ بررسی')
                        unknown=sum(s==c.UNKNOWN for s,r in self.results.values())
                        self.stage.setText('متوقف و ذخیره شد' if self.stop.is_set() else ('ذخیره شد • نیاز به بازبینی' if unknown else 'پایان بررسی • خروجی ذخیره شد'))
                        self.speed.setText(fa(unknown)+' ردیف نامشخص')
                        self.progress()
        if changed:self.refresh()
        if self.busy=='run':
            now=time.monotonic()
            if self.active and not self.saving:
                rn,host,ts=self.active
                self.current.setText('ردیف '+fa(rn)+'  •  '+self.transport+'  •  '+host+'  •  '+fa(int(now-ts))+' ثانیه سپری‌شده')
            if self.stop.is_set():self.speed.setText('در انتظار ذخیره')
            elif self.saving:self.speed.setText('ذخیرهٔ خروجی')
            elif not self.waiting:
                if self.done>=self.total:self.speed.setText('جمع‌بندی این دور…')
                elif len(self.samples)<3:self.speed.setText('در حال برآورد زمان…')
                else:
                    t,n=self.samples[0];rate=(self.done-n)/max(1,now-t)
                    seconds=max(1,int((self.total-self.done)/max(rate,.00001)+.99))
                    remain=fa((seconds+59)//60)+' دقیقه' if seconds>=60 else fa(seconds)+' ثانیه'
                    self.speed.setText(fa(max(1,round(rate*60)))+' ردیف در دقیقه • حدود '+remain+' تا پایان این دور')
            if changed:self.progress()
    def progress(self):
        n=round(1000*self.done/self.total) if self.total else 1000
        self.anim.stop();self.anim.setStartValue(max(0,self.bar.value()));self.anim.setEndValue(n);self.anim.start();self.pct.setText(fa(n//10)+'٪')
    def manual(self,s):
        k=self.selected()
        if k and self.confirm():
            def save():
                self.wb.save(self.output,{**self.updates,k:s});return k,s
            self.job('manual',save)
    def openfile(self):QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.output)))
    def link(self):
        try:webbrowser.open(c.clean_url(self.wb.rows[self.selected()]['url']))
        except Exception as e:self.warn(str(e))
    def preview(self,*args):
        k=self.selected()
        if not k or self.busy or self.results[k][0]==SKIP:return
        u=self.wb.rows[k]['url']
        def read():
            code,url,h,data=c.fetch_python(c.clean_url(u))
            typ=h.get_content_type();txt=''
            if typ=='text/html':
                p=c.Page();p.feed(data.decode(h.get_content_charset() or 'utf8','replace'));txt=c.normalize(' '.join(p.title+p.main or p.text))[:900]
            return url,typ,txt,data
        self.job('preview',read)
    def showpreview(self,v):
        url,typ,txt,data=v;dlg=QDialog(self);dlg.setWindowTitle('پیش‌نمایش محتوا');l=QVBoxLayout(dlg)
        info=label(url+'\n'+typ+'\n'+(txt or c.magic(data) or 'برای مشاهدهٔ کامل، لینک را در مرورگر باز کنید.'));info.setWordWrap(True);l.addWidget(info)
        if typ.startswith('image/'):
            pix=QPixmap();pix.loadFromData(data)
            if not pix.isNull():
                pic=label();pic.setPixmap(pix.scaled(540,320,Qt.KeepAspectRatio));l.addWidget(pic)
        b=QPushButton('باز کردن در مرورگر');b.clicked.connect(self.link);l.addWidget(b);dlg.resize(580,280);dlg.exec()
    def closeEvent(self,e):
        if self.busy:
            if self.busy=='run':self.halt()
            e.ignore()
def setup():
    app=QApplication(sys.argv);app.setLayoutDirection(Qt.RightToLeft);app.setStyle('Fusion')
    app.setFont(QFont(['Tahoma','Arial','DejaVu Sans'],10))
    return app
if __name__=='__main__':
    app=setup();w=Window();w.show();sys.exit(app.exec())
