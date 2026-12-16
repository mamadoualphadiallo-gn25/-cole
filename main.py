import os, sqlite3, sys, shutil
from pathlib import Path
from PySide6.QtCore import Qt
from PySide6.QtWidgets import *
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

APP = "IBRASY Gestion"
DATA = Path(os.getenv("APPDATA", str(Path.home()))) / "IBRASY-Gestion"
DATA.mkdir(parents=True, exist_ok=True)
DB = DATA / "ibrasy.db"
PERIODS = ["Octobre","Novembre","Décembre","Trimestre 1","Janvier","Février","Mars","Trimestre 2","Avril","Mai","Juin","Trimestre 3","Note Finale"]

class Store:
    def __init__(self):
        self.c = sqlite3.connect(DB)
        self.c.row_factory = sqlite3.Row
        self.c.execute("PRAGMA foreign_keys=ON")
        self.c.executescript("""
        CREATE TABLE IF NOT EXISTS students(id INTEGER PRIMARY KEY, matricule TEXT UNIQUE, nom TEXT NOT NULL, prenom TEXT NOT NULL, sexe TEXT, naissance TEXT, lieu TEXT, parent TEXT, telephone TEXT, observations TEXT, classe TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS subjects(id INTEGER PRIMARY KEY, nom TEXT NOT NULL, coefficient REAL NOT NULL DEFAULT 1, classe TEXT NOT NULL, UNIQUE(nom,classe));
        CREATE TABLE IF NOT EXISTS periods(id INTEGER PRIMARY KEY, nom TEXT UNIQUE NOT NULL, ordre INTEGER DEFAULT 0);
        CREATE TABLE IF NOT EXISTS grades(id INTEGER PRIMARY KEY, student_id INTEGER REFERENCES students(id) ON DELETE CASCADE, subject_id INTEGER REFERENCES subjects(id) ON DELETE CASCADE, period_id INTEGER REFERENCES periods(id) ON DELETE CASCADE, note REAL, UNIQUE(student_id,subject_id,period_id));
        """)
        if self.c.execute("SELECT COUNT(*) FROM periods").fetchone()[0] == 0:
            self.c.executemany("INSERT INTO periods(nom,ordre) VALUES(?,?)", [(p,i) for i,p in enumerate(PERIODS)])
        self.c.commit()
    def classes(self):
        return [r[0] for r in self.c.execute("SELECT classe FROM students UNION SELECT classe FROM subjects ORDER BY classe")]
    def students(self, cl=None):
        q="SELECT * FROM students"; a=()
        if cl: q+=" WHERE classe=?"; a=(cl,)
        return self.c.execute(q+" ORDER BY nom,prenom",a).fetchall()
    def subjects(self, cl):
        return self.c.execute("SELECT * FROM subjects WHERE classe=? ORDER BY nom",(cl,)).fetchall()
    def periods(self):
        return self.c.execute("SELECT * FROM periods ORDER BY ordre,id").fetchall()
    def add_student(self,v):
        self.c.execute("INSERT INTO students(matricule,nom,prenom,sexe,naissance,lieu,parent,telephone,observations,classe) VALUES(?,?,?,?,?,?,?,?,?,?)",v); self.c.commit()
    def add_subject(self,n,co,cl):
        self.c.execute("INSERT INTO subjects(nom,coefficient,classe) VALUES(?,?,?)",(n,co,cl)); self.c.commit()
    def add_period(self,n):
        o=self.c.execute("SELECT COALESCE(MAX(ordre),0)+1 FROM periods").fetchone()[0]
        self.c.execute("INSERT INTO periods(nom,ordre) VALUES(?,?)",(n,o)); self.c.commit()
    def grade(self,st,su,pe):
        r=self.c.execute("SELECT note FROM grades WHERE student_id=? AND subject_id=? AND period_id=?",(st,su,pe)).fetchone()
        return r[0] if r else None
    def set_grade(self,st,su,pe,n):
        self.c.execute("INSERT INTO grades(student_id,subject_id,period_id,note) VALUES(?,?,?,?) ON CONFLICT(student_id,subject_id,period_id) DO UPDATE SET note=excluded.note",(st,su,pe,n)); self.c.commit()
    def _weighted_average(self,st,cl,pe):
        rows=self.c.execute("SELECT g.note,s.coefficient FROM grades g JOIN subjects s ON s.id=g.subject_id WHERE g.student_id=? AND s.classe=? AND g.period_id=? AND g.note IS NOT NULL",(st,cl,pe)).fetchall()
        total=sum(float(x["coefficient"]) for x in rows)
        return round(sum(float(x["note"])*float(x["coefficient"]) for x in rows)/total,2) if total else None
    def average(self,st,cl,pe):
        period=self.c.execute("SELECT nom FROM periods WHERE id=?",(pe,)).fetchone()
        name=period["nom"] if period else ""
        groups={
            "Trimestre 1":["Octobre","Novembre","Décembre"],
            "Trimestre 2":["Janvier","Février","Mars"],
            "Trimestre 3":["Avril","Mai","Juin"],
            "Note Finale":["Trimestre 1","Trimestre 2","Trimestre 3"]
        }
        if name in groups:
            vals=[]
            for label in groups[name]:
                p=self.c.execute("SELECT id FROM periods WHERE nom=?",(label,)).fetchone()
                if p:
                    value=self.average(st,cl,p["id"]) if label.startswith("Trimestre") else self._weighted_average(st,cl,p["id"])
                    if value is not None: vals.append(value)
            return round(sum(vals)/len(vals),2) if vals else None
        return self._weighted_average(st,cl,pe)

class Window(QMainWindow):
    def __init__(self):
        super().__init__(); self.db=Store(); self.setWindowTitle(APP); self.resize(1250,760)
        self.setStyleSheet("""
        QWidget{background:#f4f6fb;color:#172033;font-size:14px}
        QLabel#heading{font-size:25px;font-weight:700;color:#14213d}
        QPushButton{background:#243b70;color:white;border:0;border-radius:7px;padding:9px 14px}
        QPushButton:hover{background:#34539a}
        QLineEdit,QComboBox,QSpinBox{background:white;border:1px solid #d6dce8;border-radius:6px;padding:7px}
        QTableWidget{background:white;gridline-color:#e8edf5}
        QHeaderView::section{background:#e9eef7;padding:8px;border:0;font-weight:600}
        QTabBar::tab{background:#e8edf5;padding:11px 18px;margin-right:2px}
        QTabBar::tab:selected{background:#243b70;color:white}
        """)
        root=QWidget(); lay=QVBoxLayout(root); head=QHBoxLayout(); box=QVBoxLayout()
        title=QLabel(APP); title.setObjectName("heading"); box.addWidget(title)
        box.addWidget(QLabel("Gestion scolaire locale — fonctionne sans Internet"))
        head.addLayout(box); head.addStretch()
        b=QPushButton("Sauvegarder"); b.clicked.connect(self.backup); head.addWidget(b); lay.addLayout(head)
        self.tabs=QTabWidget(); lay.addWidget(self.tabs); self.setCentralWidget(root)
        self.dashboard(); self.students_page(); self.subjects_page(); self.grades_page(); self.results_page(); self.refresh()
    def page(self):
        w=QWidget(); l=QVBoxLayout(w); l.setContentsMargins(16,16,16,16); return w,l
    def dashboard(self):
        w,l=self.page(); l.addWidget(QLabel("Vue d’ensemble"))
        self.stats=QLabel(); self.stats.setStyleSheet("font-size:20px;padding:24px;background:white;border-radius:10px")
        l.addWidget(self.stats); l.addWidget(QLabel("Les inscriptions sont stockées dans SQLite sans plafond fixe défini par l’application.")); self.tabs.addTab(w,"Tableau de bord")
    def students_page(self):
        w,l=self.page(); f=QFormLayout()
        self.fields=[QLineEdit() for _ in range(8)]
        self.fields[0].setPlaceholderText("Matricule (facultatif)")
        self.fields[1].setPlaceholderText("Nom"); self.fields[2].setPlaceholderText("Prénom")
        self.sex=QComboBox(); self.sex.addItems(["","M","F"]); self.cl=QComboBox(); self.cl.setEditable(True)
        labels=["Matricule","Nom","Prénom","Sexe","Classe","Naissance","Lieu de naissance","Parent / tuteur","Téléphone","Observations"]
        widgets=[self.fields[0],self.fields[1],self.fields[2],self.sex,self.cl,*self.fields[3:]]
        for a,b in zip(labels,widgets): f.addRow(a,b)
        l.addLayout(f); row=QHBoxLayout()
        for label,fn in [("Inscrire",self.add_student),("Importer Excel",self.import_students),("Exporter Excel",self.export_students)]:
            b=QPushButton(label); b.clicked.connect(fn); row.addWidget(b)
        row.addStretch(); l.addLayout(row)
        self.student_filter=QComboBox(); self.student_filter.currentTextChanged.connect(self.load_students); l.addWidget(self.student_filter)
        self.student_table=QTableWidget(); self.student_table.setEditTriggers(QAbstractItemView.NoEditTriggers); l.addWidget(self.student_table)
        self.tabs.addTab(w,"Inscriptions")
    def subjects_page(self):
        w,l=self.page(); row=QHBoxLayout()
        self.sub_cl=QComboBox(); self.sub_cl.setEditable(True); self.sub_name=QLineEdit(); self.sub_name.setPlaceholderText("Matière")
        self.sub_co=QSpinBox(); self.sub_co.setRange(1,100); self.sub_co.setValue(1)
        b=QPushButton("Ajouter matière"); b.clicked.connect(self.add_subject)
        for x in [QLabel("Classe"),self.sub_cl,self.sub_name,QLabel("Coefficient"),self.sub_co,b]: row.addWidget(x)
        l.addLayout(row); row2=QHBoxLayout(); self.period_name=QLineEdit(); self.period_name.setPlaceholderText("Nom de la nouvelle période / onglet")
        p=QPushButton("Ajouter période"); p.clicked.connect(self.add_period); row2.addWidget(self.period_name); row2.addWidget(p); l.addLayout(row2)
        self.subject_table=QTableWidget(); self.subject_table.setEditTriggers(QAbstractItemView.NoEditTriggers); l.addWidget(self.subject_table)
        self.tabs.addTab(w,"Matières et périodes")
    def grades_page(self):
        w,l=self.page(); row=QHBoxLayout(); self.grade_cl=QComboBox(); self.grade_cl.currentTextChanged.connect(self.load_grid)
        self.grade_pe=QComboBox(); self.grade_pe.currentIndexChanged.connect(self.load_grid)
        row.addWidget(QLabel("Classe")); row.addWidget(self.grade_cl); row.addWidget(QLabel("Période")); row.addWidget(self.grade_pe); row.addStretch(); l.addLayout(row)
        l.addWidget(QLabel("Notes sur 20. Laissez vide si aucune note n’est saisie."))
        self.grid=QTableWidget(); self.grid.cellChanged.connect(self.save_grade); l.addWidget(self.grid); self.tabs.addTab(w,"Saisie des notes")
    def results_page(self):
        w,l=self.page(); row=QHBoxLayout(); self.res_cl=QComboBox(); self.res_cl.currentTextChanged.connect(self.load_results)
        self.res_pe=QComboBox(); self.res_pe.currentIndexChanged.connect(self.load_results)
        row.addWidget(QLabel("Classe")); row.addWidget(self.res_cl); row.addWidget(QLabel("Période")); row.addWidget(self.res_pe)
        b=QPushButton("Exporter résultats"); b.clicked.connect(self.export_results); row.addWidget(b); row.addStretch(); l.addLayout(row)
        self.res_table=QTableWidget(); self.res_table.setEditTriggers(QAbstractItemView.NoEditTriggers); l.addWidget(self.res_table); self.tabs.addTab(w,"Moyennes et classement")
    def fill_combo(self,c,vals,all_label=None):
        old=c.currentText(); c.blockSignals(True); c.clear()
        if all_label: c.addItem(all_label)
        c.addItems(vals)
        i=c.findText(old)
        if i>=0:c.setCurrentIndex(i)
        c.blockSignals(False)
    def refresh(self):
        classes=self.db.classes()
        for c in [self.cl,self.sub_cl,self.grade_cl,self.res_cl]: self.fill_combo(c,classes)
        self.fill_combo(self.student_filter,classes,"Toutes les classes")
        periods=self.db.periods()
        for c in [self.grade_pe,self.res_pe]:
            old=c.currentText(); c.blockSignals(True); c.clear()
            for p in periods:c.addItem(p["nom"],p["id"])
            i=c.findText(old)
            if i>=0:c.setCurrentIndex(i)
            c.blockSignals(False)
        self.load_students(); self.load_subjects(); self.load_grid(); self.load_results()
        n=self.db.c.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        m=self.db.c.execute("SELECT COUNT(*) FROM subjects").fetchone()[0]
        self.stats.setText(f"ÉLÈVES INSCRITS : {n:,}     |     CLASSES : {len(classes)}     |     MATIÈRES : {m}")
    def add_student(self):
        v=[x.text().strip() for x in self.fields]
        if not v[1] or not v[2] or not self.cl.currentText().strip():
            QMessageBox.warning(self,"Champs requis","Nom, prénom et classe sont obligatoires."); return
        vals=(v[0] or None,v[1],v[2],self.sex.currentText(),v[3],v[4],v[5],v[6],v[7],self.cl.currentText().strip())
        try:self.db.add_student(vals)
        except sqlite3.IntegrityError:
            QMessageBox.warning(self,"Doublon","Ce matricule existe déjà."); return
        for x in self.fields:x.clear()
        self.refresh()
    def add_subject(self):
        if not self.sub_name.text().strip() or not self.sub_cl.currentText().strip():return
        try:self.db.add_subject(self.sub_name.text().strip(),self.sub_co.value(),self.sub_cl.currentText().strip())
        except sqlite3.IntegrityError:
            QMessageBox.warning(self,"Doublon","Cette matière existe déjà dans cette classe."); return
        self.sub_name.clear(); self.refresh()
    def add_period(self):
        n=self.period_name.text().strip()
        if not n:return
        try:self.db.add_period(n)
        except sqlite3.IntegrityError:
            QMessageBox.warning(self,"Doublon","Cette période existe déjà."); return
        self.period_name.clear(); self.refresh()
    def load_students(self):
        if not hasattr(self,"student_table"):return
        cl=self.student_filter.currentText(); rows=self.db.students(None if cl in ("","Toutes les classes") else cl)
        heads=["Matricule","Nom","Prénom","Sexe","Classe","Naissance","Téléphone"]
        self.student_table.setColumnCount(len(heads)); self.student_table.setHorizontalHeaderLabels(heads); self.student_table.setRowCount(len(rows))
        for i,r in enumerate(rows):
            for j,v in enumerate([r["matricule"] or "",r["nom"],r["prenom"],r["sexe"] or "",r["classe"],r["naissance"] or "",r["telephone"] or ""]):self.student_table.setItem(i,j,QTableWidgetItem(str(v)))
        self.student_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    def load_subjects(self):
        if not hasattr(self,"subject_table"):return
        rows=self.db.c.execute("SELECT classe,nom,coefficient FROM subjects ORDER BY classe,nom").fetchall()
        self.subject_table.setColumnCount(3); self.subject_table.setHorizontalHeaderLabels(["Classe","Matière","Coefficient"]); self.subject_table.setRowCount(len(rows))
        for i,r in enumerate(rows):
            for j,v in enumerate(r):self.subject_table.setItem(i,j,QTableWidgetItem(str(v)))
        self.subject_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    def load_grid(self):
        if not hasattr(self,"grid"):return
        cl=self.grade_cl.currentText(); pe=self.grade_pe.currentData(); students=self.db.students(cl) if cl else []; subs=self.db.subjects(cl) if cl else []
        self.grid.blockSignals(True); self.grid.setColumnCount(2+len(subs)); self.grid.setHorizontalHeaderLabels(["Matricule","Élève"]+[s["nom"]+" ×"+str(s["coefficient"]) for s in subs]); self.grid.setRowCount(len(students))
        for i,st in enumerate(students):
            a=QTableWidgetItem(st["matricule"] or ""); a.setData(Qt.UserRole,st["id"]); self.grid.setItem(i,0,a)
            self.grid.setItem(i,1,QTableWidgetItem(st["nom"]+" "+st["prenom"]))
            for j,s in enumerate(subs,2):
                n=self.db.grade(st["id"],s["id"],pe) if pe else None
                item=QTableWidgetItem("" if n is None else str(n)); item.setData(Qt.UserRole,s["id"]); item.setTextAlignment(Qt.AlignCenter); self.grid.setItem(i,j,item)
        self.grid.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents); self.grid.horizontalHeader().setStretchLastSection(True); self.grid.blockSignals(False)
    def save_grade(self,r,c):
        if c<2:return
        item=self.grid.item(r,c)
        if not item or not item.text().strip():return
        try:
            n=float(item.text().replace(",","."))
            if not 0<=n<=20:raise ValueError
            self.db.set_grade(self.grid.item(r,0).data(Qt.UserRole),item.data(Qt.UserRole),self.grade_pe.currentData(),n)
        except (ValueError,TypeError):
            QMessageBox.warning(self,"Note invalide","La note doit être comprise entre 0 et 20."); self.load_grid()
        self.load_results()
    def load_results(self):
        if not hasattr(self,"res_table"):return
        cl=self.res_cl.currentText(); pe=self.res_pe.currentData(); data=[]
        for st in (self.db.students(cl) if cl else []):
            a=self.db.average(st["id"],cl,pe) if pe else None; data.append((st,a))
        data.sort(key=lambda x:(x[1] is None,-(x[1] or 0),x[0]["nom"]))
        heads=["Rang","Matricule","Nom","Prénom","Moyenne /20","Décision"]
        self.res_table.setColumnCount(6); self.res_table.setHorizontalHeaderLabels(heads); self.res_table.setRowCount(len(data)); rank=0
        for i,(st,a) in enumerate(data):
            if a is not None:rank+=1
            decision=("Admis(e)" if a>=5 else "Ajourné(e)") if a is not None else "Non évalué"
            vals=[str(rank) if a is not None else "—",st["matricule"] or "",st["nom"],st["prenom"],"" if a is None else f"{a:.2f}",decision]
            for j,v in enumerate(vals):self.res_table.setItem(i,j,QTableWidgetItem(v))
        self.res_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    def backup(self):
        p,_=QFileDialog.getSaveFileName(self,"Sauvegarder","IBRASY_sauvegarde.db","SQLite (*.db)")
        if p:shutil.copy2(DB,p); QMessageBox.information(self,"Sauvegarde","Sauvegarde terminée.")
    def import_students(self):
        p,_=QFileDialog.getOpenFileName(self,"Importer les élèves","","Excel (*.xlsx)")
        if not p:return
        try:
            wb=load_workbook(p,data_only=True,read_only=True); ws=wb["Inscription"] if "Inscription" in wb.sheetnames else wb.active
            ok=dup=0
            for r in ws.iter_rows(min_row=6,values_only=True):
                if len(r)<4 or not r[2] or not r[3]:continue
                v=(str(r[1]).strip() if r[1] else None,str(r[2]).strip(),str(r[3]).strip(),str(r[4] or ""),str(r[5] or ""),str(r[6] or ""),str(r[7] or ""),str(r[8] or ""),str(r[9] or ""),"Classe à affecter")
                try:self.db.add_student(v);ok+=1
                except sqlite3.IntegrityError:dup+=1
            wb.close();self.refresh();QMessageBox.information(self,"Import",f"{ok} élève(s) importé(s), {dup} doublon(s) ignoré(s). Classe par défaut : Classe à affecter.")
        except Exception as e:QMessageBox.critical(self,"Erreur",str(e))
    def export_students(self):
        p,_=QFileDialog.getSaveFileName(self,"Exporter les inscriptions","Inscriptions.xlsx","Excel (*.xlsx)")
        if not p:return
        wb=Workbook();ws=wb.active;ws.title="Inscriptions";ws.append(["Matricule","Nom","Prénom","Sexe","Classe","Naissance","Lieu","Parent","Téléphone","Observations"])
        for r in self.db.students():ws.append([r["matricule"],r["nom"],r["prenom"],r["sexe"],r["classe"],r["naissance"],r["lieu"],r["parent"],r["telephone"],r["observations"]])
        format_sheet(ws);wb.save(p);QMessageBox.information(self,"Export","Fichier Excel créé.")
    def export_results(self):
        p,_=QFileDialog.getSaveFileName(self,"Exporter les résultats","Resultats.xlsx","Excel (*.xlsx)")
        if not p:return
        wb=Workbook();ws=wb.active;ws.title="Résultats";ws.append(["Rang","Matricule","Nom","Prénom","Moyenne /20","Décision"])
        for i in range(self.res_table.rowCount()):ws.append([self.res_table.item(i,j).text() if self.res_table.item(i,j) else "" for j in range(6)])
        format_sheet(ws);wb.save(p);QMessageBox.information(self,"Export","Résultats exportés.")
    def closeEvent(self,e):self.db.c.close();e.accept()

def format_sheet(ws):
    ws.freeze_panes="A2"
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF");c.fill=PatternFill("solid",fgColor="243B70");c.alignment=Alignment(horizontal="center")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),34)

if __name__=="__main__":
    app=QApplication(sys.argv); win=Window(); win.show(); sys.exit(app.exec())
