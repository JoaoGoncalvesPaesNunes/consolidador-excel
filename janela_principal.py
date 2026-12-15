import json, traceback, logging
from pathlib import Path
from PySide6.QtCore import QObject, Signal, QThread, Qt
from PySide6.QtWidgets import (QMainWindow,QWidget,QVBoxLayout,QHBoxLayout,QPushButton,QLabel,QFileDialog,QComboBox,QSpinBox,QTableWidget,QTableWidgetItem,QListWidget,QListWidgetItem,QPlainTextEdit,QMessageBox,QTabWidget,QCheckBox,QHeaderView)
from core.leitor_excel import inspect,ORIGEM
from core.pipeline import schema,run
from core.identificador_colunas import suggest
from core.exportador import export
from configuracoes.gerenciador_perfis import save,load

class Worker(QObject):
    done=Signal(object); error=Signal(str); finished=Signal()
    def __init__(self,fn): super().__init__(); self.fn=fn
    def work(self):
        try: self.done.emit(self.fn())
        except Exception as e: logging.exception('Processamento'); self.error.emit(str(e))
        finally: self.finished.emit()

class Drop(QPushButton):
    chosen=Signal(str)
    def __init__(self,text):
        super().__init__(text); self.setAcceptDrops(True); self.setMinimumHeight(100); self.clicked.connect(self.pick)
    def pick(self):
        p,_=QFileDialog.getOpenFileName(self,'Selecionar Excel','','Excel (*.xlsx *.xlsm)')
        if p: self.chosen.emit(p)
    def dragEnterEvent(self,e):
        if e.mimeData().hasUrls(): e.acceptProposedAction()
    def dropEvent(self,e):
        urls=e.mimeData().urls()
        if len(urls)==1: self.chosen.emit(urls[0].toLocalFile())

class Window(QMainWindow):
    def __init__(self):
        super().__init__(); self.setWindowTitle('Consolidador Inteligente de Excel • 1.0'); self.resize(1250,800); self.paths={}; self.result=None; self.busy=False
        root=QWidget(); self.setCentralWidget(root); layout=QHBoxLayout(root); self.nav=QListWidget(); self.nav.addItems(['1  Importação','2  Abas','3  Mapeamento','4  Regras','5  Prévia e exportação']); self.nav.setFixedWidth(190); layout.addWidget(self.nav); self.tabs=QTabWidget(); self.tabs.tabBar().hide(); layout.addWidget(self.tabs); self.nav.currentRowChanged.connect(self.tabs.setCurrentIndex)
        self.pages=[]
        for _ in range(5):
            p=QWidget(); l=QVBoxLayout(p); self.tabs.addTab(p,''); self.pages.append(l)
        for key,title in [('model','EXCEL MODELO'),('source','EXCEL DE ENTRADA')]:
            d=Drop(title+'\nArraste aqui ou clique'); self.pages[0].addWidget(d); d.chosen.connect(lambda p,k=key,d=d:self.import_file(k,p,d))
        self.pages[0].addStretch(); self.model_sheet=QComboBox(); self.model_header=QSpinBox(); self.model_header.setRange(1,100000); self.pages[1].addWidget(QLabel('Aba do modelo e linha de cabeçalho')); self.pages[1].addWidget(self.model_sheet); self.pages[1].addWidget(self.model_header); self.sheet_table=QTableWidget(0,3); self.sheet_table.setHorizontalHeaderLabels(['Usar / Aba','Cabeçalho','Dimensão']); self.pages[1].addWidget(self.sheet_table); self.btn(1,'Gerar sugestões',self.suggest_all)
        self.mapping=QTableWidget(0,6); self.mapping.setHorizontalHeaderLabels(['Aba','Destino','Origem escolhida','Confiança','Exemplos','Confirmação']); self.mapping.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch); self.pages[2].addWidget(self.mapping); self.btn(2,'Confirmar todas as escolhas atuais',self.confirm_all)
        self.pages[3].addWidget(QLabel('Configuração avançada (JSON). Etapas vazias = empilhamento. Consulte README.')); self.rules=QPlainTextEdit(json.dumps({'steps':[],'extra':[],'required':[],'group':None},indent=2)); self.pages[3].addWidget(self.rules); self.btn(3,'Salvar perfil',self.save_profile); self.btn(3,'Carregar perfil',self.load_profile); self.btn(3,'Excluir perfil',self.delete_profile); self.btn(3,'Processar e validar',self.process)
        self.summary=QLabel('Nenhum resultado'); self.pages[4].addWidget(self.summary); self.preview=QTableWidget(); self.pages[4].addWidget(self.preview); self.validation=QPlainTextEdit(); self.validation.setReadOnly(True); self.pages[4].addWidget(self.validation); self.btn(4,'Exportar resultado revisado',self.export_result); self.nav.setCurrentRow(0)
        self.setStyleSheet('QMainWindow,QWidget {background:#f5f7fb;color:#17243a;} QPushButton {background:#155e75;color:white;padding:10px;border-radius:6px;} QPushButton:disabled {background:#8796a5;} QTableWidget,QPlainTextEdit,QComboBox,QSpinBox,QListWidget {background:white;border:1px solid #cbd5e1;} QLabel {padding:5px;}')
    def btn(self,page,text,fn):
        b=QPushButton(text); b.clicked.connect(fn); self.pages[page].addWidget(b)
    def error(self,msg): QMessageBox.critical(self,'Consolidador',msg)
    def job(self,fn,done):
        if self.busy: return
        self.busy=True; self.centralWidget().setEnabled(False); self.statusBar().showMessage('Processando…'); self.thread=QThread(self); self.worker=Worker(fn); self.worker.moveToThread(self.thread); self.thread.started.connect(self.worker.work); self.worker.done.connect(done); self.worker.error.connect(self.error); self.worker.finished.connect(self.thread.quit); self.worker.finished.connect(self.worker.deleteLater); self.thread.finished.connect(self.unlock); self.thread.finished.connect(self.thread.deleteLater); self.thread.start()
    def unlock(self): self.busy=False; self.centralWidget().setEnabled(True); self.statusBar().showMessage('Pronto')
    def closeEvent(self,e):
        if self.busy: e.ignore()
        else: e.accept()
    def import_file(self,k,p,d):
        self.result=None
        def done(info):
            self.paths[k]=p; d.setText(f'{Path(p).name}\n{len(info)} abas | {sum(x[1] for x in info)} linhas | até {max(x[2] for x in info)} colunas\nImportado'); self.mapping.setRowCount(0)
            if k=='model': self.model_sheet.clear(); self.model_sheet.addItems([x[0] for x in info])
            else:
                self.sheet_table.setRowCount(len(info))
                for i,(name,r,c) in enumerate(info):
                    it=QTableWidgetItem(name); it.setFlags(it.flags()|Qt.ItemFlag.ItemIsUserCheckable); it.setCheckState(Qt.CheckState.Unchecked); self.sheet_table.setItem(i,0,it); sp=QSpinBox(); sp.setRange(1,100000); self.sheet_table.setCellWidget(i,1,sp); self.sheet_table.setItem(i,2,QTableWidgetItem(f'{r} × {c}'))
        self.job(lambda:inspect(p),done)
    def base(self):
        if set(self.paths)!={'model','source'}: raise ValueError('Importe ambos os arquivos')
        sheets={self.sheet_table.item(i,0).text():self.sheet_table.cellWidget(i,1).value() for i in range(self.sheet_table.rowCount()) if self.sheet_table.item(i,0).checkState()==Qt.CheckState.Checked}
        if not sheets: raise ValueError('Selecione abas de entrada')
        return {'version':1,'model_sheet':self.model_sheet.currentText(),'model_header':self.model_header.value(),'sheets':sheets}
    def suggest_all(self,profile=None):
        try: cfg=self.base()
        except Exception as e: self.error(str(e)); return
        self.result=None
        def done(data):
            cols,frames=data; self.mapping.setRowCount(0)
            for s,df in frames.items():
                choices=[c for c in df if c!=ORIGEM]
                for target in cols:
                    c,score,status=suggest(target,choices); i=self.mapping.rowCount(); self.mapping.insertRow(i)
                    for j,v in [(0,s),(1,target),(3,str(score)+'% — '+status),(4,str(df[c].dropna().head(3).tolist()) if c else '')]:
                        it=QTableWidgetItem(v); it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable); self.mapping.setItem(i,j,it)
                    cb=QComboBox(); cb.addItem('(vazio)',None)
                    for v in choices: cb.addItem(v,v)
                    cb.setCurrentIndex(cb.findData(c)); self.mapping.setCellWidget(i,2,cb); check=QCheckBox('Revisado'); check.setChecked(False); cb.currentIndexChanged.connect(lambda _,check=check:check.setChecked(False)); self.mapping.setCellWidget(i,5,check)
            self.nav.setCurrentRow(2)
        self.job(lambda:schema(self.paths['model'],self.paths['source'],cfg),done)
    def confirm_all(self):
        if QMessageBox.question(self,'Confirmação','Você revisou todas as associações, inclusive as ambíguas?')==QMessageBox.StandardButton.Yes:
            for i in range(self.mapping.rowCount()): self.mapping.cellWidget(i,5).setChecked(True)
    def config(self):
        cfg=self.base(); rules=json.loads(self.rules.toPlainText()); cfg.update({k:rules[k] for k in ('steps','extra','required','group') if k in rules}); cfg['mapping']={}
        for i in range(self.mapping.rowCount()):
            if not self.mapping.cellWidget(i,5).isChecked(): raise ValueError('Revise todos os mapeamentos')
            s=self.mapping.item(i,0).text(); t=self.mapping.item(i,1).text(); cfg['mapping'].setdefault(s,{})[t]=self.mapping.cellWidget(i,2).currentData()
        if set(cfg['mapping'])!=set(cfg['sheets']): raise ValueError('Gere novamente os mapeamentos')
        return cfg
    def process(self):
        self.result=None
        try: cfg=self.config()
        except Exception as e: self.error(str(e)); return
        def done(r):
            self.result=(cfg,r,dict(self.paths)); f,rejected,issues,log=r; self.summary.setText(f"Entrada: {log['Registros entrada']} | Saída: {len(f)} | Rejeitados: {len(rejected)} | Ocorrências: {len(issues)} | Abas: {len(cfg['sheets'])}"); self.preview.setColumnCount(len(f.columns)); self.preview.setHorizontalHeaderLabels(list(f.columns)); self.preview.setRowCount(min(100,len(f)))
            for i,row in enumerate(f.head(100).itertuples(index=False,name=None)):
                for j,v in enumerate(row): self.preview.setItem(i,j,QTableWidgetItem(str(v) if v is not None else ''))
            self.validation.setPlainText('\n'.join(map(str,issues[:500]))); self.nav.setCurrentRow(4)
        self.job(lambda:run(self.paths['model'],self.paths['source'],cfg),done)
    def export_result(self):
        if not self.result: self.error('Processe primeiro'); return
        cfg,r,paths=self.result
        try:
            if cfg!=self.config() or paths!=self.paths: raise ValueError('Configuração mudou; reprocesse')
        except Exception as e: self.error(str(e)); return
        p,_=QFileDialog.getSaveFileName(self,'Novo Excel','','Excel (*.xlsx)')
        if p:
            if not p.lower().endswith('.xlsx'): p+='.xlsx'
            self.job(lambda:export(p,paths['model'],paths['source'],cfg['model_sheet'],cfg['model_header'],*r[:3],cfg['mapping'],r[3]),lambda _:QMessageBox.information(self,'Exportação','Arquivo gerado.'))
    def save_profile(self):
        try:
            cfg=self.config(); p,_=QFileDialog.getSaveFileName(self,'Salvar perfil','','JSON (*.json)')
            if p: save(p,cfg)
        except Exception as e: self.error(str(e))
    def load_profile(self):
        try:
            p,_=QFileDialog.getOpenFileName(self,'Carregar perfil','','JSON (*.json)')
            if not p:return
            cfg=load(p)
            if self.base()!= {k:cfg[k] for k in ('version','model_sheet','model_header','sheets')}: raise ValueError('Seleção incompatível com perfil; ajuste as abas/cabeçalhos')
            if not self.mapping.rowCount(): raise ValueError('Gere sugestões antes de carregar perfil')
            pending=[]
            for i in range(self.mapping.rowCount()):
                s=self.mapping.item(i,0).text(); t=self.mapping.item(i,1).text(); cb=self.mapping.cellWidget(i,2); idx=cb.findData(cfg['mapping'][s][t]);
                if idx<0: raise ValueError('Coluna do perfil ausente')
                pending.append((i,cb,idx))
            for i,cb,idx in pending: cb.setCurrentIndex(idx); self.mapping.cellWidget(i,5).setChecked(False)
            self.rules.setPlainText(json.dumps({k:cfg.get(k) for k in ('steps','extra','required','group')},ensure_ascii=False,indent=2)); self.result=None
        except Exception as e: self.error(str(e))
    def delete_profile(self):
        p,_=QFileDialog.getOpenFileName(self,'Excluir perfil','','JSON (*.json)')
        if p and QMessageBox.question(self,'Excluir',p)==QMessageBox.StandardButton.Yes:
            try: load(p); Path(p).unlink()
            except Exception as e: self.error(str(e))
