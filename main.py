import sys
from pathlib import Path
from PySide6.QtCore import QThread, Signal, QUrl
from PySide6.QtGui import QTextCursor, QDesktopServices
from PySide6.QtWidgets import (QApplication,QWidget,QFileDialog,QVBoxLayout,QHBoxLayout,QLabel,QLineEdit,QPushButton,QListWidget,QTextEdit,QRadioButton,QGroupBox,QMessageBox)
from core import run_extraction, parse_mm_aaaa

class Worker(QThread):
    message=Signal(str); success=Signal(list); failure=Signal(str)
    def __init__(self,params):
        super().__init__(); self.params=params
    def run(self):
        try: self.success.emit([str(p) for p in run_extraction(**self.params,log=self.message.emit)])
        except Exception as e: self.failure.emit(str(e))

class App(QWidget):
    def __init__(self):
        super().__init__(); self.setWindowTitle('ExtratorFF — Fichas Financeiras'); self.resize(820,680); self.worker=None
        layout=QVBoxLayout(self)
        self.fields=QGroupBox('Configuração da extração'); layout.addWidget(self.fields); form=QVBoxLayout(self.fields)
        form.addWidget(QLabel('Arquivos PDF')); self.pdfs=QListWidget(); form.addWidget(self.pdfs)
        row=QHBoxLayout(); form.addLayout(row)
        self.button(row,'Adicionar PDFs…',self.add_pdfs); self.button(row,'Remover selecionados',self.remove_pdfs); self.button(row,'Limpar',self.pdfs.clear)
        row=QHBoxLayout(); form.addLayout(row)
        self.ini=QLineEdit(); self.fim=QLineEdit()
        for label,field in [('Início',self.ini),('Fim',self.fim)]:
            row.addWidget(QLabel(label)); field.setPlaceholderText('mm/aaaa'); row.addWidget(field)
        form.addWidget(QLabel('Rubricas (uma por linha)')); self.rub=QTextEdit(); self.rub.setPlaceholderText('Vencimento básico\nAuxílio-transporte'); form.addWidget(self.rub)
        row=QHBoxLayout(); form.addLayout(row); self.h=QRadioButton('Horizontal'); self.v=QRadioButton('Vertical'); self.h.setChecked(True); row.addWidget(self.h); row.addWidget(self.v)
        row=QHBoxLayout(); form.addLayout(row); self.out=QLineEdit(); self.out.setPlaceholderText('Pasta de saída'); row.addWidget(self.out); self.button(row,'Escolher pasta…',self.choose_out)
        row=QHBoxLayout(); layout.addLayout(row); self.go=self.button(row,'Gerar .xlsx',self.start); self.button(row,'Abrir pasta de saída',self.open_out)
        self.log=QTextEdit(); self.log.setReadOnly(True); layout.addWidget(self.log)
    def button(self,row,text,slot):
        b=QPushButton(text); b.clicked.connect(slot); row.addWidget(b); return b
    def add_pdfs(self):
        paths,_=QFileDialog.getOpenFileNames(self,'Selecionar PDFs','','PDF (*.pdf)')
        existing={self.pdfs.item(i).text() for i in range(self.pdfs.count())}
        for p in paths:
            if p not in existing: self.pdfs.addItem(p)
    def remove_pdfs(self):
        for item in self.pdfs.selectedItems(): self.pdfs.takeItem(self.pdfs.row(item))
    def choose_out(self):
        p=QFileDialog.getExistingDirectory(self,'Pasta de saída');
        if p: self.out.setText(p)
    def open_out(self):
        p=self.out.text().strip()
        if p and Path(p).is_dir(): QDesktopServices.openUrl(QUrl.fromLocalFile(p))
    def append_log(self,text):
        self.log.moveCursor(QTextCursor.MoveOperation.End); self.log.insertPlainText(text+'\n'); self.log.moveCursor(QTextCursor.MoveOperation.End)
    def start(self):
        paths=[self.pdfs.item(i).text() for i in range(self.pdfs.count())]; rub=list(dict.fromkeys(r.strip() for r in self.rub.toPlainText().splitlines() if r.strip())); out=self.out.text().strip()
        try:
            sm,sy=parse_mm_aaaa(self.ini.text()); em,ey=parse_mm_aaaa(self.fim.text())
            if (sy,sm)>(ey,em): raise ValueError('Período invertido.')
            if not paths or not rub or not out: raise ValueError('Preencha PDFs, rubricas e pasta de saída.')
        except ValueError as e: QMessageBox.warning(self,'Atenção',str(e)); return
        self.fields.setEnabled(False); self.go.setEnabled(False); self.log.clear()
        self.worker=Worker(dict(pdf_paths=paths,inicio_mm_aaaa=self.ini.text(),fim_mm_aaaa=self.fim.text(),rubricas=rub,orient='v' if self.v.isChecked() else 'h',out_dir=out))
        self.worker.message.connect(self.append_log); self.worker.success.connect(self.done); self.worker.failure.connect(self.error); self.worker.finished.connect(self.unlock); self.worker.start()
    def done(self,paths): QMessageBox.information(self,'Concluído',f'{len(paths)} arquivo(s) gerado(s). Confira os avisos e os valores.')
    def error(self,msg): self.append_log(msg); QMessageBox.critical(self,'Erro',msg)
    def unlock(self): self.fields.setEnabled(True); self.go.setEnabled(True)
    def closeEvent(self,event):
        if self.worker and self.worker.isRunning(): event.ignore(); QMessageBox.warning(self,'Aguarde','Extração em andamento.')
        else: event.accept()

if __name__=='__main__':
    app=QApplication(sys.argv); window=App(); window.show(); sys.exit(app.exec())
