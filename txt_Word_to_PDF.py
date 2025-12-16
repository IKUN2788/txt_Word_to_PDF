import sys
import os
import pythoncom
import win32com.client
from docx2pdf import convert as docx2pdf_convert
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QListWidget, QFileDialog, 
                             QProgressBar, QLabel, QMessageBox, QAbstractItemView)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QUrl
from PyQt5.QtGui import QIcon, QDragEnterEvent, QDropEvent
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from xml.sax.saxutils import escape

def convert_txt_to_pdf_reportlab(txt_path, pdf_path):
    # Try to register a Chinese font
    font_name = "SimSun"
    try:
        # Priority 1: Use standard CJK CIDFont (STSong-Light) which handles wrapping better
        try:
            pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
            font_name = 'STSong-Light'
        except Exception:
            # Priority 2: Use Windows system font (SimSun)
            font_path = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "simsun.ttc")
            if not os.path.exists(font_path):
                 font_path = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "simsun.ttf")
            
            if os.path.exists(font_path):
                if font_path.lower().endswith(".ttc"):
                    pdfmetrics.registerFont(TTFont(font_name, font_path, subfontIndex=0))
                else:
                    pdfmetrics.registerFont(TTFont(font_name, font_path))
            else:
                # Fallback to built-in font if Chinese font not found (might display boxes for Chinese)
                font_name = "Helvetica"
    except:
        font_name = "Helvetica"

    # Read text content
    content = ""
    try:
        with open(txt_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        try:
            with open(txt_path, 'r', encoding='gbk') as f:
                content = f.read()
        except:
            raise Exception("Cannot decode text file (not UTF-8 or GBK)")

    doc = SimpleDocTemplate(pdf_path, pagesize=A4,
                            rightMargin=50, leftMargin=50,
                            topMargin=50, bottomMargin=50)
    
    story = []
    style = ParagraphStyle(
        name='Normal',
        fontName=font_name,
        fontSize=12,
        leading=20, # Line spacing
        wordWrap='CJK', # Enable CJK word wrapping
    )

    lines = content.split('\n')
    for line in lines:
        line = line.strip()
        if not line:
            story.append(Spacer(1, 12)) # Add some space for empty lines
            continue
            
        # Escape XML characters for ReportLab Paragraph
        text = escape(line)
        p = Paragraph(text, style)
        story.append(p)
        
    doc.build(story)


class ConverterThread(QThread):
    progress_signal = pyqtSignal(int)
    log_signal = pyqtSignal(str)
    finished_signal = pyqtSignal()

    def __init__(self, files):
        super().__init__()
        self.files = files
        self.is_running = True

    def run(self):
        pythoncom.CoInitialize()
        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = False
        except Exception as e:
            self.log_signal.emit(f"无法初始化 Word: {e}")
            self.finished_signal.emit()
            return

        total_files = len(self.files)
        success_count = 0

        for index, file_path in enumerate(self.files):
            if not self.is_running:
                break
            
            try:
                abs_path = os.path.abspath(file_path)
                file_name = os.path.basename(abs_path)
                self.log_signal.emit(f"正在转换: {file_name}...")
                
                output_path = os.path.splitext(abs_path)[0] + ".pdf"
                
                if os.path.exists(output_path):
                     self.log_signal.emit(f"跳过 (文件已存在): {output_path}")
                else:
                    ext = os.path.splitext(abs_path)[1].lower()
                    if ext in [".doc", ".docx"]:
                        try:
                            docx2pdf_convert(abs_path, output_path)
                            success_count += 1
                            self.log_signal.emit(f"已完成: {output_path}")
                        except Exception as e_docx:
                            self.log_signal.emit(f"使用 docx2pdf 转换出错 {file_path}: {e_docx}，尝试使用 Word 再试一次...")
                            doc = word.Documents.Open(abs_path)
                            doc.SaveAs(output_path, FileFormat=17)
                            doc.Close()
                            success_count += 1
                            self.log_signal.emit(f"已完成: {output_path}")
                    else:
                        # For .txt files, use reportlab directly to avoid Word COM issues
                        try:
                            convert_txt_to_pdf_reportlab(abs_path, output_path)
                            success_count += 1
                            self.log_signal.emit(f"已完成: {output_path}")
                        except Exception as e_txt:
                             self.log_signal.emit(f"Python 转换 TXT 失败: {e_txt}，尝试使用 Word...")
                             doc = word.Documents.Open(abs_path)
                             doc.SaveAs(output_path, FileFormat=17)
                             doc.Close()
                             success_count += 1
                             self.log_signal.emit(f"已完成: {output_path}")

            except Exception as e:
                self.log_signal.emit(f"转换出错 {file_path}: {e}")
            
            self.progress_signal.emit(int((index + 1) / total_files * 100))

        try:
            word.Quit()
        except:
            pass
        
        self.log_signal.emit(f"任务完成。成功转换 {success_count}/{total_files} 个文件。")
        self.finished_signal.emit()

    def stop(self):
        self.is_running = False

class DragDropListWidget(QListWidget):
    files_dropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        files = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isfile(path):
                if path.lower().endswith(('.txt', '.doc', '.docx')):
                    files.append(path)
            elif os.path.isdir(path):
                for root, dirs, filenames in os.walk(path):
                    for filename in filenames:
                        if filename.lower().endswith(('.txt', '.doc', '.docx')):
                            files.append(os.path.join(root, filename))
        
        if files:
            self.files_dropped.emit(files)
        event.acceptProposedAction()

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("TXT/Word 转 PDF 转换器")
        self.resize(600, 500)
        self.setup_ui()
        self.files_to_convert = []
        self.thread = None

    def setup_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)

        # Header
        header_label = QLabel("拖拽 TXT/Word 文件到此处，或使用下方按钮")
        header_label.setAlignment(Qt.AlignCenter)
        header_label.setStyleSheet("font-size: 16px; font-weight: bold; margin-bottom: 10px;")
        layout.addWidget(header_label)

        # File List
        self.file_list = DragDropListWidget(self)
        self.file_list.files_dropped.connect(self.add_files_to_list)
        layout.addWidget(self.file_list)

        # Buttons
        btn_layout = QHBoxLayout()
        
        self.btn_add_files = QPushButton("添加文件")
        self.btn_add_files.clicked.connect(self.add_files_dialog)
        btn_layout.addWidget(self.btn_add_files)

        self.btn_add_folder = QPushButton("添加文件夹")
        self.btn_add_folder.clicked.connect(self.add_folder_dialog)
        btn_layout.addWidget(self.btn_add_folder)

        self.btn_clear = QPushButton("清空列表")
        self.btn_clear.clicked.connect(self.clear_list)
        btn_layout.addWidget(self.btn_clear)

        layout.addLayout(btn_layout)

        # Convert Button
        self.btn_convert = QPushButton("开始转换")
        self.btn_convert.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold; padding: 10px;")
        self.btn_convert.clicked.connect(self.start_conversion)
        layout.addWidget(self.btn_convert)

        # Progress Bar
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        layout.addWidget(self.progress_bar)

        # Log Area (optional, maybe just use status bar or keep it simple)
        self.status_label = QLabel("就绪")
        layout.addWidget(self.status_label)

    def add_files_to_list(self, files):
        for file in files:
            if file not in self.files_to_convert:
                self.files_to_convert.append(file)
                self.file_list.addItem(file)
        self.status_label.setText(f"文件总数: {len(self.files_to_convert)}")

    def add_files_dialog(self):
        files, _ = QFileDialog.getOpenFileNames(self, "选择文件", "", "文档 (*.txt *.doc *.docx)")
        if files:
            self.add_files_to_list(files)

    def add_folder_dialog(self):
        folder = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if folder:
            files = []
            for root, dirs, filenames in os.walk(folder):
                for filename in filenames:
                    if filename.lower().endswith(('.txt', '.doc', '.docx')):
                        files.append(os.path.join(root, filename))
            self.add_files_to_list(files)

    def clear_list(self):
        self.files_to_convert = []
        self.file_list.clear()
        self.status_label.setText("就绪")
        self.progress_bar.setValue(0)

    def start_conversion(self):
        if not self.files_to_convert:
            QMessageBox.warning(self, "警告", "未选择文件！")
            return

        self.btn_convert.setEnabled(False)
        self.btn_add_files.setEnabled(False)
        self.btn_add_folder.setEnabled(False)
        self.btn_clear.setEnabled(False)
        self.file_list.setEnabled(False)

        self.thread = ConverterThread(self.files_to_convert)
        self.thread.progress_signal.connect(self.update_progress)
        self.thread.log_signal.connect(self.update_log)
        self.thread.finished_signal.connect(self.conversion_finished)
        self.thread.start()

    def update_progress(self, val):
        self.progress_bar.setValue(val)

    def update_log(self, message):
        self.status_label.setText(message)

    def conversion_finished(self):
        self.btn_convert.setEnabled(True)
        self.btn_add_files.setEnabled(True)
        self.btn_add_folder.setEnabled(True)
        self.btn_clear.setEnabled(True)
        self.file_list.setEnabled(True)
        QMessageBox.information(self, "完成", "转换过程已完成！")
        self.progress_bar.setValue(100)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())
