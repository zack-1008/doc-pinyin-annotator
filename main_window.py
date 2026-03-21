from PySide6.QtWidgets import QMainWindow, QApplication, QTextEdit, QPushButton, QFileDialog, QVBoxLayout, QHBoxLayout, QWidget, QLabel, QComboBox, QSpinBox, QGroupBox
from PySide6.QtCore import Qt
from pypinyin import lazy_pinyin, Style
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import sys
import os

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

class PinyinApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.initUI()

    def initUI(self):
        self.setWindowTitle('拼音标注工具')
        self.setGeometry(300, 300, 600, 500)

        # 创建组件
        self.font_label = QLabel('拼音字体:')
        self.font_combo = QComboBox()
        self.font_combo.addItems(['MS Mincho', 'SimSun', 'SimHei', 'Microsoft YaHei', 'FangSong'])

        self.size_label = QLabel('拼音大小:')
        self.size_spin = QSpinBox()
        self.size_spin.setRange(9, 24)
        self.size_spin.setValue(11)

        self.output_text = QTextEdit()
        self.output_text.setReadOnly(True)
        self.output_text.setPlaceholderText("处理结果将在此显示...")

        self.word_btn = QPushButton('📁 选择Word文档')
        self.word_btn.setMinimumWidth(200)
        self.word_btn.setMinimumHeight(40)

        # 布局设置
        main_layout = QVBoxLayout()
        main_layout.setSpacing(15)
        main_layout.setContentsMargins(20, 20, 20, 20)

        # 设置区域 - 使用GroupBox
        settings_group = QGroupBox("拼音设置")
        settings_layout = QHBoxLayout()
        settings_layout.setSpacing(10)
        settings_layout.addWidget(self.font_label)
        settings_layout.addWidget(self.font_combo)
        settings_layout.addWidget(self.size_label)
        settings_layout.addWidget(self.size_spin)
        settings_layout.addStretch()
        settings_group.setLayout(settings_layout)

        # 结果区域
        result_group = QGroupBox("处理结果")
        result_layout = QVBoxLayout()
        result_layout.addWidget(self.output_text)
        result_group.setLayout(result_layout)

        main_layout.addWidget(settings_group)
        main_layout.addWidget(result_group, 1)  # stretch factor 1 to fill space
        main_layout.addWidget(self.word_btn, 0, Qt.AlignCenter)

        container = QWidget()
        container.setLayout(main_layout)
        self.setCentralWidget(container)

        # 信号连接
        self.word_btn.clicked.connect(self.handle_word_file)

    def handle_word_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, '选择Word文档', '',
            'Word文档 (*.doc *.docx)'
        )
        if path:
            self.add_pinyin_to_doc(path)

    def convert_doc_to_docx(self, filepath):
        """使用Word COM将.doc转换为.docx"""
        if not HAS_WIN32:
            raise Exception("需要安装pywin32才能读取.doc文件")

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(os.path.abspath(filepath))
            # 保存为.docx格式
            docx_path = filepath + 'x'
            doc.SaveAs(os.path.abspath(docx_path), FileFormat=16)  # 16 = wdFormatXMLDocument
            doc.Close(False)
            return docx_path
        finally:
            word.Quit()

    def add_pinyin_to_doc(self, filepath):
        try:
            # 获取用户选择的字体和大小
            pinyin_font = self.font_combo.currentText()
            pinyin_size = str(self.size_spin.value())

            is_doc = filepath.lower().endswith('.doc')
            is_docx = filepath.lower().endswith('.docx')

            if not is_doc and not is_docx:
                self.output_text.append("请选择Word文档(.doc或.docx)")
                return

            if is_doc:
                # .doc文件:先转换为.docx再处理
                if not HAS_WIN32:
                    raise Exception("需要安装pywin32才能读取.doc文件\n请运行: pip install pywin32")
                self.output_text.append("正在转换.doc文件...")
                docx_path = self.convert_doc_to_docx(filepath)
                self.output_text.append("转换完成,正在添加拼音...")
                # 处理转换后的.docx
                doc = Document(docx_path)
                self._process_docx(doc, pinyin_font, pinyin_size)
                new_path = filepath.replace('.doc', '_带拼音.docx')
                doc.save(new_path)
                self.output_text.append(f"文档已保存至：{new_path}")
                # 删除临时文件
                try:
                    os.remove(docx_path)
                except:
                    pass
            else:
                # .docx文件:直接处理
                doc = Document(filepath)
                self._process_docx(doc, pinyin_font, pinyin_size)
                new_path = filepath.replace('.docx', '_带拼音.docx')
                doc.save(new_path)
                self.output_text.append(f"文档已保存至：{new_path}")

        except Exception as e:
            self.output_text.append(f"发生错误：{str(e)}")
            import traceback
            traceback.print_exc()

    def _process_docx(self, doc, pinyin_font, pinyin_size):
        """处理.docx文件,添加拼音注解"""
        for para in doc.paragraphs:
            if not para.text.strip():
                continue
            original_runs = list(para.runs)
            para.clear()
            for run in original_runs:
                self._add_pinyin_to_run(para, run.text, pinyin_font, pinyin_size)

    def _add_pinyin_to_paragraph(self, para, text, pinyin_font, pinyin_size):
        """为段落添加拼音"""
        for char in text:
            if char.strip():
                self._add_ruby_element(para, char, pinyin_font, pinyin_size)

    def _add_pinyin_to_run(self, para, text, pinyin_font, pinyin_size):
        """为run添加拼音"""
        for char in text:
            if char.strip():
                self._add_ruby_element(para, char, pinyin_font, pinyin_size)

    def _add_ruby_element(self, para, char, pinyin_font, pinyin_size):
        """添加单个ruby元素到段落"""
        pinyin = lazy_pinyin(char, style=Style.TONE)[0]

        # 创建包裹ruby的w:r
        ruby_run = OxmlElement('w:r')

        # w:rPr - 语言设置
        rPr_outer = OxmlElement('w:rPr')
        lang = OxmlElement('w:lang')
        lang.set(qn('w:eastAsia'), 'zh-CN')
        rPr_outer.append(lang)
        ruby_run.append(rPr_outer)

        # 创建Ruby注解
        ruby = OxmlElement('w:ruby')

        # rubyPr - 完整的注解样式
        rubyPr = OxmlElement('w:rubyPr')
        rubyAlign = OxmlElement('w:rubyAlign')
        rubyAlign.set(qn('w:val'), 'distributeSpace')
        rubyPr.append(rubyAlign)
        hps = OxmlElement('w:hps')
        hps.set(qn('w:val'), pinyin_size)
        rubyPr.append(hps)
        hpsRaise = OxmlElement('w:hpsRaise')
        hpsRaise.set(qn('w:val'), '20')
        rubyPr.append(hpsRaise)
        hpsBaseText = OxmlElement('w:hpsBaseText')
        hpsBaseText.set(qn('w:val'), '22')
        rubyPr.append(hpsBaseText)
        lid = OxmlElement('w:lid')
        lid.set(qn('w:val'), 'zh-CN')
        rubyPr.append(lid)
        ruby.append(rubyPr)

        # rt - 拼音部分(在rubyBase之前)
        rt = OxmlElement('w:rt')
        rt_r = OxmlElement('w:r')
        rt_rPr = OxmlElement('w:rPr')
        rt_rFonts = OxmlElement('w:rFonts')
        rt_rFonts.set(qn('w:ascii'), pinyin_font)
        rt_rFonts.set(qn('w:eastAsia'), pinyin_font)
        rt_rFonts.set(qn('w:hAnsi'), pinyin_font)
        rt_rFonts.set(qn('w:hint'), 'eastAsia')
        rt_rPr.append(rt_rFonts)
        rt_sz = OxmlElement('w:sz')
        rt_sz.set(qn('w:val'), pinyin_size)
        rt_rPr.append(rt_sz)
        rt_lang = OxmlElement('w:lang')
        rt_lang.set(qn('w:eastAsia'), 'zh-CN')
        rt_rPr.append(rt_lang)
        rt_r.append(rt_rPr)
        rt_t = OxmlElement('w:t')
        rt_t.text = pinyin
        rt_r.append(rt_t)
        rt.append(rt_r)
        ruby.append(rt)

        # rubyBase - 汉字部分
        rubyBase = OxmlElement('w:rubyBase')
        rb_r = OxmlElement('w:r')
        rb_rPr = OxmlElement('w:rPr')
        rb_rFonts = OxmlElement('w:rFonts')
        rb_rFonts.set(qn('w:hint'), 'eastAsia')
        rb_rPr.append(rb_rFonts)
        rb_lang = OxmlElement('w:lang')
        rb_lang.set(qn('w:eastAsia'), 'zh-CN')
        rb_rPr.append(rb_lang)
        rb_r.append(rb_rPr)
        rb_t = OxmlElement('w:t')
        rb_t.text = char
        rb_r.append(rb_t)
        rubyBase.append(rb_r)
        ruby.append(rubyBase)

        ruby_run.append(ruby)
        para._p.append(ruby_run)

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = PinyinApp()
    window.show()
    sys.exit(app.exec())
