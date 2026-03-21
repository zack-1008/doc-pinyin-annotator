from PySide6.QtWidgets import QMainWindow, QApplication, QTextEdit, QPushButton, QFileDialog, QVBoxLayout, QHBoxLayout, QWidget, QLabel, QComboBox, QSpinBox, QGroupBox
from PySide6.QtCore import Qt
from pypinyin import lazy_pinyin, Style
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import sys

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
        path, _ = QFileDialog.getOpenFileName(self, '选择Word文档', '', 'Word文档 (*.docx)')
        if path:
            self.add_pinyin_to_doc(path)

    def add_pinyin_to_doc(self, filepath):
        try:
            # 获取用户选择的字体和大小
            pinyin_font = self.font_combo.currentText()
            pinyin_size = str(self.size_spin.value())

            doc = Document(filepath)

            for para in doc.paragraphs:
                if not para.text.strip():
                    continue

                original_runs = list(para.runs)
                para.clear()

                for run in original_runs:
                    for char in run.text:
                        # 获取拼音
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

            new_path = filepath.replace('.docx', '_带拼音.docx')
            doc.save(new_path)
            self.output_text.append(f"文档已保存至：{new_path}")
        except Exception as e:
            self.output_text.append(f"发生错误：{str(e)}")
            import traceback
            traceback.print_exc()

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = PinyinApp()
    window.show()
    sys.exit(app.exec())
