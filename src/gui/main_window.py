"""Minimal PyQt GUI for dedup tool."""
import sys
from pathlib import Path
from typing import Optional

from PyQt5.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QPushButton,
    QLabel,
    QFileDialog,
    QSpinBox,
    QDoubleSpinBox,
    QProgressBar,
    QTextEdit,
    QMessageBox,
    QRadioButton,
)
from PyQt5.QtCore import Qt, QThread, QUrl, pyqtSignal
from PyQt5.QtGui import QDesktopServices

from src.core.dedup import (
    MIN_LEN,
    PARAGRAPH_SIMILARITY_THRESHOLD,
    CompareResult,
    compare_documents,
    export_duplicate_thumbnails,
    build_default_output_name,
)
from src.core.report_docx import (
    export_marked_docx,
    build_docx_output_name,
)


class CompareWorker(QThread):
    """Background worker for document comparison."""
    finished = pyqtSignal(object)
    error = pyqtSignal(str)
    progress = pyqtSignal(str)

    def __init__(self, doc_a: str, doc_b: str, min_len: int, sim_threshold: float):
        super().__init__()
        self.doc_a = doc_a
        self.doc_b = doc_b
        self.min_len = min_len
        self.sim_threshold = sim_threshold

    def run(self):
        try:
            self.progress.emit("开始比较文档...")
            result = compare_documents(self.doc_a, self.doc_b, self.min_len, self.sim_threshold)
            self.finished.emit(result)
        except Exception as e:
            self.error.emit(str(e))


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("文档查重工具")
        self.setMinimumSize(600, 500)
        self.doc_a_path = ""
        self.doc_b_path = ""
        self.worker: Optional[CompareWorker] = None
        self.last_html_path = ""
        self.output_target = "both"
        self.init_ui()

    def init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)

        # File selection
        file_layout = QHBoxLayout()
        self.btn_doc_a = QPushButton("选择文档 A")
        self.btn_doc_a.clicked.connect(lambda: self.select_file("A"))
        self.lbl_doc_a = QLabel("未选择")
        file_layout.addWidget(self.btn_doc_a)
        file_layout.addWidget(self.lbl_doc_a)
        layout.addLayout(file_layout)

        file_layout2 = QHBoxLayout()
        self.btn_doc_b = QPushButton("选择文档 B")
        self.btn_doc_b.clicked.connect(lambda: self.select_file("B"))
        self.lbl_doc_b = QLabel("未选择")
        file_layout2.addWidget(self.btn_doc_b)
        file_layout2.addWidget(self.lbl_doc_b)
        layout.addLayout(file_layout2)

        # Parameters
        param_layout = QHBoxLayout()
        param_layout.addWidget(QLabel("最小重复长度:"))
        self.spin_min_len = QSpinBox()
        self.spin_min_len.setRange(4, 100)
        self.spin_min_len.setValue(MIN_LEN)
        param_layout.addWidget(self.spin_min_len)

        param_layout.addWidget(QLabel("相似度阈值:"))
        self.spin_sim = QDoubleSpinBox()
        self.spin_sim.setRange(0.0, 100.0)
        self.spin_sim.setValue(PARAGRAPH_SIMILARITY_THRESHOLD)
        self.spin_sim.setSuffix("%")
        param_layout.addWidget(self.spin_sim)
        layout.addLayout(param_layout)

        # Output target selection
        target_layout = QHBoxLayout()
        target_layout.addWidget(QLabel("输出标红文档:"))
        self.radio_a = QRadioButton("仅文档 A")
        self.radio_b = QRadioButton("仅文档 B")
        self.radio_both = QRadioButton("文档 A 和 B")
        self.radio_both.setChecked(True)
        self.radio_a.toggled.connect(self._on_target_changed)
        self.radio_b.toggled.connect(self._on_target_changed)
        self.radio_both.toggled.connect(self._on_target_changed)
        target_layout.addWidget(self.radio_a)
        target_layout.addWidget(self.radio_b)
        target_layout.addWidget(self.radio_both)
        layout.addLayout(target_layout)

        # Run button
        self.btn_run = QPushButton("开始查重")
        self.btn_run.clicked.connect(self.run_compare)
        layout.addWidget(self.btn_run)

        # Open HTML report button
        self.btn_open_html = QPushButton("查看 HTML 报告")
        self.btn_open_html.clicked.connect(self.open_html_report)
        self.btn_open_html.setEnabled(False)
        layout.addWidget(self.btn_open_html)

        # Progress
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 0)  # Indeterminate
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)

        # Log
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        layout.addWidget(self.log_text)

    def _on_target_changed(self):
        if self.radio_a.isChecked():
            self.output_target = "a"
        elif self.radio_b.isChecked():
            self.output_target = "b"
        elif self.radio_both.isChecked():
            self.output_target = "both"

    def select_file(self, side: str):
        path, _ = QFileDialog.getOpenFileName(
            self, f"选择文档 {side}", "", "文档文件 (*.docx *.doc *.pdf);;所有文件 (*)"
        )
        if path:
            if side == "A":
                self.doc_a_path = path
                self.lbl_doc_a.setText(Path(path).name)
            else:
                self.doc_b_path = path
                self.lbl_doc_b.setText(Path(path).name)

    def log(self, msg: str):
        self.log_text.append(msg)

    def run_compare(self):
        if not self.doc_a_path or not self.doc_b_path:
            QMessageBox.warning(self, "错误", "请先选择两个文档")
            return

        self.btn_run.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.log_text.clear()

        self.worker = CompareWorker(
            self.doc_a_path,
            self.doc_b_path,
            self.spin_min_len.value(),
            self.spin_sim.value(),
        )
        self.worker.finished.connect(self.on_compare_done)
        self.worker.error.connect(self.on_compare_error)
        self.worker.progress.connect(self.log)
        self.worker.start()

    def on_compare_done(self, result: CompareResult):
        self.progress_bar.setVisible(False)
        self.btn_run.setEnabled(True)

        # Export thumbnails
        output_md = build_default_output_name(self.doc_a_path, self.doc_b_path)
        thumb_dir, image_thumbs = export_duplicate_thumbnails(
            result.image_matches, result.image_map_a, result.image_map_b, output_md
        )
        result.image_thumbs = image_thumbs

        self.log(f"比较完成！")
        self.log(f"文本重复段落: {len(result.paragraph_matches)}")
        self.log(f"重复图片: {len(result.image_matches)}")
        self.log(f"页码模式 A: {result.page_mode_a}")
        self.log(f"页码模式 B: {result.page_mode_b}")

        # Export marked DOCX based on radio button selection
        output_dir = Path(output_md).parent
        if self.output_target in ("a", "both"):
            word_a = build_docx_output_name(self.doc_a_path, str(output_dir), "A")
            export_marked_docx(result, word_a, "A")
            self.log(f"标红 Word A: {word_a}")
        if self.output_target in ("b", "both"):
            word_b = build_docx_output_name(self.doc_b_path, str(output_dir), "B")
            export_marked_docx(result, word_b, "B")
            self.log(f"标红 Word B: {word_b}")

        # Generate Markdown
        from src.cli import generate_markdown
        markdown = generate_markdown(result, self.doc_a_path, self.doc_b_path, self.spin_min_len.value(), output_md)
        with open(output_md, "w", encoding="utf-8") as f:
            f.write(markdown)
        self.log(f"Markdown 报告已生成: {output_md}")

        # Generate HTML
        output_html = output_md.replace(".md", ".html")
        from src.core.report_html import generate_html
        html_content = generate_html(result, self.doc_a_path, self.doc_b_path, self.spin_min_len.value(), output_html)
        with open(output_html, "w", encoding="utf-8") as f:
            f.write(html_content)
        self.last_html_path = output_html
        self.btn_open_html.setEnabled(True)
        self.log(f"HTML 报告已生成: {output_html}")
        self.log(f"缩略图目录: {thumb_dir}")

        QMessageBox.information(self, "完成", f"查重完成！\nHTML 报告: {output_html}")

        # Clean up any temp files from .doc/.pdf conversion
        result.clean_up_temp_docs()

    def on_compare_error(self, error: str):
        self.progress_bar.setVisible(False)
        self.btn_run.setEnabled(True)
        self.log(f"错误: {error}")
        QMessageBox.critical(self, "错误", f"比较失败:\n{error}")

    def open_html_report(self):
        if self.last_html_path and Path(self.last_html_path).exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_html_path))
        else:
            QMessageBox.warning(self, "错误", "HTML 报告不存在，请先运行查重。")


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
