# from asyncio import tasks
from datetime import datetime
import sys
import os

from PyQt5.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QHBoxLayout,
    QVBoxLayout,
    QPushButton,
    QLabel,
    QTextEdit,
    QFileDialog,
    QFrame,
    QGridLayout,
    QComboBox,  # Template modu seçimi için eklendi
)

from PyQt5.QtCore import Qt, QThread, pyqtSignal

from cta_button import run_cta_check
from url_updated import validate_url_positions
from copy_check_updated import run_copy_check
from stock_check_updated import run_stock_check
from redirect_check_updated import run_redirect_check
from event_check_updated import run_event_module_check
from grammar_module import run_grammar_check
from region_check import run_region_check
from preheader_subjectline import run_preheader_check
from rules_capitals import run_exceptional_case_check


# ================= WORKER =================
class Worker(QThread):

    log = pyqtSignal(str)
    finished_signal = pyqtSignal()

    def __init__(self, tasks):
        super().__init__()
        self.tasks = tasks

    def run(self):

        # self.log.emit(" Pipeline started")

        # for name, fn in self.tasks:

        #     try:
        #         self.log.emit(f"▶ {name}")

        #         fn()

        #         self.log.emit(f"✔ {name} done")

        #     except Exception as e:
        #         self.log.emit(f"❌ {name}: {e}")

        # self.log.emit("✅ Finished")
        # self.finished_signal.emit()

        

        start_time = datetime.now()

        self.log.emit(
            f"Pipeline started at: {start_time.strftime('%H:%M:%S')}"
        )

        for name, fn in self.tasks:

            try:
                self.log.emit(f"▶ {name}")

                fn()

                self.log.emit(f"✔ {name} done")

            except Exception as e:
                self.log.emit(f"❌ {name}: {e}")

        end_time = datetime.now()
        duration = end_time - start_time

        self.log.emit(
            f"🏁 Pipeline finished at: {end_time.strftime('%H:%M:%S')}"
        )

        self.log.emit(
            f"⏱ Total duration: {str(duration).split('.')[0]}"
        )

        self.finished_signal.emit()

# ================= PROCESS CARD =================
class ProcessCard(QFrame):

    def __init__(self, title, state=True):
        super().__init__()

        self.state = state

        self.setFixedHeight(85)

        self.setStyleSheet("""
            QFrame {
                background: white;
                border-radius: 16px;
                border: 1px solid #e5e7eb;
            }
        """)

        layout = QHBoxLayout()
        layout.setContentsMargins(18, 18, 18, 18)

        self.setLayout(layout)

        self.label = QLabel(title)

        self.label.setStyleSheet("""
            font-size:14px;
            font-weight:600;
            color:#111827;
        """)

        self.btn = QPushButton()

        self.btn.setFixedWidth(90)
        self.btn.setCursor(Qt.PointingHandCursor)

        self.btn.clicked.connect(self.toggle)

        self.update_style()

        layout.addWidget(self.label)
        layout.addStretch()
        layout.addWidget(self.btn)

    def toggle(self):

        self.state = not self.state
        self.update_style()

    def update_style(self):

        if self.state:

            self.btn.setText("ACTIVE")

            self.btn.setStyleSheet("""
                QPushButton {
                    background:#2563eb;
                    color:white;
                    border:none;
                    border-radius:10px;
                    padding:8px;
                    font-weight:600;
                }

                QPushButton:hover {
                    background:#1d4ed8;
                }
            """)

        else:

            self.btn.setText("OFF")

            self.btn.setStyleSheet("""
                QPushButton {
                    background:#e5e7eb;
                    color:#111827;
                    border:none;
                    border-radius:10px;
                    padding:8px;
                    font-weight:600;
                }

                QPushButton:hover {
                    background:#d1d5db;
                }
            """)


def get_app_path():
    """EXE çalışıyorsa bulunduğu klasörü, .py çalışıyorsa scriptin klasörünü verir."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

# ================= MAIN WINDOW =================
class Dashboard(QMainWindow):

    def __init__(self):
        super().__init__()

        self.setWindowTitle("QA Dashboard")
        self.setGeometry(120, 80, 900, 780)

        self.excel = ""
        self.html = ""
        self.mail = ""

        self.init_ui()

    # ================= UI =================
    def init_ui(self):

        self.setStyleSheet("""
            QMainWindow {
                background:#f3f4f6;
            }
        """)

        root = QWidget()
        self.setCentralWidget(root)

        main_layout = QHBoxLayout()
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(20)

        root.setLayout(main_layout)

        # ======================================================
        # SIDEBAR
        # ======================================================
        sidebar = QFrame()
        sidebar.setFixedWidth(190)
        sidebar.setStyleSheet("""
            QFrame {
                background:#111827;
                border-radius:18px;
            }
        """)

        sidebar_layout = QVBoxLayout()
        sidebar_layout.setContentsMargins(18, 18, 18, 18)
        sidebar_layout.setSpacing(12)
        sidebar.setLayout(sidebar_layout)

        menu_title = QLabel("MENU")
        menu_title.setStyleSheet("""
            color:#9ca3af;
            font-size:12px;
            font-weight:600;
            letter-spacing:1px;
        """)
        sidebar_layout.addWidget(menu_title)

        def sidebar_button(text, fn):
            btn = QPushButton(text)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setStyleSheet("""
                QPushButton {
                    background:transparent;
                    color:white;
                    border:none;
                    text-align:left;
                    padding:12px;
                    border-radius:10px;
                    font-size:13px;
                    font-weight:500;
                }
                QPushButton:hover {
                    background:#1f2937;
                }
            """)
            btn.clicked.connect(fn)
            return btn

        sidebar_layout.addWidget(sidebar_button("📄 Select Excel", self.pick_excel))
        sidebar_layout.addWidget(sidebar_button("🌐 Select HTML", self.pick_html))
        sidebar_layout.addWidget(sidebar_button("✉ Select Mails", self.pick_mail))

        # --- TEMPLATE MODE SELECTION (Eklendi) ---
        template_title = QLabel("Campaign Type")
        template_title.setStyleSheet("""
            color:#9ca3af;
            font-size:11px;
            font-weight:600;
            letter-spacing:1px;
            margin-top:15px;
        """)
        sidebar_layout.addWidget(template_title)

        self.combo_template = QComboBox()
        self.combo_template.addItems(["Alpha Universe", "Generics"])
        self.combo_template.setStyleSheet("""
            QComboBox {
                background: #1f2937;
                color: white;
                border: 1px solid #374151;
                border-radius: 8px;
                padding: 6px;
                font-size: 12px;
            }
            QComboBox QAbstractItemView {
                background: #1f2937;
                color: white;
                selection-background-color: #2563eb;
            }
        """)
        sidebar_layout.addWidget(self.combo_template)

        # RUN BUTTON
        self.run_btn = QPushButton("RUN PIPELINE")
        self.run_btn.setCursor(Qt.PointingHandCursor)
        self.run_btn.setStyleSheet("""
            QPushButton {
                background:#2563eb;
                color:white;
                border:none;
                border-radius:12px;
                padding:14px;
                font-size:13px;
                font-weight:700;
                margin-top:15px;
            }
            QPushButton:hover {
                background:#1d4ed8;
            }
        """)
        self.run_btn.clicked.connect(self.run_pipeline)
        sidebar_layout.addWidget(self.run_btn)

        sidebar_layout.addStretch()

        # ======================================================
        # CENTER AREA
        # ======================================================
        center_widget = QWidget()
        center_layout = QVBoxLayout()
        center_layout.setSpacing(18)
        center_widget.setLayout(center_layout)

        # ======================================================
        # HEADER
        # ======================================================
        header = QFrame()
        header.setStyleSheet("""
            QFrame {
                background:white;
                border-radius:18px;
            }
        """)

        header_layout = QHBoxLayout()
        header_layout.setContentsMargins(25, 20, 25, 20)
        header.setLayout(header_layout)

        title_layout = QVBoxLayout()
        main_title = QLabel("QA SYSTEM")
        main_title.setStyleSheet("""
            font-size:30px;
            font-weight:700;
            color:#111827;
        """)

        sub_title = QLabel("Automation Dashboard")
        sub_title.setStyleSheet("""
            font-size:13px;
            color:#6b7280;
        """)

        title_layout.addWidget(main_title)
        title_layout.addWidget(sub_title)
        header_layout.addLayout(title_layout)
        header_layout.addStretch()

        center_layout.addWidget(header)

        # ======================================================
        # CARDS GRID
        # ======================================================
        grid_widget = QFrame()
        grid_widget.setStyleSheet("QFrame { background:transparent; }")
        grid = QGridLayout()
        grid.setSpacing(18)
        grid_widget.setLayout(grid)

        self.cards = {
            "cta": ProcessCard("CTA Check", True),
            "url": ProcessCard("URL Check", True),
            "copy": ProcessCard("Copy Check", True),
            "stock": ProcessCard("Stock Check", True),
            "redirect": ProcessCard("Redirect Check", True),
            "event": ProcessCard("Event Check", True),
            "grammar": ProcessCard("Grammar Check", True),
            "region": ProcessCard("Region Check", True),
            "preheader": ProcessCard("Preheader - Subjectline Check", True),
            "exceptional": ProcessCard("Exceptional Cases", True),
        }

        keys = list(self.cards.keys())
        for i, k in enumerate(keys):
            grid.addWidget(self.cards[k], i // 2, i % 2)

        center_layout.addWidget(grid_widget)

        # ======================================================
        # TERMINAL / LOG
        # ======================================================
        terminal_frame = QFrame()
        terminal_frame.setStyleSheet("""
            QFrame {
                background:#0b1220;
                border-radius:18px;
            }
        """)

        terminal_layout = QVBoxLayout()
        terminal_layout.setContentsMargins(15, 15, 15, 15)
        terminal_frame.setLayout(terminal_layout)

        terminal_title = QLabel("SYSTEM LOG")
        terminal_title.setStyleSheet("""
            color:#9ca3af;
            font-size:12px;
            font-weight:600;
            letter-spacing:1px;
        """)

        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setStyleSheet("""
            QTextEdit {
                background:#0b1220;
                color:#22c55e;
                border:none;
                font-size:12px;
                font-family:Consolas;
            }
        """)

        terminal_layout.addWidget(terminal_title)
        terminal_layout.addWidget(self.log_box)

        center_layout.addWidget(terminal_frame)

        main_layout.addWidget(sidebar)
        main_layout.addWidget(center_widget)


    def execute_and_log_result(self, fn):
            """Fonksiyonun geri döndürdüğü SUCCESS veya ERROR durumlarını yakalar ve loglar."""
            result = fn()
            if result and "ERROR" in str(result):
                raise Exception(result)
            return result
    # ======================================================
    # FILE PICKERS
    # ======================================================
    def pick_excel(self):
        self.excel, _ = QFileDialog.getOpenFileName(self, "Select Excel File")
        self.log(f"📄 Excel Selected: {self.excel}")

    def pick_html(self):
        self.html = QFileDialog.getExistingDirectory(self, "Select HTML Folder")
        self.log(f"🌐 HTML Folder: {self.html}")

    def pick_mail(self):
        self.mail = QFileDialog.getExistingDirectory(self, "Select Mail Folder")
        self.log(f"✉ Mail Folder: {self.mail}")

    # ======================================================
    # LOGGING
    # ======================================================
    def log(self, msg):
        self.log_box.append(msg)

    def pipeline_finished(self):
        # Buton metnini COMPLETED yapıyoruz
        self.run_btn.setText("COMPLETED")
        
        # Başarı durumunda yeşil stil uyguluyoruz
        self.run_btn.setStyleSheet("""
            QPushButton {
                background:#10b981; 
                color:white;
                border:none;
                border-radius:12px;
                padding:14px;
                font-size:13px;
                font-weight:700;
                margin-top:15px;
            }
            QPushButton:hover {
                background:#059669;
            }
        """)
        self.run_btn.setEnabled(True)

    # ======================================================
    # PIPELINE
    # ======================================================
    def run_pipeline(self):
        tasks = []
        
        # Seçili olan modu yakala ("Alpha Universe" veya "Generics")
        chosen_template_mode = self.combo_template.currentText()

        # if self.cards["cta"].state:
        #     tasks.append((
        #         "CTA",
        #         lambda: run_cta_check(
        #             self.mail,
        #             self.excel,
        #             chosen_template_mode,  # Burası sabit "A" yerine dropdown'dan gelen değerle güncellendi!
        #             "QA Output.xlsx"
        #         )
        #     ))
        if self.cards["cta"].state:
            tasks.append((
                "CTA",
                lambda: self.execute_and_log_result(
                    lambda: run_cta_check(
                        self.mail,
                        self.excel,
                        chosen_template_mode,
                        "QA Output.xlsx"
                    )
                )
            ))

        # if self.cards["url"].state:
        #     tasks.append((
        #         "URL",
        #         lambda: validate_url_positions(
        #             self.html,
        #             self.excel,
        #             "QA Output.xlsx"
        #         )
        #     ))
        if self.cards["url"].state:
            tasks.append((
                "URL Check",
                lambda: self.execute_and_log_result(
                    lambda: validate_url_positions(
                        self.html,
                        self.excel,
                        "QA Output.xlsx"
                    )
                )
            ))

        if self.cards["copy"].state:
            tasks.append((
                "COPY",
                lambda: run_copy_check(
                    self.html,
                    self.excel,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["stock"].state:
            tasks.append((
                "STOCK",
                lambda: run_stock_check(
                    self.excel,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["redirect"].state:
            tasks.append((
                "REDIRECT",
                lambda: run_redirect_check(
                    self.mail,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["event"].state:
            tasks.append((
                "EVENT",
                lambda: run_event_module_check(
                    self.excel,
                    "QA Output.xlsx"
                )
            ))

        # if self.cards["grammar"].state:
        #     tasks.append((
        #         "GRAMMAR",
        #         lambda: run_grammar_check(
        #             self.mail,
        #             "QA Output.xlsx"
        #         )
        #     ))

        # main.py içerisindeki eski blok:
        if self.cards["grammar"].state:
            tasks.append((
                "GRAMMAR",
                lambda: run_grammar_check(
                    self.mail,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["grammar"].state:
            tasks.append((
                "GRAMMAR",
                lambda: self.execute_and_log_result(
                    lambda: run_grammar_check(
                        self.mail,
                        "QA Output.xlsx"
                    )
                )
            ))



        if self.cards["region"].state:
            tasks.append((
                "REGION",
                lambda: run_region_check(
                    self.mail,
                    self.html,
                    self.excel,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["preheader"].state:
            tasks.append((
                "PREHEADER",
                lambda: run_preheader_check(
                    self.mail,
                    self.excel,
                    "QA Output.xlsx"
                )
            ))

        if self.cards["exceptional"].state:
            tasks.append((
                "EXCEPTIONAL CASES",
                lambda: run_exceptional_case_check(
                    [self.excel, self.html, self.mail],
                    "QA Output.xlsx"
                )
            ))

        self.worker = Worker(tasks)
        self.worker.log.connect(self.log)
        self.worker.finished_signal.connect(self.pipeline_finished)

        self.worker.start()

        self.run_btn.setText("RUNNING...")
        self.run_btn.setEnabled(False)  # İşlem sırasında çoklu tıklamaları engellemek için pasife alıyoruz


# ================= RUN APP =================
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = Dashboard()
    window.show()
    sys.exit(app.exec_())