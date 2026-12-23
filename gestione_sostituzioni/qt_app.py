"""
gestione_sostituzioni.qt_app
Interfaccia Grafica Professionale PySide6 (Qt 6) per Gestione Sostituzioni v4.6.
Organizzata con sidebar di navigazione, percorso giornaliero guidato,
registro assenze plurigiornaliere con supplenti nominati, registro recupero permessi brevi
(Art. 16 CCNL Scuola), pannello laterale interattivo delle alternative,
proposte di anticipo ora, archivio storico e statistiche.
"""

import os
import re
import sys
import logging
from datetime import datetime
from typing import Dict, List, Tuple, Any, Optional

from PySide6.QtCore import Qt, QDate, QTime, QTimer, QRectF
from PySide6.QtGui import QIcon, QFont, QColor, QBrush, QAction, QKeySequence, QPixmap, QPainter, QPen
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QStackedWidget, QPushButton, QLabel, QLineEdit,
    QTextEdit, QComboBox, QDateEdit, QTableWidget, QTableWidgetItem,
    QHeaderView, QFrame, QSplitter, QScrollArea, QMenu, QMessageBox,
    QFileDialog, QButtonGroup, QAbstractItemView, QCompleter, QInputDialog, QSizePolicy
)

from .config import Configuration
from .data_manager import DataManager
from .database import DatabaseHandler
from .engine import SubstitutionEngine
from .utils import to_slug, normalize_class, get_hour, parse_absent_classes, parse_off_site_teachers
from .exporters import (
    export_to_excel, export_to_word, generate_print_preview_html,
    generate_stats_html, open_html_in_browser, compute_off_site_text,
    HAS_DOCX, HAS_OPENPYXL
)
from .qt_dialogs import (
    QtEditorDialog, AboutDialog, GuideDialog, WordExportModeDialog,
    TeacherSelectionDialog, EditSubstituteDialog, AdvanceHourDialog,
    LongAbsenceDialog, ShortLeaveDebtDialog
)

logger = logging.getLogger("GestioneSostituzioni.QtApp")


# ── Fogli di stile QSS (Modern Flat / Slate Theme) ───────────────────────────
QSS_STYLE = """
QMainWindow {
    background-color: #F8FAFC;
    color: #0F172A;
}

QWidget {
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", sans-serif;
    font-size: 13px;
    color: #0F172A;
}

/* Sidebar */
#SidebarFrame {
    background-color: #0F172A;
    border-right: 1px solid #1E293B;
}

#SidebarTitle {
    color: #F8FAFC;
    font-size: 17px;
    font-weight: 800;
    letter-spacing: 0.5px;
}

#SidebarSubtitle {
    color: #38BDF8;
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
}

QPushButton.NavButton {
    background-color: transparent;
    color: #94A3B8;
    border: none;
    border-radius: 8px;
    padding: 10px 14px;
    text-align: left;
    font-size: 13px;
    font-weight: 600;
}

QPushButton.NavButton:hover {
    background-color: #1E293B;
    color: #F8FAFC;
}

QPushButton.NavButton:checked {
    background-color: #0284C7;
    color: #FFFFFF;
}

/* Header & Banner */
#TopHeaderBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E8F0;
    padding: 10px 16px;
}

#PageTitle {
    font-size: 20px;
    font-weight: 800;
    color: #0F172A;
}

/* Cards e Riquadri */
QFrame.CardFrame {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}

QFrame.FileCard {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
}

QLabel.CardTitle {
    font-size: 13px;
    font-weight: 700;
    color: #1E293B;
}

/* Pulsanti */
QPushButton#PrimaryGreenBtn {
    background-color: #16A34A;
    color: #FFFFFF;
    border: none;
    border-radius: 6px;
    padding: 8px 16px;
    font-weight: 700;
    font-size: 13px;
}
QPushButton#PrimaryGreenBtn:hover { background-color: #15803D; }

QPushButton#PrimaryBlueBtn {
    background-color: #0284C7;
    color: #FFFFFF;
    border: none;
    border-radius: 6px;
    padding: 8px 14px;
    font-weight: 700;
    font-size: 13px;
}
QPushButton#PrimaryBlueBtn:hover { background-color: #0369A1; }

QPushButton#SecondaryBtn {
    background-color: #FFFFFF;
    color: #334155;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 7px 12px;
    font-weight: 600;
}
QPushButton#SecondaryBtn:hover {
    background-color: #F1F5F9;
    border-color: #94A3B8;
}

QPushButton#DangerBtn {
    background-color: #FEE2E2;
    color: #DC2626;
    border: 1px solid #FCA5A5;
    border-radius: 6px;
    padding: 7px 12px;
    font-weight: 600;
}
QPushButton#DangerBtn:hover { background-color: #F87171; color: #FFFFFF; }

/* Tabelle */
QTableWidget {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    gridline-color: #E2E8F0;
    selection-background-color: #DBEAFE;
    selection-color: #0F172A;
}

QHeaderView::section {
    background-color: #1E293B;
    color: #FFFFFF;
    font-weight: 700;
    padding: 6px 8px;
    border: none;
    border-right: 1px solid #334155;
}

/* Input Fields */
QLineEdit, QComboBox, QDateEdit, QTextEdit {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 5px 8px;
    color: #0F172A;
}

QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QTextEdit:focus {
    border: 2px solid #0284C7;
}

/* Badge Contatori */
QLabel.PillCounter {
    background-color: #F1F5F9;
    color: #334155;
    border: 1px solid #CBD5E1;
    border-radius: 12px;
    padding: 3px 10px;
    font-weight: 700;
    font-size: 12px;
}
"""


class SortableTableWidgetItem(QTableWidgetItem):
    """QTableWidgetItem con supporto a chiavi di ordinamento naturale (es. numeri di ora, classi, date)."""

    def __init__(self, text: str, sort_key: Any = None):
        super().__init__(text)
        self.sort_key = sort_key if sort_key is not None else text.upper()

    def __lt__(self, other):
        if isinstance(other, SortableTableWidgetItem):
            try:
                return self.sort_key < other.sort_key
            except TypeError:
                return str(self.sort_key) < str(other.sort_key)
        return super().__lt__(other)


class DropFileBox(QFrame):
    """Riquadro di caricamento file con supporto a Drag & Drop, Anteprima e Svuota."""

    def __init__(self, key: str, title: str, accent_color: str, parent=None,
                 on_load=None, on_preview=None, on_clear=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.key = key
        self.title = title
        self.accent_color = accent_color
        self.on_load = on_load
        self.on_preview = on_preview
        self.on_clear = on_clear

        self.setObjectName("FileCard")
        self.setProperty("class", "FileCard")
        self.setStyleSheet(f"""
            QFrame#FileCard_{key} {{
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-left: 5px solid {accent_color};
                border-radius: 8px;
            }}
        """)
        self.setObjectName(f"FileCard_{key}")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)

        hdr = QHBoxLayout()
        lbl_t = QLabel(title)
        lbl_t.setStyleSheet(f"font-weight: 800; font-size: 13px; color: {accent_color};")
        hdr.addWidget(lbl_t)
        hdr.addStretch()

        self.lbl_status = QLabel("Nessun dato")
        self.lbl_status.setStyleSheet("color: #64748B; font-size: 12px; font-weight: 600;")
        hdr.addWidget(self.lbl_status)
        layout.addLayout(hdr)

        self.lbl_path = QLabel("Trascina qui il file (Excel o CSV) oppure clicca Carica")
        self.lbl_path.setStyleSheet("color: #94A3B8; font-size: 11px;")
        self.lbl_path.setWordWrap(True)
        layout.addWidget(self.lbl_path)

        b_row = QHBoxLayout()
        btn_prev = QPushButton("👁 Anteprima")
        btn_prev.setObjectName("SecondaryBtn")
        btn_prev.setCursor(Qt.PointingHandCursor)
        btn_prev.clicked.connect(self._preview)
        b_row.addWidget(btn_prev)

        btn_clear = QPushButton("🗑️ Svuota")
        btn_clear.setObjectName("DangerBtn")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.clicked.connect(self._clear)
        b_row.addWidget(btn_clear)

        b_row.addStretch()

        btn_load = QPushButton("📂 Carica...")
        btn_load.setObjectName("PrimaryBlueBtn")
        btn_load.setCursor(Qt.PointingHandCursor)
        btn_load.clicked.connect(self._browse)
        b_row.addWidget(btn_load)

        layout.addLayout(b_row)

    def set_loaded_info(self, text: str, is_loaded: bool = True, path_info: str = ""):
        if is_loaded:
            self.lbl_status.setText(f"✓ {text}")
            self.lbl_status.setStyleSheet("color: #16A34A; font-weight: 700; font-size: 12px;")
            if path_info:
                self.lbl_path.setText(os.path.basename(path_info))
        else:
            self.lbl_status.setText("Nessun dato")
            self.lbl_status.setStyleSheet("color: #64748B; font-weight: 600; font-size: 12px;")
            self.lbl_path.setText("Trascina qui il file (Excel o CSV) oppure clicca Carica")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if path and path.lower().endswith(('.csv', '.xlsx', '.xls', '.xlsm', '.xltx')):
                if self.on_load:
                    self.on_load(self.key, path)

    def _browse(self):
        filetypes = "Tutti i formati supportati (*.xlsx *.xls *.xlsm *.csv);;File Excel (*.xlsx *.xls *.xlsm);;File CSV (*.csv);;Tutti i file (*.*)"
        path, _ = QFileDialog.getOpenFileName(self, f"Seleziona file per {self.title}", "", filetypes)
        if path and self.on_load:
            self.on_load(self.key, path)

    def _preview(self):
        if self.on_preview:
            self.on_preview(self.key, self.title)

    def _clear(self):
        if self.on_clear:
            self.on_clear(self.key, self.title)


class QtApp(QMainWindow):
    """Finestra principale dell'applicazione Gestione Sostituzioni v4.6."""

    def __init__(self):
        super().__init__()
        self.dm = DataManager()
        self.db = DatabaseHandler()
        self.db.setup()
        self.db.load_state(self.dm)
        self.engine = SubstitutionEngine(self.dm)

        self.setWindowTitle(f"{Configuration.APP_NAME} {Configuration.APP_VERSION}")
        self.resize(1480, 940)
        self.setMinimumSize(1180, 720)
        self.setStyleSheet(QSS_STYLE)

        self.temp_files: List[str] = []
        self.loaded_paths: Dict[str, str] = {}
        self.teacher_abbr_map: Dict[str, str] = {}
        self.current_results: List[Tuple[Any, ...]] = []
        self.file_boxes: Dict[str, DropFileBox] = {}
        self._populating_table: bool = False
        self._updating_cell: bool = False
        self._today_covered_by_sub_slugs: set = set()
        self._auto_loaded_long_abs_names: set = set()
        self._locked_rows: Dict[Tuple[str, int], Tuple[Any, ...]] = {}
        self._loading_draft: bool = False
        self._icon_locked: QIcon = self._make_lock_icon(True)
        self._icon_unlocked: QIcon = self._make_lock_icon(False)

        self.setup_icons()
        self.setup_menu_bar()
        self.setup_main_layout()

        # Carica contatori storici per una rotazione equa nel tempo
        self._sync_historical_engine_usage()

        self.refresh_all_data_views()
        self.update_stats_display()
        self._load_draft_for_selected_date()
        self._sync_long_absences_for_selected_date(auto_fill=True)

        logger.info(f"Gestione Sostituzioni v{Configuration.APP_VERSION} avviata con successo in PySide6")

    def setup_icons(self):
        png_path = Configuration.resource_path("alberghiero.png")
        ico_path = Configuration.resource_path("alberghiero.ico")
        self.logo_path = png_path if os.path.exists(png_path) else None
        if self.logo_path:
            self.setWindowIcon(QIcon(self.logo_path))
        elif os.path.exists(ico_path):
            self.setWindowIcon(QIcon(ico_path))

    def setup_menu_bar(self):
        menubar = self.menuBar()

        # File
        file_menu = menubar.addMenu("&File")
        act_calc = file_menu.addAction("▶ Calcola Sostituzioni")
        act_calc.setShortcut(QKeySequence("Ctrl+Return"))
        act_calc.triggered.connect(self.run_calculation)

        act_conf = file_menu.addAction("✔ Conferma Prospetto Odierno")
        act_conf.setShortcut(QKeySequence("Ctrl+S"))
        act_conf.triggered.connect(self.confirm_current_plan)

        file_menu.addSeparator()
        act_exp_db = file_menu.addAction("Salva Backup Database...")
        act_exp_db.triggered.connect(self.export_db_file)
        act_imp_db = file_menu.addAction("Importa Database...")
        act_imp_db.triggered.connect(self.import_db_file)
        file_menu.addSeparator()
        act_reset = file_menu.addAction("⚠️ Resetta Tutti i Dati...")
        act_reset.triggered.connect(self.reset_all_data)
        act_exit = file_menu.addAction("Esci")
        act_exit.setShortcut(QKeySequence("Ctrl+Q"))
        act_exit.triggered.connect(self.close)

        # Esportazione
        exp_menu = menubar.addMenu("&Esporta")
        act_print = exp_menu.addAction("🖨 Anteprima Stampa / PDF...")
        act_print.setShortcut(QKeySequence("Ctrl+P"))
        act_print.triggered.connect(self.print_preview)
        if HAS_DOCX:
            act_word = exp_menu.addAction("📄 Esporta Documento Word (.docx)...")
            act_word.triggered.connect(self.export_word)
        if HAS_OPENPYXL:
            act_xl = exp_menu.addAction("📊 Esporta Foglio Excel (.xlsx)...")
            act_xl.triggered.connect(self.export_excel)

        # Aiuto
        help_menu = menubar.addMenu("&Aiuto")
        act_guide = help_menu.addAction("📖 Guida Rapida a Schermo")
        act_guide.setShortcut(QKeySequence("F1"))
        act_guide.triggered.connect(self.show_guide)
        act_html_man = help_menu.addAction("🌐 Apri Manuale Completo nel Browser")
        act_html_man.triggered.connect(self.open_manual_html)
        help_menu.addSeparator()
        act_about = help_menu.addAction("Informazioni su Gestione Sostituzioni...")
        act_about.triggered.connect(self.show_about)

    def setup_main_layout(self):
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QHBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # ── 1. SIDEBAR SINISTRA ──────────────────────────────────────────────
        sidebar = QFrame()
        sidebar.setObjectName("SidebarFrame")
        sidebar.setFixedWidth(230)
        s_layout = QVBoxLayout(sidebar)
        s_layout.setContentsMargins(14, 18, 14, 16)
        s_layout.setSpacing(8)

        # Logo / Titolo
        lbl_app = QLabel("GESTIONE\nSOSTITUZIONI")
        lbl_app.setObjectName("SidebarTitle")
        s_layout.addWidget(lbl_app)

        lbl_sub = QLabel(f"Versione {Configuration.APP_VERSION}")
        lbl_sub.setObjectName("SidebarSubtitle")
        s_layout.addWidget(lbl_sub)

        s_layout.addSpacing(16)

        # Bottoni di navigazione
        self.nav_group = QButtonGroup(self)
        self.nav_group.setExclusive(True)

        self.btn_nav_today = self._create_nav_btn("📅  Oggi (Sostituzioni)", 0)
        self.btn_nav_data = self._create_nav_btn("🗂  Orari e Dati (6)", 1)
        self.btn_nav_long_abs = self._create_nav_btn("📆  Assenze Plurigiorni", 2)
        self.btn_nav_recovery = self._create_nav_btn("⏱️  Recupero Permessi", 3)
        self.btn_nav_history = self._create_nav_btn("🕘  Storico Prospetti", 4)
        self.btn_nav_stats = self._create_nav_btn("📊  Statistiche Assenze", 5)

        s_layout.addWidget(self.btn_nav_today)
        s_layout.addWidget(self.btn_nav_data)
        s_layout.addWidget(self.btn_nav_long_abs)
        s_layout.addWidget(self.btn_nav_recovery)
        s_layout.addWidget(self.btn_nav_history)
        s_layout.addWidget(self.btn_nav_stats)

        s_layout.addStretch()

        # Link rapidi in basso
        btn_man = QPushButton("📖 Guida Rapida")
        btn_man.setProperty("class", "NavButton")
        btn_man.setStyleSheet("color: #CBD5E1; text-align: left;")
        btn_man.setCursor(Qt.PointingHandCursor)
        btn_man.clicked.connect(self.show_guide)
        s_layout.addWidget(btn_man)

        lbl_copy = QLabel(f"© {Configuration.APP_AUTHOR}\n{Configuration.APP_DATE}")
        lbl_copy.setStyleSheet("color: #64748B; font-size: 11px; margin-top: 6px;")
        s_layout.addWidget(lbl_copy)

        root_layout.addWidget(sidebar)

        # ── 2. STACKED WIDGET CENTRALE ───────────────────────────────────────
        self.stacked = QStackedWidget()
        self.page_today = self._create_page_today()
        self.page_data = self._create_page_data()
        self.page_long_abs = self._create_page_long_absences()
        self.page_recovery = self._create_page_short_leave_debts()
        self.page_history = self._create_page_history()
        self.page_stats = self._create_page_stats()

        self.stacked.addWidget(self.page_today)
        self.stacked.addWidget(self.page_data)
        self.stacked.addWidget(self.page_long_abs)
        self.stacked.addWidget(self.page_recovery)
        self.stacked.addWidget(self.page_history)
        self.stacked.addWidget(self.page_stats)

        self.btn_nav_today.setChecked(True)
        root_layout.addWidget(self.stacked, 1)

    def _create_nav_btn(self, text: str, page_index: int) -> QPushButton:
        btn = QPushButton(text)
        btn.setCheckable(True)
        btn.setProperty("class", "NavButton")
        btn.setCursor(Qt.PointingHandCursor)
        self.nav_group.addButton(btn)
        btn.clicked.connect(lambda: self._switch_page(page_index))
        return btn

    def _switch_page(self, index: int):
        self.stacked.setCurrentIndex(index)
        if index == 0:
            self._sync_long_absences_for_selected_date(auto_fill=True)
        elif index == 2:
            self.refresh_long_absences_table()
        elif index == 3:
            self.refresh_recovery_table()
        elif index == 4:
            self.refresh_history_table()
        elif index == 5:
            self.update_stats_display()

    # ── PAGINA 1: OGGI (CALCOLO SOSTITUZIONI) ───────────────────────────────

    def _create_page_today(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(10)

        # Barra superiore: Data + Giorno + Calcola + Esporta
        top_bar = QFrame()
        top_bar.setObjectName("TopHeaderBar")
        top_bar.setProperty("class", "CardFrame")
        tb_layout = QHBoxLayout(top_bar)
        tb_layout.setContentsMargins(12, 8, 12, 8)
        tb_layout.setSpacing(10)

        tb_layout.addWidget(QLabel("<b>DATA:</b>"))
        self.date_picker = QDateEdit()
        self.date_picker.setCalendarPopup(True)
        self.date_picker.setDate(QDate.currentDate())
        self.date_picker.setDisplayFormat("dd/MM/yyyy")
        self.date_picker.dateChanged.connect(self._on_date_changed)
        tb_layout.addWidget(self.date_picker)

        tb_layout.addWidget(QLabel("<b>GIORNO:</b>"))
        self.combo_day = QComboBox()
        self.combo_day.addItems(Configuration.DAYS[1:])
        self.combo_day.setCurrentIndex(min(max(0, QDate.currentDate().dayOfWeek() - 1), 5))
        self.combo_day.setFixedWidth(130)
        tb_layout.addWidget(self.combo_day)

        tb_layout.addSpacing(15)

        tb_layout.addWidget(QLabel("<b>FILTRO DOCENTE:</b>"))
        self.entry_teacher = QLineEdit()
        self.entry_teacher.setPlaceholderText("Es: Rossi, Bianchi (vuoto = tutti gli assenti)")
        self.entry_teacher.setMinimumWidth(220)
        tb_layout.addWidget(self.entry_teacher, 1)

        btn_calc = QPushButton("▶  PROCEDI (Calcola)")
        btn_calc.setObjectName("PrimaryGreenBtn")
        btn_calc.setCursor(Qt.PointingHandCursor)
        btn_calc.clicked.connect(self.run_calculation)
        tb_layout.addWidget(btn_calc)

        btn_clear = QPushButton("Svuota Tabella")
        btn_clear.setObjectName("DangerBtn")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.clicked.connect(self.clear_table)
        tb_layout.addWidget(btn_clear)

        layout.addWidget(top_bar)

        # Banner informativo Assenze Plurigiornaliere / Supplenti attivi nella data selezionata
        self.long_abs_banner = QFrame()
        self.long_abs_banner.setObjectName("LongAbsBanner")
        self.long_abs_banner.setStyleSheet("""
            QFrame#LongAbsBanner {
                background-color: #FEF3C7;
                border: 1px solid #F59E0B;
                border-radius: 6px;
            }
        """)
        lb_lay = QHBoxLayout(self.long_abs_banner)
        lb_lay.setContentsMargins(10, 5, 10, 5)
        lb_lay.setSpacing(8)
        self.lbl_long_abs_info = QLabel("")
        self.lbl_long_abs_info.setStyleSheet("color: #92400E; font-size: 12px; font-weight: 600; border: none; background: transparent;")
        self.lbl_long_abs_info.setWordWrap(True)
        lb_lay.addWidget(self.lbl_long_abs_info, 1)
        btn_manage_long = QPushButton("📆 Gestisci Registro")
        btn_manage_long.setObjectName("SecondaryBtn")
        btn_manage_long.setCursor(Qt.PointingHandCursor)
        btn_manage_long.setFixedHeight(24)
        btn_manage_long.setStyleSheet("padding: 1px 10px; font-size: 11px;")
        btn_manage_long.clicked.connect(lambda: (self.btn_nav_long_abs.setChecked(True), self._switch_page(2)))
        lb_lay.addWidget(btn_manage_long)
        self.long_abs_banner.setVisible(False)
        layout.addWidget(self.long_abs_banner)

        # Banner informativo Bozza Salvata per la data selezionata
        self.draft_banner = QFrame()
        self.draft_banner.setObjectName("DraftBanner")
        self.draft_banner.setStyleSheet("""
            QFrame#DraftBanner {
                background-color: #EFF6FF;
                border: 1px solid #3B82F6;
                border-radius: 6px;
            }
        """)
        db_lay = QHBoxLayout(self.draft_banner)
        db_lay.setContentsMargins(10, 5, 10, 5)
        db_lay.setSpacing(8)
        self.lbl_draft_info = QLabel("")
        self.lbl_draft_info.setStyleSheet("color: #1E3A8A; font-size: 12px; font-weight: 600; border: none; background: transparent;")
        self.lbl_draft_info.setWordWrap(True)
        db_lay.addWidget(self.lbl_draft_info, 1)
        btn_discard_draft = QPushButton("🗑️ Scarta Bozza")
        btn_discard_draft.setObjectName("DangerBtn")
        btn_discard_draft.setCursor(Qt.PointingHandCursor)
        btn_discard_draft.setFixedHeight(24)
        btn_discard_draft.setStyleSheet("padding: 1px 10px; font-size: 11px;")
        btn_discard_draft.clicked.connect(self.discard_current_draft)
        db_lay.addWidget(btn_discard_draft)
        self.draft_banner.setVisible(False)
        layout.addWidget(self.draft_banner)

        # Quattro Riquadri Immissione Giornaliera perfettamente allineati e simmetrici
        inputs_grid = QGridLayout()
        inputs_grid.setContentsMargins(0, 0, 0, 0)
        inputs_grid.setHorizontalSpacing(10)
        inputs_grid.setVerticalSpacing(0)

        # 1. Docenti Assenti
        box_abs, self.txt_absent, self.cb_absent = self._create_input_box(
            "DOCENTI ASSENTI", "#DC2626", mode="teacher",
            hint="Es: ROSSI, BIANCHI (conta in statistiche)"
        )
        inputs_grid.addWidget(box_abs, 0, 0)

        # 2. Docenti Fuori Sede (Missioni / Incarichi)
        box_off, self.txt_off_site, self.cb_off_site = self._create_input_box(
            "FUORI SEDE (Missioni)", "#4F46E5", mode="off_site",
            hint="Es: VERDI o VERDI 2 3 (non conta assenza)"
        )
        inputs_grid.addWidget(box_off, 0, 1)

        # 3. Permessi Brevi
        box_short, self.txt_short_leave, self.cb_short = self._create_input_box(
            "PERMESSI BREVI", "#0D9488", mode="short_leave",
            hint="Es: ROSSI 1 2 (conta in statistiche)"
        )
        inputs_grid.addWidget(box_short, 0, 2)

        # 4. Classi Assenti
        box_cls, self.txt_classes_absent, self.cb_classes = self._create_input_box(
            "CLASSI ASSENTI", "#D97706", mode="class",
            hint="Es: 3AENO o 3AENO 4 5 (libera docenti)"
        )
        inputs_grid.addWidget(box_cls, 0, 3)

        for col_i in range(4):
            inputs_grid.setColumnStretch(col_i, 1)

        layout.addLayout(inputs_grid)

        # Barra di stato contatori + ricerca veloce nella tabella
        mid_bar = QHBoxLayout()
        mid_bar.setSpacing(8)

        self.lbl_count_total = QLabel("0 ore scoperte")
        self.lbl_count_total.setProperty("class", "PillCounter")
        self.lbl_count_covered = QLabel("0 coperte")
        self.lbl_count_covered.setProperty("class", "PillCounter")
        self.lbl_count_covered.setStyleSheet("background-color: #DCFCE7; color: #166534; font-weight: 700;")
        self.lbl_count_pay = QLabel("0 pagamento")
        self.lbl_count_pay.setProperty("class", "PillCounter")
        self.lbl_count_pay.setStyleSheet("background-color: #FEF9C3; color: #854D0E; font-weight: 700;")
        self.lbl_count_uncovered = QLabel("0 scoperte")
        self.lbl_count_uncovered.setProperty("class", "PillCounter")
        self.lbl_count_uncovered.setStyleSheet("background-color: #FEE2E2; color: #991B1B; font-weight: 700;")

        mid_bar.addWidget(QLabel("<b>Riepilogo Assegnazioni:</b>"))
        mid_bar.addWidget(self.lbl_count_total)
        mid_bar.addWidget(self.lbl_count_covered)
        mid_bar.addWidget(self.lbl_count_pay)
        mid_bar.addWidget(self.lbl_count_uncovered)

        self.lbl_count_locked = QLabel("🔒 0 bloccate")
        self.lbl_count_locked.setProperty("class", "PillCounter")
        self.lbl_count_locked.setStyleSheet("background-color: #DBEAFE; color: #1E40AF; font-weight: 700;")
        self.lbl_count_locked.setToolTip(
            "Numero di righe modificate/bloccate manualmente: verranno preservate intatte anche cliccando PROCEDI"
        )
        self.lbl_count_locked.setVisible(False)
        mid_bar.addWidget(self.lbl_count_locked)

        self.btn_advance_proposals = QPushButton("⏩ Proposte Anticipo (0)")
        self.btn_advance_proposals.setCursor(Qt.PointingHandCursor)
        self.btn_advance_proposals.setToolTip(
            "Visualizza l'elenco dei docenti della stessa classe liberi all'ora scoperta "
            "(per ora buca o inizio lezioni successivo) che possono anticipare la propria ora"
        )
        self.btn_advance_proposals.clicked.connect(self.open_advance_proposals_dialog)
        self.btn_advance_proposals.setVisible(False)
        mid_bar.addWidget(self.btn_advance_proposals)

        mid_bar.addStretch()

        mid_bar.addWidget(QLabel("🔍 Cerca:"))
        self.filter_table_edit = QLineEdit()
        self.filter_table_edit.setPlaceholderText("Filtra classe o docente...")
        self.filter_table_edit.setFixedWidth(200)
        self.filter_table_edit.textChanged.connect(self._filter_table_rows)
        mid_bar.addWidget(self.filter_table_edit)

        layout.addLayout(mid_bar)

        # Splitter orizzontale: Tabella Risultati (sinistra) + Pannello Alternative (destra)
        splitter = QSplitter(Qt.Horizontal)

        # Tabella Risultati (5 colonne: Classe, Ora, Situazione, Sostituzione, Stato Blocco)
        self.tree = QTableWidget(0, 5)
        self.tree.setHorizontalHeaderLabels(["CLASSE", "ORA", "SITUAZIONE", "SOSTITUZIONE ASSEGNATA", "BLOCCO"])
        self.tree.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tree.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tree.horizontalHeader().setSectionResizeMode(2, QHeaderView.Interactive)
        self.tree.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tree.horizontalHeader().setSectionResizeMode(4, QHeaderView.Fixed)
        self.tree.setColumnWidth(2, 320)
        self.tree.setColumnWidth(4, 102)
        if self.tree.horizontalHeaderItem(4):
            self.tree.horizontalHeaderItem(4).setToolTip("Clicca sul lucchetto per bloccare o sbloccare la riga dal ricalcolo")
        self.tree.horizontalHeader().setSortIndicatorShown(True)
        self.tree.horizontalHeader().setSectionsClickable(True)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tree.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tree.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.SelectedClicked)
        self.tree.setSortingEnabled(True)
        self.tree.verticalHeader().setDefaultSectionSize(48)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._show_table_context_menu)
        self.tree.itemSelectionChanged.connect(self._on_table_selection_changed)
        self.tree.itemChanged.connect(self._on_table_item_changed)
        self.tree.cellClicked.connect(self._on_table_cell_clicked)
        splitter.addWidget(self.tree)

        # Pannello laterale destro: Dettaglio ora e Alternative
        self.side_panel = self._create_side_alternatives_panel()
        splitter.addWidget(self.side_panel)
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 1)

        layout.addWidget(splitter, 1)

        # Barra inferiore: Salva Bozza + Conferma prospetto + Azioni di Esportazione
        bottom_bar = QHBoxLayout()
        bottom_bar.setSpacing(10)

        btn_save_draft = QPushButton("📝  Salva Bozza")
        btn_save_draft.setObjectName("SecondaryBtn")
        btn_save_draft.setCursor(Qt.PointingHandCursor)
        btn_save_draft.setStyleSheet("background-color: #EFF6FF; color: #1D4ED8; border: 1.5px solid #3B82F6; font-weight: 700; padding: 7px 14px; border-radius: 6px;")
        btn_save_draft.setToolTip(
            "Salva una bozza per la data selezionata (es. per preparare il lavoro del giorno dopo) "
            "mantenendo le modifiche manuali senza toccare lo storico né il registro recuperi"
        )
        btn_save_draft.clicked.connect(self.save_current_draft)
        bottom_bar.addWidget(btn_save_draft)

        btn_confirm_plan = QPushButton("✔  Conferma Prospetto Odierno")
        btn_confirm_plan.setObjectName("PrimaryGreenBtn")
        btn_confirm_plan.setToolTip("Salva il prospetto nello storico e aggiorna i contatori di equità")
        btn_confirm_plan.clicked.connect(self.confirm_current_plan)
        bottom_bar.addWidget(btn_confirm_plan)

        bottom_bar.addSpacing(15)

        btn_preview = QPushButton("🖨 Anteprima Stampa (PDF)")
        btn_preview.setObjectName("PrimaryBlueBtn")
        btn_preview.clicked.connect(self.print_preview)
        bottom_bar.addWidget(btn_preview)

        if HAS_DOCX:
            btn_word = QPushButton("📄 Esporta Word (.docx)")
            btn_word.setObjectName("SecondaryBtn")
            btn_word.clicked.connect(self.export_word)
            bottom_bar.addWidget(btn_word)

        if HAS_OPENPYXL:
            btn_excel = QPushButton("📊 Esporta Excel (.xlsx)")
            btn_excel.setObjectName("SecondaryBtn")
            btn_excel.clicked.connect(self.export_excel)
            bottom_bar.addWidget(btn_excel)

        bottom_bar.addStretch()

        btn_save_db = QPushButton("💾 Salva Backup DB")
        btn_save_db.setObjectName("SecondaryBtn")
        btn_save_db.clicked.connect(self.export_db_file)
        bottom_bar.addWidget(btn_save_db)

        layout.addLayout(bottom_bar)
        return page

    def _create_input_box(self, title: str, color_hex: str, mode: str = "teacher", hint: str = "") -> Tuple[QFrame, QTextEdit, QComboBox]:
        box = QFrame()
        box.setObjectName(f"InputCard_{mode}")
        box.setMinimumWidth(260)
        box.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        box.setStyleSheet(f"""
            QFrame#InputCard_{mode} {{
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-top: 4px solid {color_hex};
                border-radius: 8px;
            }}
        """)
        l = QVBoxLayout(box)
        l.setContentsMargins(10, 8, 10, 8)
        l.setSpacing(6)

        # Riga intestazione con altezza uniforme su tutti e 4 i riquadri
        hdr_widget = QWidget()
        hdr_widget.setFixedHeight(26)
        hdr = QHBoxLayout(hdr_widget)
        hdr.setContentsMargins(0, 0, 0, 0)
        hdr.setSpacing(4)

        lbl_t = QLabel(title)
        lbl_t.setStyleSheet(f"font-weight: 800; font-size: 11.5px; color: {color_hex}; border: none; background: transparent;")
        hdr.addWidget(lbl_t)
        hdr.addStretch()

        if mode in ("teacher", "off_site", "short_leave"):
            btn_apply = QPushButton("⚡ Filtro")
            btn_apply.setObjectName("SecondaryBtn")
            btn_apply.setCursor(Qt.PointingHandCursor)
            btn_apply.setFixedHeight(24)
            btn_apply.setStyleSheet("padding: 1px 8px; font-size: 11px;")
            btn_apply.setToolTip("Invia i docenti selezionati alla casella 'FILTRO DOCENTE'")
            if mode == "teacher":
                btn_apply.clicked.connect(self._apply_absent_to_filter)
            elif mode == "off_site":
                btn_apply.clicked.connect(self._apply_off_site_to_filter)
            else:
                btn_apply.clicked.connect(self._apply_short_to_filter)
            hdr.addWidget(btn_apply)

        l.addWidget(hdr_widget)

        # Area testo uniforme su tutti e 4 i riquadri
        txt = QTextEdit()
        txt.setFont(QFont("Monospace", 12))
        txt.setFixedHeight(92)
        txt.setStyleSheet("background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; font-weight: bold;")
        l.addWidget(txt)

        # Riga controlli 1: Menu a tendina Docente / Classe a piena larghezza
        cb = QComboBox()
        cb.setEditable(True)
        cb.setInsertPolicy(QComboBox.NoInsert)
        cb.setFixedHeight(30)
        if cb.lineEdit():
            cb.lineEdit().setPlaceholderText("Seleziona classe..." if mode == "class" else "Seleziona docente...")
        l.addWidget(cb)

        # Riga controlli 2: Selettore Ore a tendina (ben visibile e comodo) + Pulsante Aggiungi
        action_row_widget = QWidget()
        action_row_widget.setFixedHeight(32)
        quick_row = QHBoxLayout(action_row_widget)
        quick_row.setContentsMargins(0, 0, 0, 0)
        quick_row.setSpacing(5)

        hour_combo_style = """
            QComboBox {
                padding: 2px 6px;
                font-size: 12px;
                font-weight: 600;
                border: 1px solid #CBD5E1;
                border-radius: 5px;
                background-color: #FFFFFF;
            }
            QComboBox:disabled {
                background-color: #F1F5F9;
                color: #94A3B8;
            }
        """

        if mode == "short_leave":
            lbl_da = QLabel("Ore:")
            lbl_da.setStyleSheet("font-size: 11.5px; font-weight: 700; color: #334155; border: none;")
            quick_row.addWidget(lbl_da)

            cb_from = QComboBox()
            cb_from.addItems([f"{h}ª" for h in range(1, 9)])
            cb_from.setFixedSize(58, 28)
            cb_from.setStyleSheet(hour_combo_style)
            cb_from.setToolTip("Ora di inizio permesso")
            quick_row.addWidget(cb_from)

            lbl_sep = QLabel("–")
            lbl_sep.setStyleSheet("font-size: 12px; font-weight: 700; color: #64748B; border: none;")
            quick_row.addWidget(lbl_sep)

            cb_to = QComboBox()
            cb_to.addItems([f"{h}ª" for h in range(1, 9)])
            cb_to.setFixedSize(58, 28)
            cb_to.setStyleSheet(hour_combo_style)
            cb_to.setToolTip("Ora di fine permesso")
            quick_row.addWidget(cb_to)

            cb_from.currentIndexChanged.connect(lambda idx, _to=cb_to: _to.setCurrentIndex(max(idx, _to.currentIndex())))

            quick_row.addStretch()

            btn_add = QPushButton("➕ Aggiungi")
            btn_add.setObjectName("SecondaryBtn")
            btn_add.setCursor(Qt.PointingHandCursor)
            btn_add.setFixedHeight(28)
            btn_add.clicked.connect(lambda: self._add_quick_short_leave(txt, cb, cb_from, cb_to))
            quick_row.addWidget(btn_add)

        elif mode in ("off_site", "class"):
            lbl_da = QLabel("Ore:")
            lbl_da.setStyleSheet("font-size: 11.5px; font-weight: 700; color: #334155; border: none;")
            quick_row.addWidget(lbl_da)

            cb_from = QComboBox()
            cb_from.addItems(["Tutto"] + [f"{h}ª" for h in range(1, 9)])
            cb_from.setFixedSize(72, 28)
            cb_from.setStyleSheet(hour_combo_style)
            cb_from.setToolTip("Seleziona 'Tutto' per l'intera giornata oppure l'ora di inizio")
            quick_row.addWidget(cb_from)

            lbl_sep = QLabel("–")
            lbl_sep.setStyleSheet("font-size: 12px; font-weight: 700; color: #64748B; border: none;")
            quick_row.addWidget(lbl_sep)

            cb_to = QComboBox()
            cb_to.addItems([f"{h}ª" for h in range(1, 9)])
            cb_to.setFixedSize(56, 28)
            cb_to.setStyleSheet(hour_combo_style)
            cb_to.setEnabled(False)
            cb_to.setToolTip("Ora di fine")
            quick_row.addWidget(cb_to)

            def _on_opt_from_changed(idx, _to=cb_to):
                if idx == 0:
                    _to.setEnabled(False)
                else:
                    _to.setEnabled(True)
                    _to.setCurrentIndex(idx - 1)

            cb_from.currentIndexChanged.connect(_on_opt_from_changed)

            quick_row.addStretch()

            btn_add = QPushButton("➕ Aggiungi")
            btn_add.setObjectName("SecondaryBtn")
            btn_add.setCursor(Qt.PointingHandCursor)
            btn_add.setFixedHeight(28)
            if mode == "off_site":
                btn_add.clicked.connect(lambda: self._add_quick_off_site(txt, cb, cb_from, cb_to))
            else:
                btn_add.clicked.connect(lambda: self._add_quick_class(txt, cb, cb_from, cb_to))
            quick_row.addWidget(btn_add)

        else:
            lbl_all_day = QLabel("Intera giornata")
            lbl_all_day.setStyleSheet("font-size: 11px; font-weight: 600; color: #64748B; border: none;")
            quick_row.addWidget(lbl_all_day)
            quick_row.addStretch()

            btn_add = QPushButton("➕ Aggiungi")
            btn_add.setObjectName("SecondaryBtn")
            btn_add.setCursor(Qt.PointingHandCursor)
            btn_add.setFixedHeight(28)
            btn_add.clicked.connect(lambda: self._add_quick_teacher(txt, cb))
            quick_row.addWidget(btn_add)

        l.addWidget(action_row_widget)

        # Riga suggerimento uniforme su tutti e 4 i riquadri
        lbl_h = QLabel(hint or " ")
        lbl_h.setFixedHeight(16)
        lbl_h.setStyleSheet("color: #64748B; font-size: 10.5px; border: none; background: transparent;")
        l.addWidget(lbl_h)

        return box, txt, cb

    def _create_side_alternatives_panel(self) -> QFrame:
        """Pannello laterale destro per mostrare le alternative di copertura per la riga selezionata."""
        panel = QFrame()
        panel.setProperty("class", "CardFrame")
        panel.setMinimumWidth(320)
        panel.setMaximumWidth(460)
        p_layout = QVBoxLayout(panel)
        p_layout.setContentsMargins(12, 12, 12, 12)
        p_layout.setSpacing(8)

        p_layout.addWidget(QLabel("<b>ALTERNATIVE PER L'ORA</b>"))
        self.lbl_side_info = QLabel("Seleziona una riga nella tabella per visualizzare tutti i sostituti disponibili.")
        self.lbl_side_info.setStyleSheet("color: #64748B; font-size: 12px;")
        self.lbl_side_info.setWordWrap(True)
        p_layout.addWidget(self.lbl_side_info)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("border: none; background: transparent;")
        self.side_alternatives_container = QWidget()
        self.side_alt_layout = QVBoxLayout(self.side_alternatives_container)
        self.side_alt_layout.setContentsMargins(0, 0, 0, 0)
        self.side_alt_layout.setSpacing(6)
        scroll.setWidget(self.side_alternatives_container)
        p_layout.addWidget(scroll, 1)

        # Azioni rapide di assegnazione
        p_layout.addSpacing(6)
        btn_mark_cov = QPushButton("✅ Segna come Coperta Manualmente")
        btn_mark_cov.setObjectName("SecondaryBtn")
        btn_mark_cov.clicked.connect(self.mark_selected_as_covered)
        p_layout.addWidget(btn_mark_cov)

        btn_mark_uncovered = QPushButton("⛔ Segna come Classe Scoperta")
        btn_mark_uncovered.setObjectName("DangerBtn")
        btn_mark_uncovered.clicked.connect(self.mark_selected_as_uncovered)
        p_layout.addWidget(btn_mark_uncovered)

        return panel

    # ── PAGINA 2: ORARI E DATI (6 RIQUADRI) ──────────────────────────────────

    def _create_page_data(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(14)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("<h1>🗂 Orari e Archivi Scolastici (I 6 Riquadri)</h1>"))
        hdr.addStretch()

        btn_imp = QPushButton("📥 Importa Backup DB...")
        btn_imp.setObjectName("SecondaryBtn")
        btn_imp.clicked.connect(self.import_db_file)
        hdr.addWidget(btn_imp)

        btn_exp = QPushButton("💾 Salva Backup DB...")
        btn_exp.setObjectName("PrimaryBlueBtn")
        btn_exp.clicked.connect(self.export_db_file)
        hdr.addWidget(btn_exp)

        layout.addLayout(hdr)

        desc = QLabel(
            "Carica qui i file orari della scuola (formato Excel .xlsx/.xls o CSV). "
            "I dati vengono salvati automaticamente nel database e rimangono persistenti tra le sessioni."
        )
        desc.setStyleSheet("color: #64748B; font-size: 13px;")
        layout.addWidget(desc)

        grid = QGridLayout()
        grid.setSpacing(12)

        boxes_cfg = [
            ("main", "1. ORARIO CLASSI / GENERALE", "#00695C", 0, 0,
             lambda p: self.dm.parse_main(p)),
            ("pers", "2. ORARIO PERSONALE DOCENTI", "#0277BD", 0, 1,
             lambda p: self.dm.parse_pers(p, 'pers')),
            ("alt", "3. MATERIA ALTERNATIVA", "#6A1B9A", 0, 2,
             lambda p: self.dm.parse_alt(p)),
            ("pot", "4. POTENZIAMENTO", "#EF6C00", 1, 0,
             lambda p: self.dm.parse_generic(p, 'pot')),
            ("pay", "5. A PAGAMENTO (Ore Eccedenti)", "#2E7D32", 1, 1,
             lambda p: self.dm.parse_generic(p, 'pay')),
            ("sos", "6. DOCENTI DI SOSTEGNO", "#D35400", 1, 2,
             lambda p: self.dm.parse_sos(p)),
        ]

        for key, title, col, r, c, loader in boxes_cfg:
            box = DropFileBox(
                key=key, title=title, accent_color=col, parent=self,
                on_load=lambda k, p, ld=loader: self._on_file_loaded(k, p, ld),
                on_preview=self._show_editor,
                on_clear=self._clear_category
            )
            self.file_boxes[key] = box
            grid.addWidget(box, r, c)

        layout.addLayout(grid)
        layout.addStretch()
        return page

    # ── PAGINA 3: ASSENZE PLURIGIORNALIERE & SUPPLENTI NOMINATI (v4.4) ──────

    def _create_page_long_absences(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(12)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("<h1>📆 Registro Assenze Plurigiornaliere e Supplenti</h1>"))
        hdr.addStretch()

        btn_new = QPushButton("➕ Nuova Assenza Plurigiornaliera")
        btn_new.setObjectName("PrimaryGreenBtn")
        btn_new.setCursor(Qt.PointingHandCursor)
        btn_new.clicked.connect(lambda: self._open_long_absence_dialog(None))
        hdr.addWidget(btn_new)
        layout.addLayout(hdr)

        lbl_desc = QLabel(
            "Registra malattie, aspettative o congedi prolungati con data di rientro ed eventuale supplente nominato. "
            "Al cambio data in <b>Oggi</b>, i docenti scoperti vengono pre-caricati automaticamente; "
            "dalla data di nomina del supplente la sostituzione interna viene interrotta in automatico."
        )
        lbl_desc.setWordWrap(True)
        lbl_desc.setStyleSheet("color: #64748B; font-size: 12.5px;")
        layout.addWidget(lbl_desc)

        flt_bar = QHBoxLayout()
        flt_bar.addWidget(QLabel("<b>Mostra:</b>"))
        self.cb_long_abs_filter = QComboBox()
        self.cb_long_abs_filter.addItems(["Attive oggi", "Tutte", "Future", "Concluse"])
        self.cb_long_abs_filter.setFixedWidth(160)
        self.cb_long_abs_filter.currentIndexChanged.connect(self.refresh_long_absences_table)
        flt_bar.addWidget(self.cb_long_abs_filter)
        flt_bar.addStretch()
        layout.addLayout(flt_bar)

        self.table_long_abs = QTableWidget(0, 8)
        self.table_long_abs.setHorizontalHeaderLabels([
            "DOCENTE", "DAL", "RIENTRO", "MOTIVO", "SUPPLENTE NOMINATO", "SUPPL. DAL", "STATO OGGI", "AZIONI"
        ])
        for ci in (1, 2, 5, 6, 7):
            self.table_long_abs.horizontalHeader().setSectionResizeMode(ci, QHeaderView.ResizeToContents)
        for ci in (0, 3, 4):
            self.table_long_abs.horizontalHeader().setSectionResizeMode(ci, QHeaderView.Stretch)
        self.table_long_abs.verticalHeader().setDefaultSectionSize(42)
        self.table_long_abs.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table_long_abs.setSelectionBehavior(QAbstractItemView.SelectRows)
        layout.addWidget(self.table_long_abs, 1)

        return page

    # ── PAGINA 4: REGISTRO RECUPERO PERMESSI BREVI — ART. 16 CCNL (v4.4) ────

    def _create_page_short_leave_debts(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(12)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("<h1>⏱️ Registro Recupero Permessi Brevi (Art. 16 CCNL)</h1>"))
        hdr.addStretch()

        btn_new = QPushButton("➕ Inserisci Permesso")
        btn_new.setObjectName("PrimaryGreenBtn")
        btn_new.setCursor(Qt.PointingHandCursor)
        btn_new.clicked.connect(lambda: self._open_short_leave_debt_dialog(None))
        hdr.addWidget(btn_new)

        if HAS_OPENPYXL:
            btn_exp = QPushButton("📊 Esporta Registro Excel")
            btn_exp.setObjectName("SecondaryBtn")
            btn_exp.setCursor(Qt.PointingHandCursor)
            btn_exp.clicked.connect(self.export_recovery_register_excel)
            hdr.addWidget(btn_exp)

        layout.addLayout(hdr)

        lbl_desc = QLabel(
            "Le ore di permesso breve fruite vengono registrate automaticamente alla conferma del prospetto "
            "con scadenza ex <b>Art. 16 CCNL Scuola</b> (entro i <b>due mesi lavorativi successivi</b> a quello di fruizione). "
            "Le ore recuperate tramite sostituzione vengono scalate in automatico; è sempre possibile modificare o registrare recuperi manuali."
        )
        lbl_desc.setWordWrap(True)
        lbl_desc.setStyleSheet("color: #64748B; font-size: 12.5px;")
        layout.addWidget(lbl_desc)

        # Barra configurazione priorità + filtro stato
        cfg_frame = QFrame()
        cfg_frame.setObjectName("RecoveryConfigBar")
        cfg_frame.setStyleSheet("""
            QFrame#RecoveryConfigBar {
                background-color: #F0F9FF;
                border: 1px solid #BAE6FD;
                border-radius: 8px;
            }
        """)
        cfg_l = QHBoxLayout(cfg_frame)
        cfg_l.setContentsMargins(12, 8, 12, 8)
        cfg_l.setSpacing(12)

        lbl_prio = QLabel("<b>Priorità nel Motore di Sostituzione:</b>")
        lbl_prio.setStyleSheet("color: #0369A1; font-size: 12px; border: none; background: transparent;")
        cfg_l.addWidget(lbl_prio)

        self.cb_recovery_priority = QComboBox()
        self.cb_recovery_priority.addItem("1. Prima del Potenziamento e prima del Pagamento (Default)", "before_pot")
        self.cb_recovery_priority.addItem("2. Dopo il Potenziamento, prima delle Ore a Pagamento", "after_pot")
        self.cb_recovery_priority.addItem("3. Solo manuale (proposto nel Pannello Laterale Destro)", "manual_only")
        saved_prio = self.db.get_setting("recovery_priority", "before_pot")
        idx_p = max(0, self.cb_recovery_priority.findData(saved_prio))
        self.cb_recovery_priority.setCurrentIndex(idx_p)
        self.cb_recovery_priority.setMinimumWidth(360)
        self.cb_recovery_priority.currentIndexChanged.connect(self._on_recovery_priority_changed)
        cfg_l.addWidget(self.cb_recovery_priority)

        cfg_l.addStretch()

        lbl_flt = QLabel("<b>Filtra:</b>")
        lbl_flt.setStyleSheet("color: #334155; font-size: 12px; border: none; background: transparent;")
        cfg_l.addWidget(lbl_flt)

        self.cb_recovery_filter = QComboBox()
        self.cb_recovery_filter.addItems(["Da recuperare / In scadenza", "Scaduti", "Recuperati", "Tutti"])
        self.cb_recovery_filter.setFixedWidth(200)
        self.cb_recovery_filter.currentIndexChanged.connect(self.refresh_recovery_table)
        cfg_l.addWidget(self.cb_recovery_filter)

        layout.addWidget(cfg_frame)

        # Riepilogo KPI
        kpi_bar = QHBoxLayout()
        kpi_bar.setSpacing(8)
        self.lbl_rec_tot_rem = QLabel("0 ore da recuperare")
        self.lbl_rec_tot_rem.setProperty("class", "PillCounter")
        self.lbl_rec_tot_rem.setStyleSheet("background-color: #E0F7FA; color: #006064; font-weight: 700;")
        self.lbl_rec_expiring = QLabel("0 in scadenza")
        self.lbl_rec_expiring.setProperty("class", "PillCounter")
        self.lbl_rec_expiring.setStyleSheet("background-color: #FEF3C7; color: #92400E; font-weight: 700;")
        self.lbl_rec_expired = QLabel("0 scadute")
        self.lbl_rec_expired.setProperty("class", "PillCounter")
        self.lbl_rec_expired.setStyleSheet("background-color: #FEE2E2; color: #991B1B; font-weight: 700;")
        kpi_bar.addWidget(self.lbl_rec_tot_rem)
        kpi_bar.addWidget(self.lbl_rec_expiring)
        kpi_bar.addWidget(self.lbl_rec_expired)
        kpi_bar.addStretch()
        layout.addLayout(kpi_bar)

        self.table_recovery = QTableWidget(0, 8)
        self.table_recovery.setHorizontalHeaderLabels([
            "DOCENTE", "DATA PERMESSO", "ORE FRUITE", "RECUPERATE", "RESIDUO", "SCADENZA (CCNL)", "STATO", "AZIONI"
        ])
        for ci in (1, 2, 3, 4, 5, 6, 7):
            self.table_recovery.horizontalHeader().setSectionResizeMode(ci, QHeaderView.ResizeToContents)
        self.table_recovery.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table_recovery.verticalHeader().setDefaultSectionSize(42)
        self.table_recovery.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table_recovery.setSelectionBehavior(QAbstractItemView.SelectRows)
        layout.addWidget(self.table_recovery, 1)

        return page

    # ── PAGINA 5: STORICO PROSPETTI ──────────────────────────────────────────

    def _create_page_history(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(12)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("<h1>🕘 Archivio Storico Prospetti Confermati</h1>"))
        hdr.addStretch()

        btn_refresh = QPushButton("Aggiorna Elenco")
        btn_refresh.setObjectName("SecondaryBtn")
        btn_refresh.clicked.connect(self.refresh_history_table)
        hdr.addWidget(btn_refresh)
        layout.addLayout(hdr)

        lbl_desc = QLabel("Consulta, ristampa o ricarica i prospetti delle supplenze precedentemente confermati o le bozze in lavorazione.")
        lbl_desc.setStyleSheet("color: #64748B; font-size: 13px;")
        layout.addWidget(lbl_desc)

        # Sezione Bozze Salvate (visibile quando esistono bozze in lavorazione)
        self.drafts_section = QFrame()
        self.drafts_section.setObjectName("DraftsHistoryBox")
        self.drafts_section.setStyleSheet("""
            QFrame#DraftsHistoryBox {
                background-color: #EFF6FF;
                border: 1px solid #93C5FD;
                border-radius: 8px;
            }
        """)
        ds_l = QVBoxLayout(self.drafts_section)
        ds_l.setContentsMargins(12, 10, 12, 10)
        ds_l.setSpacing(6)
        lbl_ds = QLabel("<b>📝 Bozze Salvate (in lavorazione — non ancora confermate):</b>")
        lbl_ds.setStyleSheet("color: #1E3A8A; font-size: 13px; border: none; background: transparent;")
        ds_l.addWidget(lbl_ds)

        self.table_drafts = QTableWidget(0, 6)
        self.table_drafts.setHorizontalHeaderLabels([
            "DATA BOZZA", "GIORNO", "DOCENTI ASSENTI", "RIGHE / BLOCCATE", "SALVATA IL", "AZIONI"
        ])
        for ci in (0, 1, 3, 4, 5):
            self.table_drafts.horizontalHeader().setSectionResizeMode(ci, QHeaderView.ResizeToContents)
        self.table_drafts.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table_drafts.verticalHeader().setDefaultSectionSize(38)
        self.table_drafts.setMaximumHeight(165)
        self.table_drafts.setEditTriggers(QTableWidget.NoEditTriggers)
        ds_l.addWidget(self.table_drafts)
        self.drafts_section.setVisible(False)
        layout.addWidget(self.drafts_section)

        self.table_history = QTableWidget(0, 6)
        self.table_history.setHorizontalHeaderLabels([
            "DATA PROSPETTO", "GIORNO", "DOCENTI ASSENTI", "SOSTITUZIONI", "CONFERMATO IL", "AZIONI"
        ])
        self.table_history.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_history.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_history.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table_history.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table_history.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.table_history.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.table_history.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_history.verticalHeader().setDefaultSectionSize(40)
        layout.addWidget(self.table_history, 1)

        return page

    # ── PAGINA 4: STATISTICHE ASSENZE ────────────────────────────────────────

    def _create_page_stats(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(14)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("<h1>📊 Statistiche e Rendicontazione Assenze</h1>"))
        hdr.addStretch()

        btn_print_st = QPushButton("🖨 Stampa Report Statistiche")
        btn_print_st.setObjectName("PrimaryBlueBtn")
        btn_print_st.clicked.connect(self.print_stats)
        hdr.addWidget(btn_print_st)

        btn_reset_st = QPushButton("Azzera Statistiche...")
        btn_reset_st.setObjectName("DangerBtn")
        btn_reset_st.clicked.connect(self.reset_stats)
        hdr.addWidget(btn_reset_st)

        layout.addLayout(hdr)

        # KPI Cards
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(12)

        self.card_kpi_w, self.lbl_kpi_w = self._create_kpi_card("Settimanale", "0.0%", "#0284C7")
        self.card_kpi_m, self.lbl_kpi_m = self._create_kpi_card("Mensile", "0.0%", "#0D9488")
        self.card_kpi_t, self.lbl_kpi_t = self._create_kpi_card("Totale Anno", "0.0%", "#16A34A")
        self.card_kpi_d, self.lbl_kpi_d = self._create_kpi_card("Monte Ore Totale", "0", "#6366F1")

        kpi_row.addWidget(self.card_kpi_w)
        kpi_row.addWidget(self.card_kpi_m)
        kpi_row.addWidget(self.card_kpi_t)
        kpi_row.addWidget(self.card_kpi_d)
        layout.addLayout(kpi_row)

        # Parametro organico totale
        org_bar = QHBoxLayout()
        org_bar.addWidget(QLabel("<b>Totale Organico Docenti della Scuola:</b>"))
        self.entry_total_teachers = QLineEdit(str(self.dm.total_teachers))
        self.entry_total_teachers.setFixedWidth(80)
        self.entry_total_teachers.textChanged.connect(self._on_total_teachers_changed)
        org_bar.addWidget(self.entry_total_teachers)
        org_bar.addStretch()
        layout.addLayout(org_bar)

        # Tabella docenti per ore di assenza
        layout.addWidget(QLabel("<b>Dettaglio Ore di Assenza per Docente (Totale Periodo):</b>"))
        self.table_stats_details = QTableWidget(0, 2)
        self.table_stats_details.setHorizontalHeaderLabels(["DOCENTE (Nominativo / Sigla)", "ORE TOTALI ASSENZA"])
        self.table_stats_details.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table_stats_details.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_stats_details.verticalHeader().setDefaultSectionSize(32)
        layout.addWidget(self.table_stats_details, 1)

        return page

    def _create_kpi_card(self, title: str, initial_val: str, accent_color: str) -> Tuple[QFrame, QLabel]:
        card = QFrame()
        card.setProperty("class", "CardFrame")
        card.setStyleSheet(f"""
            QFrame {{
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-top: 4px solid {accent_color};
                border-radius: 8px;
                padding: 12px;
            }}
        """)
        l = QVBoxLayout(card)
        l.setContentsMargins(10, 8, 10, 8)
        lbl_t = QLabel(title)
        lbl_t.setStyleSheet("color: #64748B; font-size: 12px; font-weight: 700; text-transform: uppercase;")
        l.addWidget(lbl_t)
        lbl_v = QLabel(initial_val)
        lbl_v.setStyleSheet(f"font-size: 26px; font-weight: 800; color: {accent_color};")
        l.addWidget(lbl_v)
        return card, lbl_v

    # ── LOGICA DI BUSINESS & GESTIONE DATI ────────────────────────────────────

    def _on_date_changed(self, qdate: QDate):
        """Aggiorna giorno della settimana, carica eventuale bozza salvata e sincronizza assenze plurigiornaliere."""
        dow = qdate.dayOfWeek()
        if 1 <= dow <= 6:
            self.combo_day.setCurrentIndex(dow - 1)
        if not getattr(self, '_loading_draft', False):
            self._load_draft_for_selected_date()
        self._sync_long_absences_for_selected_date(auto_fill=True)

    # ── GESTIONE BOZZE & RIGHE BLOCCATE MANUALMENTE (v4.4) ───────────────────

    def _update_locked_badge(self):
        if not hasattr(self, 'lbl_count_locked'):
            return
        n = len(self._locked_rows)
        if n > 0:
            self.lbl_count_locked.setText(f"🔒 {n} {'bloccata' if n == 1 else 'bloccate'}")
            self.lbl_count_locked.setVisible(True)
        else:
            self.lbl_count_locked.setVisible(False)

    @staticmethod
    def _make_lock_icon(locked: bool) -> QIcon:
        """Disegna un'icona vettoriale ad alto contrasto: lucchetto blu chiuso vs lucchetto grigio aperto."""
        size = 22
        pm = QPixmap(size, size)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)

        if locked:
            # Lucchetto CHIUSO blu pieno
            pen = QPen(QColor("#1D4ED8"), 2.2)
            pen.setCapStyle(Qt.RoundCap)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            # Arco chiuso centrato sopra il corpo
            p.drawArc(QRectF(6.5, 2.5, 9.0, 9.0), 0 * 16, 180 * 16)
            p.drawLine(6.5, 7.0, 6.5, 10.0)
            p.drawLine(15.5, 7.0, 15.5, 10.0)
            # Corpo pieno blu
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#1D4ED8"))
            p.drawRoundedRect(QRectF(4.0, 9.5, 14.0, 10.5), 2.8, 2.8)
            # Foro serratura bianco
            p.setBrush(QColor("#FFFFFF"))
            p.drawEllipse(QRectF(9.6, 13.0, 2.8, 2.8))
        else:
            # Lucchetto APERTO grigio chiaro con arco sollevato verso destra
            pen = QPen(QColor("#94A3B8"), 2.0)
            pen.setCapStyle(Qt.RoundCap)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            # Arco aperto sollevato e spostato a destra
            p.drawArc(QRectF(10.5, 2.0, 8.5, 8.0), 0 * 16, 180 * 16)
            p.drawLine(10.5, 6.0, 10.5, 10.0)
            # Corpo vuoto contornato grigio
            p.setBrush(QColor("#FFFFFF"))
            p.drawRoundedRect(QRectF(3.5, 10.0, 13.0, 9.8), 2.5, 2.5)

        p.end()
        return QIcon(pm)

    def _on_table_cell_clicked(self, row: int, col: int):
        """Un clic sulla colonna del lucchetto (col 4) blocca o sblocca subito la riga."""
        if col == 4:
            self._toggle_lock_row(row)

    def _apply_lock_visual_to_row(self, row_idx: int, is_locked: bool):
        it0 = self.tree.item(row_idx, 0)
        it4 = self.tree.item(row_idx, 4)
        prev_upd = self._updating_cell
        self._updating_cell = True
        try:
            if it0:
                if is_locked:
                    it0.setForeground(QBrush(QColor("#1D4ED8")))
                    it0.setToolTip("Riga bloccata: preservata intatta anche al prossimo PROCEDI")
                else:
                    it0.setForeground(QBrush(QColor("#0F172A")))
                    it0.setToolTip("")
            if it4:
                it4.setIcon(self._icon_locked if is_locked else self._icon_unlocked)
                it4.setText("Bloccata" if is_locked else "Libera")
                it4.setFont(QFont("Segoe UI", 10, QFont.Bold if is_locked else QFont.Normal))
                it4.setForeground(QBrush(QColor("#1D4ED8" if is_locked else "#64748B")))
                if is_locked:
                    it4.setBackground(QBrush(QColor("#DBEAFE")))
                else:
                    meta = it0.data(Qt.UserRole) if it0 else None
                    tag = meta[4] if (meta and len(meta) > 4) else "scoperta"
                    it4.setBackground(QBrush(QColor(Configuration.COLORS.get(tag, "#FFFFFF"))))
                if isinstance(it4, SortableTableWidgetItem):
                    it4.sort_key = 0 if is_locked else 1
                it4.setToolTip(
                    "Bloccata (protetta dal ricalcolo) — clicca per sbloccare"
                    if is_locked else
                    "Libera (ricalcolabile) — clicca per bloccare"
                )
        finally:
            self._updating_cell = prev_upd

    def _toggle_lock_row(self, row_idx: int):
        if row_idx < 0 or row_idx >= self.tree.rowCount():
            return
        it0 = self.tree.item(row_idx, 0)
        it1 = self.tree.item(row_idx, 1)
        it2 = self.tree.item(row_idx, 2)
        it3 = self.tree.item(row_idx, 3)
        if not (it0 and it1 and it2 and it3):
            return
        cls_name = it0.text().strip()
        m_h = re.search(r'\d+', it1.text())
        h_int = int(m_h.group(0)) if m_h else 1
        key = (cls_name, h_int)
        if key in self._locked_rows:
            del self._locked_rows[key]
            self._apply_lock_visual_to_row(row_idx, False)
        else:
            meta = it0.data(Qt.UserRole)
            tag = meta[4] if (meta and len(meta) > 4) else "coperta"
            slug = meta[5] if (meta and len(meta) > 5) else ""
            self._locked_rows[key] = (cls_name, h_int, it2.text().strip(), it3.text().strip(), tag, slug)
            self._apply_lock_visual_to_row(row_idx, True)
        self._update_locked_badge()

    def save_current_draft(self):
        """Salva una bozza del prospetto (riquadri + tabella + righe bloccate) per la data selezionata."""
        date_str = self.date_picker.date().toString("yyyy-MM-dd")
        day_name = self.combo_day.currentText()
        abs_text = self.txt_absent.toPlainText().strip()
        off_site_text = self.txt_off_site.toPlainText().strip()
        short_text = self.txt_short_leave.toPlainText().strip()
        cls_text = self.txt_classes_absent.toPlainText().strip()
        filter_text = self.entry_teacher.text().strip()

        rows_to_save = []
        for r in range(self.tree.rowCount()):
            it0 = self.tree.item(r, 0)
            it1 = self.tree.item(r, 1)
            it2 = self.tree.item(r, 2)
            it3 = self.tree.item(r, 3)
            c0 = it0.text().strip() if it0 else ""
            c1 = it1.text().strip() if it1 else ""
            c2 = it2.text().strip() if it2 else ""
            c3 = it3.text().strip() if it3 else ""
            m_h = re.search(r'\d+', c1)
            h_int = int(m_h.group(0)) if m_h else 1
            meta = it0.data(Qt.UserRole) if it0 else None
            tag = meta[4] if (meta and len(meta) > 4) else "scoperta"
            slug = meta[5] if (meta and len(meta) > 5) else ""
            is_locked = (c0, h_int) in self._locked_rows
            rows_to_save.append((c0, h_int, c2, c3, tag, slug, is_locked))

        self.db.save_draft_plan(
            date_str, day_name, abs_text, off_site_text, short_text, cls_text, filter_text, rows_to_save
        )
        locked_cnt = sum(1 for x in rows_to_save if x[6])
        self._show_draft_banner(date_str, day_name, datetime.now().strftime("%d/%m %H:%M"), locked_cnt)
        QMessageBox.information(
            self, "Bozza Salvata",
            f"Bozza salvata per {day_name} ({date_str}) con {len(rows_to_save)} righe "
            f"({locked_cnt} modifiche manuali bloccate 🔒).\n\n"
            f"Lo storico confermato e il registro recuperi NON sono stati modificati.\n"
            f"Domani potrai aggiungere gli ultimi assenti e cliccare PROCEDI senza perdere le tue modifiche manuali!"
        )

    def _show_draft_banner(self, date_str: str, day_name: str, saved_at: str, locked_cnt: int):
        if not hasattr(self, 'draft_banner'):
            return
        d_disp = f"{date_str[8:10]}/{date_str[5:7]}/{date_str[0:4]}" if len(date_str) >= 10 else date_str
        lock_note = f" • 🔒 {locked_cnt} modifiche manuali protette dal ricalcolo" if locked_cnt > 0 else ""
        self.lbl_draft_info.setText(f"📝 Bozza caricata per {day_name} {d_disp} (salvata: {saved_at}){lock_note}")
        self.draft_banner.setVisible(True)

    def _load_draft_for_selected_date(self):
        """Carica automaticamente eventuale bozza salvata per la data scelta nel calendario."""
        if not hasattr(self, 'date_picker') or not hasattr(self, 'txt_absent'):
            return
        date_str = self.date_picker.date().toString("yyyy-MM-dd")
        draft = self.db.get_draft_plan(date_str)
        if not draft:
            if hasattr(self, 'draft_banner'):
                self.draft_banner.setVisible(False)
            return
        self._apply_draft_data(draft)

    def _apply_draft_data(self, draft: Dict[str, Any]):
        self._loading_draft = True
        try:
            qd = QDate.fromString(draft["date"], "yyyy-MM-dd")
            if qd.isValid() and self.date_picker.date() != qd:
                self.date_picker.setDate(qd)
            if draft.get("day_name"):
                self.combo_day.setCurrentText(draft["day_name"])
            self.txt_absent.setPlainText(draft.get("absent_text", ""))
            self.txt_off_site.setPlainText(draft.get("off_site_text", ""))
            self.txt_short_leave.setPlainText(draft.get("short_text", ""))
            self.txt_classes_absent.setPlainText(draft.get("classes_text", ""))
            self.entry_teacher.setText(draft.get("filter_text", ""))

            raw_rows = draft.get("rows", [])
            self._locked_rows = {}
            display_rows = []
            for r in raw_rows:
                row6 = (r[0], int(r[1]), r[2], r[3], r[4], r[5] if len(r) > 5 else "")
                display_rows.append(row6)
                if len(r) > 6 and bool(r[6]):
                    self._locked_rows[(str(r[0]), int(r[1]))] = row6

            self.current_results = display_rows
            self._populate_table(display_rows)
            self._update_locked_badge()
            saved_at = draft.get("saved_at", "")
            self._show_draft_banner(draft["date"], draft.get("day_name", ""), saved_at, len(self._locked_rows))
        finally:
            self._loading_draft = False

    def discard_current_draft(self):
        date_str = self.date_picker.date().toString("yyyy-MM-dd")
        if QMessageBox.question(
            self, "Scarta Bozza",
            f"Eliminare la bozza salvata per il {date_str} e sbloccare tutte le righe?",
            QMessageBox.Yes | QMessageBox.No
        ) == QMessageBox.Yes:
            self.db.delete_draft_plan(date_str)
            self._locked_rows = {}
            self._update_locked_badge()
            self.draft_banner.setVisible(False)
            self.clear_table()
            self.refresh_history_table()

    # ── GESTIONE ASSENZE PLURIGIORNALIERE & SUPPLENTI (v4.4) ─────────────────

    def _sync_long_absences_for_selected_date(self, auto_fill: bool = True):
        """
        Verifica le assenze plurigiornaliere attive alla data selezionata:
        - Quelle SENZA supplente attivo vengono pre-compilate nel box DOCENTI ASSENTI.
        - Quelle CON supplente attivo vengono memorizzate in `_today_covered_by_sub_slugs`
          (così non consumano sostituzioni interne ma restano in blacklist e statistiche).
        """
        if not hasattr(self, 'date_picker') or not hasattr(self, 'txt_absent'):
            return
        date_str = self.date_picker.date().toString("yyyy-MM-dd")
        to_sub, covered = self.db.get_active_long_absences_for_date(date_str)
        self._today_covered_by_sub_slugs = {r["teacher_slug"] for r in covered}

        if auto_fill:
            # Rimuove eventuali nomi auto-caricati di una data precedente non più attivi
            curr_lines = [x.strip() for x in self.txt_absent.toPlainText().splitlines() if x.strip()]
            new_auto_slugs = {r["teacher_slug"] for r in to_sub}
            covered_slugs = {r["teacher_slug"] for r in covered}
            prev_auto_slugs = {to_slug(x) for x in self._auto_loaded_long_abs_names}

            kept_lines = [
                ln for ln in curr_lines
                if (to_slug(ln) not in prev_auto_slugs or to_slug(ln) in new_auto_slugs)
                and to_slug(ln) not in covered_slugs
            ]
            kept_slugs = {to_slug(x) for x in kept_lines}
            for r in to_sub:
                if r["teacher_slug"] not in kept_slugs:
                    kept_lines.append(r["teacher_name"])
                    kept_slugs.add(r["teacher_slug"])
            self._auto_loaded_long_abs_names = {r["teacher_name"] for r in to_sub}
            new_text = ("\n".join(kept_lines) + "\n") if kept_lines else ""
            if new_text != self.txt_absent.toPlainText():
                self.txt_absent.setPlainText(new_text)

        # Aggiorna il banner informativo in alto
        if hasattr(self, 'long_abs_banner'):
            if to_sub or covered:
                parts = []
                if to_sub:
                    names_s = ", ".join(r["teacher_name"] for r in to_sub)
                    parts.append(f"🔴 {len(to_sub)} assenze plurigiorni da sostituire (pre-caricate): {names_s}")
                if covered:
                    cov_s = ", ".join(f"{r['teacher_name']} (suppl. {r['substitute_name']})" for r in covered)
                    parts.append(f"🟢 {len(covered)} coperti da supplente esterno (sostituzione interrotta): {cov_s}")
                self.lbl_long_abs_info.setText("  •  ".join(parts))
                self.long_abs_banner.setVisible(True)
            else:
                self.long_abs_banner.setVisible(False)

    def _open_long_absence_dialog(self, record: Optional[Dict[str, Any]] = None):
        t_list, t_map = self._get_selectable_teachers()
        dlg = LongAbsenceDialog(self, t_list, t_map, record=record)
        if dlg.exec() and dlg.result_data:
            d = dlg.result_data
            self.db.save_long_absence(
                teacher_slug=d["teacher_slug"],
                teacher_name=d["teacher_name"],
                start_date=d["start_date"],
                return_date=d["return_date"],
                reason=d["reason"],
                substitute_name=d["substitute_name"],
                substitute_start_date=d["substitute_start_date"],
                notes=d["notes"],
                record_id=d["id"],
            )
            self.refresh_long_absences_table()
            self._sync_long_absences_for_selected_date(auto_fill=True)

    def _delete_long_absence(self, record_id: int, teacher_name: str):
        if QMessageBox.question(
            self, "Conferma", f"Eliminare l'assenza plurigiornaliera di {teacher_name}?",
            QMessageBox.Yes | QMessageBox.No
        ) == QMessageBox.Yes:
            self.db.delete_long_absence(record_id)
            self.refresh_long_absences_table()
            self._sync_long_absences_for_selected_date(auto_fill=True)

    def refresh_long_absences_table(self):
        if not hasattr(self, 'table_long_abs'):
            return
        today_str = self.date_picker.date().toString("yyyy-MM-dd") if hasattr(self, 'date_picker') else datetime.now().strftime("%Y-%m-%d")
        flt = self.cb_long_abs_filter.currentText() if hasattr(self, 'cb_long_abs_filter') else "Tutte"
        records = self.db.get_long_absences()

        filtered = []
        for r in records:
            is_active = r["start_date"] <= today_str < r["return_date"]
            is_future = today_str < r["start_date"]
            is_past = today_str >= r["return_date"]
            if flt == "Attive oggi" and not is_active:
                continue
            if flt == "Future" and not is_future:
                continue
            if flt == "Concluse" and not is_past:
                continue
            filtered.append((r, is_active, is_future, is_past))

        self.table_long_abs.setRowCount(0)
        for idx, (r, is_active, is_future, is_past) in enumerate(filtered):
            self.table_long_abs.insertRow(idx)

            def _fmt_d(iso: str) -> str:
                return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]}" if len(iso) >= 10 else "—"

            it_t = QTableWidgetItem(r["teacher_name"])
            it_t.setFont(QFont("Segoe UI", 11, QFont.Bold))
            it_s = QTableWidgetItem(_fmt_d(r["start_date"]))
            it_s.setTextAlignment(Qt.AlignCenter)
            it_r = QTableWidgetItem(_fmt_d(r["return_date"]))
            it_r.setTextAlignment(Qt.AlignCenter)
            it_m = QTableWidgetItem(r["reason"])
            it_sub = QTableWidgetItem(r["substitute_name"] or "—")
            it_sub_d = QTableWidgetItem(_fmt_d(r["substitute_start_date"]) if r["substitute_name"] else "—")
            it_sub_d.setTextAlignment(Qt.AlignCenter)

            sub_active = bool(r["substitute_name"] and (not r["substitute_start_date"] or today_str >= r["substitute_start_date"]))
            if is_past:
                st_txt, bg = "⚪ Conclusa", "#F1F5F9"
            elif is_future:
                st_txt, bg = "🔵 Programmata", "#EFF6FF"
            elif sub_active:
                st_txt, bg = "🟢 Coperto da supplente", "#DCFCE7"
            else:
                st_txt, bg = "🔴 Scoperto (da sostituire)", "#FEE2E2"

            it_st = QTableWidgetItem(st_txt)
            it_st.setBackground(QBrush(QColor(bg)))

            for col_i, it in enumerate((it_t, it_s, it_r, it_m, it_sub, it_sub_d, it_st)):
                self.table_long_abs.setItem(idx, col_i, it)

            btn_box = QWidget()
            bl = QHBoxLayout(btn_box)
            bl.setContentsMargins(4, 2, 4, 2)
            bl.setSpacing(4)
            btn_ed = QPushButton("✏️ Modifica")
            btn_ed.setObjectName("SecondaryBtn")
            btn_ed.setCursor(Qt.PointingHandCursor)
            btn_ed.clicked.connect(lambda _, rec=r: self._open_long_absence_dialog(rec))
            bl.addWidget(btn_ed)

            btn_del = QPushButton("🗑️")
            btn_del.setObjectName("DangerBtn")
            btn_del.setCursor(Qt.PointingHandCursor)
            btn_del.clicked.connect(lambda _, rid=r["id"], tn=r["teacher_name"]: self._delete_long_absence(rid, tn))
            bl.addWidget(btn_del)
            self.table_long_abs.setCellWidget(idx, 7, btn_box)

    # ── GESTIONE REGISTRO RECUPERO PERMESSI BREVI — ART. 16 CCNL (v4.4) ──────

    def _on_recovery_priority_changed(self):
        prio = self.cb_recovery_priority.currentData() or "before_pot"
        self.db.set_setting("recovery_priority", prio)
        logger.info(f"Priorità recupero permessi brevi aggiornata: {prio}")

    def _open_short_leave_debt_dialog(self, record: Optional[Dict[str, Any]] = None):
        t_list, t_map = self._get_selectable_teachers()
        dlg = ShortLeaveDebtDialog(self, t_list, t_map, record=record)
        if dlg.exec() and dlg.result_data:
            d = dlg.result_data
            self.db.upsert_short_leave_debt(
                teacher_slug=d["teacher_slug"],
                teacher_name=d["teacher_name"],
                leave_date=d["leave_date"],
                hours_taken=d["hours_taken"],
                due_date=d["due_date"],
                hours_recovered=d["hours_recovered"],
                notes=d["notes"],
                record_id=d["id"],
            )
            self.refresh_recovery_table()

    def _manual_deduct_recovery(self, record_id: int, teacher_slug: str, teacher_name: str):
        today_str = self.date_picker.date().toString("yyyy-MM-dd") if hasattr(self, 'date_picker') else datetime.now().strftime("%Y-%m-%d")
        ded = self.db.record_short_leave_recovery(
            teacher_slug=teacher_slug,
            hours_count=1,
            recovery_date=today_str,
            detail="Recupero manuale",
            record_id=record_id,
        )
        if ded > 0:
            self.refresh_recovery_table()
            QMessageBox.information(self, "Recupero Registrato", f"Scalata 1 ora di recupero per {teacher_name}.")

    def _delete_short_leave_debt(self, record_id: int, teacher_name: str):
        if QMessageBox.question(
            self, "Conferma", f"Eliminare la voce di permesso breve di {teacher_name} dal registro?",
            QMessageBox.Yes | QMessageBox.No
        ) == QMessageBox.Yes:
            self.db.delete_short_leave_debt(record_id)
            self.refresh_recovery_table()

    def refresh_recovery_table(self):
        if not hasattr(self, 'table_recovery'):
            return
        ref_str = self.date_picker.date().toString("yyyy-MM-dd") if hasattr(self, 'date_picker') else datetime.now().strftime("%Y-%m-%d")
        debts = self.db.get_short_leave_debts(ref_date=ref_str)

        tot_rem = sum(d["hours_remaining"] for d in debts if d["status"] in ("DA_RECUPERARE", "IN_SCADENZA"))
        cnt_expiring = sum(d["hours_remaining"] for d in debts if d["status"] == "IN_SCADENZA")
        cnt_expired = sum(d["hours_remaining"] for d in debts if d["status"] == "SCADUTO")
        self.lbl_rec_tot_rem.setText(f"{tot_rem} ore da recuperare")
        self.lbl_rec_expiring.setText(f"{cnt_expiring} ore in scadenza (≤7gg)")
        self.lbl_rec_expired.setText(f"{cnt_expired} ore scadute")

        flt = self.cb_recovery_filter.currentText() if hasattr(self, 'cb_recovery_filter') else "Tutti"
        filtered = []
        for d in debts:
            st = d["status"]
            if flt == "Da recuperare / In scadenza" and st not in ("DA_RECUPERARE", "IN_SCADENZA"):
                continue
            if flt == "Scaduti" and st != "SCADUTO":
                continue
            if flt == "Recuperati" and st != "RECUPERATO":
                continue
            filtered.append(d)

        status_meta = {
            "DA_RECUPERARE": ("🟡 Da recuperare", "#FEF9C3"),
            "IN_SCADENZA":   ("🟠 In scadenza",   "#FFEDD5"),
            "RECUPERATO":    ("🟢 Recuperato",    "#DCFCE7"),
            "SCADUTO":       ("🔴 Scaduto",       "#FEE2E2"),
        }

        def _fmt_d(iso: str) -> str:
            return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]}" if len(iso) >= 10 else "—"

        self.table_recovery.setRowCount(0)
        for idx, d in enumerate(filtered):
            self.table_recovery.insertRow(idx)

            it_t = QTableWidgetItem(d["teacher_name"])
            it_t.setFont(QFont("Segoe UI", 11, QFont.Bold))
            it_ld = QTableWidgetItem(_fmt_d(d["leave_date"]))
            it_ld.setTextAlignment(Qt.AlignCenter)
            it_tk = QTableWidgetItem(f"{d['hours_taken']}h")
            it_tk.setTextAlignment(Qt.AlignCenter)
            it_rc = QTableWidgetItem(f"{d['hours_recovered']}h")
            it_rc.setTextAlignment(Qt.AlignCenter)
            it_rm = QTableWidgetItem(f"{d['hours_remaining']}h")
            it_rm.setTextAlignment(Qt.AlignCenter)
            it_rm.setFont(QFont("Segoe UI", 11, QFont.Bold))
            it_due = QTableWidgetItem(_fmt_d(d["due_date"]))
            it_due.setTextAlignment(Qt.AlignCenter)

            st_lbl, bg = status_meta.get(d["status"], (d["status"], "#FFFFFF"))
            it_st = QTableWidgetItem(st_lbl)
            it_st.setBackground(QBrush(QColor(bg)))

            for col_i, it in enumerate((it_t, it_ld, it_tk, it_rc, it_rm, it_due, it_st)):
                self.table_recovery.setItem(idx, col_i, it)

            btn_box = QWidget()
            bl = QHBoxLayout(btn_box)
            bl.setContentsMargins(4, 2, 4, 2)
            bl.setSpacing(4)

            if d["hours_remaining"] > 0:
                btn_m1 = QPushButton("✅ -1h")
                btn_m1.setObjectName("PrimaryGreenBtn")
                btn_m1.setCursor(Qt.PointingHandCursor)
                btn_m1.setToolTip("Registra 1 ora di recupero manuale")
                btn_m1.clicked.connect(lambda _, rid=d["id"], sl=d["teacher_slug"], tn=d["teacher_name"]: self._manual_deduct_recovery(rid, sl, tn))
                bl.addWidget(btn_m1)

            btn_ed = QPushButton("✏️")
            btn_ed.setObjectName("SecondaryBtn")
            btn_ed.setCursor(Qt.PointingHandCursor)
            btn_ed.clicked.connect(lambda _, rec=d: self._open_short_leave_debt_dialog(rec))
            bl.addWidget(btn_ed)

            btn_del = QPushButton("🗑️")
            btn_del.setObjectName("DangerBtn")
            btn_del.setCursor(Qt.PointingHandCursor)
            btn_del.clicked.connect(lambda _, rid=d["id"], tn=d["teacher_name"]: self._delete_short_leave_debt(rid, tn))
            bl.addWidget(btn_del)
            self.table_recovery.setCellWidget(idx, 7, btn_box)

    def export_recovery_register_excel(self):
        if not HAS_OPENPYXL:
            return QMessageBox.critical(self, "Errore", "Libreria openpyxl non trovata.")
        path, _ = QFileDialog.getSaveFileName(self, "Esporta Registro Recupero Permessi", "Registro_Recupero_Permessi.xlsx", "Excel files (*.xlsx)")
        if not path:
            return
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Recupero Permessi Brevi"
            headers = ["Docente", "Data Permesso", "Ore Fruite", "Ore Recuperate", "Residuo", "Scadenza (Art. 16 CCNL)", "Stato", "Note"]
            ws.append(headers)
            for c_i in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=c_i)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1E293B")
                cell.alignment = Alignment(horizontal="center")

            debts = self.db.get_short_leave_debts()
            for d in debts:
                ws.append([
                    d["teacher_name"], d["leave_date"], d["hours_taken"],
                    d["hours_recovered"], d["hours_remaining"], d["due_date"],
                    d["status"], d["notes"]
                ])
            for col_letter, w in zip("ABCDEFGH", [24, 15, 12, 16, 12, 22, 16, 30]):
                ws.column_dimensions[col_letter].width = w
            wb.save(path)
            QMessageBox.information(self, "Esportazione Completata", f"Registro salvato in:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Errore", f"Impossibile esportare il registro:\n{e}")

    def _on_total_teachers_changed(self, text: str):
        try:
            val = int(text.strip())
            self.dm.total_teachers = val
            self.db.save_state(self.dm)
        except Exception:
            pass

    def _sync_historical_engine_usage(self):
        """Sincronizza l'engine con lo storico dei piani confermati."""
        try:
            pot_cnt, pay_cnt = self.db.get_historical_substitute_usage()
            self.engine.set_historical_usage(pot_cnt, pay_cnt)
        except Exception as e:
            logger.debug(f"Errore sincronizzazione storico engine: {e}")

    def _on_file_loaded(self, key: str, path: str, loader_func):
        try:
            n = loader_func(path)
            self.loaded_paths[key] = path
            self.db.save_state(self.dm)
            self.refresh_all_data_views()
            QMessageBox.information(
                self, "Caricamento Completato",
                f"File caricato con successo:\n{os.path.basename(path)}\n({n} elementi acquisiti)"
            )
        except Exception as e:
            logger.error(f"Errore caricamento file [{key}]: {e}", exc_info=True)
            QMessageBox.critical(self, "Errore Caricamento", f"Impossibile leggere il file:\n{e}")

    def _show_editor(self, key: str, title: str):
        content = self.dm.preview_data.get(key, "")

        def save_cb(new_content: str):
            if key == 'main':
                self.dm.parse_main(new_content, is_path=False)
            elif key == 'pers':
                self.dm.parse_pers(new_content, key='pers', is_path=False)
            elif key == 'sos':
                self.dm.parse_sos(new_content, is_path=False)
            elif key == 'alt':
                self.dm.parse_alt(new_content, is_path=False)
            elif key in ('pot', 'pay'):
                self.dm.parse_generic(new_content, key=key, is_path=False)

            self.db.save_state(self.dm)
            self.refresh_all_data_views()
            QMessageBox.information(self, "Salvataggio", f"Modifiche a '{title}' salvate con successo.")

        dlg = QtEditorDialog(self, title, content, save_cb)
        dlg.exec()

    def _clear_category(self, key: str, title: str):
        ans = QMessageBox.question(
            self, "Conferma Cancellazione",
            f"Sei sicuro di voler eliminare tutti i dati di '{title}'?",
            QMessageBox.Yes | QMessageBox.No
        )
        if ans == QMessageBox.Yes:
            self.dm.clear_category(key)
            self.db.clear_category(key)
            self.loaded_paths[key] = ""
            self.refresh_all_data_views()

    def refresh_all_data_views(self):
        """Aggiorna le etichette dei riquadri e i suggerimenti per i campi di inserimento."""
        # 1. Main
        cnt_main = len(self.dm.db_main)
        if 'main' in self.file_boxes:
            self.file_boxes['main'].set_loaded_info(
                f"{cnt_main} classi", cnt_main > 0, self.loaded_paths.get('main', '')
            )

        # 2. Pers
        pers_active = sum(1 for v in self.dm.db_pers.values() if isinstance(v, dict) and any(k != '_name' for k in v))
        if 'pers' in self.file_boxes:
            self.file_boxes['pers'].set_loaded_info(
                f"{pers_active} docenti", pers_active > 0, self.loaded_paths.get('pers', '')
            )

        # 3. Sostegno
        sos_active = sum(1 for v in self.dm.db_sos.values() if isinstance(v, dict) and any(k != '_name' for k in v))
        if 'sos' in self.file_boxes:
            self.file_boxes['sos'].set_loaded_info(
                f"{sos_active} docenti", sos_active > 0, self.loaded_paths.get('sos', '')
            )

        # 4, 5, 6
        has_alt = any(self.dm.db_alt[d] for d in self.dm.db_alt)
        if 'alt' in self.file_boxes:
            self.file_boxes['alt'].set_loaded_info("Orario attivo", has_alt, self.loaded_paths.get('alt', ''))

        has_pot = any(self.dm.db_pot[d] for d in self.dm.db_pot)
        if 'pot' in self.file_boxes:
            self.file_boxes['pot'].set_loaded_info("Disponibilità attive", has_pot, self.loaded_paths.get('pot', ''))

        has_pay = any(self.dm.db_pay[d] for d in self.dm.db_pay)
        if 'pay' in self.file_boxes:
            self.file_boxes['pay'].set_loaded_info("Disponibilità attive", has_pay, self.loaded_paths.get('pay', ''))

        # Aggiorna liste di autocompletamento nei selettori
        self._update_dropdown_items()

    def _get_selectable_teachers(self) -> Tuple[List[str], Dict[str, str]]:
        """Restituisce lista visualizzabile e mappatura per abbreviazioni."""
        items = []
        abbr_map = {}
        # Da Personale
        for slug, d in self.dm.db_pers.items():
            name = d.get('_name', slug).strip()
            if not name:
                continue
            disp = f"{name} (Curricolare)"
            items.append((disp, name))

        # Da Sostegno
        for slug, d in self.dm.db_sos.items():
            name = d.get('_name', slug).strip()
            if not name or name in ('ASSENTE', '(provvisorio)'):
                continue
            disp = f"{name} (Sostegno)"
            items.append((disp, name))

        items.sort(key=lambda x: x[1])
        display_list = []
        for disp, val in items:
            if disp not in abbr_map:
                abbr_map[disp] = val
                display_list.append(disp)
        return display_list, abbr_map

    def _update_dropdown_items(self):
        t_list, self.teacher_abbr_map = self._get_selectable_teachers()
        classes = sorted(list(self.dm.db_main.keys()))

        self.cb_absent.clear()
        self.cb_absent.addItems([""] + t_list)

        self.cb_off_site.clear()
        self.cb_off_site.addItems([""] + t_list)

        self.cb_short.clear()
        self.cb_short.addItems([""] + t_list)

        self.cb_classes.clear()
        self.cb_classes.addItems([""] + classes)

        # Completers per digitazione rapida
        comp_t = QCompleter(t_list, self)
        comp_t.setCaseSensitivity(Qt.CaseInsensitive)
        self.cb_absent.setCompleter(comp_t)
        self.cb_off_site.setCompleter(comp_t)
        self.cb_short.setCompleter(comp_t)

        comp_c = QCompleter(classes, self)
        comp_c.setCaseSensitivity(Qt.CaseInsensitive)
        self.cb_classes.setCompleter(comp_c)

    # ── AGGIUNTE RAPIDE ──────────────────────────────────────────────────────

    def _add_quick_teacher(self, txt: QTextEdit, cb: QComboBox):
        sel = cb.currentText().strip()
        if not sel:
            return
        val = self.teacher_abbr_map.get(sel, sel.split('(')[0].strip())
        curr = txt.toPlainText().strip()
        lines = [x.strip() for x in curr.splitlines() if x.strip()]
        if val not in lines:
            lines.append(val)
            txt.setPlainText("\n".join(lines) + "\n")
        cb.setCurrentIndex(0)

    def _add_quick_short_leave(self, txt: QTextEdit, cb: QComboBox, cb_from: QComboBox, cb_to: QComboBox):
        sel = cb.currentText().strip()
        if not sel:
            return
        val = self.teacher_abbr_map.get(sel, sel.split('(')[0].strip())
        h_start = int(cb_from.currentText().replace("ª", ""))
        h_end = int(cb_to.currentText().replace("ª", ""))
        if h_start > h_end:
            h_start, h_end = h_end, h_start
        hours_str = " ".join(str(h) for h in range(h_start, h_end + 1))
        entry = f"{val} {hours_str}"
        curr = txt.toPlainText().strip()
        lines = [x.strip() for x in curr.splitlines() if x.strip()]
        lines.append(entry)
        txt.setPlainText("\n".join(lines) + "\n")
        cb.setCurrentIndex(0)

    def _add_quick_off_site(self, txt: QTextEdit, cb: QComboBox,
                            cb_from: Optional[QComboBox] = None, cb_to: Optional[QComboBox] = None):
        sel = cb.currentText().strip()
        if not sel:
            return
        val = self.teacher_abbr_map.get(sel, sel.split('(')[0].strip())
        entry = val
        if cb_from is not None and cb_from.currentIndex() > 0:
            h_start = int(cb_from.currentText().replace("ª", ""))
            h_end = int(cb_to.currentText().replace("ª", "")) if cb_to is not None else h_start
            if h_start > h_end:
                h_start, h_end = h_end, h_start
            hours_str = " ".join(str(h) for h in range(h_start, h_end + 1))
            entry = f"{val} {hours_str}"

        curr = txt.toPlainText().strip()
        lines = [x.strip() for x in curr.splitlines() if x.strip()]
        if entry not in lines:
            lines.append(entry)
            txt.setPlainText("\n".join(lines) + "\n")
        cb.setCurrentIndex(0)
        if cb_from is not None:
            cb_from.setCurrentIndex(0)

    def _add_quick_class(self, txt: QTextEdit, cb: QComboBox,
                         cb_from: Optional[QComboBox] = None, cb_to: Optional[QComboBox] = None):
        sel = cb.currentText().strip()
        if not sel:
            return
        entry = sel
        if cb_from is not None and cb_from.currentIndex() > 0:
            h_start = int(cb_from.currentText().replace("ª", ""))
            h_end = int(cb_to.currentText().replace("ª", "")) if cb_to is not None else h_start
            if h_start > h_end:
                h_start, h_end = h_end, h_start
            hours_str = " ".join(str(h) for h in range(h_start, h_end + 1))
            entry = f"{sel} {hours_str}"

        curr = txt.toPlainText().strip()
        lines = [x.strip() for x in curr.splitlines() if x.strip()]
        if entry not in lines:
            lines.append(entry)
            txt.setPlainText("\n".join(lines) + "\n")
        cb.setCurrentIndex(0)
        if cb_from is not None:
            cb_from.setCurrentIndex(0)

    def _apply_absent_to_filter(self):
        curr = self.txt_absent.toPlainText().strip()
        teachers = [x.strip() for x in re.split(r'[\n,]+', curr) if len(x.strip()) > 1]
        if not teachers:
            return QMessageBox.warning(self, "Attenzione", "Nessun docente presente nell'elenco degli assenti.")
        unique_t = [(t, t) for t in dict.fromkeys(teachers)]
        dlg = TeacherSelectionDialog(self, "Seleziona Assenti da Inviare al Filtro", unique_t)
        if dlg.exec():
            selected = dlg.selected_teachers
            if selected:
                existing = [x.strip() for x in re.split(r'[,;]+', self.entry_teacher.text()) if x.strip()]
                for s in selected:
                    if s not in existing:
                        existing.append(s)
                self.entry_teacher.setText(", ".join(existing))

    def _apply_off_site_to_filter(self):
        curr = self.txt_off_site.toPlainText().strip()
        parsed = []
        for entry in re.split(r'[\n,;]+', curr):
            entry = entry.strip()
            if len(entry) <= 1:
                continue
            tokens = entry.split()
            hrs = []
            while len(tokens) > 1 and re.match(r'^([1-8][ª°]?(?:\s*-\s*[1-8][ª°]?)?)$', tokens[-1].strip()):
                hrs.insert(0, tokens.pop().strip())
            t = " ".join(tokens).upper()
            if t:
                label = f"{t} (ore: {' '.join(hrs)})" if hrs else f"{t} (tutto il giorno)"
                parsed.append((t, label))
        if not parsed:
            return QMessageBox.warning(self, "Attenzione", "Nessun docente presente nell'elenco dei fuori sede.")
        dlg = TeacherSelectionDialog(self, "Seleziona Docenti Fuori Sede da Inviare al Filtro", parsed)
        if dlg.exec():
            selected = dlg.selected_teachers
            if selected:
                existing = [x.strip() for x in re.split(r'[,;]+', self.entry_teacher.text()) if x.strip()]
                for s in selected:
                    if s not in existing:
                        existing.append(s)
                self.entry_teacher.setText(", ".join(existing))

    def _apply_short_to_filter(self):
        curr = self.txt_short_leave.toPlainText().strip()
        permessi = []
        for line in curr.splitlines():
            for entry in line.strip().split(','):
                parts = entry.strip().split()
                if len(parts) >= 2 and any(p.isdigit() for p in parts[1:]):
                    t = parts[0].upper()
                    hrs = [p for p in parts[1:] if p.isdigit()]
                    permessi.append((t, f"{t} (ore: {' '.join(hrs)})"))
        if not permessi:
            return QMessageBox.warning(self, "Attenzione", "Nessun permesso breve valido inserito.")
        dlg = TeacherSelectionDialog(self, "Seleziona Permessi da Inviare al Filtro", permessi)
        if dlg.exec():
            selected = dlg.selected_teachers
            if selected:
                existing = [x.strip() for x in re.split(r'[,;]+', self.entry_teacher.text()) if x.strip()]
                for s in selected:
                    if s not in existing:
                        existing.append(s)
                self.entry_teacher.setText(", ".join(existing))

    # ── CALCOLO DELLE SOSTITUZIONI ───────────────────────────────────────────

    def clear_table(self, keep_locks: bool = False):
        self.tree.setSortingEnabled(False)
        self.tree.setRowCount(0)
        self.tree.setSortingEnabled(True)
        self.current_results = []
        if not keep_locks:
            self._locked_rows = {}
            self._update_locked_badge()
        self._update_counter_badges(0, 0, 0, 0)
        self._clear_side_alternatives_panel()
        if hasattr(self, 'btn_advance_proposals'):
            self.btn_advance_proposals.setVisible(False)

    def run_calculation(self):
        locked_snapshot = dict(self._locked_rows)
        self.clear_table(keep_locks=True)
        # Sincronizza e pre-compila automaticamente eventuali assenze plurigiornaliere attive per la data scelta
        target_date_str = self.date_picker.date().toString("yyyy-MM-dd")
        self._sync_long_absences_for_selected_date(auto_fill=True)
        covered_by_sub_slugs = set(self._today_covered_by_sub_slugs)

        day = self.combo_day.currentText()
        raw_input = self.entry_teacher.text().strip()

        ui_targets_set = {to_slug(x) for x in re.split(r'[,;]+', raw_input) if len(x.strip()) > 1} if raw_input else set()
        raw_bl = self.txt_absent.toPlainText().strip()
        stats_targets_list = [to_slug(x) for x in re.split(r'[\n,]+', raw_bl) if len(x.strip()) > 1]
        stats_targets_set = set(stats_targets_list)

        raw_off_site = self.txt_off_site.toPlainText().strip()
        off_site_map = parse_off_site_teachers(raw_off_site)

        actual_short_leaves_map: Dict[str, List[int]] = {}
        for line in self.txt_short_leave.toPlainText().splitlines():
            for entry in line.strip().split(','):
                parts = entry.strip().split()
                if len(parts) >= 2:
                    s_slug = to_slug(parts[0])
                    hours = [int(p) for p in parts[1:] if p.isdigit()]
                    if s_slug and hours:
                        actual_short_leaves_map.setdefault(s_slug, []).extend(hours)

        all_candidate_targets = list(
            (
                ui_targets_set
                .union(stats_targets_set)
                .union(off_site_map.keys())
                .union(actual_short_leaves_map.keys())
            ) - covered_by_sub_slugs
        )
        if not all_candidate_targets and not covered_by_sub_slugs:
            return QMessageBox.critical(self, "Errore", "Inserisci almeno un docente (assente, fuori sede, permesso o da sostituire).")

        # Se FILTRO DOCENTE è compilato, il motore calcola sostituzioni SOLO per i docenti nel filtro,
        # così i docenti esclusi (es. coperti da supplente) NON consumano potenziamenti/disposizioni!
        substitution_targets = [t for t in ui_targets_set if t not in covered_by_sub_slugs] if ui_targets_set else all_candidate_targets

        blacklist = list(stats_targets_list)
        for cov_slug in covered_by_sub_slugs:
            if cov_slug not in blacklist:
                blacklist.append(cov_slug)
        engine_short_leaves: Dict[str, List[int]] = {k: list(v) for k, v in actual_short_leaves_map.items()}

        # Integra i docenti fuori sede nel motore (tutto il giorno -> blacklist; parziali -> engine_short_leaves)
        for o_slug, o_hrs in off_site_map.items():
            if o_hrs is None:
                if o_slug not in blacklist:
                    blacklist.append(o_slug)
                engine_short_leaves.pop(o_slug, None)
            elif o_slug not in blacklist:
                merged = set(engine_short_leaves.get(o_slug, []))
                merged.update(o_hrs)
                engine_short_leaves[o_slug] = sorted(merged)

        for t in all_candidate_targets:
            if t not in engine_short_leaves and t not in blacklist:
                blacklist.append(t)

        raw_cls = self.txt_classes_absent.toPlainText().strip()
        absent_classes_map = parse_absent_classes(raw_cls)

        # Sincronizza utilizzo storico e crediti di recupero permessi brevi (Art. 16 CCNL) prima del calcolo
        self._sync_historical_engine_usage()
        rec_credits = self.db.get_active_recovery_credits_map(ref_date=target_date_str)
        rec_priority = self.db.get_setting("recovery_priority", "before_pot")
        self.engine.set_recovery_credits(rec_credits, priority=rec_priority)

        results = self.engine.find_substitutions(
            day, substitution_targets, blacklist, engine_short_leaves, absent_classes_map,
            locked_rows=locked_snapshot if locked_snapshot else None
        )
        results.sort(key=lambda x: (x[0], x[1]))
        self.current_results = results

        # Aggiorna _locked_rows mantenendo solo le righe effettivamente preservate (non in conflitto)
        self._locked_rows = {
            (str(r[0]), int(r[1])): r
            for r in results
            if (str(r[0]), int(r[1])) in self.engine.last_locked_keys
        }
        self._update_locked_badge()

        # Aggiornamento statistiche giornaliere con la data effettiva
        # I docenti Fuori Sede (missioni/incarichi) sono in servizio e NON contano come assenze!
        # I docenti Assenti / Permessi Brevi esclusi dal FILTRO o coperti da supplente esterno
        # vengono comunque conteggiati nelle statistiche assenze senza consumare sostituti!
        try:
            tot = int(self.entry_total_teachers.text().strip()) if self.entry_total_teachers.text().strip() else self.dm.total_teachers
            self.dm.total_teachers = tot
            new_details: Dict[str, int] = {}
            counted_in_results: set = set()
            for r in results:
                if len(r) >= 6:
                    h_row = int(r[1])
                    for ts in str(r[5]).split(','):
                        if not ts:
                            continue
                        is_abs_full = ts in stats_targets_set
                        is_abs_short = ts in actual_short_leaves_map and h_row in actual_short_leaves_map[ts]
                        if is_abs_full or is_abs_short:
                            new_details[ts] = new_details.get(ts, 0) + 1
                            counted_in_results.add(ts)

            # Conta le ore di assenza anche per i docenti assenti esclusi dal FILTRO o coperti da supplente esterno
            for ts in stats_targets_set.union(covered_by_sub_slugs):
                if ts not in substitution_targets and ts not in counted_in_results:
                    hrs_cnt = self.engine.count_teacher_scheduled_hours(day, ts, absent_classes_map)
                    if hrs_cnt > 0:
                        new_details[ts] = hrs_cnt
            for ts, s_hrs in actual_short_leaves_map.items():
                if ts not in stats_targets_set and ts not in substitution_targets and ts not in counted_in_results:
                    hrs_cnt = self.engine.count_teacher_scheduled_hours(day, ts, absent_classes_map, only_hours=s_hrs)
                    if hrs_cnt > 0:
                        new_details[ts] = hrs_cnt

            if new_details:
                self.db.accumulate_daily_stats(new_details, tot, target_date=target_date_str)
                self.update_stats_display()
        except Exception as e:
            logger.error(f"Errore aggiornamento statistiche giornaliere: {e}")

        # Popolamento Tabella UI (i risultati sono già calcolati esattamente sui substitution_targets)
        self._populate_table(results)
        self._update_advance_proposals_badge()

        # Segnala eventuali conflitti su docenti assegnati manualmente in bozza ma ora assenti
        if getattr(self.engine, 'last_locked_conflicts', None):
            QMessageBox.warning(
                self, "Conflitto con Modifiche in Bozza",
                "Alcuni docenti assegnati manualmente in bozza risultano ora assenti:\n\n"
                + "\n".join(self.engine.last_locked_conflicts)
            )

        if not results:
            QMessageBox.information(self, "Esito", "Nessuna classe scoperta o sostituzione richiesta per i criteri indicati.")

    def _populate_table(self, rows_to_display: List[Tuple[Any, ...]]):
        self._populating_table = True
        self.tree.setSortingEnabled(False)
        try:
            self.tree.setRowCount(0)
            c_tot = len(rows_to_display)
            c_cov, c_pay, c_unc = 0, 0, 0

            for r_idx, r in enumerate(rows_to_display):
                cls_name = str(r[0])
                hour_int = int(r[1])
                hour_str = f"{hour_int}ª"
                sit_txt = str(r[2])
                sub_txt = str(r[3])
                tag = str(r[4])

                if tag == 'scoperta':
                    c_unc += 1
                elif tag == 'pagamento':
                    c_pay += 1
                    c_cov += 1
                else:
                    c_cov += 1

                self.tree.insertRow(r_idx)

                # Chiave di ordinamento naturale per la classe (es. 1A -> (1, 'A'), 10A -> (10, 'A'))
                m_cls = re.match(r'^(\d+)(.*)$', cls_name.strip())
                cls_key = (int(m_cls.group(1)), m_cls.group(2).upper()) if m_cls else (999, cls_name.upper())

                it0 = SortableTableWidgetItem(cls_name, sort_key=cls_key)
                it0.setTextAlignment(Qt.AlignCenter)
                it0.setFont(QFont("Segoe UI", 11, QFont.Bold))

                # Ordinamento numerico reale per l'ora
                it1 = SortableTableWidgetItem(hour_str, sort_key=hour_int)
                it1.setTextAlignment(Qt.AlignCenter)
                it1.setFont(QFont("Segoe UI", 11, QFont.Bold))

                # Ordinamento per situazione / docente assente
                it2 = SortableTableWidgetItem(sit_txt, sort_key=sit_txt.upper())
                it2.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)

                # Ordinamento per sostituzione / nota
                it3 = SortableTableWidgetItem(sub_txt, sort_key=sub_txt.upper())
                it3.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
                it3.setFont(QFont("Segoe UI", 11, QFont.Bold if tag in ('scoperta', 'pagamento') else QFont.Normal))

                # Colonna stato blocco (icona vettoriale blu chiuso 'Bloccata' vs grigio aperto 'Libera')
                is_locked = (cls_name, hour_int) in self._locked_rows
                it4 = SortableTableWidgetItem("Bloccata" if is_locked else "Libera", sort_key=(0 if is_locked else 1))
                it4.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
                it4.setFont(QFont("Segoe UI", 10, QFont.Bold if is_locked else QFont.Normal))

                # Colore di sfondo riga
                bg_hex = Configuration.COLORS.get(tag, "#FFFFFF")
                brush = QBrush(QColor(bg_hex))
                meta_tuple = (cls_name, hour_int, sit_txt, sub_txt, tag, r[5] if len(r) > 5 else "")
                for it in (it0, it1, it2, it3):
                    it.setBackground(brush)
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
                    it.setData(Qt.UserRole, meta_tuple)
                it4.setBackground(brush)
                it4.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                it4.setData(Qt.UserRole, meta_tuple)

                self.tree.setItem(r_idx, 0, it0)
                self.tree.setItem(r_idx, 1, it1)
                self.tree.setItem(r_idx, 2, it2)
                self.tree.setItem(r_idx, 3, it3)
                self.tree.setItem(r_idx, 4, it4)
                self._apply_lock_visual_to_row(r_idx, is_locked)

            self._update_counter_badges(c_tot, c_cov, c_pay, c_unc)
        finally:
            self.tree.setSortingEnabled(True)
            self._populating_table = False

    def _on_table_item_changed(self, item: QTableWidgetItem):
        """Sincronizza in tempo reale modifiche manuali digitate nelle celle (situazione, note, uscite/entrate)."""
        if getattr(self, '_populating_table', False) or getattr(self, '_updating_cell', False):
            return
        if item.column() == 4:
            return

        row = item.row()
        if row < 0 or row >= self.tree.rowCount():
            return

        it0 = self.tree.item(row, 0)
        it1 = self.tree.item(row, 1)
        it2 = self.tree.item(row, 2)
        it3 = self.tree.item(row, 3)
        if not (it0 and it1 and it2 and it3):
            return

        c0 = it0.text().strip()
        c1 = it1.text().strip()
        c2 = it2.text().strip()
        c3 = it3.text().strip()

        # Determina tag e stato di copertura in base alla modifica digitata
        c3_u = c3.upper()
        if "SCOPERTA" in c3_u:
            tag = "scoperta"
        elif "ANTICIPO" in c3_u:
            tag = "anticipo"
        elif "RECUPERO" in c3_u:
            tag = "recupero"
        elif "COPERTA" in c3_u or any(k in c3_u for k in ["ESCE", "ENTRA", "NON ENTRA", "NON VIENE", "USCITA", "ENTRATA", "ASSENTE"]):
            tag = "coperta"
        elif "DISP" in c3_u:
            tag = "disp_class"
        elif "SOSTEGNO" in c3_u:
            tag = "sostegno"
        elif "COMPRESENZA" in c3_u:
            tag = "compresenza"
        elif "POTENZIAMENTO" in c3_u:
            tag = "potenziamento"
        elif "PAGAMENTO" in c3_u:
            tag = "pagamento"
        elif c3:
            tag = "coperta"
        else:
            tag = "scoperta"

        self._updating_cell = True
        try:
            bg_hex = Configuration.COLORS.get(tag, "#FFFFFF")
            brush = QBrush(QColor(bg_hex))
            for c in range(5):
                cell_item = self.tree.item(row, c)
                if cell_item:
                    cell_item.setBackground(brush)

            it3.setFont(QFont("Segoe UI", 11, QFont.Bold if tag in ('scoperta', 'pagamento') else QFont.Normal))

            m_h = re.search(r'\d+', c1)
            h_int = int(m_h.group(0)) if m_h else 1
            old_meta = it0.data(Qt.UserRole)
            slug = old_meta[5] if (old_meta and len(old_meta) > 5) else ""
            new_meta = (c0, h_int, c2, c3, tag, slug)
            for c in range(5):
                cell_item = self.tree.item(row, c)
                if cell_item:
                    cell_item.setData(Qt.UserRole, new_meta)

            # Aggiorna la chiave di ordinamento per la cella modificata
            if isinstance(item, SortableTableWidgetItem):
                if item.column() == 0:
                    m_cls = re.match(r'^(\d+)(.*)$', c0)
                    item.sort_key = (int(m_cls.group(1)), m_cls.group(2).upper()) if m_cls else (999, c0.upper())
                elif item.column() == 1:
                    item.sort_key = h_int
                elif item.column() == 2:
                    item.sort_key = c2.upper()
                elif item.column() == 3:
                    item.sort_key = c3.upper()
        finally:
            self._updating_cell = False

        self._locked_rows[(c0, h_int)] = new_meta
        self._apply_lock_visual_to_row(row, True)
        self._update_locked_badge()
        self._recalculate_badges_from_table()
        logger.info(f"Cella modificata manualmente riga {row}: col {item.column()} -> {item.text()} (tag: {tag})")

    def _recalculate_badges_from_table(self):
        """Ricalcola i badge contatori in base allo stato effettivo e visibile delle celle."""
        c_tot = self.tree.rowCount()
        c_cov, c_pay, c_unc = 0, 0, 0
        for r in range(c_tot):
            it3 = self.tree.item(r, 3)
            sub_txt = it3.text().upper() if it3 else ""
            if "SCOPERTA" in sub_txt:
                c_unc += 1
            elif "PAGAMENTO" in sub_txt:
                c_pay += 1
                c_cov += 1
            else:
                c_cov += 1
        self._update_counter_badges(c_tot, c_cov, c_pay, c_unc)

    def _update_counter_badges(self, total: int, covered: int, pay: int, uncovered: int):
        self.lbl_count_total.setText(f"{total} ore scoperte")
        self.lbl_count_covered.setText(f"{covered} coperte")
        self.lbl_count_pay.setText(f"{pay} a pagamento")
        self.lbl_count_uncovered.setText(f"{uncovered} scoperte")

    def _filter_table_rows(self, query: str):
        q = query.strip().upper()
        for r in range(self.tree.rowCount()):
            row_text = " ".join(
                self.tree.item(r, c).text().upper() for c in range(self.tree.columnCount()) if self.tree.item(r, c)
            )
            self.tree.setRowHidden(r, bool(q and q not in row_text))

    # ── PANNELLO LATERALE INTERATTIVO ALTERNATIVE ────────────────────────────

    def _clear_side_alternatives_panel(self):
        self.lbl_side_info.setText("Seleziona una riga nella tabella per visualizzare tutti i sostituti disponibili.")
        while self.side_alt_layout.count():
            item = self.side_alt_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

    def _on_table_selection_changed(self):
        selected_rows = self.tree.selectionModel().selectedRows()
        if not selected_rows:
            self._clear_side_alternatives_panel()
            return
        row_idx = selected_rows[0].row()
        item = self.tree.item(row_idx, 0)
        if not item:
            return
        meta = item.data(Qt.UserRole)
        if not meta:
            return
        cls_name, hour_num, sit_txt, current_sub, tag, teacher_slug = meta
        # Usa il testo visibile effettivo delle celle se modificato
        it2 = self.tree.item(row_idx, 2)
        it3 = self.tree.item(row_idx, 3)
        actual_sit = it2.text().strip() if it2 else sit_txt
        actual_sub = it3.text().strip() if it3 else current_sub
        self._populate_side_alternatives(row_idx, cls_name, hour_num, actual_sit, actual_sub, tag)

    def _populate_side_alternatives(self, row_idx: int, cls_name: str, hour_num: int, sit_txt: str, current_sub: str, tag: str):
        while self.side_alt_layout.count():
            it = self.side_alt_layout.takeAt(0)
            if it.widget():
                it.widget().deleteLater()

        self.lbl_side_info.setText(
            f"<b>Classe: {cls_name}  •  {hour_num}ª Ora</b><br>"
            f"<span style='color:#64748B;'>Situazione: {sit_txt}</span>"
        )

        # Cerca alternative calcolate dall'engine
        alts = self.engine.last_alternatives.get((cls_name, hour_num), [])

        if not alts:
            lbl_no = QLabel("<i>Nessun docente alternativo libero a quest'ora.</i>")
            lbl_no.setStyleSheet("color:#94A3B8; font-size:12px; margin: 8px 0;")
            self.side_alt_layout.addWidget(lbl_no)
        else:
            for text_sub, sub_tag, reason in alts:
                is_active = (text_sub.split('(')[0].strip() in current_sub)
                bg_col = Configuration.COLORS.get(sub_tag, "#F1F5F9")
                btn_alt = QPushButton(f"{text_sub}\n↳ {reason}")
                btn_alt.setCursor(Qt.PointingHandCursor)
                border_style = "2px solid #0284C7" if is_active else "1px solid #CBD5E1"
                btn_alt.setStyleSheet(f"""
                    QPushButton {{
                        background-color: {bg_col};
                        border: {border_style};
                        border-radius: 6px;
                        padding: 8px 10px;
                        text-align: left;
                        font-weight: 600;
                        font-size: 12px;
                    }}
                    QPushButton:hover {{
                        border: 2px solid #0284C7;
                    }}
                """)
                btn_alt.clicked.connect(lambda _, ts=text_sub, st=sub_tag, r_i=row_idx: self._apply_substitute_to_row(r_i, ts, st))
                self.side_alt_layout.addWidget(btn_alt)

        # Cerca proposte di anticipo ora per questa classe e ora (escludendo i docenti di sostegno)
        adv_props = [
            p for p in self.engine.last_advance_by_slot.get((cls_name, hour_num), [])
            if not p.get("is_sostegno")
        ]
        if adv_props:
            lbl_adv = QLabel("<b>⏩ Anticipo Ora Possibile (stessa classe):</b>")
            lbl_adv.setStyleSheet("color: #1D4ED8; font-size: 11.5px; margin-top: 8px; border: none;")
            self.side_alt_layout.addWidget(lbl_adv)

            for prop in adv_props:
                avail_ico = "🟢" if prop.get("availability_type") == "ora_buca" else "🔵"
                is_active_adv = (prop["teacher"].upper() in current_sub.upper() and "ANTICIPO" in current_sub.upper())
                border_adv = "2px solid #1D4ED8" if is_active_adv else "1px solid #93C5FD"
                btn_adv = QPushButton(
                    f"⏩ {prop['teacher']} (anticipa la {prop['from_hour']}ª ora)\n"
                    f"{avail_ico} {prop['reason']}\n"
                    f"↳ {prop['effect']}"
                )
                btn_adv.setCursor(Qt.PointingHandCursor)
                btn_adv.setStyleSheet(f"""
                    QPushButton {{
                        background-color: #DBEAFE;
                        border: {border_adv};
                        border-radius: 6px;
                        padding: 7px 9px;
                        text-align: left;
                        font-weight: 600;
                        font-size: 11.5px;
                        color: #1E3A8A;
                    }}
                    QPushButton:hover {{
                        border: 2px solid #1D4ED8;
                        background-color: #BFDBFE;
                    }}
                """)
                btn_adv.clicked.connect(
                    lambda _, ts=prop["suggested_text"], r_i=row_idx: self._apply_substitute_to_row(r_i, ts, "anticipo")
                )
                self.side_alt_layout.addWidget(btn_adv)

        # Box Azioni e Note Rapide
        quick_frame = QFrame()
        quick_frame.setStyleSheet("background-color: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 6px; padding: 6px; margin-top: 8px;")
        q_lay = QVBoxLayout(quick_frame)
        q_lay.setContentsMargins(6, 6, 6, 6)
        q_lay.setSpacing(5)

        lbl_q = QLabel("<b>Azioni e Note Rapide:</b>")
        lbl_q.setStyleSheet("font-size: 11px; color: #475569;")
        q_lay.addWidget(lbl_q)

        btn_edit_dlg = QPushButton("✏️ Modifica Sostituto o Nota...")
        btn_edit_dlg.setCursor(Qt.PointingHandCursor)
        btn_edit_dlg.setStyleSheet("padding: 5px 8px; font-size: 11px; text-align: left; background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 4px;")
        btn_edit_dlg.clicked.connect(lambda: self.open_edit_substitute_dialog(row_idx))
        q_lay.addWidget(btn_edit_dlg)

        btn_exit_1515 = QPushButton("🚪 La classe esce alle ore 15,15")
        btn_exit_1515.setCursor(Qt.PointingHandCursor)
        btn_exit_1515.setStyleSheet("padding: 5px 8px; font-size: 11px; text-align: left; background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 4px;")
        btn_exit_1515.clicked.connect(lambda: self.mark_selected_as_early_exit("15,15"))
        q_lay.addWidget(btn_exit_1515)

        btn_late_2 = QPushButton("⏰ La classe entra alla 2ª ora")
        btn_late_2.setCursor(Qt.PointingHandCursor)
        btn_late_2.setStyleSheet("padding: 5px 8px; font-size: 11px; text-align: left; background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 4px;")
        btn_late_2.clicked.connect(lambda: self.mark_selected_as_late_entry("2ª"))
        q_lay.addWidget(btn_late_2)

        self.side_alt_layout.addWidget(quick_frame)
        self.side_alt_layout.addStretch()

    def _update_advance_proposals_badge(self):
        """Aggiorna il pulsante/avviso delle proposte di anticipo ora nella barra superiore (solo docenti curricolari)."""
        all_props = getattr(self.engine, 'last_advance_proposals', []) or []
        props = [p for p in all_props if not p.get("is_sostegno")]
        if not props:
            self.btn_advance_proposals.setVisible(False)
            return
        classes_cnt = len({p["class"] for p in props})
        urgent_cnt = sum(1 for p in props if p.get("current_tag") in ("scoperta", "pagamento", "sostegno"))
        cls_word = "classe" if classes_cnt == 1 else "classi"
        if urgent_cnt > 0:
            self.btn_advance_proposals.setText(f"⏩ Proposte Anticipo ({len(props)} su {classes_cnt} {cls_word})")
            self.btn_advance_proposals.setStyleSheet("""
                QPushButton {
                    background-color: #2563EB; color: #FFFFFF; border: none;
                    border-radius: 12px; padding: 4px 12px; font-weight: 700; font-size: 12px;
                }
                QPushButton:hover { background-color: #1D4ED8; }
            """)
        else:
            self.btn_advance_proposals.setText(f"⏩ Proposte Anticipo ({len(props)})")
            self.btn_advance_proposals.setStyleSheet("""
                QPushButton {
                    background-color: #DBEAFE; color: #1E3A8A; border: 1px solid #93C5FD;
                    border-radius: 12px; padding: 4px 12px; font-weight: 700; font-size: 12px;
                }
                QPushButton:hover { background-color: #BFDBFE; }
            """)
        self.btn_advance_proposals.setVisible(True)

    def open_advance_proposals_dialog(self):
        """Apre l'elenco multi-classe delle proposte di anticipo ora."""
        props = getattr(self.engine, 'last_advance_proposals', []) or []
        if not props:
            return QMessageBox.information(
                self, "Proposte di Anticipo Ora",
                "Nessuna proposta di anticipo ora individuata per il calcolo corrente."
            )
        dlg = AdvanceHourDialog(self, props, self._apply_advance_proposal_by_slot)
        dlg.exec()

    def _apply_advance_proposal_by_slot(self, cls_name: str, hour_num: int, new_sub_text: str, new_tag: str = "anticipo"):
        """Trova la riga corrispondente a (classe, ora) nella tabella e vi applica la proposta di anticipo."""
        for r in range(self.tree.rowCount()):
            it0 = self.tree.item(r, 0)
            it1 = self.tree.item(r, 1)
            if not it0 or not it1:
                continue
            m_h = re.search(r'\d+', it1.text())
            h_int = int(m_h.group(0)) if m_h else 0
            if it0.text().strip() == cls_name and h_int == hour_num:
                self._apply_substitute_to_row(r, new_sub_text, new_tag)
                return

    def _apply_substitute_to_row(self, row_idx: int, new_sub_text: str, new_tag: str):
        if row_idx < 0 or row_idx >= self.tree.rowCount():
            return
        it3 = self.tree.item(row_idx, 3)
        it0 = self.tree.item(row_idx, 0)
        if not it3 or not it0:
            return

        self._updating_cell = True
        try:
            it3.setText(new_sub_text)
            bg_hex = Configuration.COLORS.get(new_tag, "#FFFFFF")
            brush = QBrush(QColor(bg_hex))
            for c in range(5):
                item = self.tree.item(row_idx, c)
                if item:
                    item.setBackground(brush)

            meta = list(it0.data(Qt.UserRole)) if it0.data(Qt.UserRole) else [it0.text(), 1, self.tree.item(row_idx, 2).text(), new_sub_text, new_tag, ""]
            if len(meta) >= 5:
                meta[3] = new_sub_text
                meta[4] = new_tag
            for c in range(5):
                item = self.tree.item(row_idx, c)
                if item:
                    item.setData(Qt.UserRole, tuple(meta))
            self._locked_rows[(str(meta[0]), int(meta[1]))] = tuple(meta)
            self._apply_lock_visual_to_row(row_idx, True)
        finally:
            self._updating_cell = False

        self._update_locked_badge()
        logger.info(f"Riga {row_idx} modificata e bloccata: {new_sub_text} (tag: {new_tag})")
        self._recalculate_badges_from_table()
        # Aggiorna il pannello laterale
        self._on_table_selection_changed()

    def mark_selected_as_covered(self):
        sel = self.tree.selectionModel().selectedRows()
        if not sel:
            return
        row_idx = sel[0].row()
        self._apply_substitute_to_row(row_idx, "COPERTA MANUALMENTE", "coperta")

    def mark_selected_as_uncovered(self):
        sel = self.tree.selectionModel().selectedRows()
        if not sel:
            return
        row_idx = sel[0].row()
        self._apply_substitute_to_row(row_idx, "CLASSE SCOPERTA", "scoperta")

    def mark_selected_as_early_exit(self, custom_hour: str = "15,15"):
        sel = self.tree.selectionModel().selectedRows()
        if not sel:
            return
        row_idx = sel[0].row()
        self._apply_substitute_to_row(row_idx, f"LA CLASSE ESCE ALLE ORE {custom_hour}", "coperta")

    def mark_selected_as_late_entry(self, hour_str: str = "2ª"):
        sel = self.tree.selectionModel().selectedRows()
        if not sel:
            return
        row_idx = sel[0].row()
        self._apply_substitute_to_row(row_idx, f"LA CLASSE ENTRA ALLA {hour_str} ORA", "coperta")

    def _prompt_early_exit(self):
        sel = self.tree.selectionModel().selectedRows()
        if not sel:
            return
        row_idx = sel[0].row()
        hour_val, ok = QInputDialog.getText(
            self, "Uscita Anticipata",
            "Inserisci l'orario di uscita della classe (es. 14,10 oppure 15,15):",
            text="15,15"
        )
        if ok and hour_val.strip():
            self._apply_substitute_to_row(row_idx, f"LA CLASSE ESCE ALLE ORE {hour_val.strip()}", "coperta")

    def open_edit_substitute_dialog(self, row_idx: Optional[int] = None):
        """Apre la finestra di dialogo modale per modificare il testo o scegliere da candidati."""
        if row_idx is None:
            sel = self.tree.selectionModel().selectedRows()
            if not sel:
                return
            row_idx = sel[0].row()
        if row_idx < 0 or row_idx >= self.tree.rowCount():
            return

        it0 = self.tree.item(row_idx, 0)
        it1 = self.tree.item(row_idx, 1)
        it2 = self.tree.item(row_idx, 2)
        it3 = self.tree.item(row_idx, 3)
        if not (it0 and it1 and it2 and it3):
            return

        cls_name = it0.text().strip()
        hour_str = it1.text().strip()
        sit_txt = it2.text().strip()
        current_sub = it3.text().strip()

        m_h = re.search(r'\d+', hour_str)
        h_int = int(m_h.group(0)) if m_h else 1
        alts = self.engine.last_alternatives.get((cls_name, h_int), [])
        cand_list = [t[0] for t in alts]

        dlg = EditSubstituteDialog(self, cls_name, hour_str, sit_txt, current_sub, cand_list)
        if dlg.exec() and dlg.result_text:
            new_text = dlg.result_text.strip()
            c3_u = new_text.upper()
            if "SCOPERTA" in c3_u:
                tag = "scoperta"
            elif "ANTICIPO" in c3_u:
                tag = "anticipo"
            elif "RECUPERO" in c3_u:
                tag = "recupero"
            elif "PAGAMENTO" in c3_u:
                tag = "pagamento"
            elif "DISP" in c3_u:
                tag = "disp_class"
            elif "SOSTEGNO" in c3_u:
                tag = "sostegno"
            elif "COMPRESENZA" in c3_u:
                tag = "compresenza"
            elif "POTENZIAMENTO" in c3_u:
                tag = "potenziamento"
            else:
                tag = "coperta"
            self._apply_substitute_to_row(row_idx, new_text, tag)

    # ── MENU CONTESTUALE TABELLA ─────────────────────────────────────────────

    def _show_table_context_menu(self, pos):
        item = self.tree.itemAt(pos)
        if not item:
            return
        row = item.row()
        self.tree.selectRow(row)

        menu = QMenu(self)
        act_edit = menu.addAction("✏️ Modifica Sostituto o Nota...")
        act_edit.triggered.connect(lambda: self.open_edit_substitute_dialog(row))

        it0_m = self.tree.item(row, 0)
        it1_m = self.tree.item(row, 1)
        m_hm = re.search(r'\d+', it1_m.text()) if it1_m else None
        is_row_locked = bool(it0_m and m_hm and (it0_m.text().strip(), int(m_hm.group(0))) in self._locked_rows)
        act_lock = menu.addAction("🔓 Sblocca riga (consenti ricalcolo)" if is_row_locked else "🔒 Blocca riga (proteggi dal ricalcolo)")
        act_lock.triggered.connect(lambda: self._toggle_lock_row(row))

        menu.addSeparator()
        act_exit = menu.addAction("🚪 La classe esce alle ore 15,15")
        act_exit.triggered.connect(lambda: self.mark_selected_as_early_exit("15,15"))

        act_exit_other = menu.addAction("🚪 La classe esce in anticipo...")
        act_exit_other.triggered.connect(self._prompt_early_exit)

        act_late = menu.addAction("⏰ La classe entra alla 2ª ora")
        act_late.triggered.connect(lambda: self.mark_selected_as_late_entry("2ª"))

        menu.addSeparator()
        act_cov = menu.addAction("✅ Segna come Coperta")
        act_cov.triggered.connect(self.mark_selected_as_covered)

        act_unc = menu.addAction("⛔ Segna come Classe Scoperta")
        act_unc.triggered.connect(self.mark_selected_as_uncovered)

        menu.addSeparator()
        act_del = menu.addAction("❌ Rimuovi riga dalla tabella")
        act_del.triggered.connect(lambda: self.tree.removeRow(row))

        act_copy = menu.addAction("📋 Copia dati riga negli appunti")
        act_copy.triggered.connect(lambda: self._copy_row_to_clipboard(row))

        menu.exec(self.tree.viewport().mapToGlobal(pos))

    def _copy_row_to_clipboard(self, row: int):
        vals = [self.tree.item(row, c).text() for c in range(4) if self.tree.item(row, c)]
        QApplication.clipboard().setText("\t".join(vals))

    # ── CONFERMA PROSPETTO & STORICO ─────────────────────────────────────────

    def confirm_current_plan(self):
        if self.tree.rowCount() == 0:
            return QMessageBox.warning(self, "Attenzione", "Nessuna riga di sostituzione presente nella tabella da confermare.")

        date_str = self.date_picker.date().toString("yyyy-MM-dd")
        day_name = self.combo_day.currentText()
        abs_text = self.txt_absent.toPlainText().strip()
        off_site_text = self.txt_off_site.toPlainText().strip()
        short_text = self.txt_short_leave.toPlainText().strip()
        cls_text = self.txt_classes_absent.toPlainText().strip()

        rows_to_save = []
        for r in range(self.tree.rowCount()):
            it0 = self.tree.item(r, 0)
            it1 = self.tree.item(r, 1)
            it2 = self.tree.item(r, 2)
            it3 = self.tree.item(r, 3)

            c0 = it0.text().strip() if it0 else ""
            c1 = it1.text().strip() if it1 else ""
            c2 = it2.text().strip() if it2 else ""
            c3 = it3.text().strip() if it3 else ""

            m_h = re.search(r'\d+', c1)
            h_int = int(m_h.group(0)) if m_h else 1

            meta = it0.data(Qt.UserRole) if it0 else None
            tag = meta[4] if (meta and len(meta) > 4) else "scoperta"
            slug = meta[5] if (meta and len(meta) > 5) else ""

            c3_u = c3.upper()
            if "SCOPERTA" in c3_u:
                tag = "scoperta"
            elif "ANTICIPO" in c3_u:
                tag = "anticipo"
            elif "RECUPERO" in c3_u:
                tag = "recupero"
            elif "COPERTA" in c3_u or any(k in c3_u for k in ["ESCE", "ENTRA", "NON ENTRA", "NON VIENE", "USCITA", "ENTRATA", "ASSENTE"]):
                tag = "coperta"
            elif "PAGAMENTO" in c3_u:
                tag = "pagamento"

            rows_to_save.append((c0, h_int, c2, c3, tag, slug))

        self.db.save_confirmed_plan(date_str, day_name, abs_text, short_text, cls_text, rows_to_save, off_site_text=off_site_text)
        # Se esisteva una bozza per questa data, viene promossa a definitiva ed eliminata
        self.db.delete_draft_plan(date_str)
        if hasattr(self, 'draft_banner'):
            self.draft_banner.setVisible(False)
        self._sync_historical_engine_usage()

        # 1. Registra automaticamente i nuovi permessi brevi nel registro recuperi (Art. 16 CCNL)
        registered_debts = 0
        for line in short_text.splitlines():
            for entry in line.strip().split(','):
                tokens = entry.strip().split()
                hrs_list = []
                while len(tokens) > 1 and re.match(r'^([1-8])[ª°]?$', tokens[-1].strip()):
                    hrs_list.append(int(re.sub(r'\D', '', tokens.pop())))
                if tokens and hrs_list:
                    t_name = " ".join(tokens).upper()
                    t_slug = to_slug(t_name)
                    if t_slug:
                        self.db.upsert_short_leave_debt(t_slug, t_name, date_str, len(set(hrs_list)))
                        registered_debts += 1

        # 2. Scala automaticamente le ore recuperate tramite sostituzione 'RECUPERO PERMESSO'
        recovered_hours = 0
        for r_item in rows_to_save:
            c0_r, h_r, _, c3_r, tag_r, _ = r_item
            if tag_r == "recupero" or "RECUPERO PERMESSO" in str(c3_r).upper():
                m_rec = re.search(r'RECUPERO\s+PERMESSO:\s*([^\(\n]+)', str(c3_r), re.IGNORECASE)
                if m_rec:
                    rec_name = m_rec.group(1).strip()
                    rec_slug = to_slug(rec_name)
                    if rec_slug:
                        recovered_hours += self.db.record_short_leave_recovery(
                            rec_slug, hours_count=1, recovery_date=date_str, detail=f"{c0_r} ({h_r}ª ora)"
                        )

        extra_notes = []
        if registered_debts > 0:
            extra_notes.append(f"• {registered_debts} permessi brevi registrati/aggiornati nel Registro Recuperi (scadenza Art. 16 CCNL).")
        if recovered_hours > 0:
            extra_notes.append(f"• {recovered_hours} ore di permesso breve scalate automaticamente come recuperate.")
        extra_str = ("\n\n" + "\n".join(extra_notes)) if extra_notes else ""

        QMessageBox.information(
            self, "Prospetto Confermato",
            f"Il prospetto per {day_name} ({date_str}) è stato salvato nello storico!\n"
            f"I contatori per la rotazione equa sono stati aggiornati.{extra_str}"
        )

    def refresh_history_table(self):
        # 1. Aggiorna sezione Bozze Salvate (se presenti)
        if hasattr(self, 'table_drafts'):
            drafts = self.db.get_all_draft_plans()
            self.drafts_section.setVisible(len(drafts) > 0)
            self.table_drafts.setRowCount(0)
            for d_idx, d in enumerate(drafts):
                self.table_drafts.insertRow(d_idx)
                it_d = QTableWidgetItem(d['date'])
                it_d.setTextAlignment(Qt.AlignCenter)
                it_day = QTableWidgetItem(d['day_name'])
                it_day.setTextAlignment(Qt.AlignCenter)
                it_abs = QTableWidgetItem(d['absent_text'].replace('\n', ', '))
                r_list = d.get('rows', [])
                l_cnt = sum(1 for x in r_list if len(x) > 6 and x[6])
                it_cnt = QTableWidgetItem(f"{len(r_list)} righe (🔒 {l_cnt})")
                it_cnt.setTextAlignment(Qt.AlignCenter)
                it_sav = QTableWidgetItem(d.get('saved_at', ''))
                for ci, it in enumerate((it_d, it_day, it_abs, it_cnt, it_sav)):
                    self.table_drafts.setItem(d_idx, ci, it)

                b_box = QWidget()
                bl = QHBoxLayout(b_box)
                bl.setContentsMargins(4, 2, 4, 2)
                btn_ld = QPushButton("Ricarica Bozza")
                btn_ld.setObjectName("PrimaryBlueBtn")
                btn_ld.clicked.connect(lambda _, dr=d: (self._apply_draft_data(dr), self.btn_nav_today.setChecked(True), self.stacked.setCurrentIndex(0)))
                bl.addWidget(btn_ld)
                btn_dl = QPushButton("Elimina")
                btn_dl.setObjectName("DangerBtn")
                btn_dl.clicked.connect(lambda _, ds=d['date']: (self.db.delete_draft_plan(ds), self.refresh_history_table()))
                bl.addWidget(btn_dl)
                self.table_drafts.setCellWidget(d_idx, 5, b_box)

        # 2. Aggiorna tabella Prospetti Confermati
        plans = self.db.get_confirmed_plans()
        self.table_history.setRowCount(0)
        for r_idx, p in enumerate(plans):
            self.table_history.insertRow(r_idx)
            it_date = QTableWidgetItem(p['date'])
            it_date.setTextAlignment(Qt.AlignCenter)
            it_day = QTableWidgetItem(p['day_name'])
            it_day.setTextAlignment(Qt.AlignCenter)
            it_abs = QTableWidgetItem(p['absent_text'].replace('\n', ', '))
            it_cnt = QTableWidgetItem(f"{len(p.get('rows', []))} sostituzioni")
            it_cnt.setTextAlignment(Qt.AlignCenter)
            it_conf = QTableWidgetItem(p.get('confirmed_at', ''))

            self.table_history.setItem(r_idx, 0, it_date)
            self.table_history.setItem(r_idx, 1, it_day)
            self.table_history.setItem(r_idx, 2, it_abs)
            self.table_history.setItem(r_idx, 3, it_cnt)
            self.table_history.setItem(r_idx, 4, it_conf)

            # Azioni
            btn_box = QWidget()
            b_l = QHBoxLayout(btn_box)
            b_l.setContentsMargins(4, 2, 4, 2)
            btn_load = QPushButton("Ricarica")
            btn_load.setObjectName("PrimaryBlueBtn")
            btn_load.clicked.connect(lambda _, plan_data=p: self._load_plan_from_history(plan_data))
            b_l.addWidget(btn_load)

            btn_del = QPushButton("Elimina")
            btn_del.setObjectName("DangerBtn")
            btn_del.clicked.connect(lambda _, d_str=p['date']: self._delete_plan_from_history(d_str))
            b_l.addWidget(btn_del)

            self.table_history.setCellWidget(r_idx, 5, btn_box)

    def _load_plan_from_history(self, p: Dict[str, Any]):
        try:
            qd = QDate.fromString(p['date'], "yyyy-MM-dd")
            if qd.isValid():
                self.date_picker.setDate(qd)
            self.combo_day.setCurrentText(p.get('day_name', ''))
            self.txt_absent.setPlainText(p.get('absent_text', ''))
            self.txt_off_site.setPlainText(p.get('off_site_text', ''))
            self.txt_short_leave.setPlainText(p.get('short_text', ''))
            self.txt_classes_absent.setPlainText(p.get('classes_text', ''))

            rows = p.get('rows', [])
            self.current_results = rows
            self._populate_table(rows)
            self.btn_nav_today.setChecked(True)
            self.stacked.setCurrentIndex(0)
            QMessageBox.information(self, "Storico", f"Prospetto del {p['date']} ricaricato con successo.")
        except Exception as e:
            logger.error(f"Errore ricaricamento prospetto: {e}")

    def _delete_plan_from_history(self, date_str: str):
        if QMessageBox.question(self, "Conferma", f"Eliminare il prospetto del {date_str} dallo storico?",
                                QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
            self.db.delete_confirmed_plan(date_str)
            self.refresh_history_table()

    # ── ESPORTAZIONE & ANTEPRIMA STAMPA ──────────────────────────────────────

    def _collect_table_export_data(self) -> Tuple[List[Tuple[Tuple[Any, ...], str]], str, str, str, str, str, str, str]:
        """Raccoglie i dati effettivi e visibili dalla tabella (comprese tutte le modifiche digitate a mano)."""
        rows_data = []
        for r in range(self.tree.rowCount()):
            it0 = self.tree.item(r, 0)
            it1 = self.tree.item(r, 1)
            it2 = self.tree.item(r, 2)
            it3 = self.tree.item(r, 3)

            c0 = it0.text().strip() if it0 else ""
            c1 = it1.text().strip() if it1 else ""
            c2 = it2.text().strip() if it2 else ""
            c3 = it3.text().strip() if it3 else ""
            vals = (c0, c1, c2, c3)

            meta = it0.data(Qt.UserRole) if it0 else None
            tag = meta[4] if (meta and len(meta) > 4) else "scoperta"

            c3_u = c3.upper()
            if "SCOPERTA" in c3_u:
                tag = "scoperta"
            elif "ANTICIPO" in c3_u:
                tag = "anticipo"
            elif "RECUPERO" in c3_u:
                tag = "recupero"
            elif "COPERTA" in c3_u or any(k in c3_u for k in ["ESCE", "ENTRA", "NON ENTRA", "NON VIENE", "USCITA", "ENTRATA", "ASSENTE"]):
                tag = "coperta"
            elif "DISP" in c3_u:
                tag = "disp_class"
            elif "SOSTEGNO" in c3_u:
                tag = "sostegno"
            elif "COMPRESENZA" in c3_u:
                tag = "compresenza"
            elif "POTENZIAMENTO" in c3_u:
                tag = "potenziamento"
            elif "PAGAMENTO" in c3_u:
                tag = "pagamento"
            elif c3:
                tag = "coperta"

            rows_data.append((vals, tag))

        abs_txt = self.txt_absent.toPlainText().strip()
        explicit_off_site_txt = self.txt_off_site.toPlainText().strip()
        short_txt = self.txt_short_leave.toPlainText().strip()
        cls_txt = self.txt_classes_absent.toPlainText().strip()
        teacher_txt = self.entry_teacher.text().strip()
        off_site_txt = compute_off_site_text(teacher_txt, abs_txt, short_txt, explicit_off_site_txt)
        day_txt = self.combo_day.currentText()
        date_txt = self.date_picker.date().toString("dd/MM/yyyy")
        return rows_data, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt

    def print_preview(self):
        rows, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt = self._collect_table_export_data()
        if not rows:
            return QMessageBox.warning(self, "Attenzione", "Nessuna riga di sostituzione da stampare.")
        html_code = generate_print_preview_html(
            rows, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt, self.logo_path
        )
        open_html_in_browser(html_code, self.temp_files)

    def export_excel(self):
        if not HAS_OPENPYXL:
            return QMessageBox.critical(self, "Errore", "Libreria openpyxl non trovata.")
        rows, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt = self._collect_table_export_data()
        if not rows:
            return QMessageBox.warning(self, "Attenzione", "Nessuna riga di sostituzione da esportare.")
        path, _ = QFileDialog.getSaveFileName(self, "Salva Foglio Excel", "Prospetto_Sostituzioni.xlsx", "Excel files (*.xlsx)")
        if not path:
            return
        try:
            export_to_excel(path, rows, abs_txt, off_site_txt, short_txt, cls_txt, date_txt, day_txt)
            QMessageBox.information(self, "Esportazione Completata", f"File Excel salvato con successo:\n{path}")
        except Exception as e:
            logger.error(f"Errore esportazione Excel: {e}", exc_info=True)
            QMessageBox.critical(self, "Errore Esportazione", f"Impossibile salvare il file Excel:\n{e}")

    def export_word(self):
        if not HAS_DOCX:
            return QMessageBox.critical(self, "Errore", "Libreria python-docx non trovata.")
        rows, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt = self._collect_table_export_data()
        if not rows:
            return QMessageBox.warning(self, "Attenzione", "Nessuna riga di sostituzione da esportare.")

        dlg = WordExportModeDialog(self)
        if not dlg.exec() or not dlg.choice:
            return
        mode = dlg.choice

        path, _ = QFileDialog.getSaveFileName(self, "Salva Documento Word", "Prospetto_Sostituzioni.docx", "Word files (*.docx)")
        if not path:
            return
        try:
            export_to_word(
                path, mode, rows, teacher_txt, day_txt, date_txt,
                abs_txt, off_site_txt, short_txt, cls_txt, self.logo_path
            )
            QMessageBox.information(self, "Esportazione Word", f"Documento Word salvato con successo:\n{path}")
        except Exception as e:
            logger.error(f"Errore esportazione Word: {e}", exc_info=True)
            QMessageBox.critical(self, "Errore Esportazione Word", f"Impossibile generare il documento:\n{e}")

    # ── STATISTICHE ASSENZE ──────────────────────────────────────────────────

    def update_stats_display(self):
        w, m, t, d, det = self.db.get_stats()
        self.lbl_kpi_w.setText(f"{w}%")
        self.lbl_kpi_m.setText(f"{m}%")
        self.lbl_kpi_t.setText(f"{t}%")
        self.lbl_kpi_d.setText(str(d))

        self.table_stats_details.setRowCount(0)
        sorted_dets = sorted(det.items(), key=lambda x: x[1], reverse=True)
        for r_idx, (t_name, h_count) in enumerate(sorted_dets):
            self.table_stats_details.insertRow(r_idx)
            it_name = QTableWidgetItem(str(t_name))
            it_count = QTableWidgetItem(str(h_count))
            it_count.setTextAlignment(Qt.AlignCenter)
            it_count.setFont(QFont("Segoe UI", 11, QFont.Bold))
            self.table_stats_details.setItem(r_idx, 0, it_name)
            self.table_stats_details.setItem(r_idx, 1, it_count)

    def print_stats(self):
        w, m, t, d, agg_details = self.db.get_stats()
        html_code = generate_stats_html(w, m, t, d, agg_details)
        open_html_in_browser(html_code, self.temp_files)

    def reset_stats(self):
        ans = QMessageBox.question(
            self, "Conferma Azzeramento",
            "Vuoi davvero azzerare tutte le statistiche storiche delle assenze?\n"
            "Verrà creato un backup automatico del database di sicurezza.",
            QMessageBox.Yes | QMessageBox.No
        )
        if ans == QMessageBox.Yes:
            self.db.reset_stats()
            self.update_stats_display()
            QMessageBox.information(self, "Statistiche", "Le statistiche sono state azzerate.")

    # ── BACKUP & DATABASE ────────────────────────────────────────────────────

    def export_db_file(self):
        path, _ = QFileDialog.getSaveFileName(self, "Esporta Backup Database", f"sostituzioni_db_backup_{datetime.now().strftime('%Y%m%d')}.sqlite", "SQLite DB (*.sqlite)")
        if path:
            try:
                self.db.export_db(path)
                QMessageBox.information(self, "Backup Database", "Database esportato con successo.")
            except Exception as e:
                QMessageBox.critical(self, "Errore", f"Impossibile esportare il database:\n{e}")

    def import_db_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Importa Database SQLite", "", "SQLite DB (*.sqlite)")
        if not path:
            return
        ans = QMessageBox.question(
            self, "Conferma Importazione",
            "L'importazione sostituirà i dati attuali (verrà creato prima un backup di sicurezza automatico).\nContinuare?",
            QMessageBox.Yes | QMessageBox.No
        )
        if ans == QMessageBox.Yes:
            try:
                self.db.import_db(path)
                if self.db.load_state(self.dm):
                    self.refresh_all_data_views()
                    self.clear_table()
                    self.update_stats_display()
                    self.refresh_history_table()
                    QMessageBox.information(self, "Importazione", "Database importato con successo!")
                else:
                    QMessageBox.critical(self, "Errore", "Impossibile caricare lo stato dal database importato.")
            except Exception as e:
                QMessageBox.critical(self, "Errore Import", f"File non valido o corrotto:\n{e}")

    def reset_all_data(self):
        ans = QMessageBox.question(
            self, "ATTENZIONE — RESET COMPLETO",
            "Questa operazione cancellerà tutti gli orari, le disponibilità e lo storico!\n\n"
            "Verrà creato un backup automatico. Vuoi davvero procedere?",
            QMessageBox.Yes | QMessageBox.No
        )
        if ans == QMessageBox.Yes:
            self.db.create_backup("before_full_reset")
            self.dm = DataManager()
            self.engine = SubstitutionEngine(self.dm)
            self.loaded_paths = {}
            self.clear_table()
            self.txt_absent.clear()
            self.txt_off_site.clear()
            self.txt_short_leave.clear()
            self.txt_classes_absent.clear()
            self.entry_teacher.clear()

            with self.db.get_connection() as conn:
                conn.execute("DELETE FROM daily_stats")
                conn.execute("DELETE FROM settings")
                conn.execute("DELETE FROM data_store")
                conn.execute("DELETE FROM preview_store")
                conn.execute("DELETE FROM confirmed_plans")
                conn.commit()

            self.refresh_all_data_views()
            self.update_stats_display()
            self.refresh_history_table()
            QMessageBox.information(self, "Reset", "Tutti i dati sono stati cancellati.")

    # ── AIUTO E INFORMAZIONI ──────────────────────────────────────────────────

    def show_about(self):
        AboutDialog(self).exec()

    def show_guide(self):
        GuideDialog(self, self.open_manual_html).exec()

    def open_manual_html(self):
        manual_path = Configuration.resource_path("manuale_utente.html")
        if not os.path.exists(manual_path):
            manual_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "manuale_utente.html")
        if os.path.exists(manual_path):
            open_html_in_browser(open(manual_path, encoding='utf-8').read(), self.temp_files)
        else:
            QMessageBox.critical(self, "Errore", "File manuale_utente.html non trovato.")

    def closeEvent(self, event):
        """Pulizia file temporanei alla chiusura."""
        for p in self.temp_files:
            try:
                if os.path.exists(p):
                    os.unlink(p)
            except Exception:
                pass
        self.db.save_state(self.dm)
        event.accept()

