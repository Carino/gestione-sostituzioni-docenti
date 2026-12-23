"""
gestione_sostituzioni.qt_dialogs
Finestre di dialogo e componenti ausiliari PySide6 per Gestione Sostituzioni v4.6:
- QtEditorDialog: editor tabellare CSV avanzato con protezione anti-troncamento
- GuideDialog: manuale rapido interattivo aggiornato alla versione 4.6
- AboutDialog: finestra informazioni versione 4.6 (23 Dicembre 2026)
- WordExportModeDialog: selezione modalità esportazione Word (A Colori / B-N)
- TeacherSelectionDialog: selezione rapida docenti con checkbox per "Applica a Filtro"
- EditSubstituteDialog: modifica manuale sostituto o nota rapida
- AdvanceHourDialog: elenco multi-classe delle proposte di anticipo ora
- LongAbsenceDialog: inserimento/modifica assenze plurigiornaliere e supplenti nominati
- ShortLeaveDebtDialog: inserimento/modifica ore di recupero permessi brevi (Art. 16 CCNL)
"""

import csv
import io
import logging
from typing import List, Callable, Optional, Any, Dict

from PySide6.QtCore import Qt, QDate
from PySide6.QtGui import QFont, QColor, QBrush
from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QTableWidget, QTableWidgetItem, QHeaderView, QFrame,
    QTextBrowser, QCheckBox, QScrollArea, QWidget, QMessageBox,
    QComboBox, QLineEdit, QDateEdit, QSpinBox, QFormLayout, QCompleter
)

from .config import Configuration
from .utils import to_slug, compute_ccnl_recovery_due_date

logger = logging.getLogger("GestioneSostituzioni.QtDialogs")


class QtEditorDialog(QDialog):
    """Editor CSV in PySide6 con ricerca e protezione integrale delle righe in overflow."""

    def __init__(self, parent, title: str, content: str, on_save: Callable[[str], None], max_rows: int = 1200):
        super().__init__(parent)
        self.setWindowTitle(f"📊 Editor Tabellare — {title}")
        self.resize(1280, 780)
        self.on_save = on_save
        self.max_rows = max_rows
        self.overflow_rows: List[List[str]] = []
        self.delimiter = ";"

        self.rows: List[List[str]] = []
        if content:
            lines = content.splitlines()
            first = lines[0] if lines else ""
            self.delimiter = ";" if first.count(";") >= first.count(",") else ","
            try:
                self.rows = list(csv.reader(lines, delimiter=self.delimiter))
            except Exception as e:
                logger.error(f"Errore parsing editor CSV: {e}")
                self.rows = []

        if not self.rows:
            self.rows = [["" for _ in range(16)] for _ in range(50)]

        max_cols = max((len(r) for r in self.rows), default=12)
        max_cols = min(max(max_cols, 12), 80)
        self.max_cols = max_cols

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(10)

        # Toolbar superiore
        toolbar = QFrame()
        toolbar.setObjectName("EditorToolbar")
        tb_layout = QHBoxLayout(toolbar)
        tb_layout.setContentsMargins(14, 10, 14, 10)

        btn_save = QPushButton("💾  Salva e Chiudi")
        btn_save.setObjectName("PrimaryGreenBtn")
        btn_save.setCursor(Qt.PointingHandCursor)
        btn_save.clicked.connect(self.save)
        tb_layout.addWidget(btn_save)

        btn_add_row = QPushButton("➕ Aggiungi Riga")
        btn_add_row.setObjectName("SecondaryBtn")
        btn_add_row.setCursor(Qt.PointingHandCursor)
        btn_add_row.clicked.connect(self._append_empty_row)
        tb_layout.addWidget(btn_add_row)

        lbl_hint = QLabel("✏️ Doppio clic su qualsiasi cella per modificare il valore")
        lbl_hint.setStyleSheet("color: #E2E8F0; font-size: 13px; margin-left: 12px;")
        tb_layout.addWidget(lbl_hint)
        tb_layout.addStretch()

        if len(self.rows) > self.max_rows:
            self.overflow_rows = self.rows[self.max_rows:]
            lbl_ovf = QLabel(f"⚠ {len(self.overflow_rows)} righe oltre il limite (preservate al salvataggio)")
            lbl_ovf.setStyleSheet(
                "background: #FEF3C7; color: #92400E; padding: 4px 10px; "
                "border-radius: 6px; font-weight: 600;"
            )
            tb_layout.addWidget(lbl_ovf)

        btn_cancel = QPushButton("Annulla")
        btn_cancel.setObjectName("SecondaryBtn")
        btn_cancel.clicked.connect(self.reject)
        tb_layout.addWidget(btn_cancel)

        layout.addWidget(toolbar)

        # Tabella
        self.table = QTableWidget(min(len(self.rows), self.max_rows), max_cols, self)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setDefaultSectionSize(150)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setHorizontalHeaderLabels([f"Col {i + 1}" for i in range(max_cols)])

        for r_idx, row in enumerate(self.rows[:self.max_rows]):
            for c_idx in range(max_cols):
                val = row[c_idx] if c_idx < len(row) else ""
                item = QTableWidgetItem(val)
                self.table.setItem(r_idx, c_idx, item)

        layout.addWidget(self.table, 1)

        # Barra di stato
        status = QLabel(
            f"📄 {self.table.rowCount()} righe mostrate  •  {max_cols} colonne  •  "
            f"{len(self.rows)} righe totali  •  Delimitatore: «{self.delimiter}»"
        )
        status.setStyleSheet("color: #64748B; font-size: 12px;")
        layout.addWidget(status)

    def _append_empty_row(self):
        r = self.table.rowCount()
        self.table.insertRow(r)
        for c in range(self.max_cols):
            self.table.setItem(r, c, QTableWidgetItem(""))
        self.table.scrollToBottom()

    def save(self):
        output = io.StringIO()
        try:
            writer = csv.writer(output, delimiter=self.delimiter, quoting=csv.QUOTE_MINIMAL)
            for r in range(self.table.rowCount()):
                row = []
                for c in range(self.table.columnCount()):
                    it = self.table.item(r, c)
                    row.append(it.text() if it else "")
                while row and not row[-1]:
                    row.pop()
                if any(row):
                    writer.writerow(row)

            for row in self.overflow_rows:
                row_copy = list(row)
                while row_copy and not row_copy[-1]:
                    row_copy.pop()
                if any(row_copy):
                    writer.writerow([str(x) for x in row_copy])

            self.on_save(output.getvalue())
            self.accept()
        except Exception as e:
            logger.error(f"Errore salvataggio editor Qt: {e}", exc_info=True)
            QMessageBox.critical(self, "Errore Salvataggio", f"Impossibile salvare il contenuto:\n{e}")


class AboutDialog(QDialog):
    """Finestra About aggiornata alla Versione 4.0."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Informazioni su {Configuration.APP_NAME}")
        self.setFixedSize(460, 340)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(28, 28, 28, 24)
        layout.setSpacing(8)

        title = QLabel(Configuration.APP_NAME)
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 24px; font-weight: 800; color: #0F172A;")
        layout.addWidget(title)

        badge = QLabel(f"Versione {Configuration.APP_VERSION} — Edizione PySide6 (Qt 6)")
        badge.setAlignment(Qt.AlignCenter)
        badge.setStyleSheet(
            "font-size: 14px; font-weight: 700; color: #0284C7; "
            "background: #E0F2FE; padding: 6px 14px; border-radius: 12px;"
        )
        layout.addWidget(badge)

        school = QLabel(Configuration.SCHOOL_NAME)
        school.setAlignment(Qt.AlignCenter)
        school.setStyleSheet("font-size: 13px; font-weight: 600; color: #334155; margin-top: 6px;")
        layout.addWidget(school)

        upd = QLabel(f"Ultimo aggiornamento: {Configuration.APP_DATE}")
        upd.setAlignment(Qt.AlignCenter)
        upd.setStyleSheet("font-size: 13px; color: #475569;")
        layout.addWidget(upd)

        desc = QLabel(
            "Sistema professionale per l'automazione, l'ottimizzazione equa\n"
            "e la rendicontazione delle sostituzioni giornaliere dei docenti."
        )
        desc.setAlignment(Qt.AlignCenter)
        desc.setStyleSheet("font-size: 12px; color: #64748B; margin-top: 8px;")
        layout.addWidget(desc)

        layout.addStretch()

        copy_lbl = QLabel(f"{Configuration.APP_AUTHOR} copyright © 2026 — Tutti i diritti riservati")
        copy_lbl.setAlignment(Qt.AlignCenter)
        copy_lbl.setStyleSheet("font-size: 12px; font-style: italic; color: #1E293B;")
        layout.addWidget(copy_lbl)

        btn_close = QPushButton("Chiudi")
        btn_close.setObjectName("PrimaryBlueBtn")
        btn_close.setCursor(Qt.PointingHandCursor)
        btn_close.clicked.connect(self.accept)
        layout.addWidget(btn_close, alignment=Qt.AlignCenter)


class GuideDialog(QDialog):
    """Guida Rapida a schermo aggiornata alla Versione 4.0."""

    def __init__(self, parent, open_html_callback: Callable[[], None]):
        super().__init__(parent)
        self.setWindowTitle(f"Guida all'Utilizzo — {Configuration.APP_NAME} v{Configuration.APP_VERSION}")
        self.resize(820, 700)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)

        hdr = QHBoxLayout()
        lbl = QLabel(f"📖 Manuale Rapido — {Configuration.APP_NAME} v{Configuration.APP_VERSION}")
        lbl.setStyleSheet("font-size: 18px; font-weight: 800; color: #0F172A;")
        hdr.addWidget(lbl)
        hdr.addStretch()

        btn_html = QPushButton("🌐 Apri Manuale Completo nel Browser")
        btn_html.setObjectName("PrimaryBlueBtn")
        btn_html.setCursor(Qt.PointingHandCursor)
        btn_html.clicked.connect(open_html_callback)
        hdr.addWidget(btn_html)
        layout.addLayout(hdr)

        browser = QTextBrowser()
        browser.setOpenExternalLinks(True)
        browser.setStyleSheet(
            "background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 10px; "
            "padding: 14px; font-size: 13.5px; color: #1E293B;"
        )
        browser.setHtml(self._build_guide_html())
        layout.addWidget(browser, 1)

        btn_close = QPushButton("Chiudi")
        btn_close.setObjectName("SecondaryBtn")
        btn_close.clicked.connect(self.accept)
        layout.addWidget(btn_close, alignment=Qt.AlignRight)

    @staticmethod
    def _build_guide_html() -> str:
        return f"""
        <h2 style="color:#0284C7; margin-top:0;">Guida Operativa — Versione {Configuration.APP_VERSION} ({Configuration.APP_DATE})</h2>
        <p>L'applicazione <b>{Configuration.APP_NAME} v{Configuration.APP_VERSION}</b> adotta una moderna interfaccia <b>PySide6 (Qt 6)</b> organizzata in 4 sezioni nella barra laterale sinistra:</p>
        <ul>
            <li><b>📅 Oggi (Sostituzioni):</b> la postazione operativa giornaliera per inserire assenze, permessi brevi e classi fuori sede, calcolare il prospetto, ispezionare le alternative e confermare/esportare.</li>
            <li><b>🗂 Orari e Dati (6 Riquadri):</b> gestione dei 6 file ufficiali (CSV o Excel) con caricamento anche tramite <i>trascinamento (Drag &amp; Drop)</i> e editor tabellare integrato.</li>
            <li><b>🕘 Storico Prospetti:</b> archivio dei prospetti giornalieri confermati, consultabili, ricaricabili e ristampabili in ogni momento.</li>
            <li><b>📊 Statistiche Assenze:</b> indicatori percentuali settimanali, mensili e annuali con dettaglio ore per docente e stampa del report.</li>
        </ul>

        <h3 style="color:#0F172A;">1. Procedura Giornaliera (Sezione «📅 Oggi»)</h3>
        <ol>
            <li><b>Data e Giorno:</b> seleziona la data dal calendario in alto; il giorno della settimana (Lunedì–Sabato) viene impostato automaticamente (ma resta selezionabile anche manualmente).</li>
            <li><b>Docenti Assenti / Fuori Sede / Permessi Brevi / Classi Assenti (4 Riquadri):</b>
                <ul>
                    <li><b>Docenti Assenti (Rosso):</b> docenti assenti per l'intera giornata (conteggiati nelle statistiche assenze).</li>
                    <li><b>Fuori Sede / Missioni (Blu/Indaco):</b> docenti in servizio fuori sede per l'intera giornata (<code>Tutto</code>) o solo per singole ore (es. <code>VERDI 2 3</code> o <code>VERDI 2-4</code>). Le loro classi vengono sostituite, ma le ore <b>non vengono conteggiate come assenze</b> nelle statistiche.</li>
                    <li><b>Permessi Brevi (Verde Acqua):</b> seleziona le ore con i selettori a tendina <i>Da – A</i> e clicca su <b>➕ Aggiungi</b> (conteggiati nelle statistiche).</li>
                    <li><b>Classi Assenti (Arancione):</b> scegli <b>Tutto</b> per l'intera giornata oppure le <b>singole ore</b> (es. <code>3AENO 4 5</code>) per liberare i docenti in orario solo in quelle specifiche ore.</li>
                    <li>Resta sempre attiva anche la scrittura o il copia-incolla libero in tutti e quattro i riquadri.</li>
                </ul>
            </li>
            <li><b>Uso del «FILTRO DOCENTE» e Calcolo:</b>
                <ul>
                    <li><b>Senza filtro (casella vuota — uso standard):</b> cliccando <b>▶ PROCEDI (Calcola)</b> (<code>⌘/Ctrl + Invio</code>), il programma sostituisce <b>tutti</b> i docenti inseriti nei riquadri <i>Assenti</i>, <i>Fuori Sede</i> e <i>Permessi Brevi</i> (i docenti di sostegno in classe col curricolare non generano righe superflue ma restano bloccati).</li>
                    <li><b>Con filtro (modalità selettiva tramite ⚡ Filtro):</b> il programma calcola sostituzioni <b>solo</b> per i docenti inseriti nel filtro. Utile per escludere un docente assente già coperto da supplente (non consuma potenziamenti/disposizioni ma resta conteggiato nelle statistiche assenze). <i>Nota: con filtro attivo, ricorda di includere nel filtro anche eventuali docenti in Permesso Breve o Fuori Sede che desideri sostituire.</i></li>
                </ul>
            </li>
            <li><b>Ispezione e Modifica Rapida (Pannello Destro):</b> cliccando su una riga della tabella, il pannello laterale destro mostra immediatamente <b>tutti i sostituti alternativi disponibili</b> per quell'ora con la relativa motivazione; basta un clic per applicare un sostituto diverso o segnare l'ora come <i>Coperta manualmente</i>.</li>
            <li><b>Conferma ed Esportazione:</b>
                <ul>
                    <li><b>✔ Conferma Prospetto:</b> salva il prospetto nello <i>Storico</i> e consolida i contatori di rotazione equa per i giorni successivi.</li>
                    <li><b>🖨 Stampa / PDF, 📄 Word (Colori o B/N), 📊 Excel:</b> generano i documenti ufficiali pronti per firma, bacheca e registro.</li>
                </ul>
            </li>
        </ol>

        <h3 style="color:#0F172A;">2. Gerarchia di Assegnazione del Motore v4.6</h3>
        <ol>
            <li><b>🟢 Compresenza Curricolare</b> (Riquadro 1 — costo zero, continuità del gruppo classe)</li>
            <li><b>🟣 Compresenza Sostegno</b> (Riquadro 6 — docente di sostegno già assegnato alla classe)</li>
            <li><b>🟡 Docente Liberato da Classe Assente</b> (curricolare, sostegno o alternativa la cui classe è assente tutto il giorno o in quella specifica ora)</li>
            <li><b>🔵 Disposizione Oraria</b> (ore <code>D / DISP</code> dall'Orario Personale, Riquadro 2)</li>
            <li><b>🔄 Recupero Permesso Breve (Art. 16 CCNL)</b> (docenti con ore a debito liberi a quell'ora — <i>priorità configurabile: prima o dopo il Potenziamento, oppure solo manuale</i>)</li>
            <li><b>🟠 Potenziamento (Round-Robin)</b> (Riquadro 4 — bilanciato equamente sullo storico)</li>
            <li><b>💶 Ore a Pagamento (Round-Robin)</b> (Riquadro 5 — rotazione equa tra i disponibili)</li>
            <li><b>⛔ Classe Scoperta</b> (con annotazione automatica di eventuale <i>Materia Alternativa</i>)</li>
        </ol>

        <h3 style="color:#0284C7;">⭐ Principali Novità della Versione 4.6 ({Configuration.APP_DATE})</h3>
        <ul>
            <li><b>📆 Registro Assenze Plurigiornaliere e Supplenti Nominati:</b> registra una sola volta malattie, aspettative o congedi con data di rientro e eventuale supplente nominato (con data di decorrenza). Al cambio data in <i>Oggi</i>, i docenti scoperti vengono pre-compilati automaticamente mentre quelli già coperti da supplente interrompono la sostituzione interna pur restando conteggiati nelle statistiche assenze.</li>
            <li><b>⏱️ Registro Recupero Permessi Brevi (Art. 16 CCNL Scuola):</b> traccia automaticamente le ore fruite (con scadenza automatica a fine dei <b>2 mesi lavorativi successivi</b> a quello di fruizione), propone i docenti a debito come sostituti con criterio di contiguità oraria (ora buca o ora adiacente; priorità configurabile, di default prima del Potenziamento), scala automaticamente le ore alla conferma del prospetto e segnala i debiti in scadenza o scaduti.</li>
            <li><b>📝 Salva Bozza, Ricalcolo Incrementale e Colonna BLOCCO:</b> prepara il prospetto del giorno dopo il pomeriggio prima senza toccare storico o recuperi. Tutte le modifiche manuali (es. sostituto scelto a mano, <i>«Entra alla 2ª ora»</i>, <i>«Esce prima»</i>) vengono bloccate automaticamente e mostrate nella nuova colonna <b>BLOCCO</b> con icona vettoriale ad alto contrasto (<b>Bloccata</b> in blu / <b>Libera</b> in grigio, cliccabile con un clic per alternare lo stato). Le righe bloccate restano intatte quando la mattina dopo aggiungi gli ultimi assenti e premi <b>▶ PROCEDI</b> (con prenotazione dei sostituti e avviso automatico se un sostituto in bozza si assenta).</li>
            <li><b>⏩ Proposte Automatiche di Anticipo Ora (v4.3), 4° Riquadro Fuori Sede (v4.2) e Classi Assenti Parziali (v4.1).</b></li>
        </ul>
        """


class WordExportModeDialog(QDialog):
    """Finestra modale per la scelta dello stile di esportazione Word."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Esportazione Documento Word (.docx)")
        self.setFixedSize(480, 230)
        self.choice: Optional[str] = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 22, 24, 20)
        layout.setSpacing(12)

        lbl_t = QLabel("Formato del Documento Word")
        lbl_t.setAlignment(Qt.AlignCenter)
        lbl_t.setStyleSheet("font-size: 17px; font-weight: 800; color: #0F172A;")
        layout.addWidget(lbl_t)

        lbl_s = QLabel("Come desideri formattare la tabella delle sostituzioni?")
        lbl_s.setAlignment(Qt.AlignCenter)
        lbl_s.setStyleSheet("font-size: 13px; color: #475569;")
        layout.addWidget(lbl_s)

        row = QHBoxLayout()
        row.setSpacing(14)

        btn_color = QPushButton("🎨  A Colori\n(Evidenziazioni cromatiche)")
        btn_color.setObjectName("PrimaryBlueBtn")
        btn_color.setMinimumHeight(58)
        btn_color.setCursor(Qt.PointingHandCursor)
        btn_color.clicked.connect(lambda: self._select("color"))
        row.addWidget(btn_color)

        btn_bw = QPushButton("📄  Bianco e Nero\n(Stampa B/N standard)")
        btn_bw.setObjectName("SecondaryBtn")
        btn_bw.setMinimumHeight(58)
        btn_bw.setCursor(Qt.PointingHandCursor)
        btn_bw.clicked.connect(lambda: self._select("bw"))
        row.addWidget(btn_bw)

        layout.addLayout(row)

        btn_cancel = QPushButton("Annulla")
        btn_cancel.setObjectName("SecondaryBtn")
        btn_cancel.clicked.connect(self.reject)
        layout.addWidget(btn_cancel, alignment=Qt.AlignCenter)

    def _select(self, mode: str):
        self.choice = mode
        self.accept()


class TeacherSelectionDialog(QDialog):
    """Popup con caselle di spunta per inviare i docenti selezionati al filtro 'Docenti da Sostituire'."""

    def __init__(self, parent, title: str, items: List[tuple]):
        """
        items: lista di tuple (teacher_code, display_label)
        """
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(420, 440)
        self.selected_teachers: List[str] = []
        self._checks: List[tuple] = []

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 16)
        layout.setSpacing(10)

        lbl = QLabel("Seleziona i docenti da includere nel filtro «Docenti da Sostituire»:")
        lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #0F172A;")
        lbl.setWordWrap(True)
        layout.addWidget(lbl)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px;")
        container = QWidget()
        c_layout = QVBoxLayout(container)
        c_layout.setContentsMargins(12, 10, 12, 10)
        c_layout.setSpacing(6)

        for code, disp in items:
            cb = QCheckBox(disp)
            cb.setChecked(True)
            cb.setStyleSheet("font-size: 13px; padding: 4px;")
            c_layout.addWidget(cb)
            self._checks.append((code, cb))
        c_layout.addStretch()
        scroll.setWidget(container)
        layout.addWidget(scroll, 1)

        bar = QHBoxLayout()
        btn_all = QPushButton("Tutti")
        btn_all.setObjectName("SecondaryBtn")
        btn_all.clicked.connect(lambda: self._toggle_all(True))
        bar.addWidget(btn_all)

        btn_none = QPushButton("Nessuno")
        btn_none.setObjectName("SecondaryBtn")
        btn_none.clicked.connect(lambda: self._toggle_all(False))
        bar.addWidget(btn_none)

        bar.addStretch()

        btn_ok = QPushButton("✓ Conferma e Applica")
        btn_ok.setObjectName("PrimaryGreenBtn")
        btn_ok.setCursor(Qt.PointingHandCursor)
        btn_ok.clicked.connect(self._confirm)
        bar.addWidget(btn_ok)

        layout.addLayout(bar)

    def _toggle_all(self, state: bool):
        for _, cb in self._checks:
            cb.setChecked(state)

    def _confirm(self):
        seen = set()
        for code, cb in self._checks:
            if cb.isChecked() and code not in seen:
                seen.add(code)
                self.selected_teachers.append(code)
        self.accept()


class EditSubstituteDialog(QDialog):
    """Finestra modale per modificare il testo della sostituzione o inserire note speciali (es. uscita/entrata anticipata)."""

    def __init__(self, parent, cls_name: str, hour_num: Any, sit_txt: str, current_sub: str, candidates: Optional[List[str]] = None):
        super().__init__(parent)
        self.setWindowTitle(f"✏️ Modifica Sostituto — Classe {cls_name} ({hour_num}ª Ora)")
        self.resize(580, 380)
        self.result_text = current_sub

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 18)
        layout.setSpacing(12)

        # Header con riepilogo riga
        hdr_frame = QFrame()
        hdr_frame.setStyleSheet("background-color: #0F172A; border-radius: 8px; padding: 12px;")
        hdr_layout = QVBoxLayout(hdr_frame)
        hdr_layout.setContentsMargins(8, 6, 8, 6)
        hdr_layout.setSpacing(4)

        lbl_cls = QLabel(f"<b>Classe:</b> {cls_name} &nbsp;&nbsp;|&nbsp;&nbsp; <b>Ora:</b> {hour_num}ª")
        lbl_cls.setStyleSheet("color: #38BDF8; font-size: 14px;")
        hdr_layout.addWidget(lbl_cls)

        lbl_sit = QLabel(f"<b>Situazione originaria:</b> {sit_txt}")
        lbl_sit.setStyleSheet("color: #CBD5E1; font-size: 12px;")
        hdr_layout.addWidget(lbl_sit)
        layout.addWidget(hdr_frame)

        # Campo modifica
        lbl_prompt = QLabel(
            "<b>Seleziona un'opzione o digita un testo personalizzato:</b><br>"
            "<span style='color:#64748B; font-size:11.5px;'>"
            "Es: <i>«LA CLASSE ESCE ALLE ORE 15,15»</i> oppure <i>«LA CLASSE ENTRA ALLA 2ª ORA»</i></span>"
        )
        lbl_prompt.setStyleSheet("color: #1E293B; font-size: 12.5px;")
        layout.addWidget(lbl_prompt)

        self.combo = QComboBox()
        self.combo.setEditable(True)
        self.combo.setStyleSheet("""
            QComboBox {
                padding: 8px 10px;
                font-size: 13px;
                border: 1.5px solid #0284C7;
                border-radius: 6px;
                background-color: #FFFFFF;
            }
        """)

        # Popola le opzioni suggerite
        options = []
        if current_sub:
            options.append(current_sub)
        if candidates:
            for c in candidates:
                if c not in options:
                    options.append(c)

        standard_options = [
            "COPERTA MANUALMENTE",
            "CLASSE SCOPERTA",
            "LA CLASSE ESCE ALLE ORE 15,15",
            "LA CLASSE ESCE ALLE ORE 14,10",
            "LA CLASSE ESCE IN ANTICIPO",
            "LA CLASSE ENTRA ALLA 2ª ORA",
        ]
        for opt in standard_options:
            if opt not in options:
                options.append(opt)

        self.combo.addItems(options)
        self.combo.setEditText(current_sub)
        if self.combo.lineEdit():
            self.combo.lineEdit().selectAll()
        layout.addWidget(self.combo)

        # Pulsanti rapidi preset
        quick_layout = QHBoxLayout()
        quick_layout.setSpacing(6)
        btn_exit = QPushButton("🚪 Esce alle 15:15")
        btn_exit.setCursor(Qt.PointingHandCursor)
        btn_exit.setStyleSheet("background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 5px; padding: 5px 10px; font-size: 11px; font-weight: 600;")
        btn_exit.clicked.connect(lambda: self.combo.setEditText("LA CLASSE ESCE ALLE ORE 15,15"))
        quick_layout.addWidget(btn_exit)

        btn_enter = QPushButton("⏰ Entra 2ª ora")
        btn_enter.setCursor(Qt.PointingHandCursor)
        btn_enter.setStyleSheet("background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 5px; padding: 5px 10px; font-size: 11px; font-weight: 600;")
        btn_enter.clicked.connect(lambda: self.combo.setEditText("LA CLASSE ENTRA ALLA 2ª ORA"))
        quick_layout.addWidget(btn_enter)

        btn_cov = QPushButton("✅ Coperta")
        btn_cov.setCursor(Qt.PointingHandCursor)
        btn_cov.setStyleSheet("background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 5px; padding: 5px 10px; font-size: 11px; font-weight: 600;")
        btn_cov.clicked.connect(lambda: self.combo.setEditText("COPERTA MANUALMENTE"))
        quick_layout.addWidget(btn_cov)

        btn_unc = QPushButton("⛔ Scoperta")
        btn_unc.setCursor(Qt.PointingHandCursor)
        btn_unc.setStyleSheet("background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 5px; padding: 5px 10px; font-size: 11px; font-weight: 600;")
        btn_unc.clicked.connect(lambda: self.combo.setEditText("CLASSE SCOPERTA"))
        quick_layout.addWidget(btn_unc)

        quick_layout.addStretch()
        layout.addLayout(quick_layout)

        layout.addStretch()

        # Pulsanti OK / Cancel
        btn_bar = QHBoxLayout()
        btn_bar.addStretch()

        btn_cancel = QPushButton("Annulla")
        btn_cancel.setStyleSheet("padding: 7px 16px; font-size: 12px; border: 1px solid #CBD5E1; border-radius: 6px; background: #FFFFFF;")
        btn_cancel.clicked.connect(self.reject)
        btn_bar.addWidget(btn_cancel)

        btn_apply = QPushButton("✓ Applica Modifica")
        btn_apply.setStyleSheet("padding: 7px 18px; font-size: 12px; font-weight: bold; color: white; background: #0284C7; border-radius: 6px;")
        btn_apply.setCursor(Qt.PointingHandCursor)
        btn_apply.clicked.connect(self._on_apply)
        btn_bar.addWidget(btn_apply)

        layout.addLayout(btn_bar)

    def _on_apply(self):
        self.result_text = self.combo.currentText().strip()
        self.accept()


class AdvanceHourDialog(QDialog):
    """
    Finestra riepilogativa multi-classe che segnala tutti i docenti della stessa classe
    liberi all'ora scoperta (per ora buca o perché iniziano le lezioni dopo) che possono
    anticipare la propria lezione.
    """

    def __init__(self, parent, proposals: List[dict], on_apply: Callable[[str, int, str, str], None]):
        super().__init__(parent)
        self.proposals = proposals or []
        self.on_apply = on_apply
        self.setWindowTitle("⏩ Proposte di Anticipo Ora — Riepilogo Classi")
        self.resize(1060, 560)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        # Header descrittivo (calcolato sui docenti curricolari di default)
        curric_props = [p for p in self.proposals if not p.get("is_sostegno")]
        classes_set = {p["class"] for p in curric_props}
        urgent_tags = ("scoperta", "pagamento", "sostegno")
        urgent_cnt = sum(1 for p in curric_props if p.get("current_tag") in urgent_tags)
        hdr_frame = QFrame()
        hdr_frame.setStyleSheet("background-color: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 8px; padding: 10px;")
        hdr_l = QVBoxLayout(hdr_frame)
        hdr_l.setContentsMargins(8, 4, 8, 4)
        hdr_l.setSpacing(4)

        lbl_title = QLabel(
            f"<b>⏩ Proposte di anticipo ora: {len(curric_props)} opzioni su {len(classes_set)} classi</b>"
            f" &nbsp;(<span style='color:#B91C1C;'>{urgent_cnt} su ore scoperte, a pagamento o con solo sostegno</span>)"
        )
        lbl_title.setStyleSheet("font-size: 14px; color: #1E3A8A; border: none;")
        hdr_l.addWidget(lbl_title)

        lbl_sub = QLabel(
            "La colonna <b>Copertura Attuale</b> indica come è coperta in questo momento quell'ora nella tabella principale. "
            "I docenti elencati insegnano nella <b>stessa classe</b> in un'ora successiva e sono <b>liberi all'ora da coprire</b>."
        )
        lbl_sub.setWordWrap(True)
        lbl_sub.setStyleSheet("font-size: 12px; color: #334155; border: none;")
        hdr_l.addWidget(lbl_sub)
        layout.addWidget(hdr_frame)

        # Barra filtri rapidi (2 righe ordinate, QCheckBox nativi ad alta reattività)
        filter_box = QFrame()
        filter_box.setObjectName("AdvanceFilterBox")
        filter_box.setStyleSheet("""
            QFrame#AdvanceFilterBox {
                background-color: #F8FAFC;
                border: 1px solid #CBD5E1;
                border-radius: 8px;
            }
        """)
        filter_v = QVBoxLayout(filter_box)
        filter_v.setContentsMargins(12, 8, 12, 8)
        filter_v.setSpacing(6)

        chk_font = QFont()
        chk_font.setPointSize(12)
        chk_font.setWeight(QFont.DemiBold)

        filter_row1 = QHBoxLayout()
        filter_row1.setSpacing(18)

        self.chk_exclude_sostegno = QCheckBox("Escludi docenti di sostegno dai candidati")
        self.chk_exclude_sostegno.setFont(chk_font)
        self.chk_exclude_sostegno.setCursor(Qt.PointingHandCursor)
        self.chk_exclude_sostegno.setChecked(True)
        self.chk_exclude_sostegno.toggled.connect(self._populate_table)
        filter_row1.addWidget(self.chk_exclude_sostegno)

        self.chk_only_urgent = QCheckBox("Solo ore scoperte, a pagamento o con solo sostegno")
        self.chk_only_urgent.setFont(chk_font)
        self.chk_only_urgent.setCursor(Qt.PointingHandCursor)
        self.chk_only_urgent.setChecked(urgent_cnt > 0)
        self.chk_only_urgent.toggled.connect(self._populate_table)
        filter_row1.addWidget(self.chk_only_urgent)

        filter_row1.addStretch()
        filter_v.addLayout(filter_row1)

        filter_row2 = QHBoxLayout()
        filter_row2.setSpacing(18)

        self.chk_only_last = QCheckBox("Solo ultima ora della classe (uscita anticipata)")
        self.chk_only_last.setFont(chk_font)
        self.chk_only_last.setCursor(Qt.PointingHandCursor)
        self.chk_only_last.setChecked(False)
        self.chk_only_last.toggled.connect(self._populate_table)
        filter_row2.addWidget(self.chk_only_last)

        self.chk_only_ora_buca = QCheckBox("Solo docenti già a scuola (ora buca)")
        self.chk_only_ora_buca.setFont(chk_font)
        self.chk_only_ora_buca.setCursor(Qt.PointingHandCursor)
        self.chk_only_ora_buca.setChecked(False)
        self.chk_only_ora_buca.toggled.connect(self._populate_table)
        filter_row2.addWidget(self.chk_only_ora_buca)

        lbl_cls_f = QLabel("<b>Classe:</b>")
        lbl_cls_f.setStyleSheet("font-size: 12px; color: #334155; border: none; background: transparent;")
        filter_row2.addWidget(lbl_cls_f)

        self.combo_class = QComboBox()
        all_cls_sorted = sorted({str(p["class"]) for p in self.proposals})
        self.combo_class.addItems(["Tutte le classi"] + all_cls_sorted)
        self.combo_class.setFixedSize(150, 28)
        self.combo_class.currentIndexChanged.connect(self._populate_table)
        filter_row2.addWidget(self.combo_class)

        filter_row2.addStretch()
        filter_v.addLayout(filter_row2)

        layout.addWidget(filter_box)

        # Tabella proposte con intestazioni esplicite
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            "CLASSE", "ORA DA COPRIRE", "COPERTURA ATTUALE",
            "DOCENTE CHE PUÒ ANTICIPARE", "MOTIVO DISPONIBILITÀ",
            "SPOSTAMENTO PROPOSTO", "AZIONE"
        ])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setDefaultSectionSize(42)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table, 1)

        # Barra inferiore
        bottom = QHBoxLayout()
        self.lbl_shown = QLabel("")
        self.lbl_shown.setStyleSheet("color: #64748B; font-size: 12px;")
        bottom.addWidget(self.lbl_shown)
        bottom.addStretch()

        btn_close = QPushButton("Chiudi")
        btn_close.setObjectName("SecondaryBtn")
        btn_close.setCursor(Qt.PointingHandCursor)
        btn_close.clicked.connect(self.accept)
        bottom.addWidget(btn_close)
        layout.addLayout(bottom)

        self._populate_table()

    def _populate_table(self):
        exclude_sos = self.chk_exclude_sostegno.isChecked()
        only_urgent = self.chk_only_urgent.isChecked()
        only_last = self.chk_only_last.isChecked()
        only_ora_buca = self.chk_only_ora_buca.isChecked()
        cls_filter = self.combo_class.currentText() if self.combo_class.currentIndex() > 0 else ""

        filtered = []
        for p in self.proposals:
            if exclude_sos and p.get("is_sostegno"):
                continue
            if only_urgent and p.get("current_tag") not in ("scoperta", "pagamento", "sostegno"):
                continue
            if only_last and not p.get("is_last_hour"):
                continue
            if only_ora_buca and p.get("availability_type") != "ora_buca":
                continue
            if cls_filter and str(p.get("class")) != cls_filter:
                continue
            filtered.append(p)

        self.table.setRowCount(0)
        for r_idx, p in enumerate(filtered):
            self.table.insertRow(r_idx)

            it_cls = QTableWidgetItem(str(p["class"]))
            it_cls.setTextAlignment(Qt.AlignCenter)
            it_cls.setFont(QFont("Segoe UI", 11, QFont.Bold))

            it_hr = QTableWidgetItem(f"{p['hour']}ª")
            it_hr.setTextAlignment(Qt.AlignCenter)
            it_hr.setFont(QFont("Segoe UI", 11, QFont.Bold))

            tag = p.get("current_tag", "scoperta")
            tag_label = Configuration.TAG_META.get(tag, (tag, "#334155", "#FFFFFF"))[0]
            it_st = QTableWidgetItem(tag_label)
            it_st.setBackground(QBrush(QColor(Configuration.COLORS.get(tag, "#FFFFFF"))))

            it_t = QTableWidgetItem(str(p["teacher"]))
            it_t.setFont(QFont("Segoe UI", 11, QFont.Bold))

            avail_icon = "🟢 " if p.get("availability_type") == "ora_buca" else "🔵 "
            it_reason = QTableWidgetItem(avail_icon + str(p["reason"]))

            it_eff = QTableWidgetItem(str(p["effect"]))
            if p.get("is_last_hour") and not p.get("is_compresenza"):
                it_eff.setForeground(QBrush(QColor("#1D4ED8")))
                it_eff.setFont(QFont("Segoe UI", 10.5, QFont.Bold))

            self.table.setItem(r_idx, 0, it_cls)
            self.table.setItem(r_idx, 1, it_hr)
            self.table.setItem(r_idx, 2, it_st)
            self.table.setItem(r_idx, 3, it_t)
            self.table.setItem(r_idx, 4, it_reason)
            self.table.setItem(r_idx, 5, it_eff)

            btn_apply = QPushButton("⏩ Applica")
            btn_apply.setCursor(Qt.PointingHandCursor)
            btn_apply.setStyleSheet("""
                QPushButton {
                    background-color: #2563EB; color: white; font-weight: 700;
                    border: none; border-radius: 5px; padding: 5px 12px; font-size: 11.5px;
                }
                QPushButton:hover { background-color: #1D4ED8; }
                QPushButton:disabled { background-color: #16A34A; color: white; }
            """)

            def _make_handler(prop=p, btn=btn_apply):
                def _handle():
                    if self.on_apply:
                        self.on_apply(prop["class"], int(prop["hour"]), prop["suggested_text"], "anticipo")
                    btn.setText("✓ Applicato")
                    btn.setEnabled(False)
                return _handle

            btn_apply.clicked.connect(_make_handler())
            self.table.setCellWidget(r_idx, 6, btn_apply)

        self.lbl_shown.setText(f"Visualizzate {len(filtered)} proposte su {len(self.proposals)} totali.")


class LongAbsenceDialog(QDialog):
    """Finestra per inserire o modificare un'assenza plurigiornaliera con eventuale supplente nominato."""

    REASONS = ["Malattia", "Aspettativa", "Congedo Parentale", "Legge 104", "Ferie / Permesso Retribuito", "Altro"]

    def __init__(self, parent, teachers_list: List[str], teacher_abbr_map: Dict[str, str], record: Optional[Dict[str, Any]] = None):
        super().__init__(parent)
        self.teacher_abbr_map = teacher_abbr_map or {}
        self.record = record
        self.result_data: Optional[Dict[str, Any]] = None

        self.setWindowTitle("📆 Modifica Assenza Plurigiornaliera" if record else "📆 Nuova Assenza Plurigiornaliera")
        self.resize(520, 400)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 16)
        layout.setSpacing(12)

        form = QFormLayout()
        form.setSpacing(10)

        self.cb_teacher = QComboBox()
        self.cb_teacher.setEditable(True)
        self.cb_teacher.addItems([""] + teachers_list)
        comp = QCompleter(teachers_list, self)
        comp.setCaseSensitivity(Qt.CaseInsensitive)
        self.cb_teacher.setCompleter(comp)
        if record:
            self.cb_teacher.setCurrentText(record.get("teacher_name", ""))
        form.addRow("<b>Docente Assente:</b>", self.cb_teacher)

        self.dt_start = QDateEdit()
        self.dt_start.setCalendarPopup(True)
        self.dt_start.setDisplayFormat("dd/MM/yyyy")
        self.dt_start.setDate(QDate.fromString(record["start_date"], "yyyy-MM-dd") if record else QDate.currentDate())
        form.addRow("<b>Dal (inizio assenza):</b>", self.dt_start)

        self.dt_return = QDateEdit()
        self.dt_return.setCalendarPopup(True)
        self.dt_return.setDisplayFormat("dd/MM/yyyy")
        if record:
            self.dt_return.setDate(QDate.fromString(record["return_date"], "yyyy-MM-dd"))
        else:
            self.dt_return.setDate(QDate.currentDate().addDays(5))
        form.addRow("<b>Data di rientro in servizio:</b>", self.dt_return)

        self.cb_reason = QComboBox()
        self.cb_reason.setEditable(True)
        self.cb_reason.addItems(self.REASONS)
        if record and record.get("reason"):
            self.cb_reason.setCurrentText(record["reason"])
        form.addRow("<b>Motivo assenza:</b>", self.cb_reason)

        # Sezione Supplente Nominato
        self.chk_has_sub = QCheckBox("È stato nominato un supplente esterno")
        chk_f = QFont()
        chk_f.setPointSize(12)
        chk_f.setWeight(QFont.DemiBold)
        self.chk_has_sub.setFont(chk_f)
        self.chk_has_sub.setCursor(Qt.PointingHandCursor)
        form.addRow("", self.chk_has_sub)

        self.ed_sub_name = QLineEdit()
        self.ed_sub_name.setPlaceholderText("Es: Rossi Mario (supplente)")
        form.addRow("<b>Nominativo Supplente:</b>", self.ed_sub_name)

        self.dt_sub_start = QDateEdit()
        self.dt_sub_start.setCalendarPopup(True)
        self.dt_sub_start.setDisplayFormat("dd/MM/yyyy")
        self.dt_sub_start.setDate(QDate.currentDate())
        form.addRow("<b>Supplente in servizio dal:</b>", self.dt_sub_start)

        self.ed_notes = QLineEdit()
        self.ed_notes.setPlaceholderText("Eventuali note (facoltativo)")
        if record:
            self.ed_notes.setText(record.get("notes", ""))
        form.addRow("<b>Note:</b>", self.ed_notes)

        layout.addLayout(form)

        has_sub = bool(record and record.get("substitute_name", "").strip())
        self.chk_has_sub.setChecked(has_sub)
        if has_sub:
            self.ed_sub_name.setText(record.get("substitute_name", ""))
            if record.get("substitute_start_date"):
                qd = QDate.fromString(record["substitute_start_date"], "yyyy-MM-dd")
                if qd.isValid():
                    self.dt_sub_start.setDate(qd)

        def _toggle_sub(checked: bool):
            self.ed_sub_name.setEnabled(checked)
            self.dt_sub_start.setEnabled(checked)

        self.chk_has_sub.toggled.connect(_toggle_sub)
        _toggle_sub(has_sub)

        lbl_info = QLabel(
            "<i>Nota: il docente risulta assente fino al giorno precedente la data di rientro. "
            "Dalla data di entrata in servizio del supplente le sue ore non verranno più messe in sostituzione interna, "
            "ma resteranno conteggiate nelle statistiche assenze.</i>"
        )
        lbl_info.setWordWrap(True)
        lbl_info.setStyleSheet("color: #64748B; font-size: 11px;")
        layout.addWidget(lbl_info)

        btn_bar = QHBoxLayout()
        btn_bar.addStretch()
        btn_cancel = QPushButton("Annulla")
        btn_cancel.setObjectName("SecondaryBtn")
        btn_cancel.clicked.connect(self.reject)
        btn_bar.addWidget(btn_cancel)

        btn_save = QPushButton("✓ Salva Assenza")
        btn_save.setObjectName("PrimaryGreenBtn")
        btn_save.setCursor(Qt.PointingHandCursor)
        btn_save.clicked.connect(self._on_save)
        btn_bar.addWidget(btn_save)
        layout.addLayout(btn_bar)

    def _on_save(self):
        raw_t = self.cb_teacher.currentText().strip()
        if not raw_t:
            return QMessageBox.warning(self, "Attenzione", "Seleziona o digita il nominativo del docente.")
        if self.dt_return.date() <= self.dt_start.date():
            return QMessageBox.warning(self, "Attenzione", "La data di rientro deve essere successiva alla data di inizio assenza.")

        t_name = self.teacher_abbr_map.get(raw_t, raw_t.split('(')[0].strip()).upper()
        t_slug = to_slug(t_name)
        sub_name = self.ed_sub_name.text().strip() if self.chk_has_sub.isChecked() else ""
        sub_start = self.dt_sub_start.date().toString("yyyy-MM-dd") if (self.chk_has_sub.isChecked() and sub_name) else ""

        self.result_data = {
            "id": self.record["id"] if self.record else None,
            "teacher_slug": t_slug,
            "teacher_name": t_name,
            "start_date": self.dt_start.date().toString("yyyy-MM-dd"),
            "return_date": self.dt_return.date().toString("yyyy-MM-dd"),
            "reason": self.cb_reason.currentText().strip() or "Malattia",
            "substitute_name": sub_name,
            "substitute_start_date": sub_start,
            "notes": self.ed_notes.text().strip(),
        }
        self.accept()


class ShortLeaveDebtDialog(QDialog):
    """Finestra per inserire o modificare un permesso breve nel registro recuperi (Art. 16 CCNL Scuola)."""

    def __init__(self, parent, teachers_list: List[str], teacher_abbr_map: Dict[str, str], record: Optional[Dict[str, Any]] = None):
        super().__init__(parent)
        self.teacher_abbr_map = teacher_abbr_map or {}
        self.record = record
        self.result_data: Optional[Dict[str, Any]] = None

        self.setWindowTitle("⏱️ Modifica Recupero Permesso Breve" if record else "⏱️ Nuovo Permesso Breve da Recuperare")
        self.resize(500, 350)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 16)
        layout.setSpacing(12)

        form = QFormLayout()
        form.setSpacing(10)

        self.cb_teacher = QComboBox()
        self.cb_teacher.setEditable(True)
        self.cb_teacher.addItems([""] + teachers_list)
        comp = QCompleter(teachers_list, self)
        comp.setCaseSensitivity(Qt.CaseInsensitive)
        self.cb_teacher.setCompleter(comp)
        if record:
            self.cb_teacher.setCurrentText(record.get("teacher_name", ""))
        form.addRow("<b>Docente:</b>", self.cb_teacher)

        self.dt_leave = QDateEdit()
        self.dt_leave.setCalendarPopup(True)
        self.dt_leave.setDisplayFormat("dd/MM/yyyy")
        if record:
            self.dt_leave.setDate(QDate.fromString(record["leave_date"], "yyyy-MM-dd"))
        else:
            self.dt_leave.setDate(QDate.currentDate())
        form.addRow("<b>Data permesso breve:</b>", self.dt_leave)

        self.spin_taken = QSpinBox()
        self.spin_taken.setRange(1, 10)
        self.spin_taken.setValue(int(record["hours_taken"]) if record else 1)
        form.addRow("<b>Ore fruite:</b>", self.spin_taken)

        self.spin_recovered = QSpinBox()
        self.spin_recovered.setRange(0, 10)
        self.spin_recovered.setValue(int(record["hours_recovered"]) if record else 0)
        form.addRow("<b>Ore già recuperate:</b>", self.spin_recovered)

        self.dt_due = QDateEdit()
        self.dt_due.setCalendarPopup(True)
        self.dt_due.setDisplayFormat("dd/MM/yyyy")
        if record and record.get("due_date"):
            self.dt_due.setDate(QDate.fromString(record["due_date"], "yyyy-MM-dd"))
        else:
            due_iso = compute_ccnl_recovery_due_date(self.dt_leave.date().toString("yyyy-MM-dd"))
            self.dt_due.setDate(QDate.fromString(due_iso, "yyyy-MM-dd"))
        form.addRow("<b>Scadenza recupero (CCNL Art. 16):</b>", self.dt_due)

        # Ricalcola automaticamente la scadenza (+2 mesi lavorativi) al cambio data permesso se è nuovo inserimento
        if not record:
            def _auto_due(qd: QDate):
                due_iso = compute_ccnl_recovery_due_date(qd.toString("yyyy-MM-dd"))
                self.dt_due.setDate(QDate.fromString(due_iso, "yyyy-MM-dd"))
            self.dt_leave.dateChanged.connect(_auto_due)

        self.ed_notes = QLineEdit()
        self.ed_notes.setPlaceholderText("Eventuali note (es. proroga o recupero concordato)")
        if record:
            self.ed_notes.setText(record.get("notes", ""))
        form.addRow("<b>Note:</b>", self.ed_notes)

        layout.addLayout(form)

        lbl_ccnl = QLabel(
            "<i>Ex art. 16 CCNL Scuola, il recupero avviene entro i <b>due mesi lavorativi successivi</b> "
            "a quello di fruizione del permesso (data comunque modificabile manualmente).</i>"
        )
        lbl_ccnl.setWordWrap(True)
        lbl_ccnl.setStyleSheet("color: #64748B; font-size: 11px;")
        layout.addWidget(lbl_ccnl)

        btn_bar = QHBoxLayout()
        btn_bar.addStretch()
        btn_cancel = QPushButton("Annulla")
        btn_cancel.setObjectName("SecondaryBtn")
        btn_cancel.clicked.connect(self.reject)
        btn_bar.addWidget(btn_cancel)

        btn_save = QPushButton("✓ Salva Permesso")
        btn_save.setObjectName("PrimaryGreenBtn")
        btn_save.setCursor(Qt.PointingHandCursor)
        btn_save.clicked.connect(self._on_save)
        btn_bar.addWidget(btn_save)
        layout.addLayout(btn_bar)

    def _on_save(self):
        raw_t = self.cb_teacher.currentText().strip()
        if not raw_t:
            return QMessageBox.warning(self, "Attenzione", "Seleziona o digita il nominativo del docente.")
        t_name = self.teacher_abbr_map.get(raw_t, raw_t.split('(')[0].strip()).upper()
        t_slug = to_slug(t_name)
        h_taken = self.spin_taken.value()
        h_rec = min(self.spin_recovered.value(), h_taken)

        self.result_data = {
            "id": self.record["id"] if self.record else None,
            "teacher_slug": t_slug,
            "teacher_name": t_name,
            "leave_date": self.dt_leave.date().toString("yyyy-MM-dd"),
            "hours_taken": h_taken,
            "hours_recovered": h_rec,
            "due_date": self.dt_due.date().toString("yyyy-MM-dd"),
            "notes": self.ed_notes.text().strip(),
        }
        self.accept()




