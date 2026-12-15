"""
tests/test_v4_features.py
Test unitari specifici per le nuove funzionalità di Gestione Sostituzioni v4.0:
- Class matching rigoroso (no falsi positivi 3A vs 3ACC)
- Protezione cognomi (SALA, FRANCESE, CONVERSO)
- Supporto ore a Disposizione (D / DISP)
- Idempotenza ricalcolo round-robin
- Persistenza storico prospetti e backup automatico
- Esportazione Excel e Word v4.0
- Istanziazione headless di QtApp
"""

import os
import pytest
from datetime import datetime

from gestione_sostituzioni.utils import (
    canonical_class_key, classes_match, is_subject, to_slug, get_hour
)
from gestione_sostituzioni.data_manager import DataManager
from gestione_sostituzioni.engine import SubstitutionEngine
from gestione_sostituzioni.database import DatabaseHandler
from gestione_sostituzioni.exporters import export_to_excel, HAS_OPENPYXL


class TestV4ClassMatching:
    """Verifica che il confronto delle classi sia rigoroso e senza falsi positivi."""

    def test_3a_does_not_match_3acc_or_3asal(self):
        assert classes_match("3A", "3ACC") is False
        assert classes_match("3A", "3ASAL") is False
        assert classes_match("3A", "3AENO") is False

    def test_canonical_equivalences(self):
        assert classes_match("1AB", "1ABIENNIO") is True
        assert classes_match("1A", "1ABIENNIO") is True
        assert classes_match("4ACC", "4AACC") is True
        assert classes_match("5ASAL", "5ASALA") is True

    def test_biennio_vendita_separation(self):
        assert classes_match("1ABIENNIO VENDITA", "1ABIENNIO") is False
        assert classes_match("1ABIENNIO VENDITA", "1ASALA") is True


class TestV4SurnameProtection:
    """Verifica che i docenti con cognomi reali non vengano scartati nei pool."""

    def test_strict_surname_guard_allows_real_surnames(self):
        assert is_subject("SALA", strict_surname_guard=True) is False
        assert is_subject("FRANCESE", strict_surname_guard=True) is False
        assert is_subject("CONVERSO", strict_surname_guard=True) is False
        assert is_subject("GEORGI", strict_surname_guard=True) is False

    def test_strict_surname_guard_still_blocks_real_subjects(self):
        assert is_subject("MATEMATICA", strict_surname_guard=True) is True
        assert is_subject("ITALIANO", strict_surname_guard=True) is True
        assert is_subject("DIRITTO", strict_surname_guard=True) is True


class TestV4Disposizioni:
    """Verifica che le ore a disposizione (D, DISP) vengano caricate e usate."""

    def test_disposizioni_parsed_and_assigned(self):
        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {1: {"text": "ROSSI", "blocked": []}}
            }
        }
        # Docente BIANCHI ha disposizione alla 1a ora di Lunedì
        dm.db_disp = {"LUNEDÌ": {1: ["BIANCHI"]}}
        dm.db_pot = {}
        dm.db_pay = {}
        dm.db_pers = {}
        dm.db_sos = {}

        eng = SubstitutionEngine(dm)
        results = eng.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        assert len(results) == 1
        assert "DISPOSIZIONE: BIANCHI" in results[0][3]
        assert results[0][4] == "disposizione"


class TestV4RoundRobinIdempotency:
    """Verifica che invocare calcola più volte non gonfi i contatori di potenziamento."""

    def test_idempotent_calculation(self):
        dm = DataManager()
        dm.db_main = {
            "1A": {"LUNEDÌ": {1: {"text": "ROSSI", "blocked": []}}},
            "2A": {"LUNEDÌ": {1: {"text": "VERDI", "blocked": []}}}
        }
        dm.db_pot = {"LUNEDÌ": {1: ["GIALLI", "NERI"]}}
        dm.db_pay = {}
        dm.db_pers = {}
        dm.db_sos = {}
        eng = SubstitutionEngine(dm)

        # Primo calcolo
        eng.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        # Ricalcolo
        eng.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        # Il conteggio di GIALLI deve essere esattamente 1 (non 2)
        assert eng.pot_usage.get("GIALLI", 0) == 1


class TestV4DatabaseAndHistory:
    """Verifica lo storico dei prospetti e la rotazione dei backup."""

    def test_confirmed_plans_crud(self, tmp_path):
        db_path = str(tmp_path / "test_v4.sqlite")
        handler = DatabaseHandler.__new__(DatabaseHandler)
        handler.db_path = db_path
        handler.setup()

        sample_rows = [("3AENO", 1, "ROSSI", "POTENZIAMENTO: SANNA", "potenziamento", "ROSSI")]
        handler.save_confirmed_plan("2026-11-10", "MARTEDÌ", "ROSSI", "", "", sample_rows)

        plans = handler.get_confirmed_plans()
        assert len(plans) == 1
        assert plans[0]["date"] == "2026-11-10"
        assert plans[0]["day_name"] == "MARTEDÌ"

        # Verifica conteggio storico sostituzioni
        pot_cnt, pay_cnt = handler.get_historical_substitute_usage()
        assert pot_cnt.get("SANNA", 0) == 1

        # Delete
        handler.delete_confirmed_plan("2026-11-10")
        assert len(handler.get_confirmed_plans()) == 0

    def test_create_backup_creates_file(self, tmp_path, monkeypatch):
        db_path = str(tmp_path / "main.sqlite")
        handler = DatabaseHandler.__new__(DatabaseHandler)
        handler.db_path = db_path
        handler.setup()

        # Monkeypatch backup directory
        bkp_dir = str(tmp_path / "backups")
        from gestione_sostituzioni.config import Configuration
        monkeypatch.setattr(Configuration, "get_backup_dir", lambda: bkp_dir)

        path = handler.create_backup("test")
        assert path is not None
        assert os.path.exists(path)


class TestV4ExcelExport:
    """Verifica l'esportazione Excel tramite openpyxl."""

    def test_export_to_excel_success(self, tmp_path):
        if not HAS_OPENPYXL:
            pytest.skip("openpyxl non installato")
        out_file = str(tmp_path / "test_out.xlsx")
        rows = [
            (("1A", 1, "ROSSI", "POTENZIAMENTO: BIANCHI"), "potenziamento"),
            (("2B", 2, "VERDI", "CLASSE SCOPERTA"), "scoperta")
        ]
        export_to_excel(out_file, rows, "ROSSI, VERDI", "", "", "", "10/11/2026", "MARTEDÌ")
        assert os.path.exists(out_file)
        assert os.path.getsize(out_file) > 1000


class TestV4QtAppHeadless:
    """Verifica che l'applicazione PySide6 si istanzi ed esegua i calcoli senza errori."""

    def test_qt_app_offscreen(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.qt_app import QtApp

        app = QApplication.instance() or QApplication([])
        win = QtApp()
        assert win.windowTitle().startswith("Gestione Sostituzioni 4.1")
        win.clear_table()
        assert win.tree.rowCount() == 0
        win.close()

    def test_manual_cell_edit_reflected_in_export(self, tmp_path):
        """Verifica che la modifica manuale di una cella (es. 'LA CLASSE ESCE ALLE ORE 15,15')
        si rifletta fedelmente nell'esportazione Word, HTML (PDF) ed Excel."""
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.exporters import export_to_word, generate_print_preview_html, export_to_excel, HAS_DOCX, HAS_OPENPYXL

        app = QApplication.instance() or QApplication([])
        win = QtApp()

        # Popola tabella con riga scoperta
        mock_rows = [
            ("5A", 5, "DOCENTE ASSENTE: BIANCHI", "CLASSE SCOPERTA", "scoperta", "bianchi")
        ]
        win._populate_table(mock_rows)
        assert win.tree.rowCount() == 1
        assert win.tree.item(0, 3).text() == "CLASSE SCOPERTA"
        assert win.lbl_count_uncovered.text() == "1 scoperte"

        # Simula modifica manuale digitata dall'utente nella cella SOSTITUZIONE ASSEGNATA
        custom_text = "LA CLASSE ESCE ALLE ORE 15,15"
        win.tree.item(0, 3).setText(custom_text)

        # Verifica che il badge contatore si sia aggiornato in tempo reale (0 scoperte, 1 coperta)
        assert win.lbl_count_uncovered.text() == "0 scoperte"
        assert win.lbl_count_covered.text() == "1 coperte"

        # Raccoglie i dati per l'export
        rows_data, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt = win._collect_table_export_data()

        assert len(rows_data) == 1
        exported_vals, exported_tag = rows_data[0]
        assert exported_vals[0] == "5A"
        assert exported_vals[3] == custom_text
        assert exported_tag == "coperta"

        # Verifica HTML / Anteprima Stampa (PDF)
        html = generate_print_preview_html(rows_data, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt)
        assert "LA CLASSE ESCE ALLE ORE 15,15" in html
        assert "CLASSE SCOPERTA" not in html

        # Verifica Word se disponibile
        if HAS_DOCX:
            import docx
            docx_path = str(tmp_path / "test_export_custom.docx")
            export_to_word(docx_path, "color", rows_data, teacher_txt, day_txt, date_txt, abs_txt, off_site_txt, short_txt, cls_txt)
            doc = docx.Document(docx_path)
            full_docx_text = "\n".join(p.text for p in doc.paragraphs)
            for tbl in doc.tables:
                for row in tbl.rows:
                    full_docx_text += "\n" + " ".join(c.text for c in row.cells)
            assert "LA CLASSE ESCE ALLE ORE 15,15" in full_docx_text
            assert "CLASSE SCOPERTA" not in full_docx_text

        # Verifica Excel se disponibile
        if HAS_OPENPYXL:
            import openpyxl
            xlsx_path = str(tmp_path / "test_export_custom.xlsx")
            export_to_excel(xlsx_path, rows_data, abs_txt, off_site_txt, short_txt, cls_txt, date_txt, day_txt)
            wb = openpyxl.load_workbook(xlsx_path)
            ws = wb.active
            found = False
            for row in ws.iter_rows(values_only=True):
                if any(custom_text in str(cell) for cell in row if cell is not None):
                    found = True
                    break
            assert found, "Testo personalizzato non trovato nel file Excel esportato"

        win.close()

    def test_table_column_sorting(self):
        """Verifica che la tabella possa essere riordinata per Classe, Ora, Situazione o Sostituzione."""
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from PySide6.QtCore import Qt
        from gestione_sostituzioni.qt_app import QtApp

        app = QApplication.instance() or QApplication([])
        win = QtApp()

        sample_rows = [
            ("3A", 5, "VERDI (3A)", "CLASSE SCOPERTA", "scoperta", "verdi"),
            ("1B", 1, "BIANCHI (1B)", "POTENZIAMENTO: NERI", "potenziamento", "bianchi"),
            ("2A", 3, "ROSSI (2A)", "COPERTA MANUALMENTE", "coperta", "rossi"),
            ("1A", 2, "ALBERTI (1A)", "DISP: FERRARI", "disp_class", "alberti"),
        ]
        win._populate_table(sample_rows)
        assert win.tree.rowCount() == 4

        # 1. Ordinamento per ORA (Colonna 1) Crescente: 1ª, 2ª, 3ª, 5ª
        win.tree.sortItems(1, Qt.AscendingOrder)
        hours_asc = [win.tree.item(r, 1).text() for r in range(4)]
        assert hours_asc == ["1ª", "2ª", "3ª", "5ª"]

        # 2. Ordinamento per ORA Decrescente: 5ª, 3ª, 2ª, 1ª
        win.tree.sortItems(1, Qt.DescendingOrder)
        hours_desc = [win.tree.item(r, 1).text() for r in range(4)]
        assert hours_desc == ["5ª", "3ª", "2ª", "1ª"]

        # 3. Ordinamento per CLASSE (Colonna 0) Naturale Crescente: 1A, 1B, 2A, 3A
        win.tree.sortItems(0, Qt.AscendingOrder)
        classes_asc = [win.tree.item(r, 0).text() for r in range(4)]
        assert classes_asc == ["1A", "1B", "2A", "3A"]

        # 4. Ordinamento per SITUAZIONE (Colonna 2) Alfabetico per Docente: ALBERTI, BIANCHI, ROSSI, VERDI
        win.tree.sortItems(2, Qt.AscendingOrder)
        sit_asc = [win.tree.item(r, 2).text() for r in range(4)]
        assert sit_asc[0].startswith("ALBERTI")
        assert sit_asc[1].startswith("BIANCHI")
        assert sit_asc[2].startswith("ROSSI")
        assert sit_asc[3].startswith("VERDI")

        win.close()


class TestV41PartialAbsentClasses:
    """Verifica il parsing e la gestione delle classi assenti solo per alcune ore (v4.1)."""

    def test_parse_absent_classes_formats(self):
        from gestione_sostituzioni.utils import parse_absent_classes

        raw = """
        3AENO
        4BENO 4 5
        5CSAL 2-4
        1ABIENNIO VENDITA 3ª 4ª
        2B 1, 2B 6
        """
        parsed = parse_absent_classes(raw)
        assert parsed["3AENO"] is None
        assert parsed["4BENO"] == {4, 5}
        assert parsed["5CSAL"] == {2, 3, 4}
        assert parsed["1ABIENNIO VENDITA"] == {3, 4}
        # 2B normalizzata in 2B o 2BABIENNIO a seconda di normalize_class
        from gestione_sostituzioni.utils import normalize_class
        assert parsed[normalize_class("2B")] == {1, 6}

    def test_parse_absent_classes_full_day_overrides_partial(self):
        from gestione_sostituzioni.utils import parse_absent_classes

        parsed = parse_absent_classes("3AENO 2 3\n3AENO\n")
        assert parsed["3AENO"] is None

    def test_engine_partial_absent_class_frees_teachers_only_for_those_hours(self):
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine
        from gestione_sostituzioni.utils import parse_absent_classes

        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "VERDI", "blocked": []},
                    2: {"text": "VERDI", "blocked": []},
                    3: {"text": "VERDI", "blocked": []},
                }
            },
            "4BENO": {
                "LUNEDÌ": {
                    1: {"text": "ROSSI", "blocked": []},
                    2: {"text": "ROSSI", "blocked": []},
                    3: {"text": "ROSSI", "blocked": []},
                }
            },
        }
        dm.db_sos = {
            "BIANCHI": {
                "_name": "BIANCHI",
                "LUNEDÌ": {1: "3AENO", 2: "3AENO"}
            }
        }
        dm.db_alt = {
            "LUNEDÌ": {
                3: {"3AENO": "NERI"}
            }
        }

        engine = SubstitutionEngine(dm)
        absent_map = parse_absent_classes("3AENO 2 3")

        # ROSSI assente tutto il giorno -> 4BENO scoperta alle ore 1, 2, 3
        results = engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, absent_map)
        by_hour = {r[1]: r for r in results if r[0] == "4BENO"}

        # Ora 1: 3AENO è PRESENTE -> né VERDI né BIANCHI sono liberati -> 4BENO scoperta
        assert by_hour[1][4] == "scoperta"
        assert "VERDI" not in engine.last_freed_teachers[1]
        assert "BIANCHI" not in engine.last_freed_teachers[1]

        # Ora 2: 3AENO è ASSENTE -> VERDI (curricolare) e BIANCHI (sostegno) liberati!
        assert by_hour[2][4] == "disp_class"
        assert "VERDI" in by_hour[2][3] or "BIANCHI" in by_hour[2][3]
        assert "VERDI" in engine.last_freed_teachers[2]
        assert "BIANCHI" in engine.last_freed_teachers[2]

        # Ora 3: 3AENO è ASSENTE -> VERDI (curricolare) e NERI (alternativa) liberati!
        assert by_hour[3][4] == "disp_class"
        assert "VERDI" in engine.last_freed_teachers[3]
        assert "NERI" in engine.last_freed_teachers[3]

    def test_engine_partial_absent_class_skips_uncovered_only_in_absent_hours(self):
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine
        from gestione_sostituzioni.utils import parse_absent_classes

        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "VERDI", "blocked": []},
                    2: {"text": "VERDI", "blocked": []},
                    3: {"text": "VERDI", "blocked": []},
                }
            }
        }
        engine = SubstitutionEngine(dm)
        absent_map = parse_absent_classes("3AENO 2 3")

        # VERDI assente tutto il giorno: 3AENO è presente solo alla 1ª ora!
        results = engine.find_substitutions("LUNEDÌ", ["VERDI"], ["VERDI"], {}, absent_map)
        hours = [r[1] for r in results if r[0] == "3AENO"]
        assert hours == [1]




