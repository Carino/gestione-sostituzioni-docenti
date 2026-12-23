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
        assert win.windowTitle().startswith("Gestione Sostituzioni 4.6")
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


class TestV42OffSiteTeachers:
    """Verifica il 4° riquadro 'Fuori Sede (Missioni)', esclusione dalle statistiche e simmetria UI (v4.2)."""

    def test_parse_off_site_teachers_formats(self):
        from gestione_sostituzioni.utils import parse_off_site_teachers

        raw = """
        ROSSI
        VERDI 2 3
        BIANCHI 4-6
        DE LUCA 1ª 2ª
        NERI 1, NERI 5
        """
        parsed = parse_off_site_teachers(raw)
        assert parsed["ROSSI"] is None
        assert parsed["VERDI"] == {2, 3}
        assert parsed["BIANCHI"] == {4, 5, 6}
        assert parsed["DELUCA"] == {1, 2}
        assert parsed["NERI"] == {1, 5}

    def test_compute_off_site_text_combines_explicit_and_legacy(self):
        from gestione_sostituzioni.exporters import compute_off_site_text

        txt = compute_off_site_text("ROSSI, BIANCHI", "ROSSI", "", explicit_off_site_text="VERDI 2 3")
        assert "VERDI 2 3" in txt
        assert "BIANCHI" in txt
        assert "ROSSI" not in txt

    def test_off_site_teachers_substituted_but_excluded_from_absence_stats(self, tmp_path):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.database import DatabaseHandler

        app = QApplication.instance() or QApplication([])
        win = QtApp()

        # Usa un DB temporaneo isolato per non sporcare il DB reale dell'utente
        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_v42.sqlite")
        win.db.setup()
        win.dm.db_main = {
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
                }
            },
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {}
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.dm.total_teachers = 50
        win.entry_total_teachers.setText("50")
        win.combo_day.setCurrentText("LUNEDÌ")

        # ROSSI assente (conta in statistiche), VERDI fuori sede solo ore 2-3 (NON conta in statistiche!)
        win.txt_absent.setPlainText("ROSSI")
        win.txt_off_site.setPlainText("VERDI 2 3")
        win.txt_short_leave.clear()
        win.txt_classes_absent.clear()
        win.entry_teacher.clear()

        win.run_calculation()

        # In tabella: 4BENO ora 1 (ROSSI) + 3AENO ore 2 e 3 (VERDI) -> ora 1 di VERDI NON deve comparire!
        rows = [(win.tree.item(r, 0).text(), win.tree.item(r, 1).text()) for r in range(win.tree.rowCount())]
        assert ("4BENO", "1ª") in rows
        assert ("3AENO", "2ª") in rows
        assert ("3AENO", "3ª") in rows
        assert ("3AENO", "1ª") not in rows

        # Statistiche assenze: ROSSI = 1 ora, VERDI assente = NON presente!
        _, _, _, _, det = win.db.get_stats()
        assert det.get("ROSSI") == 1
        assert "VERDI" not in det

        # Verifica export include 'VERDI 2 3' nella colonna Fuori Sede
        _, _, _, _, _, off_site_txt, _, _ = win._collect_table_export_data()
        assert "VERDI 2 3" in off_site_txt

        # Verifica simmetria dei 4 riquadri
        win.resize(1480, 940)
        win.show()
        app.processEvents()
        geoms = [win.findChild(object, f"InputCard_{m}").geometry() for m in ("teacher", "off_site", "short_leave", "class")]
        widths = [g.width() for g in geoms]
        heights = [g.height() for g in geoms]
        assert max(widths) - min(widths) <= 2, f"Larghezze non simmetriche: {widths}"
        assert len(set(heights)) == 1, f"Altezze non uniformi: {heights}"

        win.close()

    def test_confirmed_plan_persists_off_site_text(self, tmp_path):
        from gestione_sostituzioni.database import DatabaseHandler

        db = DatabaseHandler()
        db.db_path = str(tmp_path / "test_hist_v42.sqlite")
        db.setup()
        db.save_confirmed_plan(
            "2026-12-16", "MERCOLEDÌ", "ROSSI", "BIANCHI 1 2", "3AENO 4 5",
            [("4BENO", 1, "ROSSI", "CLASSE SCOPERTA", "scoperta", "ROSSI")],
            off_site_text="VERDI 2 3"
        )
        plans = db.get_confirmed_plans()
        assert len(plans) == 1
        assert plans[0]["off_site_text"] == "VERDI 2 3"

    def test_filtered_out_absent_teacher_does_not_consume_substitutes_but_counts_in_stats(self, tmp_path):
        """Scenario 'Bassu con supplente': Bassu è assente (box rosso) ma esclusa dal FILTRO DOCENTE.
        - Bassu NON deve consumare l'unico docente di potenziamento disponibile alla 2ª ora (che deve andare a ROSSI).
        - Bassu NON deve comparire in tabella.
        - Bassu DEVE comunque essere conteggiata nelle statistiche assenze (per le sue 2 ore del giorno).
        """
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.database import DatabaseHandler

        app = QApplication.instance() or QApplication([])
        win = QtApp()

        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_bassu_filter.sqlite")
        win.db.setup()

        win.dm.db_main = {
            "1AENO": {
                "LUNEDÌ": {
                    1: {"text": "BASSU", "blocked": []},
                    2: {"text": "BASSU", "blocked": []},
                }
            },
            "2BENO": {
                "LUNEDÌ": {
                    2: {"text": "ROSSI", "blocked": []},
                }
            },
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {"LUNEDÌ": {2: ["BIANCHI"]}}
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.dm.total_teachers = 50
        win.entry_total_teachers.setText("50")
        win.combo_day.setCurrentText("LUNEDÌ")

        # Sia BASSU sia ROSSI sono assenti nel box rosso, ma nel FILTRO DOCENTE c'è solo ROSSI
        win.txt_absent.setPlainText("BASSU\nROSSI")
        win.txt_off_site.clear()
        win.txt_short_leave.clear()
        win.txt_classes_absent.clear()
        win.entry_teacher.setText("ROSSI")

        win.run_calculation()

        # In tabella deve esserci SOLO ROSSI (2BENO ora 2) e DEVE ricevere POTENZIAMENTO: BIANCHI!
        assert win.tree.rowCount() == 1
        assert win.tree.item(0, 0).text() == "2BENO"
        assert win.tree.item(0, 1).text() == "2ª"
        assert "BIANCHI" in win.tree.item(0, 3).text()

        # Nelle statistiche assenze devono risultare ENTRAMBI: ROSSI (1 ora) e BASSU (2 ore)!
        _, _, _, _, det = win.db.get_stats()
        assert det.get("ROSSI") == 1
        assert det.get("BASSU") == 2

        win.close()


class TestV43AdvanceHourProposals:
    """Verifica il rilevamento delle proposte di anticipo ora (ora buca / inizio dopo) e l'integrazione UI (v4.3)."""

    def test_engine_detects_ora_buca_and_entra_dopo_and_excludes_busy_teachers(self):
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine

        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "ALBERTI", "blocked": []},
                    2: {"text": "ROSSI", "blocked": []},     # ROSSI assente -> ora 2 scoperta
                    3: {"text": "OCCUPATO", "blocked": []},  # OCCUPATO insegna in 4BENO all'ora 2 -> NON libero!
                    4: {"text": "VERDI", "blocked": []},     # VERDI inizia all'ora 4 -> 'entra_dopo'
                    5: {"text": "BIANCHI", "blocked": []},   # BIANCHI insegna in 4BENO all'ora 1 -> 'ora_buca' + ultima ora!
                }
            },
            "4BENO": {
                "LUNEDÌ": {
                    1: {"text": "BIANCHI", "blocked": []},
                    2: {"text": "OCCUPATO", "blocked": []},
                }
            },
        }

        engine = SubstitutionEngine(dm)
        engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])

        props = engine.last_advance_by_slot.get(("3AENO", 2), [])
        teachers = [p["teacher"] for p in props]

        # OCCUPATO non deve comparire perché è impegnato in 4BENO all'ora 2
        assert "OCCUPATO" not in teachers
        # BIANCHI (ora buca + ultima ora) deve essere il primo in priorità!
        assert len(props) == 2
        assert props[0]["teacher"] == "BIANCHI"
        assert props[0]["availability_type"] == "ora_buca"
        assert props[0]["is_last_hour"] is True
        assert "uscita anticipata" in props[0]["suggested_text"]

        # VERDI (inizia dopo, ora intermedia 4) deve essere secondo
        assert props[1]["teacher"] == "VERDI"
        assert props[1]["availability_type"] == "entra_dopo"
        assert props[1]["is_last_hour"] is False

    def test_qt_app_advance_proposals_badge_dialog_and_apply(self, tmp_path):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.qt_dialogs import AdvanceHourDialog
        from gestione_sostituzioni.database import DatabaseHandler

        app = QApplication.instance() or QApplication([])
        win = QtApp()
        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_v43_adv.sqlite")
        win.db.setup()

        win.dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "ALBERTI", "blocked": []},
                    2: {"text": "ROSSI", "blocked": []},
                    5: {"text": "BIANCHI", "blocked": []},
                }
            },
            "4BENO": {
                "LUNEDÌ": {
                    1: {"text": "BIANCHI", "blocked": []},
                }
            },
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {}
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.dm.total_teachers = 50
        win.entry_total_teachers.setText("50")
        win.combo_day.setCurrentText("LUNEDÌ")
        win.txt_absent.setPlainText("ROSSI")
        win.txt_off_site.clear()
        win.txt_short_leave.clear()
        win.txt_classes_absent.clear()
        win.entry_teacher.clear()

        win.run_calculation()

        # Badge delle proposte visibile e valorizzato
        assert not win.btn_advance_proposals.isHidden()
        assert "Proposte Anticipo" in win.btn_advance_proposals.text()
        assert len(win.engine.last_advance_proposals) == 1

        # Istanzia la finestra AdvanceHourDialog e verifica la tabella
        dlg = AdvanceHourDialog(win, win.engine.last_advance_proposals, win._apply_advance_proposal_by_slot)
        assert dlg.table.rowCount() == 1
        assert dlg.table.item(0, 0).text() == "3AENO"
        assert dlg.table.item(0, 3).text() == "BIANCHI"

        # Applica la proposta alla riga della tabella principale
        prop = win.engine.last_advance_proposals[0]
        win._apply_advance_proposal_by_slot(prop["class"], prop["hour"], prop["suggested_text"], "anticipo")

        assert "ANTICIPO ORA: BIANCHI" in win.tree.item(0, 3).text()
        assert win.lbl_count_uncovered.text() == "0 scoperte"
        assert win.lbl_count_covered.text() == "1 coperte"

        rows_data, *_ = win._collect_table_export_data()
        assert rows_data[0][1] == "anticipo"
        assert "ANTICIPO ORA: BIANCHI" in rows_data[0][0][3]

        dlg.close()
        win.close()

    def test_advance_proposal_included_by_default_when_sostegno_present(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine
        from gestione_sostituzioni.qt_dialogs import AdvanceHourDialog

        app = QApplication.instance() or QApplication([])
        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "ALBERTI", "blocked": []},
                    2: {"text": "ROSSI", "blocked": []},   # Curricolare assente
                    5: {"text": "BIANCHI", "blocked": []}, # Ultima ora, libero alla 2ª ora
                }
            },
            "4BENO": {
                "LUNEDÌ": {
                    1: {"text": "BIANCHI", "blocked": []},
                }
            },
        }
        dm.db_sos = {
            "GALLO": {
                "_name": "GALLO",
                "LUNEDÌ": {2: "3AENO"},  # Sostegno presente alla 2ª ora in 3AENO!
            }
        }

        engine = SubstitutionEngine(dm)
        results = engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        assert len(results) == 1
        assert results[0][4] == "sostegno"

        props = engine.last_advance_proposals
        assert len(props) == 1
        assert props[0]["current_tag"] == "sostegno"
        assert "(sostegno presente)" in props[0]["effect"]

        # Deve apparire subito di default in AdvanceHourDialog con il filtro attivo!
        dlg = AdvanceHourDialog(None, props, lambda *args: None)
        assert dlg.chk_only_urgent.isChecked() is True
        assert dlg.table.rowCount() == 1
        assert dlg.table.item(0, 3).text() == "BIANCHI"
        dlg.close()

    def test_advance_dialog_excludes_sostegno_candidates_and_filters_by_ora_buca_and_class(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine
        from gestione_sostituzioni.qt_dialogs import AdvanceHourDialog

        app = QApplication.instance() or QApplication([])
        dm = DataManager()
        dm.db_main = {
            "3AENO": {
                "LUNEDÌ": {
                    1: {"text": "ALBERTI", "blocked": []},
                    2: {"text": "ROSSI", "blocked": []},        # Scoperta
                    5: {"text": "SORO GALLO", "blocked": []},   # SORO curricolare + GALLO sostegno
                }
            },
            "4BENO": {
                "LUNEDÌ": {
                    1: {"text": "SORO", "blocked": []},         # SORO ha ora buca alla 2ª!
                }
            },
        }
        dm.db_sos = {
            "GALLO": {
                "_name": "GALLO",
                "LUNEDÌ": {5: "3AENO"},
            }
        }

        engine = SubstitutionEngine(dm)
        engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])

        # Entrambi estratti ma GALLO marcato is_sostegno=True e SORO non marcato come compresenza curricolare
        props = engine.last_advance_proposals
        by_t = {p["teacher"]: p for p in props}
        assert by_t["GALLO"]["is_sostegno"] is True
        assert by_t["SORO"]["is_sostegno"] is False
        assert by_t["SORO"]["is_compresenza"] is False

        # In AdvanceHourDialog di default GALLO (sostegno) è escluso -> si vede solo SORO
        dlg = AdvanceHourDialog(None, props, lambda *args: None)
        assert dlg.chk_exclude_sostegno.isChecked() is True
        assert dlg.table.rowCount() == 1
        assert dlg.table.item(0, 3).text() == "SORO"

        # Filtro 'Solo docenti già a scuola (ora buca)' mantiene SORO
        dlg.chk_only_ora_buca.setChecked(True)
        assert dlg.table.rowCount() == 1

        # Se si toglie la spunta a 'Escludi docenti di sostegno', compaiono entrambi (se ora_buca disattivato)
        dlg.chk_only_ora_buca.setChecked(False)
        dlg.chk_exclude_sostegno.setChecked(False)
        assert dlg.table.rowCount() == 2

        dlg.close()


class TestV44LongAbsencesAndRecoveryDebts:
    """Verifica Assenze Plurigiornaliere con Supplenti Nominati e Registro Recupero Permessi Brevi (Art. 16 CCNL)."""

    def test_ccnl_recovery_due_date_two_months_after(self):
        from gestione_sostituzioni.utils import compute_ccnl_recovery_due_date

        assert compute_ccnl_recovery_due_date("2026-12-15") == "2027-02-28"
        assert compute_ccnl_recovery_due_date("2027-01-10") == "2027-03-31"
        assert compute_ccnl_recovery_due_date("2026-11-22") == "2027-01-31"

    def test_long_absences_with_substitute_start_date_and_return_date(self, tmp_path):
        from gestione_sostituzioni.database import DatabaseHandler

        db = DatabaseHandler()
        db.db_path = str(tmp_path / "test_long_abs.sqlite")
        db.setup()

        # BASSU assente dal 2026-12-14, rientro 2026-12-22, supplente nominato dal 2026-12-17
        db.save_long_absence(
            teacher_slug="BASSU",
            teacher_name="BASSU",
            start_date="2026-12-14",
            return_date="2026-12-22",
            reason="Malattia",
            substitute_name="Rossi Mario",
            substitute_start_date="2026-12-17",
        )

        # Il 15/12: prima del supplente -> da sostituire internamente
        to_sub, cov = db.get_active_long_absences_for_date("2026-12-15")
        assert len(to_sub) == 1 and to_sub[0]["teacher_slug"] == "BASSU"
        assert len(cov) == 0

        # Il 18/12: supplente già in servizio -> interrotta sostituzione interna!
        to_sub, cov = db.get_active_long_absences_for_date("2026-12-18")
        assert len(to_sub) == 0
        assert len(cov) == 1 and cov[0]["teacher_slug"] == "BASSU"

        # Il 22/12: giorno di rientro -> non più assente
        to_sub, cov = db.get_active_long_absences_for_date("2026-12-22")
        assert len(to_sub) == 0 and len(cov) == 0

    def test_short_leave_debt_priority_before_and_after_potenziamento_and_expiry(self, tmp_path):
        from gestione_sostituzioni.database import DatabaseHandler
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine

        db = DatabaseHandler()
        db.db_path = str(tmp_path / "test_debts.sqlite")
        db.setup()

        # VERDI ha 2 ore di permesso breve del 2026-12-10 -> scadenza 2027-02-28
        db.upsert_short_leave_debt("VERDI", "VERDI", "2026-12-10", hours_taken=2)
        debts = db.get_short_leave_debts(ref_date="2026-12-22")
        assert len(debts) == 1
        assert debts[0]["due_date"] == "2027-02-28"
        assert debts[0]["status"] == "DA_RECUPERARE"

        # Oltre il 28/02/2027 passa automaticamente a SCADUTO
        debts_expired = db.get_short_leave_debts(ref_date="2027-03-01")
        assert debts_expired[0]["status"] == "SCADUTO"

        # Setup orario: ROSSI assente alla 2ª ora; VERDI (a debito) è a scuola alla 1ª e libero alla 2ª; BIANCHI è in potenziamento alla 2ª
        dm = DataManager()
        dm.db_main = {
            "3AENO": {"LUNEDÌ": {2: {"text": "ROSSI", "blocked": []}}},
            "4BENO": {"LUNEDÌ": {1: {"text": "VERDI", "blocked": []}}},
        }
        dm.db_pot = {"LUNEDÌ": {2: ["BIANCHI"]}}

        credits = db.get_active_recovery_credits_map(ref_date="2026-12-22")
        engine = SubstitutionEngine(dm)

        # 1. Priorità DEFAULT ("before_pot"): VERDI (recupero permesso) viene scelto PRIMA di BIANCHI (potenziamento)
        engine.set_recovery_credits(credits, priority="before_pot")
        res1 = engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        assert res1[0][4] == "recupero"
        assert "VERDI" in res1[0][3]

        # 2. Priorità "after_pot": BIANCHI (potenziamento) viene scelto prima di VERDI
        engine.set_recovery_credits(credits, priority="after_pot")
        res2 = engine.find_substitutions("LUNEDÌ", ["ROSSI"], ["ROSSI"], {}, [])
        assert res2[0][4] == "potenziamento"
        assert "BIANCHI" in res2[0][3]

        # 3. Scarico automatico 1 ora -> residuo scende a 1h; scarico 2ª ora -> stato RECUPERATO!
        assert db.record_short_leave_recovery("VERDI", 1, recovery_date="2026-12-22", detail="3AENO (2ª ora)") == 1
        assert db.get_short_leave_debts(ref_date="2026-12-22")[0]["hours_remaining"] == 1
        assert db.record_short_leave_recovery("VERDI", 1, recovery_date="2026-12-23", detail="4BENO (3ª ora)") == 1
        assert db.get_short_leave_debts(ref_date="2026-12-23")[0]["status"] == "RECUPERATO"

    def test_run_calculation_auto_fills_active_long_absences_even_when_box_empty(self, tmp_path):
        """Verifica che cliccando PROCEDI con box Assenti vuoto, un docente plurigiorni attivo
        (es. CHIRRI dal 22/12) venga inserito automaticamente nel box Assenti e sostituito."""
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from PySide6.QtCore import QDate
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.database import DatabaseHandler

        app = QApplication.instance() or QApplication([])
        win = QtApp()
        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_chirri_autofill.sqlite")
        win.db.setup()

        win.db.save_long_absence(
            teacher_slug="CHIRRI",
            teacher_name="CHIRRI",
            start_date="2026-12-22",
            return_date="2027-01-15",
            reason="Congedo Parentale",
        )
        win.dm.db_main = {
            "5BENO": {"MARTEDÌ": {7: {"text": "CHIRRI", "blocked": []}}}
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {}
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.date_picker.setDate(QDate(2026, 12, 22))
        win.combo_day.setCurrentText("MARTEDÌ")

        # Simula box Assenti svuotato manualmente prima di cliccare PROCEDI
        win.txt_absent.clear()
        win.txt_off_site.clear()
        win.txt_short_leave.clear()
        win.entry_teacher.clear()

        win.run_calculation()

        assert "CHIRRI" in win.txt_absent.toPlainText()
        assert win.tree.rowCount() == 1
        assert win.tree.item(0, 0).text() == "5BENO"
        win.close()

    def test_end_to_end_short_leave_recovery_lifecycle_in_qt_app(self, tmp_path, monkeypatch):
        """Test completo end-to-end del ciclo di vita dei recuperi permessi brevi in QtApp:
        1. Giorno 1: VERDI fruisce permesso breve 1ª e 2ª ora -> conferma prospetto -> registrato debito 2h (scad. +2 mesi CCNL).
        2. Giorno 2: ROSSI assente alla 2ª ora, VERDI libero alla 2ª ora, BIANCHI in potenziamento ->
           priorità default assegna RECUPERO PERMESSO a VERDI -> conferma prospetto -> residuo scende a 1h (idempotente su riconferma).
        3. Giorno 3: VERDI recupera la 2ª ora -> conferma prospetto -> residuo 0h, stato RECUPERATO!
        4. Verifica cambio priorità UI ('after_pot' e 'manual_only') e aggiornamento tabella/KPI pagina Recupero Permessi.
        """
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication, QMessageBox
        from PySide6.QtCore import QDate
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.database import DatabaseHandler

        monkeypatch.setattr(QMessageBox, "information", lambda *args, **kwargs: QMessageBox.Ok)
        monkeypatch.setattr(QMessageBox, "warning", lambda *args, **kwargs: QMessageBox.Ok)

        app = QApplication.instance() or QApplication([])
        win = QtApp()
        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_e2e_recovery.sqlite")
        win.db.setup()
        win.cb_recovery_priority.setCurrentIndex(0)
        win.db.set_setting("recovery_priority", "before_pot")

        win.dm.db_main = {
            "4BENO": {
                "MARTEDÌ": {
                    1: {"text": "VERDI", "blocked": []},
                    2: {"text": "VERDI", "blocked": []},
                },
                "MERCOLEDÌ": {
                    1: {"text": "VERDI", "blocked": []},  # VERDI a scuola 1ª ora, libero 2ª ora
                },
                "GIOVEDÌ": {
                    1: {"text": "VERDI", "blocked": []},
                    4: {"text": "VERDI", "blocked": []},  # VERDI ha ora buca alla 3ª ora!
                },
            },
            "3AENO": {
                "MERCOLEDÌ": {
                    2: {"text": "ROSSI", "blocked": []},
                },
                "GIOVEDÌ": {
                    3: {"text": "ROSSI", "blocked": []},
                },
            },
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {
            "MERCOLEDÌ": {2: ["BIANCHI"]},
            "GIOVEDÌ": {3: ["BIANCHI"]},
        }
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.dm.total_teachers = 50
        win.entry_total_teachers.setText("50")

        # ── GIORNO 1: 22/12/2026 (Martedì) — VERDI chiede permesso breve ore 1 e 2
        win.date_picker.setDate(QDate(2026, 12, 22))
        win.combo_day.setCurrentText("MARTEDÌ")
        win.txt_absent.clear()
        win.txt_off_site.clear()
        win.txt_short_leave.setPlainText("VERDI 1 2")
        win.txt_classes_absent.clear()
        win.entry_teacher.clear()

        win.run_calculation()
        assert win.tree.rowCount() == 2
        win.confirm_current_plan()

        debts = win.db.get_short_leave_debts(ref_date="2026-12-22")
        assert len(debts) == 1
        assert debts[0]["teacher_slug"] == "VERDI"
        assert debts[0]["hours_taken"] == 2
        assert debts[0]["hours_remaining"] == 2
        assert debts[0]["due_date"] == "2027-02-28"
        assert debts[0]["status"] == "DA_RECUPERARE"

        # ── GIORNO 2: 23/12/2026 (Mercoledì) — ROSSI assente, VERDI recupera 1ª ora (prima di BIANCHI potenziamento)
        win.date_picker.setDate(QDate(2026, 12, 23))
        win.combo_day.setCurrentText("MERCOLEDÌ")
        win.txt_absent.setPlainText("ROSSI")
        win.txt_short_leave.clear()

        win.run_calculation()
        assert win.tree.rowCount() == 1
        assert "RECUPERO PERMESSO: VERDI" in win.tree.item(0, 3).text()
        win.confirm_current_plan()

        # Verifica scarico automatico 1h + idempotenza su riconferma dello stesso giorno
        win.confirm_current_plan()
        debts2 = win.db.get_short_leave_debts(ref_date="2026-12-23")
        assert debts2[0]["hours_recovered"] == 1
        assert debts2[0]["hours_remaining"] == 1
        assert debts2[0]["status"] == "DA_RECUPERARE"

        # ── Verifica cambio priorità UI -> "after_pot": BIANCHI potenziamento prevale su VERDI
        idx_after = win.cb_recovery_priority.findData("after_pot")
        win.cb_recovery_priority.setCurrentIndex(idx_after)
        assert win.db.get_setting("recovery_priority") == "after_pot"
        win.run_calculation()
        assert "POTENZIAMENTO: BIANCHI" in win.tree.item(0, 3).text()

        # Ripristina priorità default "before_pot"
        idx_before = win.cb_recovery_priority.findData("before_pot")
        win.cb_recovery_priority.setCurrentIndex(idx_before)

        # ── GIORNO 3: 24/12/2026 (Giovedì) — VERDI recupera la 2ª ora e azzera il debito!
        win.date_picker.setDate(QDate(2026, 12, 24))
        win.combo_day.setCurrentText("GIOVEDÌ")
        win.txt_absent.setPlainText("ROSSI")
        win.run_calculation()
        assert "RECUPERO PERMESSO: VERDI" in win.tree.item(0, 3).text()
        win.confirm_current_plan()

        debts3 = win.db.get_short_leave_debts(ref_date="2026-12-24")
        assert debts3[0]["hours_recovered"] == 2
        assert debts3[0]["hours_remaining"] == 0
        assert debts3[0]["status"] == "RECUPERATO"

        # Verifica aggiornamento UI pagina Recupero Permessi
        win.refresh_recovery_table()
        assert win.lbl_rec_tot_rem.text() == "0 ore da recuperare"
        win.close()

    def test_recovery_contiguity_excludes_isolated_hours_and_prefers_ora_buca(self):
        """Verifica il criterio di contiguità oraria per il recupero permessi brevi:
        - Docente che entra alla 4ª ora NON viene proposto alla 1ª ora (ora isolata/lontana -> esclusa!).
        - Tra un docente con 'ora buca' (1ª e 3ª ora, libero 2ª) e uno con '1h prima dell'inizio' (entra alla 3ª),
          viene preferito il docente con 'ora buca'!
        - Un docente che entra alla 3ª ora VIENE accettato alla 2ª ora ('1h prima dell'inizio').
        """
        from gestione_sostituzioni.data_manager import DataManager
        from gestione_sostituzioni.engine import SubstitutionEngine

        dm = DataManager()
        dm.db_main = {
            "1AENO": {
                "LUNEDÌ": {
                    1: {"text": "ASSENTE", "blocked": []},
                    2: {"text": "ASSENTE", "blocked": []},
                }
            },
            "2BENO": {
                "LUNEDÌ": {
                    4: {"text": "LONTANO", "blocked": []},   # LONTANO entra alla 4ª -> escluso alla 1ª e 2ª!
                }
            },
            "3CENO": {
                "LUNEDÌ": {
                    1: {"text": "BUCA", "blocked": []},
                    3: {"text": "BUCA", "blocked": []},      # BUCA ha ora buca alla 2ª!
                }
            },
            "4DENO": {
                "LUNEDÌ": {
                    3: {"text": "ADIACENTE", "blocked": []}, # ADIACENTE entra alla 3ª -> 1h prima alla 2ª!
                }
            },
        }

        credits = {
            "LONTANO": {"name": "LONTANO", "remaining": 2, "earliest_due": "2027-01-31"},
            "ADIACENTE": {"name": "ADIACENTE", "remaining": 2, "earliest_due": "2027-01-31"},
            "BUCA": {"name": "BUCA", "remaining": 1, "earliest_due": "2027-02-28"},
        }
        engine = SubstitutionEngine(dm)
        engine.set_recovery_credits(credits, priority="before_pot")

        res = engine.find_substitutions("LUNEDÌ", ["ASSENTE"], ["ASSENTE"], {}, [])
        by_h = {r[1]: r for r in res}

        # Ora 1: LONTANO (entra alla 4ª) e ADIACENTE (entra alla 3ª) sono entrambi lontani -> NESSUN recupero alla 1ª ora!
        assert by_h[1][4] == "scoperta"

        # Ora 2: BUCA (ora buca, rank 0) prevale su ADIACENTE (1h prima dell'inizio, rank 1), anche se ADIACENTE scade prima!
        assert by_h[2][4] == "recupero"
        assert "BUCA" in by_h[2][3]
        assert "ora buca" in by_h[2][3]

        # Ora 2 nelle alternative: ADIACENTE deve comparire con '1h prima dell'inizio', LONTANO NON deve comparire!
        alt_texts = [a[0] for a in engine.last_alternatives[("1AENO", 2)]]
        assert any("ADIACENTE" in t and "1h prima dell'inizio" in t for t in alt_texts)
        assert not any("LONTANO" in t for t in alt_texts)

    def test_draft_save_incremental_recalculation_and_conflict_detection(self, tmp_path, monkeypatch):
        """Test completo end-to-end di 'Salva Bozza' + ricalcolo incrementale + rilevamento conflitti:
        1. Pomeriggio prima: ROSSI assente -> modifiche manuali ('LA CLASSE ENTRA ALLA 2ª ORA' su 1AENO ora 1,
           'POTENZIAMENTO: BIANCHI' su 2BENO ora 2) -> Salva Bozza (non tocca storico).
        2. Mattina dopo: ricarica bozza, aggiunge VERDI assente (3CENO ora 2) -> PROCEDI:
           - Le 2 modifiche manuali restano INTATTE;
           - BIANCHI resta prenotato su 2BENO ora 2, quindi 3CENO ora 2 riceve NERI (nessuna doppia assegnazione!).
        3. Conflitto: anche BIANCHI chiama malato -> PROCEDI rileva il conflitto, sblocca e ricalcola SOLO 2BENO ora 2,
           mantenendo comunque intatta 1AENO ora 1 ('LA CLASSE ENTRA ALLA 2ª ORA').
        4. Conferma Prospetto -> la bozza viene promossa a definitiva ed eliminata.
        """
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication, QMessageBox
        from PySide6.QtCore import QDate
        from gestione_sostituzioni.qt_app import QtApp
        from gestione_sostituzioni.database import DatabaseHandler

        warnings_seen = []
        monkeypatch.setattr(QMessageBox, "information", lambda *args, **kwargs: QMessageBox.Ok)
        monkeypatch.setattr(QMessageBox, "warning", lambda parent, title, text, *a, **kw: (warnings_seen.append(text), QMessageBox.Ok)[1])

        app = QApplication.instance() or QApplication([])
        win = QtApp()
        win.db = DatabaseHandler()
        win.db.db_path = str(tmp_path / "test_draft_v44.sqlite")
        win.db.setup()

        win.dm.db_main = {
            "1AENO": {"MERCOLEDÌ": {1: {"text": "ROSSI", "blocked": []}}},
            "2BENO": {"MERCOLEDÌ": {2: {"text": "ROSSI", "blocked": []}}},
            "3CENO": {"MERCOLEDÌ": {2: {"text": "VERDI", "blocked": []}}},
        }
        win.dm.db_pers = {}
        win.dm.db_sos = {}
        win.dm.db_alt = {}
        win.dm.db_pot = {"MERCOLEDÌ": {2: ["BIANCHI", "NERI"]}}
        win.dm.db_pay = {}
        win.dm.db_disp = {}
        win.dm.total_teachers = 50
        win.entry_total_teachers.setText("50")

        # ── 1. Pomeriggio prima: prepara la bozza per il 23/12/2026
        win.date_picker.setDate(QDate(2026, 12, 23))
        win.combo_day.setCurrentText("MERCOLEDÌ")
        win.txt_absent.setPlainText("ROSSI")
        win.txt_off_site.clear()
        win.txt_short_leave.clear()
        win.txt_classes_absent.clear()
        win.entry_teacher.clear()
        win.run_calculation()

        # Modifiche manuali: 1AENO ora 1 -> entra alla 2ª ora; 2BENO ora 2 -> BIANCHI manuale
        for r in range(win.tree.rowCount()):
            if win.tree.item(r, 0).text() == "1AENO":
                win.tree.item(r, 3).setText("LA CLASSE ENTRA ALLA 2ª ORA")
            elif win.tree.item(r, 0).text() == "2BENO":
                win._apply_substitute_to_row(r, "POTENZIAMENTO: BIANCHI", "potenziamento")

        assert len(win._locked_rows) == 2
        win.save_current_draft()
        assert len(win.db.get_confirmed_plans()) == 0
        assert win.db.get_draft_plan("2026-12-23") is not None

        # ── 2. Mattina dopo: ricarica la bozza, aggiunge VERDI assente e clicca PROCEDI
        win.clear_table()
        assert len(win._locked_rows) == 0
        win._load_draft_for_selected_date()
        assert len(win._locked_rows) == 2
        # Verifica colonna BLOCCO ('Bloccata' / 'Libera') visibile sulle 2 righe bloccate
        assert win.tree.columnCount() == 5
        assert win.tree.item(0, 4).text() == "Bloccata"
        assert win.tree.item(1, 4).text() == "Bloccata"

        # Cliccando sulla colonna 4 sblocca/riblocca con un clic
        win._on_table_cell_clicked(0, 4)
        assert win.tree.item(0, 4).text() == "Libera"
        win._on_table_cell_clicked(0, 4)
        assert win.tree.item(0, 4).text() == "Bloccata"

        win.txt_absent.setPlainText("ROSSI\nVERDI")
        win.run_calculation()

        table_map = {(win.tree.item(r, 0).text(), win.tree.item(r, 1).text()): win.tree.item(r, 3).text() for r in range(win.tree.rowCount())}
        lock_map = {(win.tree.item(r, 0).text(), win.tree.item(r, 1).text()): win.tree.item(r, 4).text() for r in range(win.tree.rowCount())}
        assert table_map[("1AENO", "1ª")] == "LA CLASSE ENTRA ALLA 2ª ORA"
        assert table_map[("2BENO", "2ª")] == "POTENZIAMENTO: BIANCHI"
        assert lock_map[("1AENO", "1ª")] == "Bloccata"
        assert lock_map[("2BENO", "2ª")] == "Bloccata"
        assert lock_map[("3CENO", "2ª")] == "Libera"
        assert "NERI" in table_map[("3CENO", "2ª")]
        assert "BIANCHI" not in table_map[("3CENO", "2ª")]

        # ── 3. Conflitto: anche BIANCHI si assenta la mattina!
        warnings_seen.clear()
        win.txt_absent.setPlainText("ROSSI\nVERDI\nBIANCHI")
        win.run_calculation()

        assert len(win.engine.last_locked_conflicts) == 1
        assert "BIANCHI" in win.engine.last_locked_conflicts[0]
        assert len(warnings_seen) >= 1

        table_map2 = {(win.tree.item(r, 0).text(), win.tree.item(r, 1).text()): win.tree.item(r, 3).text() for r in range(win.tree.rowCount())}
        # 1AENO ora 1 resta INTATTA!
        assert table_map2[("1AENO", "1ª")] == "LA CLASSE ENTRA ALLA 2ª ORA"
        # 2BENO ora 2 NON è più assegnata all'assente BIANCHI!
        assert "BIANCHI" not in table_map2[("2BENO", "2ª")]

        # ── 4. Conferma definitiva -> bozza rimossa automaticamente!
        win.confirm_current_plan()
        assert win.db.get_draft_plan("2026-12-23") is None
        assert len(win.db.get_confirmed_plans()) == 1
        win.close()














