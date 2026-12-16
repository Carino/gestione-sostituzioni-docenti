"""
gestione_sostituzioni.database
Classe DatabaseHandler: persistenza dati tramite SQLite (v4.0).
Include gestione piani giornalieri (storico), backup automatici e statistiche.
"""

import os
import json
import shutil
import sqlite3
import logging
from datetime import datetime, timedelta
from typing import Dict, List, Tuple, Any, Optional

from .config import Configuration
from .data_manager import DataManager
from .utils import to_slug

logger = logging.getLogger("GestioneSostituzioni.Database")


class DatabaseHandler:
    """Gestisce la persistenza dei dati tramite database SQLite."""

    def __init__(self):
        self.db_path = Configuration.get_db_path()

        # [MIGRATION] Se esiste un DB locale non vuoto e non esiste quello in Application Support, copialo
        bundled_db = Configuration.resource_path(Configuration.DB_NAME)
        if os.path.exists(bundled_db) and os.path.getsize(bundled_db) > 0 and not os.path.exists(self.db_path):
            try:
                shutil.copy2(bundled_db, self.db_path)
                logger.info(f"Database migrato da '{bundled_db}' a '{self.db_path}'")
            except Exception as e:
                logger.warning(f"Impossibile migrare il database: {e}")

    def get_connection(self):
        """Restituisce una connessione al database SQLite."""
        return sqlite3.connect(self.db_path)

    def create_backup(self, tag: str = "auto") -> Optional[str]:
        """Crea un backup automatico con rotazione (mantiene gli ultimi 10)."""
        if not os.path.exists(self.db_path):
            return None
        try:
            bkp_dir = Configuration.get_backup_dir()
            os.makedirs(bkp_dir, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            bkp_path = os.path.join(bkp_dir, f"backup_{tag}_{ts}.sqlite")
            shutil.copy2(self.db_path, bkp_path)

            # Rotazione: mantieni al massimo 10 backup
            files = sorted(
                [os.path.join(bkp_dir, f) for f in os.listdir(bkp_dir) if f.endswith(".sqlite")],
                key=os.path.getmtime
            )
            while len(files) > 10:
                old = files.pop(0)
                try:
                    os.remove(old)
                except Exception:
                    pass
            logger.info(f"Backup database creato: {bkp_path}")
            return bkp_path
        except Exception as e:
            logger.warning(f"Impossibile creare backup database: {e}")
            return None

    def setup(self):
        """Crea le tabelle necessarie se non esistono."""
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute('''CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS data_store (key TEXT PRIMARY KEY, json_data TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS preview_store (key TEXT PRIMARY KEY, content TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS daily_stats (date TEXT PRIMARY KEY, absent_count INTEGER, total_teachers INTEGER, details TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS confirmed_plans (
                            date TEXT PRIMARY KEY,
                            day_name TEXT,
                            absent_text TEXT,
                            short_text TEXT,
                            classes_text TEXT,
                            rows_json TEXT,
                            confirmed_at TEXT,
                            off_site_text TEXT DEFAULT ''
                        )''')
            try:
                c.execute("ALTER TABLE daily_stats ADD COLUMN details TEXT")
            except Exception:
                pass
            try:
                c.execute("ALTER TABLE confirmed_plans ADD COLUMN off_site_text TEXT DEFAULT ''")
            except Exception:
                pass
            conn.commit()
        logger.info("Database inizializzato correttamente")

    def accumulate_daily_stats(self, new_details_dict: Dict[str, int], tot_teachers: int, target_date: Optional[str] = None):
        """
        Salva le statistiche giornaliere con strategia sostitutiva per la data specificata.
        """
        day_str = target_date or datetime.now().strftime("%Y-%m-%d")
        count = len(new_details_dict)
        details_json = json.dumps(new_details_dict)

        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute(
                "INSERT OR REPLACE INTO daily_stats (date, absent_count, total_teachers, details) VALUES (?, ?, ?, ?)",
                (day_str, count, tot_teachers, details_json)
            )
            conn.commit()
        logger.info(f"Statistiche giornaliere aggiornate ({day_str}): {count} docenti assenti su {tot_teachers} totali")

    def save_confirmed_plan(self, date_str: str, day_name: str, absent_text: str,
                            short_text: str, classes_text: str, rows: List[Tuple[Any, ...]],
                            off_site_text: str = ""):
        """Salva un prospetto giornaliero confermato nello storico."""
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rows_json = json.dumps(rows, ensure_ascii=False)
        with self.get_connection() as conn:
            conn.execute(
                """INSERT OR REPLACE INTO confirmed_plans
                   (date, day_name, absent_text, short_text, classes_text, rows_json, confirmed_at, off_site_text)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (date_str, day_name, absent_text, short_text, classes_text, rows_json, now_str, off_site_text)
            )
            conn.commit()
        logger.info(f"Prospetto confermato salvato per {date_str} ({day_name}): {len(rows)} righe")

    def get_confirmed_plans(self) -> List[Dict[str, Any]]:
        """Restituisce l'elenco dei prospetti confermati, dal più recente."""
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("""SELECT date, day_name, absent_text, short_text, classes_text, rows_json, confirmed_at, off_site_text
                         FROM confirmed_plans ORDER BY date DESC""")
            out = []
            for r in c.fetchall():
                try:
                    rows = json.loads(r[5]) if r[5] else []
                except Exception:
                    rows = []
                out.append({
                    'date': r[0],
                    'day_name': r[1],
                    'absent_text': r[2] or '',
                    'short_text': r[3] or '',
                    'classes_text': r[4] or '',
                    'rows': rows,
                    'confirmed_at': r[6] or '',
                    'off_site_text': r[7] or ''
                })
            return out

    def delete_confirmed_plan(self, date_str: str):
        """Elimina un prospetto dallo storico."""
        with self.get_connection() as conn:
            conn.execute("DELETE FROM confirmed_plans WHERE date = ?", (date_str,))
            conn.commit()

    def get_historical_substitute_usage(self) -> Tuple[Dict[str, int], Dict[str, int]]:
        """
        Calcola dai prospetti confermati quante volte ciascun docente è stato
        impiegato in potenziamento o ore a pagamento.
        """
        pot_counts: Dict[str, int] = {}
        pay_counts: Dict[str, int] = {}
        try:
            plans = self.get_confirmed_plans()
            for p in plans:
                for row in p.get('rows', []):
                    if len(row) >= 5:
                        sub_txt = str(row[3]).splitlines()[0]
                        tag = str(row[4])
                        if tag == 'potenziamento' or sub_txt.upper().startswith('POTENZIAMENTO:'):
                            name = sub_txt.split(':', 1)[-1].split('(')[0].strip()
                            slug = to_slug(name)
                            if slug:
                                pot_counts[slug] = pot_counts.get(slug, 0) + 1
                        elif tag == 'pagamento' or sub_txt.upper().startswith('PAGAMENTO:'):
                            name = sub_txt.split(':', 1)[-1].split('(')[0].strip()
                            slug = to_slug(name)
                            if slug:
                                pay_counts[slug] = pay_counts.get(slug, 0) + 1
        except Exception as e:
            logger.debug(f"Errore calcolo storico sostituzioni: {e}")
        return pot_counts, pay_counts

    def get_stats(self):
        """
        Calcola le statistiche aggregate.
        Returns: (week_avg, month_avg, total_avg, total_hours, teacher_details_map)
        """
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("SELECT date, absent_count, total_teachers, details FROM daily_stats")
            rows = c.fetchall()

        if not rows:
            return (0, 0, 0, 0, {})

        now = datetime.now()
        start_week = (now - timedelta(days=now.weekday())).strftime("%Y-%m-%d")
        start_month = now.strftime("%Y-%m-01")

        w_n, w_d = 0, 0
        m_n, m_d = 0, 0
        t_n, t_d = 0, 0

        agg_details = {}

        for r in rows:
            dt, count, total, det_str = r
            if total > 0:
                t_n += count
                t_d += total
                if dt >= start_week:
                    w_n += count
                    w_d += total
                if dt >= start_month:
                    m_n += count
                    m_d += total

            if det_str:
                try:
                    d_map = json.loads(det_str)
                    for t_name, h_count in d_map.items():
                        agg_details[t_name] = agg_details.get(t_name, 0) + h_count
                except Exception as e:
                    logger.debug(f"Errore parsing dettagli statistiche: {e}")

        def safe_pct(n, d):
            return round((n / d) * 100, 2) if d > 0 else 0

        return (safe_pct(w_n, w_d), safe_pct(m_n, m_d), safe_pct(t_n, t_d), t_d, agg_details)

    def reset_stats(self):
        """Azzera tutte le statistiche."""
        self.create_backup("before_reset_stats")
        with self.get_connection() as conn:
            conn.execute("DELETE FROM daily_stats")
            conn.commit()
        logger.info("Statistiche azzerate")

    def clear_category(self, key: str):
        """Cancella i dati di una singola categoria dal database."""
        empty_map = {
            'main': '{}',
            'pers': '{}',
            'sos': '{}',
            'alt': json.dumps({d: {} for d in Configuration.DAYS if d}),
            'pot': '{}',
            'pay': '{}'
        }
        empty_val = empty_map.get(key, '{}')
        with self.get_connection() as conn:
            conn.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)", (key, empty_val))
            conn.execute("DELETE FROM preview_store WHERE key = ?", (key,))
            conn.commit()
        logger.info(f"Dati della categoria '{key}' rimossi dal database")

    def save_state(self, dm: DataManager):
        """Salva lo stato corrente nel database."""
        with self.get_connection() as conn:
            c = conn.cursor()
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", ('absent', ''))
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", ('short', ''))
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", ('classes', ''))
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                       ('total_teachers', str(dm.total_teachers)))

            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('main', json.dumps(dm.db_main)))
            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('pers', json.dumps(dm.db_pers)))
            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('sos', json.dumps(dm.db_sos)))
            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('alt', json.dumps(dm.db_alt)))
            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('pot', json.dumps(dm.db_pot)))
            c.execute("INSERT OR REPLACE INTO data_store (key, json_data) VALUES (?, ?)",
                       ('pay', json.dumps(dm.db_pay)))

            c.execute("DELETE FROM preview_store")
            for k, v in dm.preview_data.items():
                c.execute("INSERT OR REPLACE INTO preview_store (key, content) VALUES (?, ?)", (k, v))
            conn.commit()
        logger.debug("Stato applicazione salvato nel database")

    def load_state(self, dm: DataManager) -> bool:
        """
        Carica lo stato dal database.
        Le caselle giornaliere sono sempre pulite all'avvio.
        """
        if not os.path.exists(self.db_path):
            return False
        try:
            with self.get_connection() as conn:
                c = conn.cursor()
                curr = c.execute("SELECT key, value FROM settings")
                settings = dict(curr.fetchall())
                dm.text_absent = ""
                dm.text_short = ""
                dm.text_classes = ""
                try:
                    dm.total_teachers = int(settings.get('total_teachers', 0))
                except Exception:
                    dm.total_teachers = 0

                curr = c.execute("SELECT key, content FROM preview_store")
                dm.preview_data = dict(curr.fetchall())

                if 'main' in dm.preview_data:
                    dm.parse_main(dm.preview_data['main'], is_path=False)
                if 'pers' in dm.preview_data:
                    dm.parse_pers(dm.preview_data['pers'], key='pers', is_path=False)
                if 'sos' in dm.preview_data:
                    dm.parse_sos(dm.preview_data['sos'], is_path=False)
                if 'alt' in dm.preview_data:
                    dm.parse_alt(dm.preview_data['alt'], is_path=False)
                if 'pot' in dm.preview_data:
                    dm.parse_generic(dm.preview_data['pot'], key='pot', is_path=False)
                if 'pay' in dm.preview_data:
                    dm.parse_generic(dm.preview_data['pay'], key='pay', is_path=False)

            logger.info("Stato applicazione caricato dal database")
            return True
        except Exception as e:
            logger.error(f"Errore caricamento stato dal database: {e}", exc_info=True)
            return False

    def export_db(self, destination_path: str):
        """Esporta il database su un file esterno."""
        shutil.copy2(self.db_path, destination_path)
        logger.info(f"Database esportato in: {destination_path}")

    def import_db(self, source_path: str):
        """Importa un database da un file esterno previa verifica e backup."""
        # Verifica minima integrità SQLite
        with sqlite3.connect(source_path) as test_conn:
            test_conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
        self.create_backup("before_import")
        shutil.copy2(source_path, self.db_path)
        self.setup()
        logger.info(f"Database importato da: {source_path}")
