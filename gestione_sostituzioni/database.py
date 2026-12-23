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
            c.execute('''CREATE TABLE IF NOT EXISTS draft_plans (
                            date TEXT PRIMARY KEY,
                            day_name TEXT,
                            absent_text TEXT DEFAULT '',
                            off_site_text TEXT DEFAULT '',
                            short_text TEXT DEFAULT '',
                            classes_text TEXT DEFAULT '',
                            filter_text TEXT DEFAULT '',
                            rows_json TEXT DEFAULT '[]',
                            saved_at TEXT DEFAULT ''
                        )''')
            c.execute('''CREATE TABLE IF NOT EXISTS long_absences (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            teacher_slug TEXT NOT NULL,
                            teacher_name TEXT NOT NULL,
                            start_date TEXT NOT NULL,
                            return_date TEXT NOT NULL,
                            reason TEXT DEFAULT 'Malattia',
                            substitute_name TEXT DEFAULT '',
                            substitute_start_date TEXT DEFAULT '',
                            notes TEXT DEFAULT ''
                        )''')
            c.execute('''CREATE TABLE IF NOT EXISTS short_leave_debts (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            teacher_slug TEXT NOT NULL,
                            teacher_name TEXT NOT NULL,
                            leave_date TEXT NOT NULL,
                            hours_taken INTEGER NOT NULL,
                            hours_recovered INTEGER DEFAULT 0,
                            due_date TEXT NOT NULL,
                            notes TEXT DEFAULT '',
                            recovery_log_json TEXT DEFAULT '[]',
                            UNIQUE(teacher_slug, leave_date)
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

    # ── BOZZE GIORNALIERE (v4.4) ─────────────────────────────────────────────

    def save_draft_plan(
        self,
        date_str: str,
        day_name: str,
        absent_text: str,
        off_site_text: str,
        short_text: str,
        classes_text: str,
        filter_text: str,
        rows: List[Tuple[Any, ...]],
    ):
        """Salva una bozza di prospetto per la data specificata (senza toccare storico né recuperi)."""
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rows_json = json.dumps(rows, ensure_ascii=False)
        with self.get_connection() as conn:
            conn.execute(
                """INSERT OR REPLACE INTO draft_plans
                   (date, day_name, absent_text, off_site_text, short_text, classes_text, filter_text, rows_json, saved_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (date_str, day_name, absent_text, off_site_text, short_text, classes_text, filter_text, rows_json, now_str)
            )
            conn.commit()
        logger.info(f"Bozza salvata per {date_str} ({day_name}): {len(rows)} righe")

    def get_draft_plan(self, date_str: str) -> Optional[Dict[str, Any]]:
        """Restituisce la bozza salvata per la data specificata, oppure None."""
        with self.get_connection() as conn:
            r = conn.execute(
                """SELECT date, day_name, absent_text, off_site_text, short_text, classes_text, filter_text, rows_json, saved_at
                   FROM draft_plans WHERE date = ?""",
                (date_str,)
            ).fetchone()
        if not r:
            return None
        try:
            rows = json.loads(r[7]) if r[7] else []
        except Exception:
            rows = []
        return {
            "date": r[0],
            "day_name": r[1] or "",
            "absent_text": r[2] or "",
            "off_site_text": r[3] or "",
            "short_text": r[4] or "",
            "classes_text": r[5] or "",
            "filter_text": r[6] or "",
            "rows": rows,
            "saved_at": r[8] or "",
        }

    def get_all_draft_plans(self) -> List[Dict[str, Any]]:
        """Restituisce tutte le bozze salvate, ordinate per data."""
        with self.get_connection() as conn:
            rows_db = conn.execute(
                """SELECT date, day_name, absent_text, off_site_text, short_text, classes_text, filter_text, rows_json, saved_at
                   FROM draft_plans ORDER BY date ASC"""
            ).fetchall()
        out = []
        for r in rows_db:
            try:
                rows = json.loads(r[7]) if r[7] else []
            except Exception:
                rows = []
            out.append({
                "date": r[0],
                "day_name": r[1] or "",
                "absent_text": r[2] or "",
                "off_site_text": r[3] or "",
                "short_text": r[4] or "",
                "classes_text": r[5] or "",
                "filter_text": r[6] or "",
                "rows": rows,
                "saved_at": r[8] or "",
            })
        return out

    def delete_draft_plan(self, date_str: str):
        """Elimina la bozza per la data specificata."""
        with self.get_connection() as conn:
            conn.execute("DELETE FROM draft_plans WHERE date = ?", (date_str,))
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

    def get_setting(self, key: str, default: str = "") -> str:
        """Legge una preferenza dalla tabella settings."""
        try:
            with self.get_connection() as conn:
                row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
                return row[0] if row and row[0] is not None else default
        except Exception:
            return default

    def set_setting(self, key: str, value: str):
        """Salva una preferenza nella tabella settings."""
        with self.get_connection() as conn:
            conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, str(value)))
            conn.commit()

    # ── ASSENZE PLURIGIORNALIERE & SUPPLENTI NOMINATI (v4.4) ─────────────────

    def save_long_absence(
        self,
        teacher_slug: str,
        teacher_name: str,
        start_date: str,
        return_date: str,
        reason: str = "Malattia",
        substitute_name: str = "",
        substitute_start_date: str = "",
        notes: str = "",
        record_id: Optional[int] = None,
    ) -> int:
        """Inserisce o aggiorna un'assenza plurigiornaliera."""
        with self.get_connection() as conn:
            c = conn.cursor()
            if record_id is not None:
                c.execute(
                    """UPDATE long_absences
                       SET teacher_slug=?, teacher_name=?, start_date=?, return_date=?,
                           reason=?, substitute_name=?, substitute_start_date=?, notes=?
                       WHERE id=?""",
                    (teacher_slug, teacher_name, start_date, return_date,
                     reason, substitute_name.strip(), substitute_start_date.strip(), notes.strip(), record_id)
                )
                conn.commit()
                return record_id
            else:
                c.execute(
                    """INSERT INTO long_absences
                       (teacher_slug, teacher_name, start_date, return_date, reason,
                        substitute_name, substitute_start_date, notes)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (teacher_slug, teacher_name, start_date, return_date,
                     reason, substitute_name.strip(), substitute_start_date.strip(), notes.strip())
                )
                conn.commit()
                return int(c.lastrowid)

    def get_long_absences(self) -> List[Dict[str, Any]]:
        """Restituisce tutte le assenze plurigiornaliere ordinate per data di rientro decrescente."""
        with self.get_connection() as conn:
            rows = conn.execute(
                """SELECT id, teacher_slug, teacher_name, start_date, return_date,
                          reason, substitute_name, substitute_start_date, notes
                   FROM long_absences ORDER BY start_date DESC, teacher_name ASC"""
            ).fetchall()
        return [
            {
                "id": r[0],
                "teacher_slug": r[1],
                "teacher_name": r[2],
                "start_date": r[3],
                "return_date": r[4],
                "reason": r[5] or "",
                "substitute_name": r[6] or "",
                "substitute_start_date": r[7] or "",
                "notes": r[8] or "",
            }
            for r in rows
        ]

    def get_active_long_absences_for_date(self, target_date: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
        """
        Restituisce due liste per la data specificata (start_date <= target_date < return_date):
        - to_substitute: assenze plurigiornaliere SENZA supplente attivo in quella data
        - covered_by_sub: assenze plurigiornaliere COPERTE da supplente esterno in quella data
        """
        to_substitute: List[Dict[str, Any]] = []
        covered_by_sub: List[Dict[str, Any]] = []
        for rec in self.get_long_absences():
            if rec["start_date"] <= target_date < rec["return_date"]:
                sub_name = rec["substitute_name"].strip()
                sub_start = rec["substitute_start_date"].strip()
                if sub_name and (not sub_start or target_date >= sub_start):
                    covered_by_sub.append(rec)
                else:
                    to_substitute.append(rec)
        return to_substitute, covered_by_sub

    def delete_long_absence(self, record_id: int):
        """Elimina un'assenza plurigiornaliera dal registro."""
        with self.get_connection() as conn:
            conn.execute("DELETE FROM long_absences WHERE id = ?", (record_id,))
            conn.commit()

    # ── REGISTRO RECUPERO PERMESSI BREVI — ART. 16 CCNL SCUOLA (v4.4) ────────

    def upsert_short_leave_debt(
        self,
        teacher_slug: str,
        teacher_name: str,
        leave_date: str,
        hours_taken: int,
        due_date: Optional[str] = None,
        hours_recovered: Optional[int] = None,
        notes: str = "",
        record_id: Optional[int] = None,
    ) -> int:
        """Inserisce o aggiorna un permesso breve nel registro recuperi."""
        from .utils import compute_ccnl_recovery_due_date
        eff_due = (due_date or "").strip() or compute_ccnl_recovery_due_date(leave_date)
        h_taken = max(1, int(hours_taken))
        with self.get_connection() as conn:
            c = conn.cursor()
            if record_id is not None:
                h_rec = max(0, int(hours_recovered or 0))
                c.execute(
                    """UPDATE short_leave_debts
                       SET teacher_slug=?, teacher_name=?, leave_date=?, hours_taken=?,
                           hours_recovered=?, due_date=?, notes=?
                       WHERE id=?""",
                    (teacher_slug, teacher_name, leave_date, h_taken, min(h_rec, h_taken), eff_due, notes.strip(), record_id)
                )
                conn.commit()
                return record_id

            existing = c.execute(
                "SELECT id, hours_recovered FROM short_leave_debts WHERE teacher_slug = ? AND leave_date = ?",
                (teacher_slug, leave_date)
            ).fetchone()
            if existing:
                rec_id, prev_rec = existing
                h_rec = int(hours_recovered) if hours_recovered is not None else int(prev_rec or 0)
                c.execute(
                    """UPDATE short_leave_debts
                       SET teacher_name=?, hours_taken=?, hours_recovered=?, due_date=?, notes=CASE WHEN ?!='' THEN ? ELSE notes END
                       WHERE id=?""",
                    (teacher_name, h_taken, min(max(0, h_rec), h_taken), eff_due, notes.strip(), notes.strip(), rec_id)
                )
                conn.commit()
                return int(rec_id)
            else:
                h_rec = max(0, int(hours_recovered or 0))
                c.execute(
                    """INSERT INTO short_leave_debts
                       (teacher_slug, teacher_name, leave_date, hours_taken, hours_recovered, due_date, notes, recovery_log_json)
                       VALUES (?, ?, ?, ?, ?, ?, ?, '[]')""",
                    (teacher_slug, teacher_name, leave_date, h_taken, min(h_rec, h_taken), eff_due, notes.strip())
                )
                conn.commit()
                return int(c.lastrowid)

    def get_short_leave_debts(self, ref_date: Optional[str] = None) -> List[Dict[str, Any]]:
        """
        Restituisce tutti i permessi brevi con stato calcolato rispetto a ref_date (default oggi):
        RECUPERATO | SCADUTO | IN_SCADENZA (<=7gg) | DA_RECUPERARE
        """
        ref_str = ref_date or datetime.now().strftime("%Y-%m-%d")
        try:
            ref_dt = datetime.strptime(ref_str, "%Y-%m-%d")
        except Exception:
            ref_dt = datetime.now()

        with self.get_connection() as conn:
            rows = conn.execute(
                """SELECT id, teacher_slug, teacher_name, leave_date, hours_taken,
                          hours_recovered, due_date, notes, recovery_log_json
                   FROM short_leave_debts ORDER BY due_date ASC, leave_date ASC"""
            ).fetchall()

        out: List[Dict[str, Any]] = []
        for r in rows:
            h_taken = int(r[4] or 0)
            h_rec = int(r[5] or 0)
            remaining = max(0, h_taken - h_rec)
            due_str = r[6] or ""
            try:
                log_items = json.loads(r[8]) if r[8] else []
            except Exception:
                log_items = []

            if remaining == 0:
                status = "RECUPERATO"
            elif due_str and ref_str > due_str:
                status = "SCADUTO"
            else:
                try:
                    due_dt = datetime.strptime(due_str, "%Y-%m-%d")
                    status = "IN_SCADENZA" if (due_dt - ref_dt).days <= 7 else "DA_RECUPERARE"
                except Exception:
                    status = "DA_RECUPERARE"

            out.append({
                "id": r[0],
                "teacher_slug": r[1],
                "teacher_name": r[2],
                "leave_date": r[3],
                "hours_taken": h_taken,
                "hours_recovered": h_rec,
                "hours_remaining": remaining,
                "due_date": due_str,
                "status": status,
                "notes": r[7] or "",
                "recovery_log": log_items,
            })
        return out

    def get_active_recovery_credits_map(self, ref_date: Optional[str] = None) -> Dict[str, Dict[str, Any]]:
        """
        Restituisce una mappa {teacher_slug: {'name': ..., 'remaining': int, 'earliest_due': 'YYYY-MM-DD'}}
        per tutti i docenti con ore di permesso breve ancora da recuperare e NON scadute alla data ref_date.
        """
        debts = self.get_short_leave_debts(ref_date=ref_date)
        credits: Dict[str, Dict[str, Any]] = {}
        for d in debts:
            if d["hours_remaining"] > 0 and d["status"] in ("DA_RECUPERARE", "IN_SCADENZA"):
                slug = d["teacher_slug"]
                if slug not in credits:
                    credits[slug] = {
                        "name": d["teacher_name"],
                        "remaining": d["hours_remaining"],
                        "earliest_due": d["due_date"],
                    }
                else:
                    credits[slug]["remaining"] += d["hours_remaining"]
                    if d["due_date"] < credits[slug]["earliest_due"]:
                        credits[slug]["earliest_due"] = d["due_date"]
        return credits

    def record_short_leave_recovery(
        self,
        teacher_slug: str,
        hours_count: int = 1,
        recovery_date: Optional[str] = None,
        detail: str = "",
        record_id: Optional[int] = None,
    ) -> int:
        """
        Scala `hours_count` ore dal debito più prossimo alla scadenza (FIFO) di `teacher_slug`
        (oppure dal record specifico `record_id` se indicato). Restituisce le ore effettivamente scalate.
        """
        rec_date = recovery_date or datetime.now().strftime("%Y-%m-%d")
        to_deduct = max(1, int(hours_count))
        deducted = 0

        with self.get_connection() as conn:
            c = conn.cursor()
            if record_id is not None:
                rows = c.execute(
                    "SELECT id, hours_taken, hours_recovered, recovery_log_json FROM short_leave_debts WHERE id = ?",
                    (record_id,)
                ).fetchall()
            else:
                rows = c.execute(
                    """SELECT id, hours_taken, hours_recovered, recovery_log_json
                       FROM short_leave_debts
                       WHERE teacher_slug = ? AND hours_recovered < hours_taken AND due_date >= ?
                       ORDER BY due_date ASC, leave_date ASC""",
                    (teacher_slug, rec_date)
                ).fetchall()

            for r in rows:
                if to_deduct <= 0:
                    break
                r_id, h_taken, h_rec, log_str = r
                rem = max(0, int(h_taken) - int(h_rec))
                if rem <= 0:
                    continue
                step = min(rem, to_deduct)
                try:
                    log_items = json.loads(log_str) if log_str else []
                except Exception:
                    log_items = []
                # Evita duplicazioni identiche nello stesso giorno/dettaglio
                entry = {"date": rec_date, "hours": step, "detail": detail}
                if detail and any(x.get("date") == rec_date and x.get("detail") == detail for x in log_items):
                    continue
                log_items.append(entry)
                c.execute(
                    "UPDATE short_leave_debts SET hours_recovered = ?, recovery_log_json = ? WHERE id = ?",
                    (int(h_rec) + step, json.dumps(log_items, ensure_ascii=False), r_id)
                )
                to_deduct -= step
                deducted += step
            conn.commit()
        return deducted

    def delete_short_leave_debt(self, record_id: int):
        """Elimina una voce dal registro recuperi permessi brevi."""
        with self.get_connection() as conn:
            conn.execute("DELETE FROM short_leave_debts WHERE id = ?", (record_id,))
            conn.commit()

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
