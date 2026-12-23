"""
gestione_sostituzioni.config
Configurazione centralizzata: costanti, versione, colori, tema, percorsi.
"""

import os
import sys
import logging

logger = logging.getLogger("GestioneSostituzioni.Config")


class Configuration:
    """Configurazione centralizzata dell'applicazione."""

    APP_NAME = "Gestione Sostituzioni"
    APP_VERSION = "4.6"
    APP_DATE = "23 Dicembre 2026"
    APP_AUTHOR = "Mario Carta"
    SCHOOL_NAME = "I.P.S.A.R - I.P.S.E.O.A Alberghiero Sassari"

    SUBJECT_BLACKLIST = [
        "ITALIANO", "STORIA", "INGLESE", "MATEMATICA", "RELIGIONE", "ED.FISICA",
        "SOSTEGNO", "DIRITTO", "ECONOMIA", "INFORMATICA", "SCIENZE", "CHIMICA",
        "FISICA", "GEO", "LETTERE", "LABOR.", "LABORATORIO", "ENOGASTRONOMIA",
        "CUCINA", "SALA", "VENDITA", "ACCOGLIENZA", "TURISTICA", "ALIMENTAZIONE",
        "FRANCESE", "TEDESCO", "SPAGNOLO", "TIC", "TTP", "CONV"
    ]

    DAYS = [None, "LUNEDÌ", "MARTEDÌ", "MERCOLEDÌ", "GIOVEDÌ", "VENERDÌ", "SABATO"]

    COLORS = {
        'compresenza': '#B2DFDB',
        'sostegno': '#D1C4E9',
        'disp_class': '#FFF9C4',
        'disposizione': '#B3E5FC',
        'recupero': '#E0F7FA',
        'potenziamento': '#FFE0B2',
        'pagamento': '#C8E6C9',
        'scoperta': '#FFCDD2',
        'alternativa': '#E1BEE7',
        'coperta': '#A5D6A7',
        'anticipo': '#DBEAFE'
    }

    TAG_META = {
        'compresenza':  ('🟢 Compresenza',          '#00695C', '#B2DFDB'),
        'sostegno':     ('🟣 Sostegno',             '#4527A0', '#D1C4E9'),
        'disp_class':   ('🟡 Classe Assente',       '#F57F17', '#FFF9C4'),
        'disposizione': ('🔵 Disposizione Oraria',  '#0277BD', '#B3E5FC'),
        'recupero':     ('🔄 Recupero Permesso',    '#00838F', '#E0F7FA'),
        'potenziamento':('🟠 Potenziamento',        '#E65100', '#FFE0B2'),
        'pagamento':    ('💶 Ore a Pagamento',      '#2E7D32', '#C8E6C9'),
        'alternativa':  ('✝️ Materia Alternativa',  '#6A1B9A', '#E1BEE7'),
        'coperta':      ('✅ Coperta Manualmente',  '#1B5E20', '#A5D6A7'),
        'anticipo':     ('⏩ Anticipo Ora',         '#1D4ED8', '#DBEAFE'),
        'scoperta':     ('⛔ Classe Scoperta',      '#C62828', '#FFCDD2'),
    }

    THEME = {
        'primary': '#1E293B',
        'secondary': '#F1F5F9',
        'accent': '#0284C7',
        'text': '#0F172A',
        'bg': '#F8FAFC',
        'btn_bg': '#F0F0F0',
        'btn_fg': '#000000'
    }

    DB_NAME = "sostituzioni_db.sqlite"

    @staticmethod
    def get_db_path():
        """Restituisce il percorso scrivibile del database per la piattaforma corrente."""
        if sys.platform == 'darwin':
            lib_path = os.path.expanduser('~/Library/Application Support/GestioneSostituzioni')
        elif sys.platform == 'win32':
            lib_path = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), 'GestioneSostituzioni')
        else:
            lib_path = os.path.expanduser('~/.config/GestioneSostituzioni')
        if not os.path.exists(lib_path):
            os.makedirs(lib_path, exist_ok=True)
        return os.path.join(lib_path, Configuration.DB_NAME)

    @staticmethod
    def get_backup_dir():
        """Restituisce la cartella per i backup automatici del database."""
        db_dir = os.path.dirname(Configuration.get_db_path())
        bkp_dir = os.path.join(db_dir, "backups")
        os.makedirs(bkp_dir, exist_ok=True)
        return bkp_dir

    @staticmethod
    def resource_path(relative_path: str) -> str:
        """Restituisce il percorso della risorsa, compatibile con PyInstaller."""
        try:
            base_path = sys._MEIPASS
        except AttributeError:
            base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base_path, relative_path)
