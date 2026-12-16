#!/usr/bin/env python3
"""
Gestione Sostituzioni v4.2 — Entry Point Modulare
Avvia l'applicazione nativa in PySide6 (Qt 6) con supporto fallback.
"""

import os
import sys
import logging

# Assicura che il path del progetto sia nel PYTHONPATH
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gestione_sostituzioni.logging_config import setup_logging
from gestione_sostituzioni.config import Configuration

logger = logging.getLogger("GestioneSostituzioni")


def run_qt():
    """Avvia l'applicazione nativa moderna in PySide6."""
    from PySide6.QtWidgets import QApplication
    from gestione_sostituzioni.qt_app import QtApp

    app = QApplication.instance()
    if not app:
        app = QApplication(sys.argv)

    app.setApplicationName(Configuration.APP_NAME)
    app.setApplicationVersion(Configuration.APP_VERSION)
    app.setOrganizationName("Mario Carta")

    win = QtApp()
    win.show()
    return app.exec()


def run_tk():
    """Avvia l'interfaccia classica Tkinter (modalità compatibilità)."""
    from gestione_sostituzioni.app import App
    logger.info("Avvio in modalità classica Tkinter...")
    app = App()
    app.mainloop()
    return 0


def main():
    """Entry point principale dell'applicazione."""
    setup_logging(level=logging.INFO)
    logger.info(f"=== {Configuration.APP_NAME} v{Configuration.APP_VERSION} ({Configuration.APP_DATE}) — Avvio ===")

    # Se l'utente richiede esplicitamente la versione legacy Tkinter
    if "--tk" in sys.argv:
        sys.exit(run_tk())

    try:
        sys.exit(run_qt())
    except ImportError as e:
        logger.warning(f"PySide6 non disponibile ({e}) — Avvio interfaccia Tkinter di fallback...")
        try:
            sys.exit(run_tk())
        except Exception as e_tk:
            logger.critical(f"Errore fatale avvio fallback: {e_tk}", exc_info=True)
            sys.exit(1)
    except Exception as e:
        logger.critical(f"Errore fatale all'avvio: {e}", exc_info=True)

        # Salva crash log sul Desktop come fallback
        log_path = os.path.expanduser("~/Desktop/gestione_crash.log")
        try:
            import traceback
            with open(log_path, "w", encoding="utf-8") as f:
                f.write(f"SI È VERIFICATO UN ERRORE ALL'AVVIO:\n{str(e)}\n\n")
                f.write(traceback.format_exc())
        except Exception:
            pass

        try:
            from PySide6.QtWidgets import QApplication, QMessageBox
            app = QApplication.instance() or QApplication(sys.argv)
            QMessageBox.critical(
                None, "Errore Avvio",
                f"Il programma non è riuscito a partire.\n"
                f"Un log è stato salvato sul Desktop: gestione_crash.log\n\n"
                f"Errore: {str(e)}"
            )
        except Exception:
            pass
        sys.exit(1)


if __name__ == "__main__":
    main()
