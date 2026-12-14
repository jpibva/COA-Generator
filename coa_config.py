"""Configuración compartida por todos los módulos: versión, carpeta del programa, config y log."""

import logging
import os
from logging.handlers import RotatingFileHandler

from coa_storage import CONFIG_FILE, LOG_FILE, load_config

APP_VERSION = "2.8"
APP_DIR = os.path.dirname(os.path.abspath(__file__))

# Un único dict compartido: los editores lo modifican y todos los módulos ven el cambio.
config = load_config(CONFIG_FILE)


def setup_logging():
    """Log de errores rotativo: máximo 1 MB por archivo y 3 archivos anteriores."""
    root = logging.getLogger()
    if any(isinstance(h, RotatingFileHandler) for h in root.handlers):
        return
    handler = RotatingFileHandler(LOG_FILE, maxBytes=1_000_000, backupCount=3, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    root.addHandler(handler)
    root.setLevel(logging.ERROR)
