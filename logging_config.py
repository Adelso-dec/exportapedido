"""Configuração de logging compartilhada entre web_app.py e app.py.

Grava em logs/app.log (com rotação) e também no console, para permitir
acompanhar o processamento tanto em execução local quanto em produção
(gunicorn, executável PyInstaller).
"""
import logging
from logging.handlers import RotatingFileHandler

import app_paths

LOG_DIR = app_paths.DADOS_DIR / "logs"
LOG_FILE = LOG_DIR / "app.log"


def setup_logging(nome_logger: str) -> logging.Logger:
    LOG_DIR.mkdir(exist_ok=True)

    logger = logging.getLogger(nome_logger)
    if logger.handlers:
        return logger

    logger.setLevel(logging.INFO)
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = RotatingFileHandler(
        LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=5, encoding="utf-8-sig"
    )
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    logger.propagate = False
    return logger
