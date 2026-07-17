"""
mail/config.py — Configurazione di logging/recap per l'invio email
(letta da logging_config.json, con default di sicurezza se il file manca).
"""

import json


def _load_logging_config():
    try:
        with open("logging_config.json", "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        # Config di default se il file non esiste
        return {
            "logging": {"enabled": True, "save_to_file": True},
            "recap_email": {
                "enabled": True,
                "destinatario": "ufficioprogetti@moveoservizi.com",
                "oggetto_base": "REPORT GEEK"
            }
        }


LOGGING_CONFIG = _load_logging_config()
