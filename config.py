from pathlib import Path

# EMAIL


DESTINATARI = [ #incidenti standard
    "ufficioprogetti@moveoservizi.com",

    "elena.pagani@medicair.it",
    "luca.cozzi@medicair.it",
    "basilio.pau@moveoservizi.com",
]

DESTINATARI_EVENTI_RILIEVO = [ #no incidenti standard
    "michele.cecchi@moveoservizi.com",
    "direzione@moveoservizi.com",
]

# alias opzionale
destinatari = DESTINATARI

# PATH
APP_BASE_DIR = Path(__file__).resolve().parent

REPORT_BASE_DIR = Path(r"C:\Users\Administrator\OneDrive - MOVEO SERVIZI - SOCIETA' PER AZIONI\Ufficio Progetti - Archivio Progetti\Clienti\002 - Medicair\002_02 - Manutenzione impianto P800\REPORT_APP")
REPORT_EXCEL_PATH = REPORT_BASE_DIR / "Incidenti_robot.xlsx"
ROBOT_VERSION_PATH = REPORT_BASE_DIR / "robotVersion.xlsx"

REPORT_INFO_IMPIANTO_DIR = REPORT_BASE_DIR / "INFO_IMPIANTO"
INFO_IMPIANTO_INDEX_CACHE_PATH = REPORT_INFO_IMPIANTO_DIR / "00_indice_info_impianto.xlsx"
INFO_IMPIANTO_CACHE_MANIFEST_PATH = REPORT_INFO_IMPIANTO_DIR / "_cache_manifest.json"

CREDENTIALS_FILE = APP_BASE_DIR / "credentials.txt"

LOGS_DIR = APP_BASE_DIR / "logs"
ACTIVITY_LOG_FILE = LOGS_DIR / "activity.log"
EMAIL_LOG_DIR = LOGS_DIR / "email"
EMAIL_LOG_FILE = EMAIL_LOG_DIR / "email_log.jsonl"

EMAIL_TEMPLATES_JSON_PATH = APP_BASE_DIR / "templates" / "email_templates.json"

STATIC_DIR = APP_BASE_DIR / "static"
LATEX_DIR = APP_BASE_DIR / "latex"
LATEX_TEMPLATES_DIR = LATEX_DIR / "templates"
LATEX_TMP_DIR = LATEX_DIR / "tmp"
LATEX_LOGO_PATH = STATIC_DIR / "img" / "LOGO.png"

LATEX_BIN_DIR = Path(r"C:\Users\Administrator\AppData\Local\Programs\MiKTeX\miktex\bin\x64")
PDFLATEX_CMD = LATEX_BIN_DIR / "pdflatex.exe"

# Alias storico: usare LATEX_BIN_DIR/PDFLATEX_CMD nel nuovo codice.
LATEX_PATH = LATEX_BIN_DIR
