import os
from pathlib import Path
from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------------------------------

ROOT_DIR = Path(__file__).resolve().parent.parent

# Cargar variables de entorno desde el archivo .env (si existe)
load_dotenv(ROOT_DIR / ".env")

# 1. Modo Silencioso
MODO_SILENCIOSO = os.getenv("MODO_SILENCIOSO", "False").strip().lower() == "true"

# 2. Cuenta Origen Principal (opcional, para automatizar)
CUENTA_ORIGEN_DEFAULT = os.getenv("CUENTA_ORIGEN_DEFAULT", "").strip()

# 3. Rutas y hojas del Excel
EXCEL_PATH_ENV = os.getenv("EXCEL_PATH", "data/envios.xlsx")
if Path(EXCEL_PATH_ENV).is_absolute():
    EXCEL_PATH = Path(EXCEL_PATH_ENV)
else:
    EXCEL_PATH = ROOT_DIR / EXCEL_PATH_ENV

HOJA_ENVIOS     = os.getenv("HOJA_ENVIOS", "envios")
HOJA_LOG        = os.getenv("HOJA_LOG", "log_envios")
FILA_DATOS      = int(os.getenv("FILA_DATOS", "2"))

# ---------------------------------------------------------------------------
# CONSTANTES OUTLOOK
# ---------------------------------------------------------------------------
OL_MAIL_ITEM   = 0
OL_FORMAT_HTML = 2
