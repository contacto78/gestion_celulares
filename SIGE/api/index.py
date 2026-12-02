from pathlib import Path
import os
import sys


ROOT = Path(__file__).resolve().parents[1]
APP_DIR = ROOT / "Gestion_Celular"
DATA_DIR = Path(os.environ.get("SIGE_DATA_DIR", "/tmp/sige"))

os.environ.setdefault("SIGE_DATA_DIR", str(DATA_DIR))
sys.path.insert(0, str(APP_DIR))

from app_web import app, prepare_database  # noqa: E402


if os.environ.get("VERCEL"):
    if not app.config["WORKBOOK_IN_SUPABASE"]:
        raise RuntimeError("Configura SIGE_WORKBOOK_STORAGE=supabase en este entorno.")
    if len(os.environ.get("SIGE_SECRET_KEY", "")) < 32:
        raise RuntimeError("Configura una clave fija SIGE_SECRET_KEY de al menos 32 caracteres.")

prepare_database()

