from pathlib import Path
from src.config import ROOT_DIR

def leer_html(ruta_relativa: str) -> str:
    """
    Lee un archivo HTML y asegura que su codificación sea UTF-8.
    """
    ruta = Path(ruta_relativa)
    if not ruta.is_absolute():
        ruta = ROOT_DIR / ruta
    if not ruta.exists():
        raise FileNotFoundError(f"Archivo HTML no encontrado: {ruta}")
    
    try:
        return ruta.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        contenido = ruta.read_text(encoding="iso-8859-1")
        return contenido.replace("charset=iso-8859-1", "charset=UTF-8")
