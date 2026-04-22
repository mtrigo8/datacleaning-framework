import logging
import json
import re
from pathlib import Path
from typing import Any, Callable
from functools import wraps
import pandas as pd


# ──────────────────────────────────────────────
#  LOGGER
# ──────────────────────────────────────────────

def setup_logger(name: str, log_file: str = "logs/cleaning.log") -> logging.Logger:
    """
    Crea y devuelve un logger que escribe simultáneamente en consola y en archivo.

    Parameters:
    name     : Nombre del logger, usa __name__ desde cada módulo.
    log_file : Ruta al archivo de log. Se crea la carpeta si no existe.
    """
    Path(log_file).parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger(name)

    if logger.handlers:
        return logger

    logger.setLevel(logging.DEBUG)

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )

    # Handler consola
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)

    # Handler archivo
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(formatter)

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)

    return logger


# ──────────────────────────────────────────────
#  VALIDACIÓN
# ──────────────────────────────────────────────

def validate_dataframe(df: pd.DataFrame | dict, source: str = "") -> None:
    """
    Comprueba que el DataFrame (o dict de DataFrames) es utilizable.
    Lanza ValueError con mensaje claro si algo falla.

    Parameters:
    df     : DataFrame o dict de DataFrames a validar.
    source : Nombre del archivo origen, para mensajes de error más útiles.
    """
    label = f" (archivo: {source})" if source else ""

    if df is None:
        raise ValueError(f"El DataFrame está vacío{label}. Revisa que el archivo existe y tiene datos.")

    if isinstance(df, dict):
        if len(df) == 0:
            raise ValueError(f"El Excel no tiene hojas{label}.")
        for sheet_name, sheet_df in df.items():
            _validate_single_df(sheet_df, label=f"{label} hoja: '{sheet_name}'")
    else:
        _validate_single_df(df, label=label)


def _validate_single_df(df: pd.DataFrame, label: str = "") -> None:
    if not isinstance(df, pd.DataFrame):
        raise TypeError(f"Se esperaba un DataFrame{label}, se recibió {type(df)}.")
    if df.empty:
        raise ValueError(f"El DataFrame no contiene filas{label}.")
    if len(df.columns) == 0:
        raise ValueError(f"El DataFrame no tiene columnas{label}.")
    if len(df.columns) != len(set(df.columns)):
        duplicated = [c for c in df.columns if list(df.columns).count(c) > 1]
        raise ValueError(f"Columnas duplicadas detectadas{label}: {set(duplicated)}")


# ──────────────────────────────────────────────
#  CONFIGURACIÓN
# ──────────────────────────────────────────────

def load_config(config_path: str) -> dict:
    """
    Lee un archivo JSON de configuración y lo devuelve como diccionario.
    Si el archivo no existe devuelve un dict vacío en lugar de lanzar error,
    para que los scripts de cliente puedan arrancar sin config opcional.

    Parameters:
    config_path : Ruta al archivo .json de configuración del cliente.
    """
    path = Path(config_path)

    if not path.exists():
        return {}

    if path.suffix.lower() != ".json":
        raise ValueError(f"Formato de config no soportado: '{path.suffix}'. Usa .json")

    with open(path, encoding="utf-8") as f:
        config = json.load(f)

    return config



# ──────────────────────────────────────────────
#  SISTEMA DE ARCHIVOS
# ──────────────────────────────────────────────

def ensure_dir(path: str) -> Path:
    """
    Crea una carpeta (y todas las intermedias necesarias) si no existe.
    Devuelve el Path para poder encadenarlo.

    Parameters:
    path : Ruta de la carpeta a garantizar.
    """
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


# ──────────────────────────────────────────────
#  SANITIZACIÓN DE NOMBRES
# ──────────────────────────────────────────────

def sanitize_filename(name: str) -> str:
    """
    Convierte cualquier string en un nombre de archivo seguro:
    sin espacios, sin caracteres especiales, en minúsculas.
    Útil para generar los nombres de output a partir del nombre del cliente.

    Ejemplo: "Clínica Dental López" → "clinica_dental_lopez"
    """
    name = name.lower().strip()
    replacements = {"á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u", "ñ": "n", "ü": "u"}
    for original, replacement in replacements.items():
        name = name.replace(original, replacement)
    name = re.sub(r"[^a-z0-9]+", "_", name)
    name = name.strip("_")
    return name