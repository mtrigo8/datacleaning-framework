import pandas as pd
from pathlib import Path
import chardet
from typing import Union, Dict
import os

from core.utils import setup_logger, validate_dataframe

logger = setup_logger(__name__)


def _clean_column_names(
    df: Union[pd.DataFrame, Dict[str, pd.DataFrame]]
) -> Union[pd.DataFrame, Dict[str, pd.DataFrame]]:
    if isinstance(df, dict):
        for sheet_name, sheet_df in df.items():
            df[sheet_name] = _clean_column_names(sheet_df)
        return df
    df.columns = (
        df.columns.astype(str)
        .str.lower()
        .str.replace(' ', '_', regex=False)
        .str.replace(r'[^a-z0-9_]', '', regex=True)
    )
    return df


def load_folder(folder_path: str) -> list[pd.DataFrame]:
    """
    Lee todos los archivos de una carpeta y los devuelve como lista de DataFrames.
    Los archivos que fallen se omiten sin detener el proceso.
    """
    file_array = [
        os.path.join(folder_path, f)
        for f in os.listdir(folder_path)
        if os.path.isfile(os.path.join(folder_path, f))
    ]

    lista_dataframes = []
    for file in file_array:
        try:
            df = load_file(file)
            if df is not None:
                lista_dataframes.append(df)
        except ValueError as e:
            logger.warning(f"Archivo omitido — {Path(file).name}: {e}")

    logger.info(f"load_folder: {len(lista_dataframes)} archivos cargados de '{folder_path}'")
    return lista_dataframes


def load_file(file_path: str) -> pd.DataFrame:
    """
    Detecta la extensión del archivo y delega en la función de carga correspondiente.
    Limpia los nombres de columna y valida el resultado antes de devolverlo.
    """
    extension = Path(file_path).suffix.lower()

    match extension:
        case ".csv":
            df = load_csv(file_path)
        case ".xlsx" | ".xls" | ".xlsm" | ".xlsb" | ".odf" | ".ods" | ".odt":
            df = load_excel(file_path)
        case ".json":
            df = load_json(file_path)
        case _:
            raise ValueError(
                f"Extensión no soportada: '{extension}'. "
                f"Formatos válidos: .csv, .xlsx, .xls, .xlsm, .xlsb, .odf, .ods, .odt, .json"
            )

    if df is not None:
        df = _clean_column_names(df)
        validate_dataframe(df, source=Path(file_path).name)
        logger.info(f"Archivo '{Path(file_path).name}' ({extension}) cargado y validado correctamente.")
        return df


def load_csv(file_path: str) -> pd.DataFrame:
    """
    Carga un CSV detectando el encoding automáticamente con chardet.
    """
    try:
        with open(file_path, 'rb') as f:
            raw_data = f.read(10000)
        result = chardet.detect(raw_data)
        detected_encoding = result['encoding'] or 'utf-8'
        logger.debug(f"Encoding detectado para '{Path(file_path).name}': {detected_encoding}")
        df = pd.read_csv(file_path, encoding=detected_encoding)
        return df
    except Exception as e:
        logger.error(f"Error cargando CSV '{Path(file_path).name}': {e}")


def load_excel(
    file_path: str,
    sheet_name: Union[str, int, None] = 0
) -> Union[pd.DataFrame, Dict[str, pd.DataFrame]]:
    """
    Carga un Excel con openpyxl. Si sheet_name=None carga todas las hojas
    y devuelve un dict {nombre_hoja: DataFrame}.
    """
    try:
        df = pd.read_excel(file_path, sheet_name=sheet_name, engine='openpyxl')
        if isinstance(df, dict):
            logger.debug(f"Excel '{Path(file_path).name}': {len(df)} hojas cargadas → {list(df.keys())}")
        else:
            logger.debug(f"Excel '{Path(file_path).name}': hoja {sheet_name!r} cargada.")
        return df
    except Exception as e:
        logger.error(f"Error cargando Excel '{Path(file_path).name}': {e}")


def load_json(file_path: str) -> pd.DataFrame:
    """
    Carga un JSON y lo convierte en DataFrame.
    """
    try:
        df = pd.read_json(file_path)
        logger.debug(f"JSON '{Path(file_path).name}' cargado correctamente.")
        return df
    except Exception as e:
        logger.error(f"Error cargando JSON '{Path(file_path).name}': {e}")