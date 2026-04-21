import pandas as pd
from pathlib import Path
import chardet
from typing import Union, Dict

def load_file(file_path: str) -> pd.DataFrame:
    extension = Path(file_path).suffix
    match extension:
        case ".csv":
            df = load_csv()
            return
        case ".xlsx" | ".xls" | ".xlsm" | ".xlsb" | ".odf" | ".ods" | ".odt":
            df = load_excel
            return
    


def load_csv(file_path: str) -> pd.DataFrame:
    """
    Load a CSV file into a pandas DataFrame.

    Parameters:
    file_path (str): The path to the CSV file.

    Returns:
    pd.DataFrame: A DataFrame containing the data from the CSV file.
    """
    try:
        with open(file_path, 'rb') as f:
            raw_data = f.read(10000)
        result = chardet.detect(raw_data)
        detected_encoding = result['encoding'] or 'utf-8' #utf-8 por si falla el detector
        df = pd.read_csv(file_path, encoding_errors = detected_encoding)
        return df
    except Exception as e:
        print(f"Error loading CSV file: {e}")
        return pd.DataFrame()
    

def load_excel(file_path: str, sheet_name: Union[str, int, None] = 0) -> Union[pd.DataFrame, Dict[str, pd.DataFrame]]:
    """
    Load an Excel file into a pandas DataFrame using openpyxl.

    Parameters:
    file_path (str): The path to the Excel file.
    sheet_name (str, int, or None, optional): The name or zero-indexed position of the sheet to load. 
                                              Defaults to 0 (the first sheet). 
                                              If None is passed, it loads all sheets as a dictionary.

    Returns:
    pd.DataFrame or dict: A DataFrame containing the data from the Excel file (or a dict of DataFrames if sheet_name=None).
    """
    try:
        # Se añade el motor openpyxl y el parámetro opcional sheet_name
        df = pd.read_excel(file_path, sheet_name=sheet_name, engine='openpyxl')
        return df
    except Exception as e:
        print(f"Error loading Excel file: {e}")
        return pd.DataFrame()