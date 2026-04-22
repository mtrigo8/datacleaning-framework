import pandas as pd
from pathlib import Path
from datetime import datetime
from typing import Union, Dict, List, Optional
import time
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from core.utils import setup_logger, ensure_dir

logger = setup_logger(__name__)


class CleaningReport:
    """
    Acumula métricas durante el pipeline de limpieza y genera
    el archivo de datos limpio más un informe de calidad para el cliente.
    """

    def __init__(self, original_df: Union[pd.DataFrame, Dict[str, pd.DataFrame]]):
        self._start_time = time.time()
        self._steps: List[dict] = []
        self._original_df = original_df
        self._original_rows = self._count_rows(original_df)
        self._original_cols = self._count_cols(original_df)
        logger.debug(
            f"CleaningReport iniciado — {self._original_rows} filas, "
            f"{self._original_cols} columnas."
        )

    # ------------------------------------------------------------------
    # Métodos internos de conteo
    # ------------------------------------------------------------------

    def _count_rows(self, df: Union[pd.DataFrame, Dict[str, pd.DataFrame]]) -> int:
        if isinstance(df, dict):
            return sum(sheet.shape[0] for sheet in df.values())
        return df.shape[0]

    def _count_cols(self, df: Union[pd.DataFrame, Dict[str, pd.DataFrame]]) -> int:
        if isinstance(df, dict):
            return next(iter(df.values())).shape[1]
        return df.shape[1]

    # ------------------------------------------------------------------
    # API pública
    # ------------------------------------------------------------------

    def log_step(self, step_name: str, before: int, after: int, details: str = "") -> None:
        """
        Registra lo que hizo un módulo de limpieza.
        Llámalo al final de cada módulo de capa 2.
        """
        self._steps.append({
            "paso":     step_name,
            "antes":    before,
            "después":  after,
            "cambio":   before - after,
            "detalles": details,
        })
        logger.debug(f"Paso registrado — '{step_name}': {before} → {after} (cambio: -{before - after})")

    def print_summary(self) -> None:
        """
        Imprime por consola un resumen del pipeline hasta el momento.
        """
        elapsed = round(time.time() - self._start_time, 2)
        separator = "─" * 52

        print(f"\n{separator}")
        print(f"  INFORME DE LIMPIEZA")
        print(separator)
        print(f"  Filas originales   : {self._original_rows}")
        print(f"  Columnas           : {self._original_cols}")
        print(f"  Tiempo transcurrido: {elapsed}s")
        print(separator)

        if not self._steps:
            print("  No se han registrado pasos todavía.")
        else:
            for i, step in enumerate(self._steps, 1):
                print(f"  {i}. {step['paso']}")
                print(f"     Antes: {step['antes']}  →  Después: {step['después']}  "
                      f"(cambio: -{step['cambio']})")
                if step["detalles"]:
                    print(f"     Detalles: {step['detalles']}")

        print(separator + "\n")

    # ------------------------------------------------------------------
    # Guardar datos limpios
    # ------------------------------------------------------------------

    def save_clean_data(
        self,
        df: Union[pd.DataFrame, Dict[str, pd.DataFrame]],
        output_path: str
    ) -> None:
        """
        Guarda el DataFrame limpio como Excel con formato profesional.
        """
        try:
            ensure_dir(Path(output_path).parent)

            if isinstance(df, dict):
                with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                    for sheet_name, sheet_df in df.items():
                        sheet_df.to_excel(writer, sheet_name=str(sheet_name), index=False)
            else:
                with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                    df.to_excel(writer, sheet_name="datos_limpios", index=False)

            wb = openpyxl.load_workbook(output_path)
            for ws in wb.worksheets:
                self._apply_format(ws)
            wb.save(output_path)

            logger.info(f"Datos limpios guardados en: '{output_path}'")

        except Exception as e:
            logger.error(f"Error guardando datos limpios en '{output_path}': {e}")

    def _apply_format(self, ws) -> None:
        """
        Aplica cabecera con fondo oscuro, filas alternas y autoajuste de columnas.
        """
        HEADER_FILL   = PatternFill("solid", fgColor="2C3E50")
        HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
        ROW_FILL_ODD  = PatternFill("solid", fgColor="F2F2F2")
        ROW_FILL_EVEN = PatternFill("solid", fgColor="FFFFFF")
        CENTER        = Alignment(horizontal="center", vertical="center")

        for cell in ws[1]:
            cell.font      = HEADER_FONT
            cell.fill      = HEADER_FILL
            cell.alignment = CENTER

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill = ROW_FILL_ODD if row_idx % 2 != 0 else ROW_FILL_EVEN
            for cell in row:
                cell.fill = fill

        for col_idx, col_cells in enumerate(ws.columns, start=1):
            max_length = max(
                (len(str(cell.value)) for cell in col_cells if cell.value is not None),
                default=10
            )
            adjusted_width = max(10, min(max_length + 4, 50))
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width

    # ------------------------------------------------------------------
    # Generar informe de calidad
    # ------------------------------------------------------------------

    def generate_report(
        self,
        clean_df: Union[pd.DataFrame, Dict[str, pd.DataFrame]],
        output_path: str,
        client_name: Optional[str] = None
    ) -> None:
        """
        Genera un Excel de informe con dos pestañas:
          - 'resumen'       : métricas globales del pipeline.
          - 'detalle_pasos' : tabla con cada paso registrado.
        """
        try:
            ensure_dir(Path(output_path).parent)

            elapsed       = round(time.time() - self._start_time, 2)
            final_rows    = self._count_rows(clean_df)
            total_removed = self._original_rows - final_rows
            generated_at  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            wb = openpyxl.Workbook()

            # ── Pestaña 1: Resumen ──────────────────────────────────────
            ws_summary = wb.active
            ws_summary.title = "resumen"

            title_font   = Font(bold=True, size=13, color="FFFFFF")
            title_fill   = PatternFill("solid", fgColor="2C3E50")
            label_font   = Font(bold=True, size=11)
            value_fill   = PatternFill("solid", fgColor="EBF5FB")
            section_font = Font(bold=True, size=11, color="FFFFFF")
            section_fill = PatternFill("solid", fgColor="1A5276")

            title_text = f"Informe de limpieza — {client_name}" if client_name else "Informe de limpieza"
            ws_summary["A1"] = title_text
            ws_summary["A1"].font      = title_font
            ws_summary["A1"].fill      = title_fill
            ws_summary["A1"].alignment = Alignment(horizontal="center")
            ws_summary.merge_cells("A1:B1")

            ws_summary["A2"] = "Generado el"
            ws_summary["B2"] = generated_at
            ws_summary["A2"].font = label_font

            ws_summary["A3"] = "Métricas del dataset"
            ws_summary["A3"].font = section_font
            ws_summary["A3"].fill = section_fill
            ws_summary.merge_cells("A3:B3")

            metrics = [
                ("Filas originales",         self._original_rows),
                ("Filas finales",            final_rows),
                ("Filas eliminadas (total)", total_removed),
                ("Columnas",                 self._original_cols),
                ("Pasos de limpieza",        len(self._steps)),
                ("Tiempo de ejecución (s)",  elapsed),
            ]

            for i, (label, value) in enumerate(metrics, start=4):
                ws_summary[f"A{i}"] = label
                ws_summary[f"B{i}"] = value
                ws_summary[f"A{i}"].font = label_font
                ws_summary[f"B{i}"].fill = value_fill

            ws_summary.column_dimensions["A"].width = 30
            ws_summary.column_dimensions["B"].width = 22

            # ── Pestaña 2: Detalle de pasos ────────────────────────────
            ws_detail = wb.create_sheet("detalle_pasos")

            headers = ["Paso", "Filas antes", "Filas después", "Filas cambiadas", "Detalles"]
            for col_idx, header in enumerate(headers, start=1):
                cell = ws_detail.cell(row=1, column=col_idx, value=header)
                cell.font      = Font(bold=True, color="FFFFFF", size=11)
                cell.fill      = PatternFill("solid", fgColor="2C3E50")
                cell.alignment = Alignment(horizontal="center")

            ODD  = PatternFill("solid", fgColor="F2F2F2")
            EVEN = PatternFill("solid", fgColor="FFFFFF")

            for row_idx, step in enumerate(self._steps, start=2):
                row_data = [
                    step["paso"],
                    step["antes"],
                    step["después"],
                    step["cambio"],
                    step["detalles"],
                ]
                fill = ODD if row_idx % 2 != 0 else EVEN
                for col_idx, value in enumerate(row_data, start=1):
                    cell = ws_detail.cell(row=row_idx, column=col_idx, value=value)
                    cell.fill = fill

            detail_col_widths = [35, 14, 16, 18, 45]
            for col_idx, width in enumerate(detail_col_widths, start=1):
                ws_detail.column_dimensions[get_column_letter(col_idx)].width = width

            wb.save(output_path)
            logger.info(f"Informe de calidad guardado en: '{output_path}'")

        except Exception as e:
            logger.error(f"Error generando el informe en '{output_path}': {e}")