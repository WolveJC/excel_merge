from copy import copy
from pathlib import Path
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
import xlrd

from infrastructure.copiers.base import SheetCopier
from infrastructure.xls_style_mapper import XlsStyleMapper


class XlsSheetCopier(SheetCopier):
    """Estrategia de copia con preservación de formato para archivos .xls."""

    def supports(self, file_path: str | Path) -> bool:
        return Path(file_path).suffix.lower() == ".xls"

    def copy_sheet(
        self,
        source_path: str | Path,
        source_sheet: str,
        target_ws: Worksheet,
    ) -> None:
        path = Path(source_path)
        wb_xls = xlrd.open_workbook(str(path), formatting_info=True)
        try:
            if source_sheet not in wb_xls.sheet_names():
                raise KeyError(f"La hoja '{source_sheet}' no existe en '{path.name}'.")

            ws_xls = wb_xls.sheet_by_name(source_sheet)
            style_mapper = XlsStyleMapper(wb_xls)

            # 1. Anchos de columna (1/256 de carácter)
            for col_idx, col_info in ws_xls.colinfo_map.items():
                if col_info and col_info.width is not None:
                    col_letter = get_column_letter(col_idx + 1)
                    target_ws.column_dimensions[col_letter].width = max(col_info.width / 256.0, 2.0)
                    if getattr(col_info, "hidden", 0):
                        target_ws.column_dimensions[col_letter].hidden = True

            # 2. Altos de fila (twips -> 1 punto = 20 twips)
            for row_idx, row_info in ws_xls.rowinfo_map.items():
                if row_info and getattr(row_info, "height", None):
                    target_ws.row_dimensions[row_idx + 1].height = row_info.height / 20.0
                    if getattr(row_info, "hidden", 0):
                        target_ws.row_dimensions[row_idx + 1].hidden = True

            # 3. Celdas: valores, tipos y estilos
            for r in range(ws_xls.nrows):
                for c in range(ws_xls.ncols):
                    ctype = ws_xls.cell_type(r, c)
                    val = ws_xls.cell_value(r, c)
                    xf_idx = ws_xls.cell_xf_index(r, c)

                    if ctype == xlrd.XL_CELL_DATE:
                        try:
                            val = xlrd.xldate_as_datetime(val, wb_xls.datemode)
                        except Exception:
                            pass
                    elif ctype == xlrd.XL_CELL_BOOLEAN:
                        val = bool(val)
                    elif ctype == xlrd.XL_CELL_EMPTY:
                        val = None

                    font, fill, border, alignment, num_fmt_str = style_mapper.get_openpyxl_style(xf_idx)

                    has_border = any([
                        border.top.style,
                        border.bottom.style,
                        border.left.style,
                        border.right.style,
                    ])
                    if val is None and fill is None and not has_border:
                        continue

                    cell_dst = target_ws.cell(row=r + 1, column=c + 1, value=val)
                    cell_dst.font = copy(font)
                    if fill is not None:
                        cell_dst.fill = copy(fill)
                    if has_border:
                        cell_dst.border = copy(border)
                    cell_dst.alignment = copy(alignment)

                    if ctype == xlrd.XL_CELL_DATE and num_fmt_str == "General":
                        cell_dst.number_format = "DD/MM/YYYY"
                    elif num_fmt_str:
                        cell_dst.number_format = num_fmt_str

            # 4. Celdas combinadas (rlo, rhi, clo, chi son 0-based y exclusivos al final)
            for rlo, rhi, clo, chi in ws_xls.merged_cells:
                target_ws.merge_cells(
                    start_row=rlo + 1,
                    start_column=clo + 1,
                    end_row=rhi,
                    end_column=chi,
                )

            # 5. Ajuste básico de impresión
            target_ws.page_setup.fitToWidth = 1
            target_ws.page_setup.fitToHeight = 0
            target_ws.sheet_properties.pageSetUpPr.fitToPage = True
        finally:
            wb_xls.release_resources()
