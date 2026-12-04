from copy import copy
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from infrastructure.copiers.base import SheetCopier


class XlsxSheetCopier(SheetCopier):
    """Estrategia de copia con preservación de formato para archivos .xlsx y .xlsm."""

    SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}

    def supports(self, file_path: str | Path) -> bool:
        return Path(file_path).suffix.lower() in self.SUPPORTED_EXTENSIONS

    def copy_sheet(
        self,
        source_path: str | Path,
        source_sheet: str,
        target_ws: Worksheet,
    ) -> None:
        path = Path(source_path)
        wb_src = load_workbook(str(path), data_only=True)
        try:
            if source_sheet not in wb_src.sheetnames:
                raise KeyError(f"La hoja '{source_sheet}' no existe en '{path.name}'.")

            ws_src = wb_src[source_sheet]

            # 1. Dimensiones de columnas y filas
            for col, col_dim in ws_src.column_dimensions.items():
                if col_dim.width is not None:
                    target_ws.column_dimensions[col].width = col_dim.width
                target_ws.column_dimensions[col].hidden = col_dim.hidden

            for row_idx, row_dim in ws_src.row_dimensions.items():
                if row_dim.height is not None:
                    target_ws.row_dimensions[row_idx].height = row_dim.height
                target_ws.row_dimensions[row_idx].hidden = row_dim.hidden

            # 2. Coordenadas dentro de rangos combinados
            merged_coords: set[tuple[int, int]] = set()
            for merge in ws_src.merged_cells.ranges:
                for r in range(merge.min_row, merge.max_row + 1):
                    for c in range(merge.min_col, merge.max_col + 1):
                        merged_coords.add((r, c))

            # 3. Celdas: valores y estilos
            for row in ws_src.iter_rows(max_row=ws_src.max_row, max_col=ws_src.max_column):
                if not row:
                    continue

                for cell in row:
                    has_border = False
                    if cell.border:
                        has_border = any([
                            getattr(cell.border.top, "style", None) is not None,
                            getattr(cell.border.bottom, "style", None) is not None,
                            getattr(cell.border.left, "style", None) is not None,
                            getattr(cell.border.right, "style", None) is not None,
                        ])

                    has_fill = bool(
                        cell.fill and getattr(cell.fill, "fill_type", None) is not None
                    )
                    has_num_fmt = cell.number_format != "General"
                    has_alignment = bool(
                        cell.alignment
                        and (
                            cell.alignment.horizontal is not None
                            or cell.alignment.vertical is not None
                            or cell.alignment.wrap_text
                        )
                    )
                    has_custom_font = bool(
                        cell.font
                        and (
                            cell.font.bold
                            or cell.font.italic
                            or cell.font.underline
                            or cell.font.size
                            or cell.font.name
                        )
                    )

                    in_merge = (cell.row, cell.column) in merged_coords

                    has_meaningful_style = cell.has_style and (
                        has_border
                        or has_fill
                        or has_num_fmt
                        or has_alignment
                        or has_custom_font
                        or in_merge
                    )

                    if cell.value is None and not has_meaningful_style:
                        continue

                    cell_dst = target_ws.cell(
                        row=cell.row, column=cell.column, value=cell.value
                    )

                    if cell.has_style:
                        if cell.font:
                            cell_dst.font = copy(cell.font)
                        if cell.border:
                            cell_dst.border = copy(cell.border)
                        if cell.fill:
                            cell_dst.fill = copy(cell.fill)
                        if cell.number_format:
                            cell_dst.number_format = copy(cell.number_format)
                        if cell.alignment:
                            cell_dst.alignment = copy(cell.alignment)

            # 4. Celdas combinadas
            for merge in ws_src.merged_cells.ranges:
                target_ws.merge_cells(str(merge))

            # 5. Configuración de página e impresión
            target_ws.page_margins = copy(ws_src.page_margins)
            target_ws.page_setup = copy(ws_src.page_setup)
            target_ws.sheet_properties.pageSetUpPr.fitToPage = (
                ws_src.sheet_properties.pageSetUpPr.fitToPage
            )
        finally:
            wb_src.close()
