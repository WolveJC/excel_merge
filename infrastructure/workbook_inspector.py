from pathlib import Path
from openpyxl import load_workbook
import xlrd


class WorkbookInspector:
    """Inspecciona libros de Excel (.xls, .xlsx, .xlsm) para obtener sus hojas."""

    SUPPORTED_EXTENSIONS = {".xls", ".xlsx", ".xlsm"}

    def is_supported(self, file_path: str | Path) -> bool:
        return Path(file_path).suffix.lower() in self.SUPPORTED_EXTENSIONS

    def get_sheet_names(self, file_path: str | Path) -> list[str]:
        path = Path(file_path)
        ext = path.suffix.lower()

        if ext not in self.SUPPORTED_EXTENSIONS:
            raise ValueError(f"Formato de archivo no soportado: {path.name}")

        if ext == ".xls":
            wb_xls = xlrd.open_workbook(str(path), on_demand=True)
            try:
                return list(wb_xls.sheet_names())
            finally:
                wb_xls.release_resources()

        wb_xlsx = load_workbook(str(path), read_only=True)
        try:
            return list(wb_xlsx.sheetnames)
        finally:
            wb_xlsx.close()
