from abc import ABC, abstractmethod
from pathlib import Path
from openpyxl.worksheet.worksheet import Worksheet


class SheetCopier(ABC):
    """Contrato base para estrategias de copia de hojas con formato a openpyxl."""

    @abstractmethod
    def supports(self, file_path: str | Path) -> bool:
        """Indica si esta estrategia puede procesar el archivo indicado."""

    @abstractmethod
    def copy_sheet(
        self,
        source_path: str | Path,
        source_sheet: str,
        target_ws: Worksheet,
    ) -> None:
        """Copia contenido, formato y estructura de una hoja hacia target_ws."""
