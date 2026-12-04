from collections.abc import Callable
from pathlib import Path
import re
from openpyxl import Workbook

from domain.models import MergeResult, MergeTask
from infrastructure.copiers.base import SheetCopier
from infrastructure.copiers.xls_copier import XlsSheetCopier
from infrastructure.copiers.xlsx_copier import XlsxSheetCopier


class MergeService:
    """Orquesta la consolidación de hojas desde múltiples archivos hacia un .xlsx."""

    INVALID_CHARS_PATTERN = re.compile(r"[\\:/\?\*\[\]]")
    MAX_SHEET_NAME_LEN = 31

    def __init__(self, copiers: list[SheetCopier] | None = None):
        self._copiers: list[SheetCopier] = copiers or [
            XlsSheetCopier(),
            XlsxSheetCopier(),
        ]

    def _get_copier(self, file_path: str | Path) -> SheetCopier | None:
        for copier in self._copiers:
            if copier.supports(file_path):
                return copier
        return None

    def _sanitize_name(self, name: str) -> str:
        cleaned = self.INVALID_CHARS_PATTERN.sub("_", name).strip()
        if not cleaned:
            cleaned = "Hoja"
        return cleaned[: self.MAX_SHEET_NAME_LEN]

    def _unique_name(self, base_name: str, used_names: set[str]) -> str:
        candidate = self._sanitize_name(base_name)
        if candidate not in used_names:
            return candidate

        counter = 1
        while True:
            suffix = f"_{counter}"
            prefix_len = max(1, self.MAX_SHEET_NAME_LEN - len(suffix))
            candidate = self._sanitize_name(f"{candidate[:prefix_len]}{suffix}")
            if candidate not in used_names:
                return candidate
            counter += 1

    def merge(
        self,
        tasks: list[MergeTask],
        output_path: str | Path,
        on_progress: Callable[[int, int, str], None] | None = None,
    ) -> MergeResult:
        out_path = Path(output_path)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")

        result = MergeResult(output_path=str(out_path))
        total = len(tasks)
        if total == 0:
            return result

        wb_out = Workbook()
        default_sheet = wb_out.active
        used_names: set[str] = set()

        for index, task in enumerate(tasks, start=1):
            label = f"{Path(task.source_path).name} [{task.source_sheet}]"
            if on_progress:
                on_progress(index, total, f"Procesando ({index}/{total}): {label}")

            copier = self._get_copier(task.source_path)
            if copier is None:
                result.skipped_sheets.append(label)
                result.errors.append(f"Sin estrategia compatible para: {label}")
                continue

            try:
                final_title = self._unique_name(task.target_sheet, used_names)
                used_names.add(final_title)
                target_ws = wb_out.create_sheet(title=final_title)
                copier.copy_sheet(task.source_path, task.source_sheet, target_ws)

                result.copied_count += 1
                result.copied_sheets.append(final_title)
            except Exception as exc:
                result.skipped_sheets.append(label)
                result.errors.append(f"Error en {label}: {exc}")

        if len(wb_out.sheetnames) > 1 and default_sheet.title in wb_out.sheetnames:
            wb_out.remove(default_sheet)

        wb_out.save(str(out_path))
        return result
