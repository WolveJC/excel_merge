from pathlib import Path
import re

from domain.models import MergeTask, SheetItem
from infrastructure.workbook_inspector import WorkbookInspector


class SheetCatalog:
    """Gestiona los archivos cargados, las hojas detectadas y los nombres destino."""

    INVALID_CHARS_PATTERN = re.compile(r"[\\:/\?\*\[\]]")
    MAX_SHEET_NAME_LEN = 31

    def __init__(self, inspector: WorkbookInspector | None = None):
        self._inspector = inspector or WorkbookInspector()
        self._file_paths: list[str] = []
        self._items: list[SheetItem] = []

    @property
    def file_paths(self) -> list[str]:
        return list(self._file_paths)

    @property
    def items(self) -> list[SheetItem]:
        return list(self._items)

    def sanitize_sheet_name(self, name: str) -> str:
        cleaned = self.INVALID_CHARS_PATTERN.sub("_", name).strip()
        if not cleaned:
            cleaned = "Hoja"
        return cleaned[: self.MAX_SHEET_NAME_LEN]

    def _used_target_names(self) -> set[str]:
        return {item.target_sheet for item in self._items if item.target_sheet}

    def _make_unique_target_name(self, base_name: str, used_names: set[str]) -> str:
        candidate = self.sanitize_sheet_name(base_name)
        if candidate not in used_names:
            return candidate

        counter = 1
        while True:
            suffix = f"_{counter}"
            prefix_len = max(1, self.MAX_SHEET_NAME_LEN - len(suffix))
            candidate = self.sanitize_sheet_name(f"{candidate[:prefix_len]}{suffix}")
            if candidate not in used_names:
                return candidate
            counter += 1

    def add_files(self, file_paths: list[str | Path]) -> tuple[list[SheetItem], list[str], list[tuple[str, str]]]:
        """
        Añade archivos nuevos sin borrar los existentes.

        Retorna:
            added_items: nuevos SheetItem creados
            duplicate_files: rutas/nombres ya cargados previamente
            failed_files: lista de (nombre_archivo, mensaje_error)
        """
        existing_abs = {str(Path(p).resolve()) for p in self._file_paths}
        used_names = self._used_target_names()

        added_items: list[SheetItem] = []
        duplicate_files: list[str] = []
        failed_files: list[tuple[str, str]] = []

        for raw_path in file_paths:
            path = Path(raw_path)
            resolved = str(path.resolve())

            if resolved in existing_abs:
                duplicate_files.append(path.name)
                continue

            try:
                sheet_names = self._inspector.get_sheet_names(path)
            except Exception as exc:
                failed_files.append((path.name, str(exc)))
                continue

            existing_abs.add(resolved)
            self._file_paths.append(str(path))

            stem = path.stem
            total_sheets = len(sheet_names)

            for idx, sheet_name in enumerate(sheet_names, start=1):
                proposed = stem if total_sheets == 1 else f"{stem} - {idx}"
                unique_target = self._make_unique_target_name(proposed, used_names)
                used_names.add(unique_target)

                item = SheetItem(
                    file_path=str(path),
                    file_name=path.name,
                    original_sheet=sheet_name,
                    target_sheet=unique_target,
                    selected=True,
                )
                self._items.append(item)
                added_items.append(item)

        return added_items, duplicate_files, failed_files

    def remove_indices(self, indices: list[int]) -> None:
        """Elimina ítems por índice y sincroniza la lista de archivos activos."""
        index_set = set(indices)
        self._items = [item for idx, item in enumerate(self._items) if idx not in index_set]
        self._sync_file_paths()

    def remove_file(self, file_path: str | Path) -> None:
        """Elimina todas las hojas asociadas a un archivo específico."""
        target_resolved = str(Path(file_path).resolve())
        self._items = [
            item for item in self._items if str(Path(item.file_path).resolve()) != target_resolved
        ]
        self._sync_file_paths()

    def clear(self) -> None:
        self._file_paths.clear()
        self._items.clear()

    def set_all_selected(self, selected: bool) -> None:
        for item in self._items:
            item.selected = selected

    def set_file_selected(self, file_path: str | Path, selected: bool) -> None:
        target_resolved = str(Path(file_path).resolve())
        for item in self._items:
            if str(Path(item.file_path).resolve()) == target_resolved:
                item.selected = selected

    def toggle_selected(self, index: int) -> bool | None:
        if 0 <= index < len(self._items):
            self._items[index].selected = not self._items[index].selected
            return self._items[index].selected
        return None

    def rename_target_sheet(self, index: int, new_name: str) -> str | None:
        if not (0 <= index < len(self._items)):
            return None
        cleaned = self.sanitize_sheet_name(new_name)
        if not cleaned:
            return None
        self._items[index].target_sheet = cleaned
        return cleaned

    def build_tasks(self) -> list[MergeTask]:
        return [
            MergeTask(
                source_path=item.file_path,
                source_sheet=item.original_sheet,
                target_sheet=item.target_sheet,
            )
            for item in self._items
            if item.selected
        ]

    def _sync_file_paths(self) -> None:
        remaining = {str(Path(item.file_path).resolve()) for item in self._items}
        self._file_paths = [
            p for p in self._file_paths if str(Path(p).resolve()) in remaining
        ]
