from pathlib import Path
import threading
from tkinter import filedialog, messagebox

from application.merge_service import MergeService
from application.sheet_catalog import SheetCatalog
from domain.models import MergeResult


class MergerPresenter:
    """Coordina eventos de la UI con SheetCatalog y MergeService."""

    def __init__(
        self,
        view,
        catalog: SheetCatalog,
        merge_service: MergeService,
    ):
        self.view = view
        self.catalog = catalog
        self.merge_service = merge_service
        self._is_running = False

    def initialize(self) -> None:
        self._refresh_view()

    def on_add_files(self) -> None:
        if self._is_running:
            return

        selected_paths = filedialog.askopenfilenames(
            parent=self.view.root,
            title="Añadir Archivos de Excel",
            filetypes=[
                ("Todos los de Excel", "*.xlsx *.xlsm *.xls"),
                ("Archivos Modernos", "*.xlsx *.xlsm"),
                ("Archivos Antiguos", "*.xls"),
            ],
        )
        if not selected_paths:
            return

        added_items, duplicate_files, failed_files = self.catalog.add_files(selected_paths)

        for file_name, error_msg in failed_files:
            messagebox.showerror(
                "Error al leer archivo",
                f"No se pudo abrir '{file_name}':\n{error_msg}",
                parent=self.view.root,
            )

        if not added_items and duplicate_files and not failed_files:
            messagebox.showinfo(
                "Sin cambios",
                "Los archivos seleccionados ya estaban cargados en la lista.",
                parent=self.view.root,
            )

        self._refresh_view()

    def on_remove_selected(self) -> None:
        if self._is_running:
            return

        indices = self.view.table.get_selected_indices()
        if not indices:
            messagebox.showinfo(
                "Atención",
                "Selecciona al menos una fila en la tabla para quitarla.",
                parent=self.view.root,
            )
            return

        self.catalog.remove_indices(indices)
        self._refresh_view()

    def on_remove_file(self, file_path: str) -> None:
        if self._is_running:
            return

        self.catalog.remove_file(file_path)
        self._refresh_view()

    def on_clear_all(self) -> None:
        if self._is_running:
            return

        self.catalog.clear()
        self._refresh_view()

    def on_select_all(self) -> None:
        if self._is_running:
            return

        self.catalog.set_all_selected(True)
        self._refresh_view()

    def on_deselect_all(self) -> None:
        if self._is_running:
            return

        self.catalog.set_all_selected(False)
        self._refresh_view()

    def on_select_file(self, file_path: str, selected: bool) -> None:
        if self._is_running:
            return

        self.catalog.set_file_selected(file_path, selected)
        self._refresh_view()

    def on_toggle_row(self, index: int) -> None:
        if self._is_running:
            return

        if self.catalog.toggle_selected(index) is not None:
            self._refresh_view()

    def on_rename_row(self, index: int, new_name: str) -> None:
        if self._is_running:
            return

        if self.catalog.rename_target_sheet(index, new_name) is not None:
            self._refresh_view()

    def on_start_merge(self) -> None:
        if self._is_running:
            return

        tasks = self.catalog.build_tasks()
        if not tasks:
            messagebox.showwarning(
                "Atención",
                "No has seleccionado ninguna hoja para consolidar.",
                parent=self.view.root,
            )
            return

        output_file = filedialog.asksaveasfilename(
            parent=self.view.root,
            title="Guardar Consolidado Como",
            defaultextension=".xlsx",
            filetypes=[("Libro de Excel Moderno", "*.xlsx")],
        )
        if not output_file:
            return

        self._is_running = True
        self.view.set_busy(True)
        self.view.set_status("Procesando y preservando formato de hojas seleccionadas...")

        worker = threading.Thread(
            target=self._run_merge_worker,
            args=(tasks, output_file),
            daemon=True,
        )
        worker.start()

    def _run_merge_worker(self, tasks, output_file: str) -> None:
        def report_progress(_current: int, _total: int, message: str) -> None:
            self.view.root.after(0, self.view.set_status, message)

        try:
            result = self.merge_service.merge(
                tasks=tasks,
                output_path=output_file,
                on_progress=report_progress,
            )
            self.view.root.after(0, self._finish_merge_success, result)
        except Exception as exc:
            self.view.root.after(0, self._finish_merge_fatal_error, str(exc))

    def _finish_merge_success(self, result: MergeResult) -> None:
        self._is_running = False
        self.view.set_busy(False)

        if result.errors:
            self.view.set_status(
                f"Consolidado con {result.copied_count} hoja(s) y {len(result.errors)} advertencia(s)/error(es)."
            )
            details = "\n".join(result.errors[:10])
            messagebox.showwarning(
                "Completado con incidencias",
                f"Se guardó el archivo en:\n{result.output_path}\n\n"
                f"Hojas copiadas: {result.copied_count}\n"
                f"Incidencias:\n{details}",
                parent=self.view.root,
            )
        else:
            self.view.set_status("¡Consolidación completada con éxito!")
            messagebox.showinfo(
                "¡Éxito!",
                f"El archivo consolidado ha sido guardado exitosamente en:\n{result.output_path}",
                parent=self.view.root,
            )

    def _finish_merge_fatal_error(self, error_message: str) -> None:
        self._is_running = False
        self.view.set_busy(False)
        self.view.set_status("Ocurrió un error durante el proceso.")
        messagebox.showerror(
            "Error",
            f"Ocurrió un error al consolidar:\n{error_message}",
            parent=self.view.root,
        )

    def _refresh_view(self) -> None:
        rows = [
            (
                item.selected,
                item.file_name,
                item.original_sheet,
                item.target_sheet,
                item.file_path,
            )
            for item in self.catalog.items
        ]
        self.view.table.render_rows(rows)

        total_sheets = len(rows)
        selected_sheets = sum(1 for item in self.catalog.items if item.selected)
        total_files = len(self.catalog.file_paths)

        if total_sheets == 0:
            self.view.set_status("Esperando selección de archivos...")
            self.view.set_can_merge(False)
        else:
            self.view.set_status(
                f"Se detectaron {total_sheets} hoja(s) ({selected_sheets} marcadas) "
                f"en {total_files} archivo(s). Listos para procesar."
            )
            self.view.set_can_merge(selected_sheets > 0)

    @staticmethod
    def resolve_path(path_str: str) -> str:
        return str(Path(path_str))
