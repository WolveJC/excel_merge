import tkinter as tk
from tkinter import ttk

from ui.widgets.sheets_table import SheetsTableWidget
from ui.widgets.toolbar import ToolbarWidget


class MainWindow:
    """Ventana principal de la aplicación (Vista pasiva)."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Consolidador de Hojas de Excel (Con Preservación de Formato)")
        self.root.geometry("860x600")
        self.root.minsize(720, 500)

        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.presenter = None
        self.toolbar: ToolbarWidget
        self.table: SheetsTableWidget
        self.lbl_status: ttk.Label
        self.progress: ttk.Progressbar
        self.btn_merge: ttk.Button

    def bind_presenter(self, presenter) -> None:
        """Conecta los eventos visuales con el presenter y construye los widgets."""
        self.presenter = presenter
        self._build_ui()

    def _build_ui(self) -> None:
        assert self.presenter is not None

        # 1. Barra superior
        self.toolbar = ToolbarWidget(
            parent=self.root,
            on_add_files=self.presenter.on_add_files,
            on_remove_selected=self.presenter.on_remove_selected,
            on_clear_all=self.presenter.on_clear_all,
            on_select_all=self.presenter.on_select_all,
            on_deselect_all=self.presenter.on_deselect_all,
        )
        self.toolbar.pack(fill=tk.X)

        # 2. Tabla central de hojas
        self.table = SheetsTableWidget(
            parent=self.root,
            on_toggle_row=self.presenter.on_toggle_row,
            on_rename_row=self.presenter.on_rename_row,
            on_select_file=self.presenter.on_select_file,
            on_remove_file=self.presenter.on_remove_file,
        )
        self.table.pack(fill=tk.BOTH, expand=True)

        # 3. Barra de estado, progreso y botón de ejecución
        frame_status = ttk.Frame(self.root, padding=10)
        frame_status.pack(fill=tk.X)

        self.lbl_status = ttk.Label(
            frame_status,
            text="Esperando selección de archivos...",
            font=("Arial", 9, "italic"),
        )
        self.lbl_status.pack(anchor=tk.W, pady=(0, 5))

        self.progress = ttk.Progressbar(frame_status, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 10))

        self.btn_merge = ttk.Button(
            frame_status,
            text="⚡ Crear Archivo Consolidado",
            command=self.presenter.on_start_merge,
            state=tk.DISABLED,
        )
        self.btn_merge.pack(fill=tk.X, ipady=5)

    def set_status(self, message: str) -> None:
        self.lbl_status.configure(text=message)

    def set_can_merge(self, can_merge: bool) -> None:
        self.btn_merge.configure(state=tk.NORMAL if can_merge else tk.DISABLED)

    def set_busy(self, busy: bool) -> None:
        self.toolbar.set_enabled(not busy)
        self.table.set_enabled(not busy)
        if busy:
            self.btn_merge.configure(state=tk.DISABLED)
            self.progress.start(10)
        else:
            self.progress.stop()
