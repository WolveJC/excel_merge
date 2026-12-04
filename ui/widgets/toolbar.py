from collections.abc import Callable
import tkinter as tk
from tkinter import ttk


class ToolbarWidget(ttk.Frame):
    """Barra superior con acciones generales sobre archivos y selección."""

    def __init__(
        self,
        parent: tk.Misc,
        on_add_files: Callable[[], None],
        on_remove_selected: Callable[[], None],
        on_clear_all: Callable[[], None],
        on_select_all: Callable[[], None],
        on_deselect_all: Callable[[], None],
        padding: int | tuple[int, ...] = 10,
    ):
        super().__init__(parent, padding=padding)

        self.btn_add = ttk.Button(
            self,
            text="📁 Añadir Archivos Excel",
            command=on_add_files,
        )
        self.btn_add.pack(side=tk.LEFT, padx=5)

        self.btn_remove = ttk.Button(
            self,
            text="➖ Quitar Seleccionado",
            command=on_remove_selected,
        )
        self.btn_remove.pack(side=tk.LEFT, padx=5)

        self.btn_clear = ttk.Button(
            self,
            text="🗑️ Limpiar Todo",
            command=on_clear_all,
        )
        self.btn_clear.pack(side=tk.LEFT, padx=5)

        self.btn_select_all = ttk.Button(
            self,
            text="☑ Marcar Todo",
            command=on_select_all,
        )
        self.btn_select_all.pack(side=tk.LEFT, padx=5)

        self.btn_deselect_all = ttk.Button(
            self,
            text="☐ Desmarcar Todo",
            command=on_deselect_all,
        )
        self.btn_deselect_all.pack(side=tk.LEFT, padx=5)

    def set_enabled(self, enabled: bool) -> None:
        state = tk.NORMAL if enabled else tk.DISABLED
        for btn in (
            self.btn_add,
            self.btn_remove,
            self.btn_clear,
            self.btn_select_all,
            self.btn_deselect_all,
        ):
            btn.configure(state=state)
