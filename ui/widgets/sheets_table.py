from collections.abc import Callable
import tkinter as tk
from tkinter import ttk


class SheetsTableWidget(ttk.Frame):
    """Tabla de hojas detectadas con selección por clic, edición inline y menú contextual."""

    def __init__(
        self,
        parent: tk.Misc,
        on_toggle_row: Callable[[int], None],
        on_rename_row: Callable[[int, str], None],
        on_select_file: Callable[[str, bool], None],
        on_remove_file: Callable[[str], None],
        padding: int | tuple[int, ...] = (10, 0, 10, 10),
    ):
        super().__init__(parent, padding=padding)
        self._on_toggle_row = on_toggle_row
        self._on_rename_row = on_rename_row
        self._on_select_file = on_select_file
        self._on_remove_file = on_remove_file
        self._row_file_paths: list[str] = []

        lbl_help = ttk.Label(
            self,
            text=(
                "Hojas detectadas (Doble clic en 'Nombre de Pestaña' para editar | "
                "Clic derecho para opciones de archivo):"
            ),
            font=("Arial", 9, "bold"),
        )
        lbl_help.pack(anchor=tk.W, pady=(0, 5))

        table_container = ttk.Frame(self)
        table_container.pack(fill=tk.BOTH, expand=True)

        scroll_y = ttk.Scrollbar(table_container, orient=tk.VERTICAL)
        scroll_x = ttk.Scrollbar(table_container, orient=tk.HORIZONTAL)

        self.tree = ttk.Treeview(
            table_container,
            columns=("procesar", "archivo_rel", "hoja_original", "hoja_nueva"),
            show="headings",
            yscrollcommand=scroll_y.set,
            xscrollcommand=scroll_x.set,
        )

        scroll_y.configure(command=self.tree.yview)
        scroll_x.configure(command=self.tree.xview)

        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        self.tree.heading("procesar", text="Copiar")
        self.tree.heading("archivo_rel", text="Archivo de Origen")
        self.tree.heading("hoja_original", text="Hoja Original")
        self.tree.heading("hoja_nueva", text="Nombre de Pestaña en Consolidado")

        self.tree.column("procesar", width=65, anchor=tk.CENTER)
        self.tree.column("archivo_rel", width=260)
        self.tree.column("hoja_original", width=180)
        self.tree.column("hoja_nueva", width=270)

        self._context_menu = tk.Menu(self, tearoff=0)
        self._active_editor: ttk.Entry | None = None

        self.tree.bind("<Button-1>", self._handle_click)
        self.tree.bind("<Double-1>", self._handle_double_click)
        self.tree.bind("<Button-3>", self._handle_context_menu)

    def render_rows(self, rows: list[tuple[bool, str, str, str, str]]) -> None:
        """
        Dibuja todas las filas en la tabla.
        Cada tupla contiene: (selected, file_name, original_sheet, target_sheet, file_path)
        """
        self._destroy_editor()
        for item_id in self.tree.get_children():
            self.tree.delete(item_id)

        self._row_file_paths = []
        for idx, (selected, file_name, orig_sheet, target_sheet, file_path) in enumerate(rows):
            mark = "☑" if selected else "☐"
            self.tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(mark, file_name, orig_sheet, target_sheet),
            )
            self._row_file_paths.append(file_path)

    def get_selected_indices(self) -> list[int]:
        indices: list[int] = []
        for item_id in self.tree.selection():
            try:
                indices.append(int(item_id))
            except ValueError:
                continue
        return indices

    def set_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.tree.configure(state=state)
        if not enabled:
            self._destroy_editor()

    def _destroy_editor(self) -> None:
        if self._active_editor is not None:
            self._active_editor.destroy()
            self._active_editor = None

    def _handle_click(self, event: tk.Event) -> None:
        if str(self.tree.cget("state")) == "disabled":
            return
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        if self.tree.identify_column(event.x) != "#1":
            return

        row_id = self.tree.identify_row(event.y)
        if row_id:
            try:
                self._on_toggle_row(int(row_id))
            except ValueError:
                pass

    def _handle_double_click(self, event: tk.Event) -> None:
        if str(self.tree.cget("state")) == "disabled":
            return
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        if self.tree.identify_column(event.x) != "#4":
            return

        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return

        bbox = self.tree.bbox(row_id, "#4")
        if not bbox:
            return

        self._destroy_editor()
        x, y, width, height = bbox
        current_values = self.tree.item(row_id, "values")
        current_name = current_values[3] if len(current_values) > 3 else ""

        entry = ttk.Entry(self.tree)
        entry.place(x=x, y=y, width=width, height=height)
        entry.insert(0, current_name)
        entry.select_range(0, tk.END)
        entry.focus_set()
        self._active_editor = entry

        def commit_edit(_event: tk.Event | None = None) -> None:
            if self._active_editor is None:
                return
            new_name = entry.get().strip()
            self._destroy_editor()
            if new_name:
                try:
                    self._on_rename_row(int(row_id), new_name)
                except ValueError:
                    pass

        def cancel_edit(_event: tk.Event | None = None) -> str:
            self._destroy_editor()
            return "break"

        entry.bind("<Return>", commit_edit)
        entry.bind("<FocusOut>", commit_edit)
        entry.bind("<Escape>", cancel_edit)

    def _handle_context_menu(self, event: tk.Event) -> None:
        if str(self.tree.cget("state")) == "disabled":
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return

        try:
            idx = int(row_id)
        except ValueError:
            return

        if not (0 <= idx < len(self._row_file_paths)):
            return

        file_path = self._row_file_paths[idx]
        values = self.tree.item(row_id, "values")
        file_name = values[1] if len(values) > 1 else file_path

        self.tree.selection_set(row_id)
        self._context_menu.delete(0, tk.END)
        self._context_menu.add_command(
            label=f"☑ Marcar todas las hojas de '{file_name}'",
            command=lambda p=file_path: self._on_select_file(p, True),
        )
        self._context_menu.add_command(
            label=f"☐ Desmarcar todas las hojas de '{file_name}'",
            command=lambda p=file_path: self._on_select_file(p, False),
        )
        self._context_menu.add_separator()
        self._context_menu.add_command(
            label=f"🗑️ Quitar '{file_name}' de la lista",
            command=lambda p=file_path: self._on_remove_file(p),
        )
        self._context_menu.post(event.x_root, event.y_root)
