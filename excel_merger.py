import os
import re
from copy import copy
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import xlrd


# Mapeo de estilos de borde de xlrd (0..13) a openpyxl
XLRD_BORDER_MAP = {
    0: None,
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "mediumDashDot",
    11: "dashDotDot",
    12: "mediumDashDotDot",
    13: "slantDashDot",
}

# Mapeo de alineación horizontal de xlrd a openpyxl
XLRD_HORZ_MAP = {
    0: "general",
    1: "left",
    2: "center",
    3: "right",
    4: "fill",
    5: "justify",
    6: "centerContinuous",
    7: "distributed",
}

# Mapeo de alineación vertical de xlrd a openpyxl
XLRD_VERT_MAP = {
    0: "top",
    1: "center",
    2: "bottom",
    3: "justify",
    4: "distributed",
}


class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Consolidador de Hojas de Excel (Con Preservación de Formato)")
        self.root.geometry("860x600")
        self.root.minsize(720, 500)

        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.archivos = []
        self.crear_interfaz()

    def crear_interfaz(self):
        # Panel Superior: Botones de control general
        frame_top = ttk.Frame(self.root, padding=10)
        frame_top.pack(fill=tk.X)

        btn_agregar = ttk.Button(
            frame_top,
            text="📁 Añadir Archivos Excel",
            command=self.seleccionar_archivos
        )
        btn_agregar.pack(side=tk.LEFT, padx=5)

        btn_quitar = ttk.Button(
            frame_top,
            text="➖ Quitar Seleccionado",
            command=self.quitar_seleccionado
        )
        btn_quitar.pack(side=tk.LEFT, padx=5)

        btn_limpiar = ttk.Button(
            frame_top,
            text="🗑️ Limpiar Todo",
            command=self.limpiar_lista
        )
        btn_limpiar.pack(side=tk.LEFT, padx=5)

        btn_marcar = ttk.Button(
            frame_top,
            text="☑ Marcar Todo",
            command=lambda: self.alternar_seleccion_global(True)
        )
        btn_marcar.pack(side=tk.LEFT, padx=5)

        btn_desmarcar = ttk.Button(
            frame_top,
            text="☐ Desmarcar Todo",
            command=lambda: self.alternar_seleccion_global(False)
        )
        btn_desmarcar.pack(side=tk.LEFT, padx=5)

        # Tabla de Vista Previa
        frame_mid = ttk.Frame(self.root, padding=(10, 0, 10, 10))
        frame_mid.pack(fill=tk.BOTH, expand=True)

        lbl_tabla = ttk.Label(
            frame_mid,
            text="Hojas detectadas (Doble clic en 'Nombre de Pestaña' para editar | Clic derecho para opciones de archivo):",
            font=("Arial", 9, "bold")
        )
        lbl_tabla.pack(anchor=tk.W, pady=(0, 5))

        scroll_y = ttk.Scrollbar(frame_mid, orient=tk.VERTICAL)
        scroll_x = ttk.Scrollbar(frame_mid, orient=tk.HORIZONTAL)

        self.tabla = ttk.Treeview(
            frame_mid,
            columns=("procesar", "archivo_rel", "hoja_original", "hoja_nueva"),
            show="headings",
            yscrollcommand=scroll_y.set,
            xscrollcommand=scroll_x.set
        )

        scroll_y.config(command=self.tabla.yview)
        scroll_x.config(command=self.tabla.xview)

        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tabla.pack(fill=tk.BOTH, expand=True)

        self.tabla.heading("procesar", text="Copiar")
        self.tabla.heading("archivo_rel", text="Archivo de Origen")
        self.tabla.heading("hoja_original", text="Hoja Original")
        self.tabla.heading("hoja_nueva", text="Nombre de Pestaña en Consolidado")

        self.tabla.column("procesar", width=60, anchor=tk.CENTER)
        self.tabla.column("archivo_rel", width=260)
        self.tabla.column("hoja_original", width=180)
        self.tabla.column("hoja_nueva", width=270)

        # Eventos para interacción
        self.tabla.bind("<Double-1>", self.al_hacer_doble_clic)
        self.tabla.bind("<Button-1>", self.al_hacer_clic)
        self.tabla.bind("<Button-3>", self.mostrar_menu_contextual)

        self.menu_contextual = tk.Menu(self.root, tearoff=0)

        # Estado y Barra de Progreso
        frame_status = ttk.Frame(self.root, padding=10)
        frame_status.pack(fill=tk.X)

        self.lbl_status = ttk.Label(
            frame_status,
            text="Esperando selección de archivos...",
            font=("Arial", 9, "italic")
        )
        self.lbl_status.pack(anchor=tk.W, pady=(0, 5))

        self.progress = ttk.Progressbar(frame_status, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 10))

        # Botón Ejecutar
        self.btn_procesar = ttk.Button(
            frame_status,
            text="⚡ Crear Archivo Consolidado",
            command=self.iniciar_procesamiento,
            state=tk.DISABLED
        )
        self.btn_procesar.pack(fill=tk.X, ipady=5)

    def seleccionar_archivos(self):
        archivos_sel = filedialog.askopenfilenames(
            title="Añadir Archivos de Excel",
            filetypes=[
                ("Todos los de Excel", "*.xlsx *.xlsm *.xls"),
                ("Archivos Modernos", "*.xlsx *.xlsm"),
                ("Archivos Antiguos", "*.xls")
            ]
        )
        if not archivos_sel:
            return

        rutas_existentes = {os.path.abspath(r) for r in self.archivos}
        nuevos_archivos = []

        for ruta in archivos_sel:
            ruta_abs = os.path.abspath(ruta)
            if ruta_abs not in rutas_existentes:
                rutas_existentes.add(ruta_abs)
                self.archivos.append(ruta)
                nuevos_archivos.append(ruta)

        if nuevos_archivos:
            self.cargar_hojas(nuevos_archivos)
        else:
            messagebox.showinfo(
                "Sin cambios",
                "Los archivos seleccionados ya estaban cargados en la lista."
            )

    def quitar_seleccionado(self):
        seleccionados = self.tabla.selection()
        if not seleccionados:
            messagebox.showinfo("Atención", "Selecciona al menos una fila en la tabla para quitarla.")
            return

        for item in seleccionados:
            self.tabla.delete(item)

        # Sincronizar self.archivos con las rutas que aún queden en la tabla
        rutas_en_tabla = {
            os.path.abspath(self.tabla.item(item, "tags")[0])
            for item in self.tabla.get_children()
        }
        self.archivos = [r for r in self.archivos if os.path.abspath(r) in rutas_en_tabla]

        total = len(self.tabla.get_children())
        if total == 0:
            self.btn_procesar.config(state=tk.DISABLED)
            self.lbl_status.config(text="Esperando selección de archivos...")
        else:
            self.lbl_status.config(text=f"Quedan {total} hoja(s) en la lista.")

    def quitar_archivo_completo(self, ruta_archivo):
        ruta_obj = os.path.abspath(ruta_archivo)
        for item in list(self.tabla.get_children()):
            ruta_item = os.path.abspath(self.tabla.item(item, "tags")[0])
            if ruta_item == ruta_obj:
                self.tabla.delete(item)

        self.archivos = [r for r in self.archivos if os.path.abspath(r) != ruta_obj]
        total = len(self.tabla.get_children())
        if total == 0:
            self.btn_procesar.config(state=tk.DISABLED)
            self.lbl_status.config(text="Esperando selección de archivos...")
        else:
            self.lbl_status.config(text=f"Quedan {total} hoja(s) en la lista.")

    def limpiar_lista(self):
        self.archivos.clear()
        for i in self.tabla.get_children():
            self.tabla.delete(i)
        self.btn_procesar.config(state=tk.DISABLED)
        self.lbl_status.config(text="Esperando selección de archivos...")

    def alternar_seleccion_global(self, estado):
        simbolo = "☑" if estado else "☐"
        for item in self.tabla.get_children():
            vals = list(self.tabla.item(item, "values"))
            vals[0] = simbolo
            self.tabla.item(item, values=vals)

    def alternar_seleccion_por_archivo(self, ruta_archivo, estado):
        simbolo = "☑" if estado else "☐"
        for item in self.tabla.get_children():
            ruta_item = self.tabla.item(item, "tags")[0]
            if ruta_item == ruta_archivo:
                vals = list(self.tabla.item(item, "values"))
                vals[0] = simbolo
                self.tabla.item(item, values=vals)

    def al_hacer_clic(self, event):
        region = self.tabla.identify_region(event.x, event.y)
        if region == "cell":
            column = self.tabla.identify_column(event.x)
            if column == "#1":
                item = self.tabla.identify_row(event.y)
                if item:
                    vals = list(self.tabla.item(item, "values"))
                    vals[0] = "☐" if vals[0] == "☑" else "☑"
                    self.tabla.item(item, values=vals)

    def mostrar_menu_contextual(self, event):
        item = self.tabla.identify_row(event.y)
        if item:
            self.tabla.selection_set(item)
            ruta_archivo = self.tabla.item(item, "tags")[0]
            nombre_archivo = self.tabla.item(item, "values")[1]

            self.menu_contextual.delete(0, tk.END)
            self.menu_contextual.add_command(
                label=f"☑ Marcar todas las hojas de '{nombre_archivo}'",
                command=lambda: self.alternar_seleccion_por_archivo(ruta_archivo, True)
            )
            self.menu_contextual.add_command(
                label=f"☐ Desmarcar todas las hojas de '{nombre_archivo}'",
                command=lambda: self.alternar_seleccion_por_archivo(ruta_archivo, False)
            )
            self.menu_contextual.add_separator()
            self.menu_contextual.add_command(
                label=f"🗑️ Quitar '{nombre_archivo}' de la lista",
                command=lambda: self.quitar_archivo_completo(ruta_archivo)
            )
            self.menu_contextual.post(event.x_root, event.y_root)

    def al_hacer_doble_clic(self, event):
        region = self.tabla.identify_region(event.x, event.y)
        if region != "cell":
            return

        column = self.tabla.identify_column(event.x)
        if column == "#4":
            item = self.tabla.identify_row(event.y)
            if not item:
                return

            x, y, w, h = self.tabla.bbox(item, column)
            val_actual = self.tabla.item(item, "values")[3]

            entry = ttk.Entry(self.tabla)
            entry.place(x=x, y=y, width=w, height=h)
            entry.insert(0, val_actual)
            entry.focus()

            def guardar_cambio(event=None):
                nuevo_val = entry.get().strip()
                if nuevo_val:
                    nuevo_val = self.sanitizar_nombre_hoja(nuevo_val)
                    vals = list(self.tabla.item(item, "values"))
                    vals[3] = nuevo_val
                    self.tabla.item(item, values=vals)
                entry.destroy()

            entry.bind("<Return>", guardar_cambio)
            entry.bind("<FocusOut>", guardar_cambio)

    def sanitizar_nombre_hoja(self, nombre):
        nombre_limpio = re.sub(r'[\\:\/\?\*\[\]]', '_', nombre)
        return nombre_limpio[:31]

    def obtener_nombres_hojas(self, ruta_archivo):
        """Lee los nombres de las hojas en archivos .xlsx/.xlsm y .xls."""
        if ruta_archivo.lower().endswith('.xls'):
            wb_xls = xlrd.open_workbook(ruta_archivo, on_demand=True)
            nombres = wb_xls.sheet_names()
            wb_xls.release_resources()
            return nombres
        else:
            wb = load_workbook(ruta_archivo, read_only=True)
            nombres = wb.sheetnames
            wb.close()
            return nombres

    def cargar_hojas(self, archivos_a_cargar=None):
        if archivos_a_cargar is None:
            for i in self.tabla.get_children():
                self.tabla.delete(i)
            lista_archivos = self.archivos
        else:
            lista_archivos = archivos_a_cargar

        nombres_hoja_usados = set()
        for item in self.tabla.get_children():
            vals = self.tabla.item(item, "values")
            if len(vals) >= 4 and vals[3]:
                nombres_hoja_usados.add(vals[3])

        total_hojas = len(self.tabla.get_children())

        for ruta_archivo in lista_archivos:
            nombre_archivo_base = os.path.splitext(os.path.basename(ruta_archivo))[0]
            try:
                hojas = self.obtener_nombres_hojas(ruta_archivo)
                num_hojas = len(hojas)

                for idx, nombre_hoja in enumerate(hojas, start=1):
                    if num_hojas == 1:
                        nombre_propuesto = nombre_archivo_base
                    else:
                        nombre_propuesto = f"{nombre_archivo_base} - {idx}"

                    nombre_final = self.sanitizar_nombre_hoja(nombre_propuesto)

                    count = 1
                    nombre_base_temp = nombre_final
                    while nombre_final in nombres_hoja_usados:
                        sufijo = f"_{count}"
                        nombre_final = self.sanitizar_nombre_hoja(
                            nombre_base_temp[:31 - len(sufijo)] + sufijo
                        )
                        count += 1

                    nombres_hoja_usados.add(nombre_final)

                    self.tabla.insert(
                        "",
                        tk.END,
                        values=("☑", os.path.basename(ruta_archivo), nombre_hoja, nombre_final),
                        tags=(ruta_archivo,)
                    )
                    total_hojas += 1

            except Exception as e:
                messagebox.showerror(
                    "Error al leer archivo",
                    f"No se pudo abrir '{os.path.basename(ruta_archivo)}':\n{str(e)}"
                )

        if total_hojas > 0:
            self.btn_procesar.config(state=tk.NORMAL)
            self.lbl_status.config(
                text=f"Se detectaron {total_hojas} hoja(s) en {len(self.archivos)} archivo(s). Listos para procesar."
            )

    def iniciar_procesamiento(self):
        hojas_a_procesar = []
        for item in self.tabla.get_children():
            vals = self.tabla.item(item, "values")
            if vals[0] == "☑":
                ruta_abs = self.tabla.item(item, "tags")[0]
                hoja_orig = vals[2]
                hoja_nueva = vals[3]
                hojas_a_procesar.append((ruta_abs, hoja_orig, hoja_nueva))

        if not hojas_a_procesar:
            messagebox.showwarning("Atención", "No has seleccionado ninguna hoja para consolidar.")
            return

        archivo_guardar = filedialog.asksaveasfilename(
            title="Guardar Consolidado Como",
            defaultextension=".xlsx",
            filetypes=[("Libro de Excel Moderno", "*.xlsx")]
        )

        if not archivo_guardar:
            return

        self.btn_procesar.config(state=tk.DISABLED)
        self.progress.start(10)
        self.lbl_status.config(text="Procesando y preservando formato de hojas seleccionadas...")

        hilo = threading.Thread(target=self.procesar_consolidacion, args=(archivo_guardar, hojas_a_procesar))
        hilo.start()

    def procesar_consolidacion(self, ruta_destino, hojas_a_procesar):
        try:
            wb_nuevo = Workbook()
            hoja_defecto = wb_nuevo.active

            archivos_map = {}
            for ruta, h_orig, h_nueva in hojas_a_procesar:
                if ruta not in archivos_map:
                    archivos_map[ruta] = []
                archivos_map[ruta].append((h_orig, h_nueva))

            nombres_hoja_usados = set()

            for ruta_archivo, lista_hojas in archivos_map.items():
                if ruta_archivo.lower().endswith('.xls'):
                    wb_xls = xlrd.open_workbook(ruta_archivo, formatting_info=True)
                    for nombre_hoja_orig, nombre_final in lista_hojas:
                        if nombre_hoja_orig in wb_xls.sheet_names():
                            ws_xls = wb_xls.sheet_by_name(nombre_hoja_orig)

                            count = 1
                            nombre_base_temp = nombre_final
                            while nombre_final in nombres_hoja_usados:
                                sufijo = f"_{count}"
                                nombre_final = self.sanitizar_nombre_hoja(
                                    nombre_base_temp[:31 - len(sufijo)] + sufijo
                                )
                                count += 1

                            nombres_hoja_usados.add(nombre_final)
                            ws_destino = wb_nuevo.create_sheet(title=nombre_final)
                            self.copiar_hoja_xls_completa(wb_xls, ws_xls, ws_destino)

                    wb_xls.release_resources()
                else:
                    wb_origen = load_workbook(ruta_archivo, data_only=True)
                    for nombre_hoja_orig, nombre_final in lista_hojas:
                        if nombre_hoja_orig in wb_origen.sheetnames:
                            ws_origen = wb_origen[nombre_hoja_orig]

                            count = 1
                            nombre_base_temp = nombre_final
                            while nombre_final in nombres_hoja_usados:
                                sufijo = f"_{count}"
                                nombre_final = self.sanitizar_nombre_hoja(
                                    nombre_base_temp[:31 - len(sufijo)] + sufijo
                                )
                                count += 1

                            nombres_hoja_usados.add(nombre_final)
                            ws_destino = wb_nuevo.create_sheet(title=nombre_final)
                            self.copiar_hoja_xlsx_completa(ws_origen, ws_destino)

                    wb_origen.close()

            if len(wb_nuevo.sheetnames) > 1 and hoja_defecto.title in wb_nuevo.sheetnames:
                wb_nuevo.remove(hoja_defecto)

            wb_nuevo.save(ruta_destino)
            self.root.after(0, self.finalizar_exito, ruta_destino)

        except Exception as e:
            self.root.after(0, self.finalizar_error, str(e))

    def _xlrd_color_a_hex(self, wb_xls, color_idx, default_hex=None):
        """Convierte un índice de color de xlrd a código ARGB hex válido para openpyxl."""
        if color_idx is None:
            return default_hex
        # 64 = automático / sin color en xlrd; 65 = negro automático
        if color_idx in (64, 0x7FFF):
            return default_hex
        if color_idx == 65:
            return "FF000000"
        rgb = wb_xls.colour_map.get(color_idx)
        if rgb and isinstance(rgb, tuple) and len(rgb) == 3:
            r, g, b = rgb
            return f"FF{r:02X}{g:02X}{b:02X}"
        return default_hex

    def copiar_hoja_xls_completa(self, wb_xls, ws_xls, ws_dst):
        """Copia valores, estilos, bordes, rellenos, fuentes, tamaños y celdas combinadas desde .xls."""
        # 1. Anchos de columna (xlrd almacena ancho en unidades de 1/256 de carácter)
        for col_idx, col_info in ws_xls.colinfo_map.items():
            if col_info and col_info.width is not None:
                col_letter = get_column_letter(col_idx + 1)
                ws_dst.column_dimensions[col_letter].width = max(col_info.width / 256.0, 2.0)
                if getattr(col_info, "hidden", 0):
                    ws_dst.column_dimensions[col_letter].hidden = True

        # 2. Altos de fila (xlrd almacena altura en twips: 1 punto = 20 twips)
        for row_idx, row_info in ws_xls.rowinfo_map.items():
            if row_info and getattr(row_info, "height", None):
                ws_dst.row_dimensions[row_idx + 1].height = row_info.height / 20.0
                if getattr(row_info, "hidden", 0):
                    ws_dst.row_dimensions[row_idx + 1].hidden = True

        # Caché de estilos XF para acelerar la conversión
        xf_cache = {}

        def obtener_estilo_openpyxl(xf_idx):
            if xf_idx in xf_cache:
                return xf_cache[xf_idx]

            xf = wb_xls.xf_list[xf_idx]

            # Fuente
            f_xls = wb_xls.font_list[xf.font_index]
            f_color = self._xlrd_color_a_hex(wb_xls, f_xls.colour_index, default_hex="FF000000")
            underline_val = "single" if getattr(f_xls, "underline_type", 0) else None
            font_opx = Font(
                name=f_xls.name or "Arial",
                size=max(f_xls.height / 20.0, 6.0),
                bold=bool(f_xls.bold),
                italic=bool(f_xls.italic),
                underline=underline_val,
                strike=bool(getattr(f_xls, "struck_out", 0)),
                color=f_color
            )

            # Relleno
            fill_opx = None
            bg = xf.background
            if bg and getattr(bg, "fill_pattern", 0) != 0:
                fg_hex = self._xlrd_color_a_hex(wb_xls, bg.pattern_colour_index)
                if fg_hex:
                    fill_opx = PatternFill(fill_type="solid", start_color=fg_hex, end_color=fg_hex)

            # Bordes
            b_xls = xf.border
            def hacer_lado(line_style_idx, color_idx):
                st = XLRD_BORDER_MAP.get(line_style_idx)
                if not st:
                    return Side(style=None)
                c_hex = self._xlrd_color_a_hex(wb_xls, color_idx, default_hex="FF000000")
                return Side(style=st, color=c_hex)

            border_opx = Border(
                top=hacer_lado(b_xls.top_line_style, b_xls.top_colour_index),
                bottom=hacer_lado(b_xls.bottom_line_style, b_xls.bottom_colour_index),
                left=hacer_lado(b_xls.left_line_style, b_xls.left_colour_index),
                right=hacer_lado(b_xls.right_line_style, b_xls.right_colour_index),
            )

            # Alineación y ajuste de texto
            al_xls = xf.alignment
            horz = XLRD_HORZ_MAP.get(al_xls.hor_align, "general")
            vert = XLRD_VERT_MAP.get(al_xls.vert_align, "bottom")
            align_opx = Alignment(
                horizontal=horz,
                vertical=vert,
                wrap_text=bool(al_xls.text_wrapped),
                shrink_to_fit=bool(getattr(al_xls, "shrink_to_fit", 0)),
                indent=getattr(al_xls, "indent_level", 0) or 0
            )

            # Formato numérico
            num_fmt = wb_xls.format_map.get(xf.format_key)
            num_fmt_str = num_fmt.format_str if num_fmt else "General"

            resultado = (font_opx, fill_opx, border_opx, align_opx, num_fmt_str)
            xf_cache[xf_idx] = resultado
            return resultado

        # 3. Celdas: valores, tipos (fechas, números, texto) y estilos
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

                font_opx, fill_opx, border_opx, align_opx, num_fmt_str = obtener_estilo_openpyxl(xf_idx)

                tiene_borde = any([
                    border_opx.top.style,
                    border_opx.bottom.style,
                    border_opx.left.style,
                    border_opx.right.style,
                ])
                if val is None and fill_opx is None and not tiene_borde:
                    continue

                cell_dst = ws_dst.cell(row=r + 1, column=c + 1, value=val)
                cell_dst.font = copy(font_opx)
                if fill_opx is not None:
                    cell_dst.fill = copy(fill_opx)
                if tiene_borde:
                    cell_dst.border = copy(border_opx)
                cell_dst.alignment = copy(align_opx)
                if ctype == xlrd.XL_CELL_DATE and num_fmt_str == "General":
                    cell_dst.number_format = "DD/MM/YYYY"
                elif num_fmt_str:
                    cell_dst.number_format = num_fmt_str

        # 4. Celdas combinadas (rlo, rhi, clo, chi en xlrd son 0-based y exclusivos al final)
        for (rlo, rhi, clo, chi) in ws_xls.merged_cells:
            ws_dst.merge_cells(
                start_row=rlo + 1,
                start_column=clo + 1,
                end_row=rhi,
                end_column=chi
            )

        # 5. Configuración de página básica para impresión
        ws_dst.page_setup.fitToWidth = 1
        ws_dst.page_setup.fitToHeight = 0
        ws_dst.sheet_properties.pageSetUpPr.fitToPage = True

    def copiar_hoja_xlsx_completa(self, ws_src, ws_dst):
        """Copia valores, estilos completos, dimensiones y celdas combinadas desde .xlsx/.xlsm."""
        for col, col_dim in ws_src.column_dimensions.items():
            if col_dim.width is not None:
                ws_dst.column_dimensions[col].width = col_dim.width
            ws_dst.column_dimensions[col].hidden = col_dim.hidden

        for row_idx, row_dim in ws_src.row_dimensions.items():
            if row_dim.height is not None:
                ws_dst.row_dimensions[row_idx].height = row_dim.height
            ws_dst.row_dimensions[row_idx].hidden = row_dim.hidden

        # Registrar todas las coordenadas que pertenecen a rangos combinados
        celdas_combinadas = set()
        for merge in ws_src.merged_cells.ranges:
            for r in range(merge.min_row, merge.max_row + 1):
                for c in range(merge.min_col, merge.max_col + 1):
                    celdas_combinadas.add((r, c))

        for row in ws_src.iter_rows(max_row=ws_src.max_row, max_col=ws_src.max_column):
            if not row:
                continue

            for cell in row:
                tiene_borde = False
                if cell.border:
                    tiene_borde = any([
                        getattr(cell.border.top, 'style', None) is not None,
                        getattr(cell.border.bottom, 'style', None) is not None,
                        getattr(cell.border.left, 'style', None) is not None,
                        getattr(cell.border.right, 'style', None) is not None
                    ])

                tiene_relleno = bool(cell.fill and getattr(cell.fill, 'fill_type', None) is not None)
                tiene_formato_num = cell.number_format != 'General'
                tiene_alineacion = bool(
                    cell.alignment and (
                        cell.alignment.horizontal is not None
                        or cell.alignment.vertical is not None
                        or cell.alignment.wrap_text
                    )
                )
                tiene_fuente_esp = bool(
                    cell.font and (
                        cell.font.bold
                        or cell.font.italic
                        or cell.font.underline
                        or cell.font.size
                        or cell.font.name
                    )
                )

                en_combinacion = (cell.row, cell.column) in celdas_combinadas

                tiene_formato_real = cell.has_style and (
                    tiene_borde
                    or tiene_relleno
                    or tiene_formato_num
                    or tiene_alineacion
                    or tiene_fuente_esp
                    or en_combinacion
                )

                if cell.value is None and not tiene_formato_real:
                    continue

                cell_dst = ws_dst.cell(row=cell.row, column=cell.column, value=cell.value)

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

        for merge in ws_src.merged_cells.ranges:
            ws_dst.merge_cells(str(merge))

        # Copiar configuración de página e impresión
        ws_dst.page_margins = copy(ws_src.page_margins)
        ws_dst.page_setup = copy(ws_src.page_setup)
        ws_dst.sheet_properties.pageSetUpPr.fitToPage = ws_src.sheet_properties.pageSetUpPr.fitToPage

    def finalizar_exito(self, ruta):
        self.progress.stop()
        self.btn_procesar.config(state=tk.NORMAL)
        self.lbl_status.config(text="¡Consolidación completada con éxito!")
        messagebox.showinfo("¡Éxito!", f"El archivo consolidado ha sido guardado exitosamente en:\n{ruta}")

    def finalizar_error(self, mensaje_error):
        self.progress.stop()
        self.btn_procesar.config(state=tk.NORMAL)
        self.lbl_status.config(text="Ocurrió un error durante el proceso.")
        messagebox.showerror("Error", f"Ocurrió un error al consolidar:\n{mensaje_error}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
