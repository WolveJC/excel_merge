from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import xlrd


class XlsStyleMapper:
    """Convierte estilos XF de xlrd a estilos equivalentes de openpyxl con caché."""

    BORDER_MAP = {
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

    HORZ_ALIGN_MAP = {
        0: "general",
        1: "left",
        2: "center",
        3: "right",
        4: "fill",
        5: "justify",
        6: "centerContinuous",
        7: "distributed",
    }

    VERT_ALIGN_MAP = {
        0: "top",
        1: "center",
        2: "bottom",
        3: "justify",
        4: "distributed",
    }

    def __init__(self, wb_xls):
        self.wb_xls = wb_xls
        self._xf_cache: dict[int, tuple[Font, PatternFill | None, Border, Alignment, str]] = {}

    def color_to_hex(self, color_idx: int | None, default_hex: str | None = None) -> str | None:
        if color_idx is None or color_idx in (64, 0x7FFF):
            return default_hex
        if color_idx == 65:
            return "FF000000"

        rgb = self.wb_xls.colour_map.get(color_idx)
        if rgb and isinstance(rgb, tuple) and len(rgb) == 3:
            r, g, b = rgb
            return f"FF{r:02X}{g:02X}{b:02X}"
        return default_hex

    def _build_side(self, line_style_idx: int, color_idx: int) -> Side:
        style = self.BORDER_MAP.get(line_style_idx)
        if not style:
            return Side(style=None)
        color_hex = self.color_to_hex(color_idx, default_hex="FF000000")
        return Side(style=style, color=color_hex)

    def get_openpyxl_style(
        self, xf_idx: int
    ) -> tuple[Font, PatternFill | None, Border, Alignment, str]:
        if xf_idx in self._xf_cache:
            return self._xf_cache[xf_idx]

        xf = self.wb_xls.xf_list[xf_idx]

        # Fuente
        f_xls = self.wb_xls.font_list[xf.font_index]
        font_color = self.color_to_hex(f_xls.colour_index, default_hex="FF000000")
        underline_val = "single" if getattr(f_xls, "underline_type", 0) else None
        font = Font(
            name=f_xls.name or "Arial",
            size=max(f_xls.height / 20.0, 6.0),
            bold=bool(f_xls.bold),
            italic=bool(f_xls.italic),
            underline=underline_val,
            strike=bool(getattr(f_xls, "struck_out", 0)),
            color=font_color,
        )

        # Relleno
        fill = None
        bg = xf.background
        if bg and getattr(bg, "fill_pattern", 0) != 0:
            fg_hex = self.color_to_hex(bg.pattern_colour_index)
            if fg_hex:
                fill = PatternFill(fill_type="solid", start_color=fg_hex, end_color=fg_hex)

        # Bordes
        b_xls = xf.border
        border = Border(
            top=self._build_side(b_xls.top_line_style, b_xls.top_colour_index),
            bottom=self._build_side(b_xls.bottom_line_style, b_xls.bottom_colour_index),
            left=self._build_side(b_xls.left_line_style, b_xls.left_colour_index),
            right=self._build_side(b_xls.right_line_style, b_xls.right_colour_index),
        )

        # Alineación
        al_xls = xf.alignment
        horz = self.HORZ_ALIGN_MAP.get(al_xls.hor_align, "general")
        vert = self.VERT_ALIGN_MAP.get(al_xls.vert_align, "bottom")
        alignment = Alignment(
            horizontal=horz,
            vertical=vert,
            wrap_text=bool(al_xls.text_wrapped),
            shrink_to_fit=bool(getattr(al_xls, "shrink_to_fit", 0)),
            indent=getattr(al_xls, "indent_level", 0) or 0,
        )

        # Formato numérico
        num_fmt = self.wb_xls.format_map.get(xf.format_key)
        num_fmt_str = num_fmt.format_str if num_fmt else "General"

        styled = (font, fill, border, alignment, num_fmt_str)
        self._xf_cache[xf_idx] = styled
        return styled
