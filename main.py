import tkinter as tk

from application.merge_service import MergeService
from application.sheet_catalog import SheetCatalog
from infrastructure.copiers.xls_copier import XlsSheetCopier
from infrastructure.copiers.xlsx_copier import XlsxSheetCopier
from infrastructure.workbook_inspector import WorkbookInspector
from ui.main_window import MainWindow
from ui.presenter import MergerPresenter


def main() -> None:
    # 1. Infraestructura
    inspector = WorkbookInspector()
    copiers = [
        XlsSheetCopier(),
        XlsxSheetCopier(),
    ]

    # 2. Aplicación
    catalog = SheetCatalog(inspector=inspector)
    merge_service = MergeService(copiers=copiers)

    # 3. Interfaz de Usuario (MVP ligero)
    root = tk.Tk()
    window = MainWindow(root=root)
    presenter = MergerPresenter(
        view=window,
        catalog=catalog,
        merge_service=merge_service,
    )
    window.bind_presenter(presenter)
    presenter.initialize()

    root.mainloop()


if __name__ == "__main__":
    main()
