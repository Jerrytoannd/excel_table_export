import os
import sys
import pandas as pd
from PyQt6.QtCore import QAbstractTableModel, QModelIndex, QSize, Qt
from PyQt6.QtGui import QColor, QIcon, QPainter, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)


# ------------------------------------------------------------------------------
# Create an Excel icon directly in code (green + "X" text)
# ------------------------------------------------------------------------------
def create_excel_icon():
    pixmap = QPixmap(24, 24)
    pixmap.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)

    # Draw a rounded rectangle background in the standard Excel green (#107C41).
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor("#107c41"))
    painter.drawRoundedRect(2, 2, 20, 20, 4, 4)

    # Draw a white “X” in the center of the icon.
    painter.setPen(QColor("white"))
    font = painter.font()
    font.setBold(True)
    font.setPointSize(11)
    painter.setFont(font)
    painter.drawText(pixmap.rect(), Qt.AlignmentFlag.AlignCenter, "X")

    painter.end()
    return QIcon(pixmap)


# ------------------------------------------------------------------------------
# 1. Table Data Model (Pandas Table Model)
# ------------------------------------------------------------------------------
class PandasModel(QAbstractTableModel):

    def __init__(self, data=pd.DataFrame()):
        super().__init__()
        self._data = data

    def rowCount(self, parent=QModelIndex()):
        return self._data.shape[0]

    def columnCount(self, parent=QModelIndex()):
        return self._data.shape[1]

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        if role == Qt.ItemDataRole.DisplayRole:
            val = self._data.iloc[index.row(), index.column()]
            return str(val).replace("\r\n", " ").replace("\n", " ").strip()
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if role == Qt.ItemDataRole.DisplayRole:
            if orientation == Qt.Orientation.Horizontal:
                clean_header = (
                    str(self._data.columns[section])
                    .replace("\r\n", " - ")
                    .replace("\n", " - ")
                    .strip()
                )
                return clean_header
            if orientation == Qt.Orientation.Vertical:
                return str(section + 1)
        return None

    def update_data(self, new_data):
        self.beginResetModel()
        self._data = new_data
        self.endResetModel()


# ------------------------------------------------------------------------------
# 2. Column Selection and Ordering Dialog (Two Side-by-Side Columns: Left – Right)
# ------------------------------------------------------------------------------
class ColumnConfigDialog(QDialog):

    def __init__(self, parent, all_columns, current_order, selected_status):
        super().__init__(parent)
        self.setWindowTitle("Select and Reorder Excel Export Columns")
        self.resize(900, 580)

        self.all_columns = list(all_columns)
        self.current_order = list(current_order)
        self.selected_status = selected_status

        self.result_order = []
        self.result_selected = {}

        self._build_ui()

    def _build_ui(self):
        main_layout = QVBoxLayout(self)

        lbl_info = QLabel(
            "<b>Select columns on the left, click 'Add ➔' to move them to the export list and reorder them:</b>"
        )
        main_layout.addWidget(lbl_info)

        content_layout = QHBoxLayout()
        content_layout.setStretch(0, 1)
        content_layout.setStretch(1, 0)
        content_layout.setStretch(2, 1)

        # Global QListWidget style: force selected items (including "Select All") to use a blue background with white text
        list_style = """
            QListWidget {
                outline: none;
            }
            QListWidget::item:selected {
                background-color: #0078d4;
                color: white;
            }
        """

        # Define a common fixed width for balanced alignment on both sides
        box_width = 390

        # --- 1.LEFT PANEL: All Columns & Bottom Buttons ---
        left_outer_layout = QVBoxLayout()
        left_layout = QVBoxLayout()
        left_layout.addWidget(QLabel("<b>All column:</b>"))

        self.list_left = QListWidget()
        self.list_left.setFixedWidth(box_width)
        self.list_left.setSelectionMode(
            QAbstractItemView.SelectionMode.ExtendedSelection
        )
        self.list_left.setStyleSheet(list_style)
        left_layout.addWidget(self.list_left)
        left_outer_layout.addLayout(left_layout)

        left_btn_layout = QHBoxLayout()
        left_btn_layout.setContentsMargins(0, 0, 0, 0)

        btn_select_all_left = QPushButton("Select All")
        btn_select_all_left.setFixedHeight(32)
        btn_select_all_left.clicked.connect(
            lambda: self.set_all_items(self.list_left, True)
        )
        left_btn_layout.addWidget(btn_select_all_left)

        btn_deselect_all_left = QPushButton("Deselect All")
        btn_deselect_all_left.setFixedHeight(32)
        btn_deselect_all_left.clicked.connect(
            lambda: self.set_all_items(self.list_left, False)
        )
        left_btn_layout.addWidget(btn_deselect_all_left)

        btn_cancel = QPushButton("Cancel")
        btn_cancel.setFixedHeight(32)
        btn_cancel.clicked.connect(self.reject)
        left_btn_layout.addWidget(btn_cancel)

        left_outer_layout.addLayout(left_btn_layout)
        content_layout.addLayout(left_outer_layout)

        # --- 2. Center navigation buttons (Add / Remove) ---
        mid_layout = QVBoxLayout()
        mid_layout.addStretch()

        btn_add = QPushButton(">> Add")
        btn_add.setStyleSheet("font-weight: bold; padding: 6px;")
        btn_add.clicked.connect(self.move_to_right)
        mid_layout.addWidget(btn_add)

        btn_remove = QPushButton("<< Remove")
        btn_remove.setStyleSheet("padding: 6px;")
        btn_remove.clicked.connect(self.move_to_left)
        mid_layout.addWidget(btn_remove)

        mid_layout.addStretch()
        content_layout.addLayout(mid_layout)

        # --- 3. Right panel: Export columns & bottom buttons ---
        right_outer_layout = QVBoxLayout()
        right_layout = QVBoxLayout()
        right_layout.addWidget(QLabel("<b>Export Columns:</b>"))

        self.list_right = QListWidget()
        self.list_right.setFixedWidth(box_width)
        self.list_right.setSelectionMode(
            QAbstractItemView.SelectionMode.ExtendedSelection
        )
        self.list_right.setStyleSheet(list_style)
        self.list_right.setDragEnabled(True)
        self.list_right.setAcceptDrops(True)
        self.list_right.setDropIndicatorShown(True)
        self.list_right.setDefaultDropAction(Qt.DropAction.MoveAction)
        right_layout.addWidget(self.list_right)
        right_outer_layout.addLayout(right_layout)

        right_btn_layout = QHBoxLayout()
        right_btn_layout.setContentsMargins(0, 0, 0, 0)

        btn_top = QPushButton("▲ Top")
        btn_top.setFixedHeight(32)
        btn_top.clicked.connect(self.move_to_top)
        right_btn_layout.addWidget(btn_top)

        btn_up = QPushButton("▲ Up")
        btn_up.setFixedHeight(32)
        btn_up.clicked.connect(self.move_up)
        right_btn_layout.addWidget(btn_up)

        btn_down = QPushButton("▼ Down")
        btn_down.setFixedHeight(32)
        btn_down.clicked.connect(self.move_down)
        right_btn_layout.addWidget(btn_down)

        btn_bottom = QPushButton("▼ Bottom")
        btn_bottom.setFixedHeight(32)
        btn_bottom.clicked.connect(self.move_to_bottom)
        right_btn_layout.addWidget(btn_bottom)

        btn_confirm = QPushButton("Confirm")
        btn_confirm.setFixedHeight(32)
        btn_confirm.setStyleSheet(
            "font-weight: bold; background-color: #0078d4; color: white;"
        )
        btn_confirm.clicked.connect(self.confirm)
        right_btn_layout.addWidget(btn_confirm)

        # Force the frame containing the 5 buttons on the right to match the exact width of box_width
        right_btn_widget = QWidget()
        right_btn_widget.setLayout(right_btn_layout)
        right_btn_widget.setFixedWidth(box_width)
        right_outer_layout.addWidget(right_btn_widget)

        content_layout.addLayout(right_outer_layout)

        main_layout.addLayout(content_layout)
        self.init_data()

    def init_data(self):
        right_cols = []
        left_cols = []

        for col in self.current_order:
            if self.selected_status.get(col, False):
                right_cols.append(col)
            else:
                left_cols.append(col)

        for col in self.all_columns:
            if col not in right_cols and col not in left_cols:
                left_cols.append(col)

        if not right_cols and not self.selected_status:
            left_cols = list(self.all_columns)
            right_cols = []

        for col in left_cols:
            item = QListWidgetItem(str(col).replace("\n", " ").strip())
            item.setData(Qt.ItemDataRole.UserRole, col)
            self.list_left.addItem(item)

        for col in right_cols:
            item = QListWidgetItem(str(col).replace("\n", " ").strip())
            item.setData(Qt.ItemDataRole.UserRole, col)
            self.list_right.addItem(item)

        self.list_left.clearSelection()
        self.list_left.setCurrentItem(None)

    def set_all_items(self, list_widget, select=True):
        if select:
            for i in range(list_widget.count()):
                list_widget.item(i).setSelected(True)
        else:
            list_widget.clearSelection()
            list_widget.setCurrentItem(None)

    def move_to_right(self):
        for item in self.list_left.selectedItems():
            row = self.list_left.row(item)
            taken_item = self.list_left.takeItem(row)
            self.list_right.addItem(taken_item)

    def move_to_left(self):
        for item in self.list_right.selectedItems():
            row = self.list_right.row(item)
            taken_item = self.list_right.takeItem(row)
            self.list_left.addItem(taken_item)

    def move_up(self):
        for item in self.list_right.selectedItems():
            row = self.list_right.row(item)
            if row > 0:
                self.list_right.takeItem(row)
                self.list_right.insertItem(row - 1, item)
                item.setSelected(True)

    def move_down(self):
        items = self.list_right.selectedItems()
        for item in reversed(items):
            row = self.list_right.row(item)
            if row < self.list_right.count() - 1:
                self.list_right.takeItem(row)
                self.list_right.insertItem(row + 1, item)
                item.setSelected(True)

    def move_to_top(self):
        for item in self.list_right.selectedItems():
            row = self.list_right.row(item)
            if row > 0:
                self.list_right.takeItem(row)
                self.list_right.insertItem(0, item)
                item.setSelected(True)

    def move_to_bottom(self):
        items = self.list_right.selectedItems()
        for item in reversed(items):
            row = self.list_right.row(item)
            if row < self.list_right.count() - 1:
                self.list_right.takeItem(row)
                self.list_right.addItem(item)
                item.setSelected(True)

    def confirm(self):
        self.result_order = []
        self.result_selected = {}

        for i in range(self.list_right.count()):
            item = self.list_right.item(i)
            col_key = item.data(Qt.ItemDataRole.UserRole)
            self.result_order.append(col_key)
            self.result_selected[col_key] = True

        for i in range(self.list_left.count()):
            item = self.list_left.item(i)
            col_key = item.data(Qt.ItemDataRole.UserRole)
            self.result_order.append(col_key)
            self.result_selected[col_key] = False

        self.accept()


# ------------------------------------------------------------------------------
# 3.(MAIN WINDOW)
# ------------------------------------------------------------------------------
class ScrollableGridExporterApp(QMainWindow):

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Data Filter & Export Tool")
        self.resize(1280, 800)

        # Add logo
        if hasattr(sys, "_MEIPASS"):
            base_dir = sys._MEIPASS
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(base_dir, "assets", "logo.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.file_path = ""
        self.excel_file = None
        self.df_original = pd.DataFrame()
        self.df_filtered = pd.DataFrame()

        self.column_order = []
        self.custom_export_order = []
        self.column_checkboxes_status = {}

        self._build_ui()

    def _build_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(8)

        excel_icon = create_excel_icon()

        # ---------------- 1. File & Sheet Selection Frame ----------------
        group_source = QGroupBox("1. Data Source")
        layout_source = QHBoxLayout(group_source)

        btn_browse = QPushButton(" Select File Excel")
        btn_browse.setFixedHeight(26)
        btn_browse.setIcon(excel_icon)
        btn_browse.setIconSize(QSize(18, 18))
        btn_browse.clicked.connect(self.load_excel_file)
        layout_source.addWidget(btn_browse)

        self.lbl_file = QLabel("")
        self.lbl_file.setStyleSheet("color: black;")
        layout_source.addWidget(self.lbl_file)

        layout_source.addSpacing(15)
        layout_source.addWidget(QLabel("Sheet:"))

        self.combo_sheets = QComboBox()
        self.combo_sheets.setMinimumWidth(150)
        self.combo_sheets.setFixedHeight(26)
        self.combo_sheets.currentIndexChanged.connect(self.load_sheet_data)
        layout_source.addWidget(self.combo_sheets)

        layout_source.addStretch()
        main_layout.addWidget(group_source)

        # ---------------- 2. Advanced Search Frame ----------------
        group_filter = QGroupBox("2. Filter")
        layout_filter = QHBoxLayout(group_filter)

        layout_filter.addWidget(QLabel("Filter by Column:"))
        self.combo_search_col = QComboBox()
        self.combo_search_col.setMinimumWidth(150)
        self.combo_search_col.setFixedHeight(26)
        self.combo_search_col.currentIndexChanged.connect(self.apply_filter)
        layout_filter.addWidget(self.combo_search_col)

        layout_filter.addSpacing(15)
        layout_filter.addWidget(QLabel("Search Keyword:"))
        self.entry_search = QLineEdit()
        self.entry_search.setFixedHeight(26)
        self.entry_search.setMinimumWidth(200)
        self.entry_search.textChanged.connect(self.apply_filter)
        layout_filter.addWidget(self.entry_search)

        layout_filter.addStretch()

        self.lbl_row_count = QLabel("<b>Total Rows: 0</b>")
        layout_filter.addWidget(self.lbl_row_count)

        main_layout.addWidget(group_filter)

        # ---------------- 3. Table View Frame (QTableView) ----------------
        self.table_view = QTableView()
        self.table_model = PandasModel()
        self.table_view.setModel(self.table_model)
        self.table_view.setAlternatingRowColors(True)
        self.table_view.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        table_style = """
            QTableView {
                gridline-color: #dcdcdc;
                background-color: #ffffff;
                alternate-background-color: #f8f9fa;
                selection-background-color: #0078d4;
                selection-color: white;
                border: 1px solid #bcbcbc;
            }
        """
        self.table_view.setStyleSheet(table_style)

        main_layout.addWidget(self.table_view, stretch=1)

        # ---------------- 4. File Export Action Frame ----------------
        group_bottom = QGroupBox("3. Export File Excel")
        layout_bottom = QHBoxLayout(group_bottom)
        layout_bottom.setContentsMargins(10, 10, 10, 10)

        btn_style = """
            QPushButton {
                font-size: 12px;
                padding: 6px 14px;
                border: 1px solid #bcbcbc;
                border-radius: 4px;
                background-color: #f8f9fa;
            }
            QPushButton:hover { background-color: #e2e6ea; }
            QPushButton:pressed { background-color: #d3d9df; }
        """

        btn_config_cols = QPushButton("⚙ Select Column")
        btn_config_cols.setStyleSheet(btn_style)
        btn_config_cols.setFixedHeight(30)
        btn_config_cols.clicked.connect(self.open_column_config_dialog)
        layout_bottom.addWidget(btn_config_cols)

        layout_bottom.addStretch()

        btn_export = QPushButton(" Export")
        btn_export.setStyleSheet("""
            QPushButton {
                font-size: 12px;
                font-weight: bold;
                padding: 6px 16px;
                border: 1px solid #005a9e;
                border-radius: 4px;
                background-color: #0078d4;
                color: white;
            }
            QPushButton:hover { background-color: #106ebe; }
            QPushButton:pressed { background-color: #005a9e; }
        """)
        btn_export.setFixedHeight(30)
        btn_export.setIcon(excel_icon)
        btn_export.setIconSize(QSize(20, 20))
        btn_export.clicked.connect(self.export_to_excel)
        layout_bottom.addWidget(btn_export)

        main_layout.addWidget(group_bottom)

    def load_excel_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Select Excel File", "", "Excel Files (*.xlsx *.xls)"
        )
        if not file_path:
            return
        try:
            self.file_path = file_path
            self.lbl_file.setText(os.path.basename(file_path))

            self.excel_file = pd.ExcelFile(self.file_path)
            sheet_names = self.excel_file.sheet_names

            self.combo_sheets.blockSignals(True)
            self.combo_sheets.clear()
            self.combo_sheets.addItems(sheet_names)
            self.combo_sheets.blockSignals(False)

            if sheet_names:
                self.load_sheet_data()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to read the file.:\n{str(e)}")

    def load_sheet_data(self):
        selected_sheet = self.combo_sheets.currentText()
        if not selected_sheet:
            return
        try:
            df_preview = self.excel_file.parse(
                selected_sheet, header=None, nrows=20, keep_default_na=False
            )

            header_row = 0
            header_keywords = [
                "sn",
                "tag",
                "item",
                "model",
                "description",
                "qty",
                "unit",
                "stt",
                "name",
                "field",
            ]

            for idx, row in df_preview.iterrows():
                row_str = " ".join([str(val).lower() for val in row.values])
                matches = sum(1 for kw in header_keywords if kw in row_str)
                if matches >= 2:
                    header_row = idx
                    break

            self.df_original = self.excel_file.parse(
                selected_sheet, header=header_row, keep_default_na=False
            ).fillna("")
            self.df_original = self.df_original.ffill().fillna("")

            valid_cols = [
                col
                for col in self.df_original.columns
                if not str(col).startswith("Unnamed:")
            ]
            self.df_original = self.df_original[valid_cols]
            self.df_filtered = self.df_original.copy()

            self.column_order = list(self.df_original.columns)
            self.custom_export_order = []
            self.column_checkboxes_status = {col: False for col in self.column_order}

            self.combo_search_col.blockSignals(True)
            self.combo_search_col.clear()
            filter_cols = ["All column"] + [
                str(c).replace("\n", " ").strip() for c in self.column_order
            ]
            self.combo_search_col.addItems(filter_cols)
            self.combo_search_col.blockSignals(False)

            self.entry_search.clear()
            self.update_table_view()

        except Exception as e:
            QMessageBox.critical(
                self, "Error", f"Failed to read the worksheet.:\n{str(e)}"
            )

    def apply_filter(self):
        search_term = self.entry_search.text().strip().lower()
        selected_col_idx = self.combo_search_col.currentIndex()

        if not search_term:
            self.df_filtered = self.df_original.copy()
        else:
            if selected_col_idx > 0:
                col_name = self.column_order[selected_col_idx - 1]
                mask = (
                    self.df_original[col_name]
                    .astype(str)
                    .str.lower()
                    .str.contains(search_term)
                )
            else:
                mask = (
                    self.df_original.astype(str)
                    .apply(lambda x: x.str.lower().str.contains(search_term))
                    .any(axis=1)
                )

            self.df_filtered = self.df_original[mask]

        self.update_table_view()

    def update_table_view(self):
        self.table_model.update_data(self.df_filtered)
        self.table_view.resizeColumnsToContents()

        for c in range(self.table_model.columnCount()):
            current_w = self.table_view.columnWidth(c)
            self.table_view.setColumnWidth(c, max(current_w + 15, 50))

        self.lbl_row_count.setText(f"<b>Total rows:: {len(self.df_filtered)}</b>")

    def open_column_config_dialog(self):
        if self.df_original.empty:
            QMessageBox.warning(self, "Warning", "No Excel data available!")
            return

        dialog = ColumnConfigDialog(
            self,
            self.column_order,
            self.custom_export_order,
            self.column_checkboxes_status,
        )
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.custom_export_order = dialog.result_order
            self.column_checkboxes_status = dialog.result_selected
            QMessageBox.information(
                self, "Success", "Export column settings saved successfully!"
            )

    def export_to_excel(self):
        if self.df_filtered.empty:
            QMessageBox.warning(self, "Warning", "Nothing to export!")
            return

        selected_columns = []
        for col in self.custom_export_order:
            if self.column_checkboxes_status.get(col, False):
                selected_columns.append(col)

        if not selected_columns:
            QMessageBox.warning(
                self,
                "Warning",
                "No columns selected for export in the configuration table.",
            )
            return

        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "Lưu file Excel",
            "Filtered_Export.xlsx",
            "Excel Files (*.xlsx)",
        )
        if not save_path:
            return

        try:
            df_export = self.df_filtered[selected_columns]
            df_export.to_excel(save_path, index=False)
            QMessageBox.information(
                self,
                "Success",
                f"Successfully exported {len(df_export)} rows to the Excel file!",
            )
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to export the file:\n{str(e)}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    window = ScrollableGridExporterApp()
    window.show()
    sys.exit(app.exec())
