# conda activate ptopy311

# pip install PyQt5 pandas openpyxl PyPDF2 python-dotenv pyinstaller
'''
PDF Splitter by Document Table
Программа для разбивки из сканированного PDF-файла в отдельные PDF-документы c названиям в соответствии с Excel-таблицей
Разработчик: alexsevas
Email: a1exsevas@yandex.ru
Версия: 0.1

Сборка exe:
pyinstaller --onefile --windowed --icon=icon-192.ico PDF_splitter.py
'''


import sys
import os
import re
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QFileDialog, QMessageBox, QTableWidget,
    QTableWidgetItem, QPushButton, QVBoxLayout, QHBoxLayout, QWidget,
    QLabel, QComboBox, QProgressBar, QMenu, QAction
)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QPalette
import pandas as pd
from PyPDF2 import PdfReader, PdfWriter
from pathlib import Path


class PDFSplitterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF Splitter by Document Table")
        self.setGeometry(100, 100, 1200, 800)

        # Инициализация данных
        self.pdf_path = None
        self.excel_path = None
        self.df = None  # DataFrame с данными из Excel
        self.column_mapping = {
            'number_col': None,
            'full_name_col': None,
            'short_name_col': None
        }
        self.output_dir = None  # Выходная папка
        self.is_dark_theme = False  # Флаг темы

        self.init_ui()
        self.setup_menu()
        self.setup_table_columns()

    def init_ui(self):
        """Инициализация интерфейса"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout()

        # --- Информационная строка с цветным фоном ---
        self.info_label = QLabel("Выберите PDF-файл для отображения информации.")
        self.info_label.setStyleSheet("""
            background-color: #e0f7ff;
            color: #00698c;
            padding: 8px;
            border-radius: 4px;
            font-weight: bold;
            border: 1px solid #b0e0f0;
        """)
        self.info_label.setAlignment(Qt.AlignLeft)
        self.info_label.setMinimumHeight(40)
        layout.addWidget(self.info_label)

        # Кнопки выбора файлов
        btn_layout = QHBoxLayout()

        self.btn_pdf = QPushButton("Выбрать большой PDF")
        self.btn_pdf.clicked.connect(self.select_pdf)
        btn_layout.addWidget(self.btn_pdf)

        self.btn_excel = QPushButton("Выбрать Excel-таблицу")
        self.btn_excel.clicked.connect(self.select_excel)
        btn_layout.addWidget(self.btn_excel)

        # Кнопка "Загрузить данные" — изначально НЕАКТИВНА
        self.btn_load = QPushButton("Загрузить данные")
        self.btn_load.clicked.connect(self.load_excel_data)
        self.btn_load.setEnabled(False)
        btn_layout.addWidget(self.btn_load)

        self.btn_save_table = QPushButton("Сохранить таблицу")
        self.btn_save_table.clicked.connect(self.save_table)
        btn_layout.addWidget(self.btn_save_table)

        self.btn_split = QPushButton("Разбить PDF на файлы")
        self.btn_split.clicked.connect(self.split_pdf)
        self.btn_split.setEnabled(False)
        btn_layout.addWidget(self.btn_split)

        # Кнопка выбора выходной папки
        self.btn_output_dir = QPushButton("Выбрать папку для выходных файлов")
        self.btn_output_dir.clicked.connect(self.select_output_directory)
        btn_layout.addWidget(self.btn_output_dir)

        layout.addLayout(btn_layout)

        # Выбор столбцов — теперь обязательный шаг
        col_select_layout = QHBoxLayout()
        col_select_layout.addWidget(QLabel("Порядковый номер:"))
        self.cmb_number = QComboBox()
        self.cmb_number.currentIndexChanged.connect(self.update_load_button_state)
        col_select_layout.addWidget(self.cmb_number)

        col_select_layout.addWidget(QLabel("Полное название:"))
        self.cmb_full = QComboBox()
        self.cmb_full.currentIndexChanged.connect(self.update_load_button_state)
        col_select_layout.addWidget(self.cmb_full)

        col_select_layout.addWidget(QLabel("Короткое имя:"))
        self.cmb_short = QComboBox()
        self.cmb_short.currentIndexChanged.connect(self.update_load_button_state)
        col_select_layout.addWidget(self.cmb_short)

        layout.addLayout(col_select_layout)

        # Прогресс-бар
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setMaximumHeight(30)
        layout.addWidget(self.progress_bar)

        # Таблица
        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels([
            "Порядковый номер", "Полное название", "Короткое имя",
            "Страницы (ввод)", "Страницы (валидация)", "Имя файла (итоговое)"
        ])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

        # Статус-бар
        self.statusBar().showMessage("Готово")

        central_widget.setLayout(layout)

        # Установим начальную тему (светлая)
        self.set_light_theme()

    def setup_menu(self):
        """Создание главного меню"""
        menubar = self.menuBar()

        # --- Меню Файл ---
        file_menu = menubar.addMenu("&Файл")

        act_select_pdf = QAction("&Выбрать PDF...", self)
        act_select_pdf.triggered.connect(self.select_pdf)
        file_menu.addAction(act_select_pdf)

        act_select_excel = QAction("&Выбрать Excel...", self)
        act_select_excel.triggered.connect(self.select_excel)
        file_menu.addAction(act_select_excel)

        file_menu.addSeparator()

        act_exit = QAction("&Выход", self)
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        # --- Меню Действия ---
        action_menu = menubar.addMenu("&Действия")

        act_load = QAction("&Загрузить данные", self)
        act_load.triggered.connect(self.load_excel_data)
        act_load.setEnabled(False)
        self.act_load = act_load  # Сохраняем ссылку для управления
        action_menu.addAction(act_load)

        act_split = QAction("&Разбить PDF", self)
        act_split.triggered.connect(self.split_pdf)
        act_split.setEnabled(False)
        self.act_split = act_split  # Сохраняем ссылку
        action_menu.addAction(act_split)

        act_save_table = QAction("&Сохранить таблицу", self)
        act_save_table.triggered.connect(self.save_table)
        action_menu.addAction(act_save_table)

        # --- Меню Вид ---
        view_menu = menubar.addMenu("&Вид")

        self.theme_action = QAction("&Тема: Светлая", self)
        self.theme_action.triggered.connect(self.toggle_theme)
        view_menu.addAction(self.theme_action)

        # --- Меню Справка ---
        help_menu = menubar.addMenu("&Справка")

        act_about = QAction("&О программе", self)
        act_about.triggered.connect(self.show_about)
        help_menu.addAction(act_about)

    def setup_table_columns(self):
        """Настройка ширины столбцов"""
        self.table.setColumnWidth(0, 100)
        self.table.setColumnWidth(1, 250)
        self.table.setColumnWidth(2, 150)
        self.table.setColumnWidth(3, 150)
        self.table.setColumnWidth(4, 150)
        self.table.setColumnWidth(5, 250)

    def select_pdf(self):
        """Выбор большого PDF-файла"""
        path, _ = QFileDialog.getOpenFileName(self, "Выберите большой PDF-файл", "", "PDF Files (*.pdf)")
        if path:
            self.pdf_path = path
            try:
                reader = PdfReader(path)
                total_pages = len(reader.pages)
                self.info_label.setText(f"PDF: {os.path.basename(path)}\nПуть: {path}\nСтраниц: {total_pages}")
                self.update_split_button_state()  # Проверяем возможность разбиения
            except Exception as e:
                QMessageBox.warning(self, "Ошибка", f"Не удалось прочитать PDF: {e}")
                self.info_label.setText(f"Ошибка при чтении PDF: {str(e)}")
                self.pdf_path = None
        else:
            self.info_label.setText("Выберите PDF-файл для отображения информации.")

    def select_excel(self):
        """Выбор Excel-файла"""
        path, _ = QFileDialog.getOpenFileName(self, "Выберите Excel-таблицу", "", "Excel Files (*.xlsx *.xls)")
        if path:
            self.excel_path = path
            self.statusBar().showMessage(f"Выбран Excel: {os.path.basename(path)}")
            self.update_column_comboboxes()
            # Сброс состояния
            self.btn_load.setEnabled(False)
            self.act_load.setEnabled(False)
            self.btn_split.setEnabled(False)
            self.act_split.setEnabled(False)
            self.table.setRowCount(0)  # Очистить таблицу
            self.cmb_number.setCurrentIndex(-1)
            self.cmb_full.setCurrentIndex(-1)
            self.cmb_short.setCurrentIndex(-1)
        else:
            self.statusBar().showMessage("Excel не выбран.")

    def update_column_comboboxes(self):
        """Обновление ComboBox'ов с именами столбцов Excel"""
        if not self.excel_path:
            return

        try:
            df_temp = pd.read_excel(self.excel_path, nrows=1, header=0)
            df_temp.columns = [str(col) for col in df_temp.columns]
            columns = df_temp.columns.tolist()
            self.available_columns = columns

            for cmb in [self.cmb_number, self.cmb_full, self.cmb_short]:
                cmb.blockSignals(True)
                cmb.clear()
                cmb.addItems(columns)
                cmb.setCurrentIndex(-1)
                cmb.blockSignals(False)

            # Автоподбор столбцов по содержанию
            for i, col in enumerate(columns):
                col_lower = str(col).lower()
                if any(x in col_lower for x in ('номер', 'num', 'no', 'id', '№')):
                    self.cmb_number.setCurrentIndex(i)
                elif any(x in col_lower for x in ('название', 'name', 'title', 'doc', 'документ')):
                    self.cmb_full.setCurrentIndex(i)
                elif any(x in col_lower for x in ('коротк', 'short', 'abbr', 'alias', 'корт')):
                    self.cmb_short.setCurrentIndex(i)

            self.update_load_button_state()

        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось прочитать заголовки Excel: {e}")

    def update_load_button_state(self):
        """Обновляет состояние кнопки 'Загрузить данные' в зависимости от выбора столбцов"""
        number_ok = self.cmb_number.currentIndex() >= 0
        full_ok = self.cmb_full.currentIndex() >= 0
        short_ok = self.cmb_short.currentIndex() >= 0

        all_selected = number_ok and full_ok and short_ok
        self.btn_load.setEnabled(all_selected)
        self.act_load.setEnabled(all_selected)

        if all_selected:
            self.statusBar().showMessage("Все столбцы выбраны. Нажмите 'Загрузить данные'.")
        else:
            self.statusBar().showMessage("Выберите все три столбца: порядковый номер, полное название, короткое имя.")

    def update_split_button_state(self):
        """Обновляет состояние кнопки 'Разбить PDF' — доступна только после загрузки данных и выбора PDF"""
        pdf_selected = self.pdf_path is not None
        data_loaded = self.df is not None and len(self.df) > 0
        enabled = pdf_selected and data_loaded
        self.btn_split.setEnabled(enabled)
        self.act_split.setEnabled(enabled)

        if enabled:
            self.statusBar().showMessage("Готово к разбиению PDF.")
        else:
            self.statusBar().showMessage("Выберите PDF и загрузите данные для разбиения.")

    def load_excel_data(self):
        """Загрузка данных из Excel и отображение в таблице — только после выбора столбцов"""
        if not self.excel_path:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите Excel-файл!")
            return

        if self.cmb_number.currentIndex() < 0 or self.cmb_full.currentIndex() < 0 or self.cmb_short.currentIndex() < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите все три столбца перед загрузкой данных.")
            return

        try:
            self.df = pd.read_excel(self.excel_path, header=0)
            self.df.columns = [str(col) for col in self.df.columns]
            self.df = self.df.astype(str)

            number_col = self.cmb_number.currentText()
            full_col = self.cmb_full.currentText()
            short_col = self.cmb_short.currentText()

            missing_cols = []
            for col, name in [(number_col, "порядковый номер"), (full_col, "полное название"), (short_col, "короткое имя")]:
                if col not in self.df.columns:
                    missing_cols.append(f"'{col}' ({name})")

            if missing_cols:
                QMessageBox.warning(
                    self, "Отсутствующие столбцы",
                    f"Следующие столбцы не найдены в таблице:\n" + "\n".join(missing_cols) +
                    f"\n\nДоступные столбцы: {list(self.df.columns)}"
                )
                return

            self.table.setRowCount(len(self.df))

            for row in range(len(self.df)):
                number_val = self.df.iloc[row][number_col] if number_col else ""
                full_val = self.df.iloc[row][full_col] if full_col else ""
                short_val = self.df.iloc[row][short_col] if short_col else ""

                self.table.setItem(row, 0, QTableWidgetItem(number_val))
                self.table.setItem(row, 1, QTableWidgetItem(full_val))
                self.table.setItem(row, 2, QTableWidgetItem(short_val))

                self.table.setItem(row, 3, QTableWidgetItem(""))
                self.table.setItem(row, 4, QTableWidgetItem(""))
                self.table.setItem(row, 5, QTableWidgetItem(""))

            self.column_mapping['number_col'] = number_col
            self.column_mapping['full_name_col'] = full_col
            self.column_mapping['short_name_col'] = short_col

            self.statusBar().showMessage(f"Загружено {len(self.df)} строк из Excel.")
            self.update_split_button_state()

        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Ошибка загрузки Excel: {e}\nПодробности: {str(e)}")

    def validate_pages_input(self, page_str):
        """Валидация ввода страниц: "1", "1,3,5", "2-5", "1,3-5,7" """
        if not page_str.strip():
            return []

        pages = []
        parts = page_str.split(',')

        for part in parts:
            part = part.strip()
            if '-' in part:
                try:
                    start, end = map(int, part.split('-'))
                    if start > end:
                        return None
                    pages.extend(range(start, end + 1))
                except ValueError:
                    return None
            else:
                try:
                    pages.append(int(part))
                except ValueError:
                    return None

        return sorted(list(set(pages)))

    def sanitize_filename(self, name):
        """Заменяет запрещённые символы в имени файла"""
        replacements = {
            '\\': '-', '/': '-', '|': '-',
            '!': '.', '?': '.',
            ':': '_', '*': '_', '"': '_', '<': '_', '>': '_'
        }
        for old, new in replacements.items():
            name = name.replace(old, new)
        name = name.strip()
        while name.endswith('.'):
            name = name[:-1]
        return name if name else "unnamed"

    def generate_output_filename(self, number, short_name):
        """Генерация финального имени файла: {number}_{short_name}.pdf"""
        safe_number = self.sanitize_filename(str(number))
        safe_short = self.sanitize_filename(str(short_name))
        return f"{safe_number}_{safe_short}.pdf"

    def split_pdf(self):
        """Основная логика разбиения PDF с прогресс-баром и выбором папки"""
        if not self.pdf_path:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите PDF-файл!")
            return

        if self.df is None or len(self.df) == 0:
            QMessageBox.warning(self, "Ошибка", "Сначала загрузите Excel-таблицу!")
            return

        if not hasattr(self, 'output_dir') or not self.output_dir:
            reply = QMessageBox.question(
                self, "Выбор папки",
                "Папка для выходных файлов не выбрана. Использовать папку рядом с PDF?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.Yes:
                self.output_dir = Path(self.pdf_path).with_suffix("")
                self.output_dir.mkdir(exist_ok=True)
            else:
                return

        invalid_rows = []
        for row in range(self.table.rowCount()):
            page_input = self.table.item(row, 3).text().strip()
            number = self.table.item(row, 0).text().strip()
            short_name = self.table.item(row, 2).text().strip()

            if not number or not short_name:
                invalid_rows.append(f"Строка {row + 1}: пропущены номер или короткое имя.")
                continue

            validated_pages = self.validate_pages_input(page_input)
            if validated_pages is None:
                invalid_rows.append(f"Строка {row + 1}: неверный формат страниц '{page_input}'")
                continue

            self.table.setItem(row, 4, QTableWidgetItem(", ".join(map(str, validated_pages))))
            output_name = self.generate_output_filename(number, short_name)
            self.table.setItem(row, 5, QTableWidgetItem(output_name))

        if invalid_rows:
            QMessageBox.warning(
                self, "Ошибки ввода",
                "Найдены ошибки в вводе страниц:\n" + "\n".join(invalid_rows)
            )
            return

        try:
            reader = PdfReader(self.pdf_path)
            total_pages = len(reader.pages)
            total_files = sum(1 for row in range(self.table.rowCount()) if self.table.item(row, 5).text())

            if total_files == 0:
                QMessageBox.warning(self, "Нет задач", "Нет строк с корректными именами файлов.")
                return

            self.progress_bar.setValue(0)
            self.progress_bar.setMaximum(total_files)
            self.progress_bar.setFormat("Обработка... %p% (%v/%m)")

            success_count = 0
            for row in range(self.table.rowCount()):
                page_input = self.table.item(row, 3).text().strip()
                output_name = self.table.item(row, 5).text()

                if not output_name or output_name == "":
                    continue

                validated_pages = self.validate_pages_input(page_input)
                if not validated_pages:
                    continue

                invalid_page_numbers = [p for p in validated_pages if p < 1 or p > total_pages]
                if invalid_page_numbers:
                    QMessageBox.warning(
                        self, "Ошибка",
                        f"В строке {row + 1} указаны несуществующие страницы: {invalid_page_numbers}\n"
                        f"Всего страниц в PDF: {total_pages}"
                    )
                    return

                writer = PdfWriter()
                for page_num in validated_pages:
                    writer.add_page(reader.pages[page_num - 1])

                output_path = Path(self.output_dir) / output_name
                with open(output_path, 'wb') as f:
                    writer.write(f)

                success_count += 1
                self.progress_bar.setValue(success_count)
                QApplication.processEvents()

            QMessageBox.information(
                self, "Успех",
                f"Разбиение завершено!\nСоздано {success_count} файлов в папке:\n{self.output_dir}"
            )

        except Exception as e:
            QMessageBox.critical(self, "Ошибка при разбиении PDF", str(e))
            self.progress_bar.setValue(0)

    def select_output_directory(self):
        """Выбор папки для сохранения выходных файлов"""
        dir_path = QFileDialog.getExistingDirectory(self, "Выберите папку для сохранения файлов")
        if dir_path:
            self.output_dir = dir_path
            self.statusBar().showMessage(f"Выходная папка: {os.path.basename(dir_path)}")

    def save_table(self):
        """Сохранение таблицы обратно в Excel"""
        if self.df is None:
            QMessageBox.warning(self, "Ошибка", "Нет данных для сохранения!")
            return

        self.df['Страницы (ввод)'] = [
            self.table.item(row, 3).text() if self.table.item(row, 3) else "" for row in range(self.table.rowCount())
        ]
        self.df['Страницы (валидация)'] = [
            self.table.item(row, 4).text() if self.table.item(row, 4) else "" for row in range(self.table.rowCount())
        ]
        self.df['Имя файла (итоговое)'] = [
            self.table.item(row, 5).text() if self.table.item(row, 5) else "" for row in range(self.table.rowCount())
        ]

        path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить таблицу", "",
            "Excel Files (*.xlsx);;All Files (*)"
        )
        if path:
            if not path.endswith('.xlsx'):
                path += '.xlsx'
            try:
                self.df.to_excel(path, index=False)
                QMessageBox.information(self, "Успех", f"Таблица сохранена в {path}")
            except Exception as e:
                QMessageBox.critical(self, "Ошибка", f"Не удалось сохранить файл: {e}")

    def toggle_theme(self):
        """Переключение между светлой и тёмной темой"""
        self.is_dark_theme = not self.is_dark_theme
        if self.is_dark_theme:
            self.set_dark_theme()
            self.theme_action.setText("&Тема: Тёмная")
        else:
            self.set_light_theme()
            self.theme_action.setText("&Тема: Светлая")

    def set_light_theme(self):
        """Установка светлой темы"""
        QApplication.setStyle("Fusion")
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(240, 240, 240))
        palette.setColor(QPalette.WindowText, Qt.black)
        palette.setColor(QPalette.Base, QColor(255, 255, 255))
        palette.setColor(QPalette.AlternateBase, QColor(240, 240, 240))
        palette.setColor(QPalette.Text, Qt.black)
        palette.setColor(QPalette.Button, QColor(240, 240, 240))
        palette.setColor(QPalette.ButtonText, Qt.black)
        palette.setColor(QPalette.BrightText, Qt.red)
        palette.setColor(QPalette.Link, QColor(42, 130, 218))
        palette.setColor(QPalette.Highlight, QColor(42, 130, 218))
        palette.setColor(QPalette.HighlightedText, Qt.white)
        QApplication.setPalette(palette)

        # Стиль информационной строки
        self.info_label.setStyleSheet("""
            background-color: #e0f7ff;
            color: #00698c;
            padding: 8px;
            border-radius: 4px;
            font-weight: bold;
            border: 1px solid #b0e0f0;
        """)

    def set_dark_theme(self):
        """Установка тёмной темы"""
        QApplication.setStyle("Fusion")
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(53, 53, 53))
        palette.setColor(QPalette.WindowText, Qt.white)
        palette.setColor(QPalette.Base, QColor(25, 25, 25))
        palette.setColor(QPalette.AlternateBase, QColor(53, 53, 53))
        palette.setColor(QPalette.Text, Qt.white)
        palette.setColor(QPalette.Button, QColor(53, 53, 53))
        palette.setColor(QPalette.ButtonText, Qt.white)
        palette.setColor(QPalette.BrightText, Qt.red)
        palette.setColor(QPalette.Link, QColor(42, 130, 218))
        palette.setColor(QPalette.Highlight, QColor(42, 130, 218))
        palette.setColor(QPalette.HighlightedText, Qt.black)
        QApplication.setPalette(palette)

        # Стиль информационной строки для тёмной темы
        self.info_label.setStyleSheet("""
            background-color: #1a3d5a;
            color: #a0d8f1;
            padding: 8px;
            border-radius: 4px;
            font-weight: bold;
            border: 1px solid #2a5d8c;
        """)

    def show_about(self):
        """Окно 'О программе'"""
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Information)
        msg.setWindowTitle("О программе")
        msg.setText(
            "PDF Splitter by Document Table\n\n"
            "Версия: 0.1\n"
            "Разработчик: alexsevas\n"
            "Email: a1exsevas@yandex.ru\n\n"
            "Программа для разбивки из сканированного\n"
            "PDF-файла в отдельные PDF-документы c\n"
            "названиям в соответствии с Excel-таблицей."
        )
        msg.setStandardButtons(QMessageBox.Ok)
        msg.exec_()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFSplitterApp()
    window.show()
    sys.exit(app.exec_())