# conda activate ptopy311

# pip install PyQt5 pandas openpyxl PyPDF2 python-dotenv
'''
PDF Splitter by Document Table
Программа для разбивки из сканированного PDF-файла в отдельные PDF-документы c названиям в соответствии с Excel-таблицей
Разработчик: alexsevas
Email: a1exsevas@yandex.ru
Версия: 0.01
'''

import sys
import os
import re
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QFileDialog, QMessageBox, QTableWidget,
    QTableWidgetItem, QPushButton, QVBoxLayout, QHBoxLayout, QWidget,
    QLabel, QComboBox
)
from PyQt5.QtCore import Qt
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
            'number_col': None,      # Столбец порядкового номера
            'full_name_col': None,   # Полное название документа
            'short_name_col': None   # Короткое наименование файла
        }

        self.init_ui()
        self.setup_table_columns()

    def init_ui(self):
        """Инициализация интерфейса"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout()

        # Кнопки выбора файлов
        btn_layout = QHBoxLayout()

        self.btn_pdf = QPushButton("Выбрать большой PDF")
        self.btn_pdf.clicked.connect(self.select_pdf)
        btn_layout.addWidget(self.btn_pdf)

        self.btn_excel = QPushButton("Выбрать Excel-таблицу")
        self.btn_excel.clicked.connect(self.select_excel)
        btn_layout.addWidget(self.btn_excel)

        self.btn_load = QPushButton("Загрузить данные")
        self.btn_load.clicked.connect(self.load_excel_data)
        btn_layout.addWidget(self.btn_load)

        self.btn_save_table = QPushButton("Сохранить таблицу")
        self.btn_save_table.clicked.connect(self.save_table)
        btn_layout.addWidget(self.btn_save_table)

        self.btn_split = QPushButton("Разбить PDF на файлы")
        self.btn_split.clicked.connect(self.split_pdf)
        btn_layout.addWidget(self.btn_split)

        layout.addLayout(btn_layout)

        # Выбор столбцов
        col_select_layout = QHBoxLayout()
        col_select_layout.addWidget(QLabel("Порядковый номер:"))
        self.cmb_number = QComboBox()
        col_select_layout.addWidget(self.cmb_number)

        col_select_layout.addWidget(QLabel("Полное название:"))
        self.cmb_full = QComboBox()
        col_select_layout.addWidget(self.cmb_full)

        col_select_layout.addWidget(QLabel("Короткое имя:"))
        self.cmb_short = QComboBox()
        col_select_layout.addWidget(self.cmb_short)

        layout.addLayout(col_select_layout)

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
            self.statusBar().showMessage(f"Выбран PDF: {os.path.basename(path)}")

    def select_excel(self):
        """Выбор Excel-файла"""
        path, _ = QFileDialog.getOpenFileName(self, "Выберите Excel-таблицу", "", "Excel Files (*.xlsx *.xls)")
        if path:
            self.excel_path = path
            self.statusBar().showMessage(f"Выбран Excel: {os.path.basename(path)}")
            # После выбора Excel — обновляем выпадающие списки
            self.update_column_comboboxes()

    def update_column_comboboxes(self):
        """Обновление ComboBox'ов с именами столбцов Excel"""
        if not self.excel_path:
            return

        try:
            df_temp = pd.read_excel(self.excel_path, nrows=1)  # Только заголовки
            columns = df_temp.columns.tolist()
            self.cmb_number.clear()
            self.cmb_full.clear()
            self.cmb_short.clear()
            self.cmb_number.addItems(columns)
            self.cmb_full.addItems(columns)
            self.cmb_short.addItems(columns)
            # По умолчанию предположим, что есть столбцы с такими именами
            for i, col in enumerate(columns):
                if 'номер' in str(col).lower() or 'num' in str(col).lower():
                    self.cmb_number.setCurrentIndex(i)
                elif 'название' in str(col).lower() or 'name' in str(col).lower():
                    self.cmb_full.setCurrentIndex(i)
                elif 'коротк' in str(col).lower() or 'short' in str(col).lower():
                    self.cmb_short.setCurrentIndex(i)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось прочитать заголовки Excel: {e}")

    def load_excel_data(self):
        """Загрузка данных из Excel и отображение в таблице"""
        if not self.excel_path:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите Excel-файл!")
            return

        try:
            self.df = pd.read_excel(self.excel_path)
            self.df = self.df.astype(str)  # Все как строки для безопасности

            # Устанавливаем количество строк
            self.table.setRowCount(len(self.df))

            # Заполняем таблицу данными
            for row in range(len(self.df)):
                # Колонки: номер, полное имя, короткое имя
                number_val = self.df.iloc[row][self.cmb_number.currentText()] if self.cmb_number.currentText() else ""
                full_val = self.df.iloc[row][self.cmb_full.currentText()] if self.cmb_full.currentText() else ""
                short_val = self.df.iloc[row][self.cmb_short.currentText()] if self.cmb_short.currentText() else ""

                self.table.setItem(row, 0, QTableWidgetItem(number_val))
                self.table.setItem(row, 1, QTableWidgetItem(full_val))
                self.table.setItem(row, 2, QTableWidgetItem(short_val))

                # Пустые поля для ввода страниц и вывода валидации/имени
                self.table.setItem(row, 3, QTableWidgetItem(""))  # Страницы (ввод)
                self.table.setItem(row, 4, QTableWidgetItem(""))  # Страницы (валидация)
                self.table.setItem(row, 5, QTableWidgetItem(""))  # Имя файла

            # Сохраняем текущие настройки столбцов
            self.column_mapping['number_col'] = self.cmb_number.currentText()
            self.column_mapping['full_name_col'] = self.cmb_full.currentText()
            self.column_mapping['short_name_col'] = self.cmb_short.currentText()

            self.statusBar().showMessage(f"Загружено {len(self.df)} строк из Excel.")

        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Ошибка загрузки Excel: {e}")

    def validate_pages_input(self, page_str):
        """
        Валидация ввода страниц: "1", "1,3,5", "2-5", "1,3-5,7"
        Возвращает список номеров страниц или None, если ошибка
        """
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

        # Убираем дубликаты и сортируем
        return sorted(list(set(pages)))

    def sanitize_filename(self, name):
        """
        Заменяет запрещённые символы в имени файла:
        / \ | -> -
        ! ? -> .
        остальные запрещённые -> _
        """
        # Запрещённые символы в Windows: \ / : * ? " < > |
        replacements = {
            '\\': '-', '/': '-', '|': '-',
            '!': '.', '?': '.',
            ':': '_', '*': '_', '"': '_', '<': '_', '>': '_'
        }
        for old, new in replacements.items():
            name = name.replace(old, new)
        # Удаляем лишние пробелы в начале/конце
        name = name.strip()
        # Убираем точки в конце (недопустимы в именах файлов)
        while name.endswith('.'):
            name = name[:-1]
        return name if name else "unnamed"

    def generate_output_filename(self, number, short_name):
        """Генерация финального имени файла: {number}_{short_name}.pdf"""
        safe_number = self.sanitize_filename(str(number))
        safe_short = self.sanitize_filename(str(short_name))
        return f"{safe_number}_{safe_short}.pdf"

    def split_pdf(self):
        """Основная логика разбиения PDF"""
        if not self.pdf_path:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите PDF-файл!")
            return

        if not self.df is not None or len(self.df) == 0:
            QMessageBox.warning(self, "Ошибка", "Сначала загрузите Excel-таблицу!")
            return

        # Пройдём по всем строкам и проверим ввод страниц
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

            # Сохраняем валидацию
            self.table.setItem(row, 4, QTableWidgetItem(", ".join(map(str, validated_pages))))

            # Генерируем имя файла
            output_name = self.generate_output_filename(number, short_name)
            self.table.setItem(row, 5, QTableWidgetItem(output_name))

        # Если есть ошибки — показываем и прекращаем
        if invalid_rows:
            QMessageBox.warning(
                self, "Ошибки ввода",
                "Найдены ошибки в вводе страниц:\n" + "\n".join(invalid_rows)
            )
            return

        # Теперь разбиваем PDF
        try:
            reader = PdfReader(self.pdf_path)
            total_pages = len(reader.pages)

            # Создаём папку рядом с PDF
            pdf_dir = Path(self.pdf_path).with_suffix("")
            pdf_dir.mkdir(exist_ok=True)

            success_count = 0
            for row in range(self.table.rowCount()):
                page_input = self.table.item(row, 3).text().strip()
                output_name = self.table.item(row, 5).text()

                if not output_name or output_name == "":  # Пропускаем, если не сгенерировано
                    continue

                validated_pages = self.validate_pages_input(page_input)
                if not validated_pages:
                    continue

                # Проверяем, что страницы не выходят за пределы
                invalid_page_numbers = [p for p in validated_pages if p < 1 or p > total_pages]
                if invalid_page_numbers:
                    QMessageBox.warning(
                        self, "Ошибка",
                        f"В строке {row + 1} указаны несуществующие страницы: {invalid_page_numbers}\n"
                        f"Всего страниц в PDF: {total_pages}"
                    )
                    return

                # Создаём новый PDF
                writer = PdfWriter()
                for page_num in validated_pages:
                    writer.add_page(reader.pages[page_num - 1])  # PyPDF2 индексируется с 0

                output_path = pdf_dir / output_name
                with open(output_path, 'wb') as f:
                    writer.write(f)

                success_count += 1

            QMessageBox.information(
                self, "Успех",
                f"Разбиение завершено!\nСоздано {success_count} файлов в папке:\n{pdf_dir}"
            )

        except Exception as e:
            QMessageBox.critical(self, "Ошибка при разбиении PDF", str(e))

    def save_table(self):
        """Сохранение таблицы обратно в Excel"""
        if self.df is None:
            QMessageBox.warning(self, "Ошибка", "Нет данных для сохранения!")
            return

        # Добавляем новые столбцы в DataFrame
        self.df['Страницы (ввод)'] = [
            self.table.item(row, 3).text() if self.table.item(row, 3) else "" for row in range(self.table.rowCount())
        ]
        self.df['Страницы (валидация)'] = [
            self.table.item(row, 4).text() if self.table.item(row, 4) else "" for row in range(self.table.rowCount())
        ]
        self.df['Имя файла (итоговое)'] = [
            self.table.item(row, 5).text() if self.table.item(row, 5) else "" for row in range(self.table.rowCount())
        ]

        # Предлагаем сохранить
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


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFSplitterApp()
    window.show()
    sys.exit(app.exec_())