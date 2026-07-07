import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import os
from io import BytesIO
import re
import sys
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import threading
import tempfile
import shutil
import json


class ScheduleApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор личных расписаний преподавателей")
        self.root.geometry("1300x800")
        self.root.minsize(1100, 650)

        self.all_teachers = []
        self.selected_teachers = []
        self.uploaded_files = []
        self.all_lessons = []
        self.found_teachers = set()
        self.current_font_size = 9

        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        self.config_file = os.path.join(self.base_dir, "config.json")
        self.teachers_file_path = os.path.join(self.base_dir, "Список преподавателей", "Преподаватели_кафедры.xlsx")
        self.docs_folder = os.path.join(self.base_dir, "Документация")

        self.load_config()

        if not os.path.exists(os.path.dirname(self.teachers_file_path)):
            os.makedirs(os.path.dirname(self.teachers_file_path))
        if not os.path.exists(self.schedule_folder):
            os.makedirs(self.schedule_folder)
        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)
        if not os.path.exists(self.docs_folder):
            os.makedirs(self.docs_folder)

        self.init_teachers_file()
        self.create_widgets()
        self.load_teachers_list()

    def load_config(self):
        """Загружает конфигурацию из файла"""
        default_config = {
            "schedule_folder": os.path.join(self.base_dir, "Расписания по направлениям"),
            "export_folder": os.path.join(self.base_dir, "Расписания преподавателей")
        }

        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    self.schedule_folder = config.get("schedule_folder", default_config["schedule_folder"])
                    self.export_folder = config.get("export_folder", default_config["export_folder"])
            except:
                self.schedule_folder = default_config["schedule_folder"]
                self.export_folder = default_config["export_folder"]
        else:
            self.schedule_folder = default_config["schedule_folder"]
            self.export_folder = default_config["export_folder"]
            self.save_config()

    def save_config(self):
        """Сохраняет конфигурацию в файл"""
        try:
            config = {
                "schedule_folder": self.schedule_folder,
                "export_folder": self.export_folder
            }
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
        except:
            pass

    def show_help(self):
        """Показывает окно с инструкцией"""
        help_window = tk.Toplevel(self.root)
        help_window.title("Инструкция по использованию")
        help_window.geometry("600x500")
        help_window.minsize(500, 400)

        # Заголовок
        title_label = tk.Label(help_window, text="Инструкция по использованию приложения",
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=10)

        # Текст инструкции с прокруткой
        text_frame = tk.Frame(help_window)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        scrollbar = tk.Scrollbar(text_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        help_text = tk.Text(text_frame, yscrollcommand=scrollbar.set, wrap=tk.WORD, font=("Arial", 10))
        help_text.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=help_text.yview)

        instruction = """
        ИНСТРУКЦИЯ ПО ИСПОЛЬЗОВАНИЮ ПРИЛОЖЕНИЯ
        ========================================

        1. РАБОТА СО СПИСКОМ ПРЕПОДАВАТЕЛЕЙ
        ------------------------------------
        - Все преподаватели загружаются из файла "Преподаватели_кафедры.xlsx"
        - Для добавления преподавателя откройте файл через кнопку "Открыть файл"
        - После редактирования нажмите "Обновить" для обновления списка
        - Для удаления преподавателя выберите его и нажмите "Удалить"

        2. ВЫБОР ПРЕПОДАВАТЕЛЕЙ ДЛЯ ПОИСКА
        ------------------------------------
        - Выберите преподавателя из левого списка и нажмите "Добавить одно"
        - Для добавления всех преподавателей нажмите "Добавить все"
        - Для удаления преподавателя из выбранных выберите его и нажмите "Удалить"
        - Кнопка "Очистить все" удаляет всех выбранных преподавателей

        3. ЗАГРУЗКА РАСПИСАНИЙ
        ----------------------
        - Нажмите "Выбрать файлы" для загрузки отдельных файлов расписания
        - Нажмите "Подгрузить из папки" для загрузки всех файлов из папки
        - Кнопка "Открыть папку" открывает папку с расписаниями
        - Кнопка "Изменить папку" позволяет выбрать другую папку

        4. ГЕНЕРАЦИЯ РАСПИСАНИЯ
        -----------------------
        - После загрузки файлов и выбора преподавателей нажмите "Сгенерировать"
        - Прогресс отображается в шкале ниже кнопки
        - Результаты отображаются в таблице

        5. ЭКСПОРТ РЕЗУЛЬТАТОВ
        -----------------------
        - "Скачать отдельно по преподавателям" — создаёт отдельный файл для каждого преподавателя
        - "Скачать совместное для всех" — создаёт общий файл для всех выбранных преподавателей
        - "Изменить файл экспорта" — позволяет выбрать имя и место сохранения
        - "Открыть папку экспорта" — открывает папку с сохранёнными файлами

        6. ДОПОЛНИТЕЛЬНЫЕ ФУНКЦИИ
        --------------------------
        - Кнопки A+/A− увеличивают/уменьшают размер шрифта во всём приложении
        - Кнопка "Документация" открывает папку для документации

        """

        help_text.insert(tk.END, instruction)
        help_text.config(state=tk.DISABLED)

        # Кнопка закрытия
        tk.Button(help_window, text="Закрыть", command=help_window.destroy,
                  font=("Arial", 10), padx=20, pady=5).pack(pady=10)

    def change_schedule_folder(self):
        """Изменяет папку с расписаниями"""
        folder = filedialog.askdirectory(
            title="Выберите папку с расписаниями",
            initialdir=self.schedule_folder
        )
        if folder:
            self.schedule_folder = folder
            self.save_config()
            self.schedule_folder_label.config(text=f"Папка: {self.schedule_folder}")

    def change_export_folder(self):
        """Изменяет папку для экспорта"""
        folder = filedialog.askdirectory(
            title="Выберите папку для экспорта",
            initialdir=self.export_folder
        )
        if folder:
            self.export_folder = folder
            self.save_config()
            self.export_folder_label.config(text=f"Папка экспорта: {self.export_folder}")

    def change_export_file(self):
        """Изменяет файл для экспорта (выбор файла)"""
        file_path = filedialog.asksaveasfilename(
            title="Выберите файл для экспорта",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            return file_path
        return None

    def open_export_folder(self):
        """Открывает папку экспорта"""
        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)
        try:
            if sys.platform == 'win32':
                os.startfile(self.export_folder)
            elif sys.platform == 'darwin':
                os.system(f'open "{self.export_folder}"')
            else:
                os.system(f'xdg-open "{self.export_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def open_docs_folder(self):
        """Открывает папку с документацией"""
        if not os.path.exists(self.docs_folder):
            os.makedirs(self.docs_folder)
        try:
            if sys.platform == 'win32':
                os.startfile(self.docs_folder)
            elif sys.platform == 'darwin':
                os.system(f'open "{self.docs_folder}"')
            else:
                os.system(f'xdg-open "{self.docs_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def increase_font_size(self):
        """Увеличивает размер шрифта во всём приложении"""
        self.current_font_size += 1
        self.update_all_fonts()

    def decrease_font_size(self):
        """Уменьшает размер шрифта во всём приложении"""
        if self.current_font_size > 6:
            self.current_font_size -= 1
            self.update_all_fonts()

    def update_all_fonts(self):
        """Обновляет размер шрифта для всех элементов"""
        font_sizes = {
            'title': self.current_font_size + 5,
            'heading': self.current_font_size + 1,
            'normal': self.current_font_size,
            'small': self.current_font_size - 1,
            'button': self.current_font_size,
            'listbox': self.current_font_size,
            'tree': self.current_font_size,
            'label': self.current_font_size
        }

        if hasattr(self, 'title_label'):
            self.title_label.config(font=("Arial", font_sizes['title'], "bold"))

        for widget in self.root.winfo_children():
            self._update_widget_fonts(widget, font_sizes)

        if hasattr(self, 'result_tree'):
            style = ttk.Style()
            style.configure("Treeview", rowheight=font_sizes['tree'] + 16, font=("Arial", font_sizes['tree']))
            style.configure("Treeview.Heading", font=("Arial", font_sizes['tree'], "bold"))

        for listbox in [self.all_teachers_listbox, self.selected_teachers_listbox, self.files_listbox]:
            if listbox:
                listbox.config(font=("Arial", font_sizes['listbox']))

        for label in [self.all_teachers_count_label, self.selected_teachers_count_label,
                      self.files_label, self.result_info_label, self.schedule_folder_label,
                      self.export_folder_label, self.progress_label]:
            if label:
                label.config(font=("Arial", font_sizes['small']))

        for btn in self.all_buttons:
            if btn:
                btn.config(font=("Arial", font_sizes['button']))

        if hasattr(self, 'search_entry'):
            self.search_entry.config(font=("Arial", font_sizes['normal']))

    def _update_widget_fonts(self, widget, font_sizes):
        """Рекурсивно обновляет шрифты всех виджетов"""
        if isinstance(widget, tk.LabelFrame):
            widget.config(font=("Arial", font_sizes['heading'], "bold"))
        elif isinstance(widget, tk.Label):
            if widget.cget('text') and 'Папка' not in widget.cget('text'):
                widget.config(font=("Arial", font_sizes['normal']))
        elif isinstance(widget, tk.Button):
            if widget not in self.all_buttons:
                self.all_buttons.append(widget)
            widget.config(font=("Arial", font_sizes['button']))
        elif isinstance(widget, tk.Entry):
            widget.config(font=("Arial", font_sizes['normal']))
        elif isinstance(widget, tk.Listbox):
            widget.config(font=("Arial", font_sizes['listbox']))

        try:
            for child in widget.winfo_children():
                self._update_widget_fonts(child, font_sizes)
        except:
            pass

    def init_teachers_file(self):
        """Создаёт файл со списком преподавателей, если его нет"""
        if not os.path.exists(self.teachers_file_path):
            df_empty = pd.DataFrame(columns=["ФИО преподавателя"])
            df_empty.to_excel(self.teachers_file_path, index=False)

    def load_teachers_list(self):
        """Загружает список преподавателей из файла"""
        try:
            if os.path.exists(self.teachers_file_path):
                df = pd.read_excel(self.teachers_file_path)
                if "ФИО преподавателя" in df.columns:
                    self.all_teachers = df["ФИО преподавателя"].dropna().astype(str).tolist()
                    self.all_teachers = [t for t in self.all_teachers if t.strip()]
                    self.update_all_teachers_list()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить список преподавателей: {e}")

    def save_teachers_list(self):
        """Сохраняет список всех преподавателей в файл"""
        try:
            df = pd.DataFrame({"ФИО преподавателя": self.all_teachers})
            df.to_excel(self.teachers_file_path, index=False)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить список преподавателей: {e}")

    def update_all_teachers_list(self):
        """Обновляет список всех преподавателей"""
        self.all_teachers_listbox.delete(0, tk.END)
        for teacher in sorted(self.all_teachers):
            self.all_teachers_listbox.insert(tk.END, teacher)
        self.all_teachers_count_label.config(text=f"Всего: {len(self.all_teachers)}")

    def update_selected_teachers_list(self):
        """Обновляет список выбранных преподавателей"""
        self.selected_teachers_listbox.delete(0, tk.END)
        for teacher in sorted(self.selected_teachers):
            self.selected_teachers_listbox.insert(tk.END, teacher)
        self.selected_teachers_count_label.config(text=f"Выбрано: {len(self.selected_teachers)}")

    def filter_all_teachers(self, event=None):
        """Фильтрует список всех преподавателей по поиску"""
        search_text = self.search_entry.get().strip().lower()
        self.all_teachers_listbox.delete(0, tk.END)

        for teacher in sorted(self.all_teachers):
            if search_text in teacher.lower():
                self.all_teachers_listbox.insert(tk.END, teacher)

    def add_selected_teacher(self):
        """Добавляет выбранного преподавателя в список выбранных"""
        selection = self.all_teachers_listbox.curselection()
        if not selection:
            messagebox.showinfo("Информация", "Выберите преподавателя из списка")
            return

        teacher = self.all_teachers_listbox.get(selection[0])
        if teacher not in self.selected_teachers:
            self.selected_teachers.append(teacher)
            self.update_selected_teachers_list()
        else:
            messagebox.showinfo("Информация", "Преподаватель уже выбран")

    def add_all_teachers(self):
        """Добавляет всех преподавателей в список выбранных"""
        if not self.all_teachers:
            messagebox.showinfo("Информация", "Список преподавателей пуст")
            return

        added = 0
        for teacher in self.all_teachers:
            if teacher not in self.selected_teachers:
                self.selected_teachers.append(teacher)
                added += 1

        if added > 0:
            self.update_selected_teachers_list()
        else:
            messagebox.showinfo("Информация", "Все преподаватели уже выбраны")

    def remove_selected_teacher(self):
        """Удаляет выбранного преподавателя из списка выбранных"""
        selection = self.selected_teachers_listbox.curselection()
        if not selection:
            messagebox.showinfo("Информация", "Выберите преподавателя из списка выбранных")
            return

        teacher = self.selected_teachers_listbox.get(selection[0])
        if teacher in self.selected_teachers:
            self.selected_teachers.remove(teacher)
            self.update_selected_teachers_list()

    def clear_selected(self):
        """Очищает список выбранных преподавателей"""
        self.selected_teachers = []
        self.update_selected_teachers_list()

    def add_teacher_dialog(self):
        """Открывает диалог для добавления нового преподавателя"""
        teacher = tk.simpledialog.askstring("Добавить преподавателя", "Введите ФИО преподавателя:", parent=self.root)
        if teacher and teacher.strip():
            if teacher.strip() not in self.all_teachers:
                self.all_teachers.append(teacher.strip())
                self.save_teachers_list()
                self.update_all_teachers_list()
                self.filter_all_teachers()
            else:
                messagebox.showinfo("Информация", "Такой преподаватель уже есть в списке")

    def delete_teacher(self):
        """Удаляет выбранного преподавателя из списка всех"""
        selection = self.all_teachers_listbox.curselection()
        if not selection:
            messagebox.showinfo("Информация", "Выберите преподавателя для удаления")
            return

        teacher = self.all_teachers_listbox.get(selection[0])
        if teacher in self.all_teachers:
            if messagebox.askyesno("Подтверждение", f"Удалить преподавателя '{teacher}'?"):
                self.all_teachers.remove(teacher)
                if teacher in self.selected_teachers:
                    self.selected_teachers.remove(teacher)
                    self.update_selected_teachers_list()
                self.save_teachers_list()
                self.update_all_teachers_list()
                self.filter_all_teachers()

    def open_teachers_file(self):
        """Открывает файл с преподавателями в Excel"""
        if os.path.exists(self.teachers_file_path):
            try:
                if sys.platform == 'win32':
                    os.startfile(self.teachers_file_path)
                elif sys.platform == 'darwin':
                    os.system(f'open "{self.teachers_file_path}"')
                else:
                    os.system(f'xdg-open "{self.teachers_file_path}"')

                messagebox.showinfo("Информация", "Файл открыт!\nПосле редактирования нажмите 'Обновить список'")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть файл: {e}")
        else:
            messagebox.showerror("Ошибка", "Файл не найден")

    def refresh_teachers(self):
        """Обновляет список преподавателей из файла"""
        self.load_teachers_list()
        self.filter_all_teachers()

    def load_files(self):
        """Загружает файлы расписания через диалог"""
        files = filedialog.askopenfilenames(
            title="Выберите файлы расписания",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if files:
            for f in files:
                if f not in self.uploaded_files:
                    self.uploaded_files.append(f)
                    self.files_listbox.insert(tk.END, os.path.basename(f))
            self.files_label.config(text=f"Файлов: {len(self.uploaded_files)}")

    def load_files_from_folder(self):
        """Загружает все файлы из папки расписания"""
        if not os.path.exists(self.schedule_folder):
            os.makedirs(self.schedule_folder)
            messagebox.showinfo("Информация", f"Папка создана:\n{self.schedule_folder}")
            return

        files = [f for f in os.listdir(self.schedule_folder)
                 if f.endswith(('.xlsx', '.xls'))]

        if not files:
            messagebox.showinfo("Информация", f"В папке\n{self.schedule_folder}\nнет файлов Excel")
            return

        self.uploaded_files = []
        self.files_listbox.delete(0, tk.END)

        for f in files:
            file_path = os.path.join(self.schedule_folder, f)
            self.uploaded_files.append(file_path)
            self.files_listbox.insert(tk.END, f)

        self.files_label.config(text=f"Файлов: {len(self.uploaded_files)}")

    def open_schedule_folder(self):
        """Открывает папку с расписаниями"""
        if not os.path.exists(self.schedule_folder):
            os.makedirs(self.schedule_folder)

        try:
            if sys.platform == 'win32':
                os.startfile(self.schedule_folder)
            elif sys.platform == 'darwin':
                os.system(f'open "{self.schedule_folder}"')
            else:
                os.system(f'xdg-open "{self.schedule_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def clear_files(self):
        """Очищает список загруженных файлов"""
        self.uploaded_files = []
        self.files_listbox.delete(0, tk.END)
        self.files_label.config(text="Файлов: 0")

    def clear_results(self):
        """Очищает результаты"""
        self.all_lessons = []
        self.found_teachers = set()
        self.result_tree.delete(*self.result_tree.get_children())
        self.result_info_label.config(text="Найдено занятий: 0 | Преподавателей: 0")

    def generate_schedule(self):
        """Запускает генерацию расписания"""
        if not self.uploaded_files:
            messagebox.showwarning("Предупреждение", "Сначала загрузите файлы расписания")
            return
        if not self.selected_teachers:
            messagebox.showwarning("Предупреждение", "Выберите преподавателей для поиска")
            return

        self.clear_results()

        self.generate_btn.config(state=tk.DISABLED, text="Генерация...")
        self.progress_label.config(text="Выполняется генерация...")
        self.progress_var.set(0)

        thread = threading.Thread(target=self._search_teachers_thread)
        thread.daemon = True
        thread.start()

    def _search_teachers_thread(self):
        """Выполняет поиск (в потоке)"""
        try:
            all_lessons = []
            found_teachers = set()

            total_files = len(self.uploaded_files)

            for idx, file_path in enumerate(self.uploaded_files):
                with open(file_path, 'rb') as f:
                    file_bytes = f.read()

                lessons = self.parse_schedule_file(file_bytes, os.path.basename(file_path), self.selected_teachers)
                all_lessons.extend(lessons)
                for lesson in lessons:
                    found_teachers.add(lesson['teacher_clean'])

                progress = ((idx + 1) / total_files) * 100
                self.root.after(0, lambda p=progress: self.progress_var.set(p))
                self.root.after(0, lambda p=progress, i=idx + 1: self.progress_label.config(
                    text=f"Обработано {i} из {total_files} файлов"))

            grouped_lessons = self.group_lessons(all_lessons)

            self.all_lessons = grouped_lessons
            self.found_teachers = found_teachers

            self.root.after(0, self._update_results)

        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Ошибка", f"Ошибка при генерации: {e}"))
        finally:
            self.root.after(0, lambda: self.generate_btn.config(state=tk.NORMAL, text="Сгенерировать"))
            self.root.after(0, lambda: self.progress_label.config(text="Готово"))
            self.root.after(0, lambda: self.progress_var.set(100))

    def parse_schedule_file(self, file_bytes, file_name, teachers_list):
        """Парсит файл расписания"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            tmp_file.write(file_bytes)
            tmp_file_path = tmp_file.name

        all_lessons = []

        teacher_search_dict = {}
        for teacher in teachers_list:
            if not teacher.strip():
                continue
            parts = teacher.strip().split()
            if parts:
                last_name = parts[0]
                teacher_search_dict[last_name.lower()] = {
                    'full_name': teacher,
                    'last_name': last_name
                }

        wb = load_workbook(tmp_file_path, data_only=True)

        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]

            groups_row_idx = None
            groups_row_values = []
            group_cols = {}

            for row_idx in range(1, sheet.max_row + 1):
                row_values = []
                for col_idx in range(1, sheet.max_column + 1):
                    cell = sheet.cell(row=row_idx, column=col_idx)
                    val = str(cell.value) if cell.value is not None else ""
                    row_values.append(val)

                row_str = ' '.join(row_values)

                if "Направленность" in row_str or "специализация" in row_str:
                    groups_row_idx = row_idx
                    groups_row_values = row_values
                    break

            if groups_row_idx is None:
                for row_idx in range(1, sheet.max_row + 1):
                    row_values = []
                    for col_idx in range(1, sheet.max_column + 1):
                        cell = sheet.cell(row=row_idx, column=col_idx)
                        val = str(cell.value) if cell.value is not None else ""
                        row_values.append(val)

                    for col_idx, val in enumerate(row_values):
                        if isinstance(val, str) and re.search(r'[A-Za-zА-Яа-я]+\s*\d+[/\-]?\d*', val):
                            row_str = ' '.join(row_values)
                            if not any(day in row_str for day in
                                       ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота']):
                                if not any(word in row_str for word in
                                           ['Курс', 'Направление', 'День', 'Время', 'РАСПИСАНИЕ']):
                                    groups_row_idx = row_idx
                                    groups_row_values = row_values
                                    break
                    if groups_row_idx is not None:
                        break

            if groups_row_idx is None:
                continue

            groups = []

            for col_idx in range(6, sheet.max_column + 1, 2):
                val = str(groups_row_values[col_idx - 1]) if col_idx - 1 < len(groups_row_values) else ""
                if not val.strip() or val == 'nan':
                    if col_idx + 1 <= sheet.max_column:
                        val = str(groups_row_values[col_idx]) if col_idx < len(groups_row_values) else ""

                if val.strip() and val not in ['nan', '']:
                    if re.search(r'[A-Za-zА-Яа-я]+\s*\d*[/\-]?\d*', val) or re.search(r'^\d+$', val):
                        groups.append({
                            'group_name': val.strip(),
                            'col_idx': col_idx - 1,
                            'col_idx2': col_idx
                        })
                        group_cols[col_idx - 1] = val.strip()
                        group_cols[col_idx] = val.strip()

            if not groups:
                continue

            time_row_idx = None
            for row_idx in range(groups_row_idx + 1, sheet.max_row + 1):
                for col_idx in range(1, sheet.max_column + 1):
                    cell = sheet.cell(row=row_idx, column=col_idx)
                    val = str(cell.value) if cell.value is not None else ""
                    if "Время" in val or "время" in val:
                        time_row_idx = row_idx
                        break
                if time_row_idx is not None:
                    break

            if time_row_idx is None:
                time_row_idx = groups_row_idx + 3

            df_expanded = self.expand_merged_cells(tmp_file_path, sheet_name)

            start_row = time_row_idx + 1

            for row_idx in range(len(df_expanded)):
                for col_idx in range(len(df_expanded.columns)):
                    cell_val = str(df_expanded.iloc[row_idx, col_idx]) if pd.notna(
                        df_expanded.iloc[row_idx, col_idx]) else ""

                    if not cell_val or cell_val == 'nan' or len(cell_val.strip()) < 5:
                        continue

                    for last_name_lower, teacher_info in teacher_search_dict.items():
                        if last_name_lower in cell_val.lower():
                            full_teacher_name = teacher_info['full_name']

                            group_name = None
                            if col_idx in group_cols:
                                group_name = group_cols[col_idx]
                            else:
                                for check_row in range(row_idx - 1, groups_row_idx - 1, -1):
                                    if check_row < 0:
                                        break
                                    for g in groups:
                                        g_val = str(df_expanded.iloc[check_row, g['col_idx']]) if g['col_idx'] < len(
                                            df_expanded.columns) and pd.notna(
                                            df_expanded.iloc[check_row, g['col_idx']]) else ""
                                        if not g_val or g_val == 'nan' or len(g_val.strip()) < 3:
                                            if g['col_idx2'] < len(df_expanded.columns):
                                                g_val = str(df_expanded.iloc[check_row, g['col_idx2']]) if pd.notna(
                                                    df_expanded.iloc[check_row, g['col_idx2']]) else ""

                                        if g_val and g_val != 'nan' and len(g_val.strip()) > 3:
                                            if re.search(r'[A-Za-zА-Яа-я]+\s*\d+[/\-]?\d*', g_val):
                                                group_name = g['group_name']
                                                break
                                    if group_name is not None:
                                        break

                            if group_name is None and groups:
                                group_name = groups[0]['group_name']

                            if group_name is None:
                                continue

                            day_val = ""
                            for check_col in range(col_idx - 1, -1, -1):
                                if check_col < 0:
                                    break
                                val = str(df_expanded.iloc[row_idx, check_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, check_col]) else ""
                                if val and val != 'nan' and len(val.strip()) > 0:
                                    days = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота',
                                            'Воскресенье']
                                    day_abbr = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс']
                                    if val.strip() in days or val.strip() in day_abbr:
                                        day_val = val.strip()
                                        break

                            if not day_val:
                                for check_row in range(row_idx - 1, -1, -1):
                                    if check_row < 0:
                                        break
                                    val = str(df_expanded.iloc[check_row, 0]) if pd.notna(
                                        df_expanded.iloc[check_row, 0]) else ""
                                    if val and val != 'nan' and len(val.strip()) > 0:
                                        days = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота',
                                                'Воскресенье']
                                        day_abbr = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс']
                                        if val.strip() in days or val.strip() in day_abbr:
                                            day_val = val.strip()
                                            break

                            pair_val = ""
                            for check_col in range(col_idx - 1, -1, -1):
                                if check_col < 0:
                                    break
                                val = str(df_expanded.iloc[row_idx, check_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, check_col]) else ""
                                if val and val != 'nan' and len(val.strip()) > 0:
                                    pair_match = re.search(r'^(\d+)$', val.strip())
                                    if pair_match:
                                        pair_val = pair_match.group(1)
                                        break

                            if not pair_val:
                                for check_row in range(row_idx - 1, -1, -1):
                                    if check_row < 0:
                                        break
                                    val = str(df_expanded.iloc[check_row, 2]) if pd.notna(
                                        df_expanded.iloc[check_row, 2]) else ""
                                    if val and val != 'nan' and len(val.strip()) > 0:
                                        pair_match = re.search(r'^(\d+)$', val.strip())
                                        if pair_match:
                                            pair_val = pair_match.group(1)
                                            break

                            time_val = ""
                            for check_col in range(col_idx - 1, -1, -1):
                                if check_col < 0:
                                    break
                                val = str(df_expanded.iloc[row_idx, check_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, check_col]) else ""
                                if val and val != 'nan' and len(val.strip()) > 0:
                                    if ':' in val and '-' in val:
                                        time_val = val.strip()
                                        break

                            if not time_val:
                                for check_row in range(row_idx - 1, -1, -1):
                                    if check_row < 0:
                                        break
                                    val = str(df_expanded.iloc[check_row, 4]) if pd.notna(
                                        df_expanded.iloc[check_row, 4]) else ""
                                    if val and val != 'nan' and len(val.strip()) > 0:
                                        if ':' in val and '-' in val:
                                            time_val = val.strip()
                                            break

                            if not day_val or not pair_val or not time_val:
                                continue

                            teacher_pattern = re.escape(full_teacher_name)
                            match = re.search(rf'{teacher_pattern}(?:,?\s*(?:доцент|профессор|ст\.\s*преп\.?)?)?',
                                              cell_val, re.IGNORECASE)

                            if match:
                                found_teacher = match.group(0).strip()
                                subject = cell_val[:match.start()].strip()
                            else:
                                parts = full_teacher_name.split()
                                if len(parts) >= 2:
                                    pattern = re.escape(parts[0]) + r'\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?'
                                    match2 = re.search(pattern, cell_val, re.IGNORECASE)
                                    if match2:
                                        found_teacher = match2.group(0).strip()
                                        subject = cell_val[:match2.start()].strip()
                                    else:
                                        pattern = re.escape(parts[0]) + r'\s+[А-ЯЁ]\.'
                                        match3 = re.search(pattern, cell_val, re.IGNORECASE)
                                        if match3:
                                            found_teacher = match3.group(0).strip()
                                            subject = cell_val[:match3.start()].strip()
                                        else:
                                            found_teacher = full_teacher_name
                                            subject = cell_val
                                else:
                                    found_teacher = full_teacher_name
                                    subject = cell_val

                            room_match = re.search(r'ауд\.\s*([A-Za-zА-Яа-я0-9]+)', cell_val)
                            room = room_match.group(1).strip() if room_match else ""

                            lesson_type_match = re.search(r'(лекция|лаб|п/?з|прак|семинар|КСРС)', cell_val,
                                                          re.IGNORECASE)
                            lesson_type = lesson_type_match.group(1) if lesson_type_match else ""

                            if lesson_type and lesson_type in subject:
                                subject = subject.replace(lesson_type, "").strip()
                            subject = re.sub(r'\s+', ' ', subject).strip()

                            if not subject:
                                subject = "Не определено"

                            relative_row = row_idx - start_row
                            if relative_row < 0:
                                relative_row = 0
                            if relative_row % 2 == 0:
                                week_type = "числитель"
                            else:
                                week_type = "знаменатель"

                            all_lessons.append({
                                'day': day_val,
                                'pair_number': pair_val,
                                'time': time_val,
                                'group': group_name,
                                'subject': subject,
                                'teacher': found_teacher,
                                'teacher_clean': full_teacher_name,
                                'lesson_type': lesson_type,
                                'room': room,
                                'week_type': week_type,
                                'full_text': cell_val,
                                'sheet': sheet_name,
                                'file_name': file_name,
                                'row_idx': row_idx,
                                'col_idx': col_idx
                            })

        wb.close()

        try:
            os.unlink(tmp_file_path)
        except:
            pass

        return all_lessons

    def expand_merged_cells(self, file_path, sheet_name):
        """Разбивает объединённые ячейки"""
        wb = load_workbook(file_path, data_only=True)
        sheet = wb[sheet_name]

        max_row = sheet.max_row
        max_col = sheet.max_column

        data = {}

        for row_idx in range(1, max_row + 1):
            for col_idx in range(1, max_col + 1):
                cell = sheet.cell(row=row_idx, column=col_idx)
                value = cell.value if cell.value is not None else ""
                data[(row_idx, col_idx)] = value

        merged_ranges = list(sheet.merged_cells.ranges)

        for merged_range in merged_ranges:
            start_row = merged_range.min_row
            start_col = merged_range.min_col
            end_row = merged_range.max_row
            end_col = merged_range.max_col

            cell = sheet.cell(row=start_row, column=start_col)
            value = cell.value if cell.value is not None else ""

            for row_idx in range(start_row, end_row + 1):
                for col_idx in range(start_col, end_col + 1):
                    data[(row_idx, col_idx)] = value

        max_row_idx = max(r for r, c in data.keys())
        max_col_idx = max(c for r, c in data.keys())

        df_expanded = pd.DataFrame(index=range(max_row_idx), columns=range(max_col_idx))

        for (row_idx, col_idx), value in data.items():
            df_expanded.iloc[row_idx - 1, col_idx - 1] = value

        df_expanded = df_expanded.fillna("")

        wb.close()
        return df_expanded

    def group_lessons(self, all_lessons):
        """Группирует занятия и объединяет числитель/знаменатель"""
        if not all_lessons:
            return []

        temp_groups = {}

        for lesson in all_lessons:
            key = (
                lesson['day'],
                lesson['pair_number'],
                lesson['teacher_clean'],
                lesson['subject'],
                lesson['lesson_type'],
                lesson['room']
            )

            if key not in temp_groups:
                temp_groups[key] = {
                    'day': lesson['day'],
                    'pair_number': lesson['pair_number'],
                    'time': lesson['time'],
                    'teacher': lesson['teacher'],
                    'teacher_clean': lesson['teacher_clean'],
                    'subject': lesson['subject'],
                    'lesson_type': lesson['lesson_type'],
                    'room': lesson['room'],
                    'groups': set(),
                    'week_types': set(),
                    'full_texts': set(),
                    'sheets': set(),
                    'file_name': lesson['file_name'],
                    'row_indices': set(),
                    'col_indices': set()
                }

            temp_groups[key]['groups'].add(lesson['group'])
            temp_groups[key]['week_types'].add(lesson['week_type'])
            temp_groups[key]['full_texts'].add(lesson['full_text'])
            temp_groups[key]['sheets'].add(lesson['sheet'])
            temp_groups[key]['row_indices'].add(lesson['row_idx'])
            temp_groups[key]['col_indices'].add(lesson['col_idx'])

        result = []
        for key, val in temp_groups.items():

            week_types = sorted(val['week_types'])
            if len(week_types) == 2 and "числитель" in week_types and "знаменатель" in week_types:
                val['week_type'] = "Все"
            else:
                val['week_type'] = ', '.join(week_types)
            val['groups'] = ', '.join(sorted(val['groups']))
            val['full_text'] = ' | '.join(sorted(val['full_texts']))
            val['sheet'] = ', '.join(sorted(val['sheets']))
            val['row_idx'] = min(val['row_indices'])
            val['col_idx'] = min(val['col_indices'])
            result.append(val)

        return result

    def _update_results(self):
        """Обновляет отображение результатов в таблице с сортировкой по преподавателям и дням недели"""
        self.result_tree.delete(*self.result_tree.get_children())

        if not self.all_lessons:
            self.result_info_label.config(text="Найдено занятий: 0 | Преподавателей: 0")
            return

        day_order = {
            'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4,
            'Пятница': 5, 'Суббота': 6, 'Воскресенье': 7,
            'Пн': 1, 'Вт': 2, 'Ср': 3, 'Чт': 4, 'Пт': 5, 'Сб': 6, 'Вс': 7
        }

        teacher_lessons = {}
        for lesson in self.all_lessons:
            teacher = lesson['teacher_clean']
            if teacher not in teacher_lessons:
                teacher_lessons[teacher] = []
            teacher_lessons[teacher].append(lesson)

        sorted_teachers = sorted(teacher_lessons.keys())

        for teacher in sorted_teachers:
            lessons = teacher_lessons[teacher]
            lessons_sorted = sorted(lessons, key=lambda x: (day_order.get(x['day'], 99), int(x['pair_number'])))

            for i, lesson in enumerate(lessons_sorted, 1):
                self.result_tree.insert("", tk.END, values=(
                    lesson['teacher_clean'],
                    i,
                    lesson['day'],
                    lesson['pair_number'],
                    lesson['time'],
                    lesson['groups'],
                    lesson['subject'],
                    lesson['lesson_type'],
                    lesson['room'],
                    lesson['week_type']
                ))

        self.result_info_label.config(
            text=f"Найдено занятий: {len(self.all_lessons)} | Преподавателей: {len(self.found_teachers)}")

    def _export_lessons_to_path(self, lessons, teacher_name, file_path):
        """Экспортирует занятия в Excel с красивым оформлением"""
        try:
            day_order = {
                'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4,
                'Пятница': 5, 'Суббота': 6, 'Воскресенье': 7,
                'Пн': 1, 'Вт': 2, 'Ср': 3, 'Чт': 4, 'Пт': 5, 'Сб': 6, 'Вс': 7
            }
            sorted_lessons = sorted(lessons, key=lambda x: (day_order.get(x['day'], 99), int(x['pair_number'])))

            from openpyxl import Workbook
            from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
            from openpyxl.utils import get_column_letter

            wb = Workbook()
            ws = wb.active
            ws.title = "Расписание"

            title_cell = ws.cell(row=1, column=1, value=f"Расписание преподавателя: {teacher_name}")
            title_cell.font = Font(bold=True, size=14)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
            title_cell.alignment = Alignment(horizontal='center', vertical='center')

            headers = ['День', 'Пара', 'Время', 'Неделя', 'Группы', 'Информация']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=3, column=col, value=header)
                cell.font = Font(bold=True, size=11, color="FFFFFF")
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

            current_row = 4
            current_day = None
            day_start_row = 4

            for lesson in sorted_lessons:
                groups_str = lesson['groups'] if lesson['groups'] else ""
                room_str = f" ауд.{lesson['room']}" if lesson['room'] else ""
                subject_info = lesson['subject']
                if room_str:
                    subject_info += room_str
                if groups_str:
                    subject_info += f" ({groups_str})"

                if current_day is not None and lesson['day'] != current_day:
                    if current_row - day_start_row > 1:
                        ws.merge_cells(start_row=day_start_row, start_column=1, end_row=current_row - 1, end_column=1)
                        cell = ws.cell(row=day_start_row, column=1)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    day_start_row = current_row

                ws.cell(row=current_row, column=1, value=lesson['day'])
                ws.cell(row=current_row, column=2, value=int(lesson['pair_number']))
                ws.cell(row=current_row, column=3, value=lesson['time'])
                ws.cell(row=current_row, column=4, value=lesson['week_type'])
                ws.cell(row=current_row, column=5, value=groups_str)
                ws.cell(row=current_row, column=6, value=subject_info)

                for col in range(1, 7):
                    cell = ws.cell(row=current_row, column=col)
                    if col == 6:
                        cell.alignment = Alignment(horizontal='left', vertical='center')
                    else:
                        cell.alignment = Alignment(horizontal='center', vertical='center')

                current_day = lesson['day']
                current_row += 1

            if current_row - day_start_row > 1:
                ws.merge_cells(start_row=day_start_row, start_column=1, end_row=current_row - 1, end_column=1)
                cell = ws.cell(row=day_start_row, column=1)
                cell.alignment = Alignment(horizontal='center', vertical='center')

            column_widths = {'A': 18, 'B': 10, 'C': 18, 'D': 14, 'E': 20, 'F': 50}
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width

            wb.save(file_path)

        except Exception as e:
            raise e

    def export_individual(self):
        """Экспортирует отдельные файлы для ВСЕХ выбранных преподавателей"""
        if not self.found_teachers:
            messagebox.showwarning("Предупреждение", "Нет найденных преподавателей")
            return

        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)

        exported = 0
        for teacher in sorted(self.found_teachers):
            teacher_lessons = [l for l in self.all_lessons if l['teacher_clean'] == teacher]
            if teacher_lessons:
                file_path = os.path.join(self.export_folder,
                                         f"Расписание_{teacher.replace(' ', '_').replace('.', '').replace(',', '')}.xlsx")
                self._export_lessons_to_path(teacher_lessons, teacher, file_path)
                exported += 1

        if exported > 0:
            messagebox.showinfo("Информация", f"Экспортировано {exported} расписаний в папку:\n{self.export_folder}")
            try:
                if sys.platform == 'win32':
                    os.startfile(self.export_folder)
                elif sys.platform == 'darwin':
                    os.system(f'open "{self.export_folder}"')
                else:
                    os.system(f'xdg-open "{self.export_folder}"')
            except:
                pass
        else:
            messagebox.showwarning("Предупреждение", "Не найдено занятий для экспорта")

    def export_combined(self):
        """Экспортирует совместное расписание для всех выбранных преподавателей с объединением дней недели"""
        if not self.all_lessons:
            messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
            return

        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)

        teacher_names = sorted(self.found_teachers)

        clean_names = []
        for name in teacher_names[:5]:
            clean = name.replace(' ', '_').replace('.', '').replace(',', '')
            clean_names.append(clean)

        if len(teacher_names) > 5:
            name_part = "_".join(clean_names) + "_и_др"
        else:
            name_part = "_".join(clean_names)

        file_name = f"Совместное_расписание_{name_part}.xlsx"
        file_path = os.path.join(self.export_folder, file_name)

        counter = 1
        while os.path.exists(file_path):
            file_name = f"Совместное_расписание_{name_part}_{counter}.xlsx"
            file_path = os.path.join(self.export_folder, file_name)
            counter += 1

        try:
            day_order = {
                'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4,
                'Пятница': 5, 'Суббота': 6, 'Воскресенье': 7,
                'Пн': 1, 'Вт': 2, 'Ср': 3, 'Чт': 4, 'Пт': 5, 'Сб': 6, 'Вс': 7
            }
            sorted_lessons = sorted(self.all_lessons,
                                    key=lambda x: (x['teacher_clean'], day_order.get(x['day'], 99), int(x['pair_number'])))

            from openpyxl import Workbook

            wb = Workbook()
            ws = wb.active
            ws.title = "Расписание"

            title_cell = ws.cell(row=1, column=1, value=f"Совместное расписание ({len(self.found_teachers)} преподавателей)")
            title_cell.font = Font(bold=True, size=14)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
            title_cell.alignment = Alignment(horizontal='center', vertical='center')

            headers = ['Преподаватель', 'День', 'Пара', 'Время', 'Неделя', 'Группы', 'Информация']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=3, column=col, value=header)
                cell.font = Font(bold=True, size=11, color="FFFFFF")
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

            current_row = 4
            current_teacher = None
            teacher_start_row = 4
            day_start_row = 4
            current_day = None

            for lesson in sorted_lessons:
                groups_str = lesson['groups'] if lesson['groups'] else ""
                room_str = f" ауд.{lesson['room']}" if lesson['room'] else ""
                subject_info = lesson['subject']
                if room_str:
                    subject_info += room_str
                if groups_str:
                    subject_info += f" ({groups_str})"


                if current_teacher is not None and lesson['teacher_clean'] != current_teacher:

                    if current_row - day_start_row > 1:
                        ws.merge_cells(start_row=day_start_row, start_column=2, end_row=current_row - 1, end_column=2)
                        cell = ws.cell(row=day_start_row, column=2)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    # Объединяем преподавателя
                    if current_row - teacher_start_row > 1:
                        ws.merge_cells(start_row=teacher_start_row, start_column=1, end_row=current_row - 1, end_column=1)
                        cell = ws.cell(row=teacher_start_row, column=1)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    teacher_start_row = current_row
                    day_start_row = current_row
                    current_day = None


                if current_day is not None and lesson['day'] != current_day:
                    if current_row - day_start_row > 1:
                        ws.merge_cells(start_row=day_start_row, start_column=2, end_row=current_row - 1, end_column=2)
                        cell = ws.cell(row=day_start_row, column=2)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    day_start_row = current_row

                ws.cell(row=current_row, column=1, value=lesson['teacher_clean'])
                ws.cell(row=current_row, column=2, value=lesson['day'])
                ws.cell(row=current_row, column=3, value=int(lesson['pair_number']))
                ws.cell(row=current_row, column=4, value=lesson['time'])
                ws.cell(row=current_row, column=5, value=lesson['week_type'])
                ws.cell(row=current_row, column=6, value=groups_str)
                ws.cell(row=current_row, column=7, value=subject_info)

                for col in range(1, 8):
                    cell = ws.cell(row=current_row, column=col)
                    if col == 1 or col == 6 or col == 7:
                        cell.alignment = Alignment(horizontal='left' if col == 7 else 'center', vertical='center')
                    else:
                        cell.alignment = Alignment(horizontal='center', vertical='center')

                current_teacher = lesson['teacher_clean']
                current_day = lesson['day']
                current_row += 1


            if current_row - day_start_row > 1:
                ws.merge_cells(start_row=day_start_row, start_column=2, end_row=current_row - 1, end_column=2)
                cell = ws.cell(row=day_start_row, column=2)
                cell.alignment = Alignment(horizontal='center', vertical='center')


            if current_row - teacher_start_row > 1:
                ws.merge_cells(start_row=teacher_start_row, start_column=1, end_row=current_row - 1, end_column=1)
                cell = ws.cell(row=teacher_start_row, column=1)
                cell.alignment = Alignment(horizontal='center', vertical='center')

            column_widths = {'A': 25, 'B': 18, 'C': 10, 'D': 18, 'E': 14, 'F': 20, 'G': 50}
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width

            wb.save(file_path)

            messagebox.showinfo("Успешно", f"Совместное расписание сохранено:\n{file_path}")

            try:
                if sys.platform == 'win32':
                    os.startfile(self.export_folder)
                elif sys.platform == 'darwin':
                    os.system(f'open "{self.export_folder}"')
                else:
                    os.system(f'xdg-open "{self.export_folder}"')
            except:
                pass

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл: {e}")

    def create_widgets(self):
        """Создаёт все элементы интерфейса"""

        top_frame = tk.Frame(self.root, bg="#2c3e50", height=50)
        top_frame.pack(fill=tk.X)
        top_frame.pack_propagate(False)

        self.title_label = tk.Label(top_frame, text="Генератор личных расписаний преподавателей",
                                    font=("Arial", 14, "bold"), fg="white", bg="#2c3e50")
        self.title_label.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        font_frame = tk.Frame(top_frame, bg="#2c3e50")
        font_frame.pack(side=tk.RIGHT, padx=15, pady=5)

        tk.Button(font_frame, text="A−", command=self.decrease_font_size,
                  bg="#34495e", fg="white", font=("Arial", 11, "bold"), width=3,
                  padx=5, pady=5).pack(side=tk.LEFT, padx=3)
        tk.Button(font_frame, text="A+", command=self.increase_font_size,
                  bg="#34495e", fg="white", font=("Arial", 11, "bold"), width=3,
                  padx=5, pady=5).pack(side=tk.LEFT, padx=3)

        # Кнопка "?" для справки
        help_btn = tk.Button(font_frame, text="?", command=self.show_help,
                             bg="#f39c12", fg="white", font=("Arial", 12, "bold"),
                             width=3, padx=5, pady=5)
        help_btn.pack(side=tk.LEFT, padx=3)

        main_panel = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashrelief=tk.RAISED, sashwidth=5)
        main_panel.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        left_frame = tk.Frame(main_panel, width=280)
        main_panel.add(left_frame, width=280)

        all_frame = tk.LabelFrame(left_frame, text="Все преподаватели", font=("Arial", 10, "bold"))
        all_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))

        search_frame = tk.Frame(all_frame)
        search_frame.pack(fill=tk.X, padx=5, pady=3)

        tk.Label(search_frame, text="Поиск:").pack(side=tk.LEFT)
        self.search_entry = tk.Entry(search_frame)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self.search_entry.bind("<KeyRelease>", self.filter_all_teachers)

        all_list_frame = tk.Frame(all_frame)
        all_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=3)

        scrollbar_all = tk.Scrollbar(all_list_frame)
        scrollbar_all.pack(side=tk.RIGHT, fill=tk.Y)

        self.all_teachers_listbox = tk.Listbox(all_list_frame, yscrollcommand=scrollbar_all.set,
                                               font=("Arial", 9), selectmode=tk.SINGLE)
        self.all_teachers_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_all.config(command=self.all_teachers_listbox.yview)

        all_btn_frame = tk.Frame(all_frame)
        all_btn_frame.pack(fill=tk.X, padx=5, pady=3)

        tk.Button(all_btn_frame, text="Открыть файл", command=self.open_teachers_file,
                  font=("Arial", 9), pady=5).pack(side=tk.LEFT, padx=2)
        tk.Button(all_btn_frame, text="Обновить", command=self.refresh_teachers,
                  font=("Arial", 9), pady=5).pack(side=tk.LEFT, padx=2)
        tk.Button(all_btn_frame, text="Удалить", command=self.delete_teacher,
                  font=("Arial", 9), pady=5).pack(side=tk.LEFT, padx=2)

        self.all_teachers_count_label = tk.Label(all_frame, text="Всего: 0", font=("Arial", 8))
        self.all_teachers_count_label.pack(anchor=tk.W, padx=5)

        add_btn_frame = tk.Frame(all_frame)
        add_btn_frame.pack(fill=tk.X, padx=5, pady=3)

        btn_add_all = tk.Button(add_btn_frame, text="Добавить все", command=self.add_all_teachers,
                                bg="#2ecc71", fg="white", font=("Arial", 9), pady=6, width=18)
        btn_add_all.pack(side=tk.LEFT, padx=2)
        btn_add_selected = tk.Button(add_btn_frame, text="Добавить одно", command=self.add_selected_teacher,
                                     bg="#3498db", fg="white", font=("Arial", 9), pady=6, width=18)
        btn_add_selected.pack(side=tk.LEFT, padx=2)

        selected_frame = tk.LabelFrame(left_frame, text="Выбранные преподаватели", font=("Arial", 10, "bold"))
        selected_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))

        selected_list_frame = tk.Frame(selected_frame)
        selected_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=3)

        scrollbar_sel = tk.Scrollbar(selected_list_frame)
        scrollbar_sel.pack(side=tk.RIGHT, fill=tk.Y)

        self.selected_teachers_listbox = tk.Listbox(selected_list_frame, yscrollcommand=scrollbar_sel.set,
                                                    font=("Arial", 9), selectmode=tk.SINGLE)
        self.selected_teachers_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_sel.config(command=self.selected_teachers_listbox.yview)

        sel_btn_frame = tk.Frame(selected_frame)
        sel_btn_frame.pack(fill=tk.X, padx=5, pady=3)

        tk.Button(sel_btn_frame, text="Удалить", command=self.remove_selected_teacher,
                  bg="#e74c3c", fg="white", font=("Arial", 9), pady=6, width=18).pack(side=tk.LEFT, padx=2)
        tk.Button(sel_btn_frame, text="Очистить все", command=self.clear_selected,
                  bg="#e67e22", fg="white", font=("Arial", 9), pady=6, width=18).pack(side=tk.LEFT, padx=2)

        self.selected_teachers_count_label = tk.Label(selected_frame, text="Выбрано: 0", font=("Arial", 8))
        self.selected_teachers_count_label.pack(anchor=tk.W, padx=5)

        right_frame = tk.Frame(main_panel)
        main_panel.add(right_frame)

        load_frame = tk.LabelFrame(right_frame, text="Загрузка файлов расписания", font=("Arial", 10, "bold"))
        load_frame.pack(fill=tk.X, pady=(0, 5))

        btn_load_frame = tk.Frame(load_frame)
        btn_load_frame.pack(fill=tk.X, pady=5, padx=5)

        tk.Button(btn_load_frame, text="Выбрать файлы", command=self.load_files,
                  bg="#3498db", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_load_frame, text="Подгрузить из папки", command=self.load_files_from_folder,
                  bg="#2ecc71", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_load_frame, text="Открыть папку", command=self.open_schedule_folder,
                  bg="#f39c12", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(btn_load_frame, text="Изменить папку", command=self.change_schedule_folder,
                  bg="#9b59b6", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        self.files_label = tk.Label(btn_load_frame, text="Файлов: 0", font=("Arial", 8))
        self.files_label.pack(side=tk.LEFT, padx=10)

        tk.Button(btn_load_frame, text="Очистить", command=self.clear_files,
                  bg="#e74c3c", fg="white", font=("Arial", 8), pady=6).pack(side=tk.RIGHT)

        self.schedule_folder_label = tk.Label(load_frame, text=f"Папка: {self.schedule_folder}",
                                              font=("Arial", 7), fg="gray")
        self.schedule_folder_label.pack(anchor=tk.W, padx=5, pady=2)

        self.files_listbox = tk.Listbox(load_frame, height=2, font=("Arial", 9))
        self.files_listbox.pack(fill=tk.X, padx=5, pady=3)

        generate_frame = tk.Frame(right_frame)
        generate_frame.pack(fill=tk.X, pady=5)

        self.generate_btn = tk.Button(generate_frame, text="Сгенерировать",
                                      command=self.generate_schedule, bg="#2ecc71", fg="white",
                                      font=("Arial", 12, "bold"), padx=20, pady=10)
        self.generate_btn.pack()

        progress_frame = tk.Frame(right_frame)
        progress_frame.pack(fill=tk.X, pady=2)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X)

        self.progress_label = tk.Label(progress_frame, text="", font=("Arial", 8))
        self.progress_label.pack()

        result_frame = tk.LabelFrame(right_frame, text="Результаты", font=("Arial", 10, "bold"))
        result_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 5))

        info_frame = tk.Frame(result_frame)
        info_frame.pack(fill=tk.X, padx=5, pady=2)

        self.result_info_label = tk.Label(info_frame, text="Найдено занятий: 0 | Преподавателей: 0", font=("Arial", 8))
        self.result_info_label.pack(side=tk.LEFT)

        tk.Button(info_frame, text="Очистить", command=self.clear_results,
                  bg="#e74c3c", fg="white", font=("Arial", 8), pady=4).pack(side=tk.RIGHT)

        tree_frame = tk.Frame(result_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=3)

        columns = ("Преподаватель", "№", "День", "Пара", "Время", "Группы", "Дисциплина", "Тип", "Ауд.", "Неделя")
        self.result_tree = ttk.Treeview(tree_frame, columns=columns, show="headings")

        col_widths = {
            "Преподаватель": 160,
            "№": 40,
            "День": 110,
            "Пара": 50,
            "Время": 110,
            "Группы": 110,
            "Дисциплина": 200,
            "Тип": 80,
            "Ауд.": 60,
            "Неделя": 110
        }

        for col in columns:
            self.result_tree.heading(col, text=col, anchor=tk.W)
            self.result_tree.column(col, width=col_widths.get(col, 80), anchor=tk.W, minwidth=30)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=28, font=("Arial", 9))
        style.configure("Treeview.Heading", font=("Arial", 9, "bold"))

        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.result_tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.result_tree.xview)
        self.result_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.result_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        bottom_frame = tk.Frame(right_frame)
        bottom_frame.pack(fill=tk.X, pady=3)

        export_btn_frame = tk.Frame(bottom_frame)
        export_btn_frame.pack(fill=tk.X, pady=2)

        tk.Button(export_btn_frame, text="Скачать отдельно по преподавателям",
                  command=self.export_individual, bg="#f39c12", fg="white",
                  font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(export_btn_frame, text="Скачать совместное для всех",
                  command=self.export_combined, bg="#9b59b6", fg="white",
                  font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        right_btn_frame = tk.Frame(export_btn_frame)
        right_btn_frame.pack(side=tk.RIGHT, padx=2)

        tk.Button(right_btn_frame, text="Изменить файл экспорта", command=self.change_export_file,
                  bg="#e67e22", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(right_btn_frame, text="Открыть папку экспорта", command=self.open_export_folder,
                  bg="#1abc9c", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)
        tk.Button(right_btn_frame, text="Документация", command=self.open_docs_folder,
                  bg="#34495e", fg="white", font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        self.export_folder_label = tk.Label(bottom_frame, text=f"Папка экспорта: {self.export_folder}",
                                            font=("Arial", 7), fg="gray")
        self.export_folder_label.pack(anchor=tk.W, padx=5, pady=2)

        self.all_buttons = []
        for widget in self.root.winfo_children():
            self._collect_buttons(widget)

    def _collect_buttons(self, widget):
        """Рекурсивно собирает все кнопки для обновления шрифта"""
        if isinstance(widget, tk.Button):
            self.all_buttons.append(widget)
        try:
            for child in widget.winfo_children():
                self._collect_buttons(child)
        except:
            pass


if __name__ == "__main__":
    root = tk.Tk()
    app = ScheduleApp(root)
    root.mainloop()