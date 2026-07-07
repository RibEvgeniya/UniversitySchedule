import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
import re
import sys
import json
import threading
import tempfile
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from collections import defaultdict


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
        self.create_directories()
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
                return
            except:
                pass
        self.schedule_folder = default_config["schedule_folder"]
        self.export_folder = default_config["export_folder"]
        self.save_config()

    def save_config(self):
        """Сохраняет конфигурацию в файл"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump({"schedule_folder": self.schedule_folder, "export_folder": self.export_folder}, f,
                          ensure_ascii=False, indent=2)
        except:
            pass

    def create_directories(self):
        """Создает необходимые директории"""
        for folder in [os.path.dirname(self.teachers_file_path), self.schedule_folder,
                       self.export_folder, self.docs_folder]:
            if not os.path.exists(folder):
                os.makedirs(folder)

    def init_teachers_file(self):
        """Создаёт файл со списком преподавателей, если его нет"""
        if not os.path.exists(self.teachers_file_path):
            pd.DataFrame(columns=["ФИО преподавателя"]).to_excel(self.teachers_file_path, index=False)

    def load_teachers_list(self):
        """Загружает список преподавателей из файла"""
        try:
            if os.path.exists(self.teachers_file_path):
                df = pd.read_excel(self.teachers_file_path)
                if "ФИО преподавателя" in df.columns:
                    self.all_teachers = [t for t in df["ФИО преподавателя"].dropna().astype(str).tolist() if t.strip()]
                    self.update_all_teachers_list()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить список преподавателей: {e}")

    def save_teachers_list(self):
        """Сохраняет список всех преподавателей в файл"""
        try:
            pd.DataFrame({"ФИО преподавателя": self.all_teachers}).to_excel(self.teachers_file_path, index=False)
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
        if not self.all_teachers:
            messagebox.showinfo("Информация", "Список преподавателей пуст")
            return
        added = sum(1 for t in self.all_teachers if t not in self.selected_teachers)
        if added:
            self.selected_teachers.extend([t for t in self.all_teachers if t not in self.selected_teachers])
            self.update_selected_teachers_list()
        else:
            messagebox.showinfo("Информация", "Все преподаватели уже выбраны")

    def remove_selected_teacher(self):
        selection = self.selected_teachers_listbox.curselection()
        if not selection:
            messagebox.showinfo("Информация", "Выберите преподавателя из списка выбранных")
            return
        teacher = self.selected_teachers_listbox.get(selection[0])
        if teacher in self.selected_teachers:
            self.selected_teachers.remove(teacher)
            self.update_selected_teachers_list()

    def clear_selected(self):
        self.selected_teachers = []
        self.update_selected_teachers_list()

    def delete_teacher(self):
        selection = self.all_teachers_listbox.curselection()
        if not selection:
            messagebox.showinfo("Информация", "Выберите преподавателя для удаления")
            return
        teacher = self.all_teachers_listbox.get(selection[0])
        if messagebox.askyesno("Подтверждение", f"Удалить преподавателя '{teacher}'?"):
            self.all_teachers.remove(teacher)
            if teacher in self.selected_teachers:
                self.selected_teachers.remove(teacher)
                self.update_selected_teachers_list()
            self.save_teachers_list()
            self.update_all_teachers_list()
            self.filter_all_teachers()

    def open_teachers_file(self):
        if os.path.exists(self.teachers_file_path):
            try:
                if sys.platform == 'win32':
                    os.startfile(self.teachers_file_path)
                else:
                    os.system(
                        f'open "{self.teachers_file_path}"' if sys.platform == 'darwin' else f'xdg-open "{self.teachers_file_path}"')
                messagebox.showinfo("Информация", "Файл открыт!\nПосле редактирования нажмите 'Обновить список'")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть файл: {e}")

    def refresh_teachers(self):
        self.load_teachers_list()
        self.filter_all_teachers()

    def load_files(self):
        files = filedialog.askopenfilenames(
            title="Выберите файлы расписания",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        for f in files:
            if f not in self.uploaded_files:
                self.uploaded_files.append(f)
                self.files_listbox.insert(tk.END, os.path.basename(f))
        self.files_label.config(text=f"Файлов: {len(self.uploaded_files)}")

    def load_files_from_folder(self):
        if not os.path.exists(self.schedule_folder):
            os.makedirs(self.schedule_folder)
            messagebox.showinfo("Информация", f"Папка создана:\n{self.schedule_folder}")
            return
        files = [f for f in os.listdir(self.schedule_folder) if f.endswith(('.xlsx', '.xls'))]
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
        if not os.path.exists(self.schedule_folder):
            os.makedirs(self.schedule_folder)
        try:
            if sys.platform == 'win32':
                os.startfile(self.schedule_folder)
            else:
                os.system(
                    f'open "{self.schedule_folder}"' if sys.platform == 'darwin' else f'xdg-open "{self.schedule_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def clear_files(self):
        self.uploaded_files = []
        self.files_listbox.delete(0, tk.END)
        self.files_label.config(text="Файлов: 0")

    def clear_results(self):
        self.all_lessons = []
        self.found_teachers = set()
        self.result_tree.delete(*self.result_tree.get_children())
        self.result_info_label.config(text="Найдено занятий: 0 | Преподавателей: 0")

    def generate_schedule(self):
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
        threading.Thread(target=self._search_teachers_thread, daemon=True).start()

    def _search_teachers_thread(self):
        try:
            all_lessons = []
            found_teachers = set()
            total_files = len(self.uploaded_files)

            for idx, file_path in enumerate(self.uploaded_files):
                with open(file_path, 'rb') as f:
                    lessons = self.parse_schedule_file(f.read(), os.path.basename(file_path), self.selected_teachers)
                all_lessons.extend(lessons)
                found_teachers.update(l['teacher_clean'] for l in lessons)

                progress = ((idx + 1) / total_files) * 100
                self.root.after(0, lambda p=progress: self.progress_var.set(p))
                self.root.after(0, lambda i=idx + 1: self.progress_label.config(
                    text=f"Обработано {i} из {total_files} файлов"))

            self.all_lessons = all_lessons
            self.found_teachers = found_teachers
            self.root.after(0, self._update_results)

        except Exception as e:
            error_msg = str(e)
            self.root.after(0, lambda: self._show_error_message(error_msg))
        finally:
            self.root.after(0, lambda: self.generate_btn.config(state=tk.NORMAL, text="Сгенерировать"))
            self.root.after(0, lambda: self.progress_label.config(text="Готово"))
            self.root.after(0, lambda: self.progress_var.set(100))

    def _show_error_message(self, error_msg):
        """Показывает сообщение об ошибке"""
        messagebox.showerror("Ошибка", f"Ошибка при генерации: {error_msg}")

    def expand_merged_cells(self, file_path, sheet_name):
        """Разбивает объединённые ячейки и возвращает DataFrame"""
        wb = load_workbook(file_path, data_only=True)
        sheet = wb[sheet_name]

        max_row = min(sheet.max_row, 150)
        max_col = min(sheet.max_column, 30)

        data = {}
        for row_idx in range(1, max_row + 1):
            for col_idx in range(1, max_col + 1):
                cell = sheet.cell(row=row_idx, column=col_idx)
                value = cell.value if cell.value is not None else ""
                data[(row_idx, col_idx)] = value

        merged_ranges = list(sheet.merged_cells.ranges)
        for merged_range in merged_ranges:
            if merged_range.min_row <= max_row and merged_range.min_col <= max_col:
                start_row = merged_range.min_row
                start_col = merged_range.min_col
                end_row = min(merged_range.max_row, max_row)
                end_col = min(merged_range.max_col, max_col)
                cell = sheet.cell(row=start_row, column=start_col)
                value = cell.value if cell.value is not None else ""
                for row_idx in range(start_row, end_row + 1):
                    for col_idx in range(start_col, end_col + 1):
                        data[(row_idx, col_idx)] = value

        df = pd.DataFrame(index=range(1, max_row + 1), columns=range(1, max_col + 1))
        for (r, c), v in data.items():
            if r <= max_row and c <= max_col:
                df.iloc[r - 1, c - 1] = v
        wb.close()
        return df.fillna("")

    def parse_schedule_file(self, file_bytes, file_name, teachers_list):
        """Парсит файл расписания простым перебором строк"""
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            tmp_file.write(file_bytes)
            tmp_file_path = tmp_file.name

        all_lessons = []

        teacher_search_dict = {}
        for teacher in teachers_list:
            if teacher.strip():
                parts = teacher.strip().split()
                if parts:
                    teacher_search_dict[parts[0].lower()] = {
                        'full_name': teacher,
                        'last_name': parts[0]
                    }

        try:
            wb = load_workbook(tmp_file_path, data_only=True)

            for sheet_name in wb.sheetnames:
                sheet = wb[sheet_name]

                df_expanded = self.expand_merged_cells(tmp_file_path, sheet_name)

                groups_row_idx = None

                for row_idx in range(min(len(df_expanded), 40)):
                    row_values = []
                    for col_idx in range(min(len(df_expanded.columns), 35)):
                        val = str(df_expanded.iloc[row_idx, col_idx]) if pd.notna(
                            df_expanded.iloc[row_idx, col_idx]) else ""
                        row_values.append(val)
                    row_str = ' '.join(row_values)

                    if "Направленность" in row_str and "специализация" in row_str:
                        groups_row_idx = row_idx
                        break

                if groups_row_idx is None:
                    continue

                day_col = 0
                pair_col = 2
                time_col = 4

                start_row = groups_row_idx + 2

                for row_idx in range(start_row, min(len(df_expanded), start_row + 100)):
                    for col_idx in range(min(len(df_expanded.columns), 35)):
                        cell_val = str(df_expanded.iloc[row_idx, col_idx]) if pd.notna(
                            df_expanded.iloc[row_idx, col_idx]) else ""

                        if not cell_val or cell_val == 'nan' or len(cell_val.strip()) < 5:
                            continue

                        for last_name_lower, teacher_info in teacher_search_dict.items():
                            if last_name_lower in cell_val.lower():
                                full_teacher_name = teacher_info['full_name']

                                teacher_pattern = re.escape(full_teacher_name)
                                match = re.search(rf'{teacher_pattern}(?:,?\s*(?:доцент|профессор|ст\.\s*преп\.?)?)?',
                                                  cell_val, re.IGNORECASE)

                                if match:
                                    subject = cell_val[:match.start()].strip()
                                    found_teacher = match.group(0).strip()
                                else:
                                    parts = full_teacher_name.split()
                                    if len(parts) >= 2:
                                        pattern = re.escape(parts[0]) + r'\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?'
                                        match2 = re.search(pattern, cell_val, re.IGNORECASE)
                                        if match2:
                                            subject = cell_val[:match2.start()].strip()
                                            found_teacher = match2.group(0).strip()
                                        else:
                                            pattern = re.escape(parts[0]) + r'\s+[А-ЯЁ]\.'
                                            match3 = re.search(pattern, cell_val, re.IGNORECASE)
                                            if match3:
                                                subject = cell_val[:match3.start()].strip()
                                                found_teacher = match3.group(0).strip()
                                            else:
                                                subject = cell_val
                                                found_teacher = full_teacher_name
                                    else:
                                        subject = cell_val
                                        found_teacher = full_teacher_name


                                if "Русский язык" in subject:
                                    continue

                                lesson_type_match = re.search(r'(лекция|лаб|п/?з|прак|семинар|КСРС)', cell_val,
                                                              re.IGNORECASE)
                                lesson_type = lesson_type_match.group(1) if lesson_type_match else ""

                                room_match = re.search(r'ауд\.\s*([A-Za-zА-Яа-я0-9]+)', cell_val)
                                room = room_match.group(1).strip() if room_match else ""

                                if lesson_type and lesson_type in subject:
                                    subject = subject.replace(lesson_type, "").strip()
                                subject = re.sub(r'\s+', ' ', subject).strip()
                                if not subject:
                                    subject = "Не определено"

                                group_val = str(df_expanded.iloc[groups_row_idx, col_idx]) if pd.notna(
                                    df_expanded.iloc[groups_row_idx, col_idx]) else ""
                                if not group_val or group_val == 'nan' or len(group_val.strip()) == 0:
                                    if col_idx + 1 < len(df_expanded.columns):
                                        group_val = str(df_expanded.iloc[groups_row_idx, col_idx + 1]) if pd.notna(
                                            df_expanded.iloc[groups_row_idx, col_idx + 1]) else ""
                                if not group_val or group_val == 'nan' or len(group_val.strip()) == 0:
                                    if col_idx - 1 >= 0:
                                        group_val = str(df_expanded.iloc[groups_row_idx, col_idx - 1]) if pd.notna(
                                            df_expanded.iloc[groups_row_idx, col_idx - 1]) else ""

                                group_name = group_val.strip() if group_val and group_val != 'nan' else ""
                                if not group_name:
                                    continue

                                day_val = str(df_expanded.iloc[row_idx, day_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, day_col]) else ""
                                if not day_val or day_val == 'nan':
                                    for check_row in range(row_idx - 1, start_row - 1, -1):
                                        if check_row < 0:
                                            break
                                        val = str(df_expanded.iloc[check_row, day_col]) if pd.notna(
                                            df_expanded.iloc[check_row, day_col]) else ""
                                        if val and val != 'nan' and len(val.strip()) > 0:
                                            days = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота',
                                                    'Воскресенье']
                                            day_abbr = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс']
                                            if val.strip() in days or val.strip() in day_abbr:
                                                day_val = val.strip()
                                                break

                                if not day_val or day_val == 'nan':
                                    continue

                                pair_val = str(df_expanded.iloc[row_idx, pair_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, pair_col]) else ""
                                if not pair_val or pair_val == 'nan':
                                    for check_row in range(row_idx - 1, start_row - 1, -1):
                                        if check_row < 0:
                                            break
                                        val = str(df_expanded.iloc[check_row, pair_col]) if pd.notna(
                                            df_expanded.iloc[check_row, pair_col]) else ""
                                        if val and val != 'nan' and len(val.strip()) > 0:
                                            if re.search(r'^(\d+)$', val.strip()):
                                                pair_val = val.strip()
                                                break

                                if not pair_val or pair_val == 'nan':
                                    continue

                                time_val = str(df_expanded.iloc[row_idx, time_col]) if pd.notna(
                                    df_expanded.iloc[row_idx, time_col]) else ""
                                if not time_val or time_val == 'nan':
                                    for check_row in range(row_idx - 1, start_row - 1, -1):
                                        if check_row < 0:
                                            break
                                        val = str(df_expanded.iloc[check_row, time_col]) if pd.notna(
                                            df_expanded.iloc[check_row, time_col]) else ""
                                        if val and val != 'nan' and len(val.strip()) > 0:
                                            if ':' in val and '-' in val:
                                                time_val = val.strip()
                                                break

                                if not time_val or time_val == 'nan':
                                    continue

                                week_type = "знаменатель"

                                next_row_idx = row_idx + 1
                                if next_row_idx < len(df_expanded):
                                    next_day_val = str(df_expanded.iloc[next_row_idx, day_col]) if pd.notna(
                                        df_expanded.iloc[next_row_idx, day_col]) else ""
                                    next_pair_val = str(df_expanded.iloc[next_row_idx, pair_col]) if pd.notna(
                                        df_expanded.iloc[next_row_idx, pair_col]) else ""

                                    if next_day_val and next_day_val != 'nan' and next_pair_val and next_pair_val != 'nan':
                                        if next_day_val.strip() == day_val and next_pair_val.strip() == pair_val:
                                            week_type = "числитель"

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
        except Exception as e:
            print(f"Ошибка при парсинге файла {file_name}: {e}")
        finally:
            try:
                os.unlink(tmp_file_path)
            except:
                pass

        # Группировка по общим полям (кроме группы)
        grouped_by_common = {}
        for lesson in all_lessons:
            key = (
                lesson['day'],
                lesson['pair_number'],
                lesson['time'],
                lesson['subject'],
                lesson['teacher_clean'],
                lesson['lesson_type'],
                lesson['room'],
                lesson['week_type']
            )

            if key not in grouped_by_common:
                grouped_by_common[key] = {
                    'day': lesson['day'],
                    'pair_number': lesson['pair_number'],
                    'time': lesson['time'],
                    'subject': lesson['subject'],
                    'teacher': lesson['teacher'],
                    'teacher_clean': lesson['teacher_clean'],
                    'lesson_type': lesson['lesson_type'],
                    'room': lesson['room'],
                    'week_type': lesson['week_type'],
                    'groups': set(),
                    'full_text': lesson['full_text'],
                    'sheet': lesson['sheet'],
                    'file_name': lesson['file_name']
                }

            grouped_by_common[key]['groups'].add(lesson['group'])

        temp_lessons = []
        for key, val in grouped_by_common.items():
            groups_list = sorted(val['groups'])
            groups_str = ', '.join(groups_list)

            temp_lessons.append({
                'day': val['day'],
                'pair_number': val['pair_number'],
                'time': val['time'],
                'group': groups_str,
                'subject': val['subject'],
                'teacher': val['teacher'],
                'teacher_clean': val['teacher_clean'],
                'lesson_type': val['lesson_type'],
                'room': val['room'],
                'week_type': val['week_type'],
                'full_text': val['full_text'],
                'sheet': val['sheet'],
                'file_name': val['file_name']
            })

        # Группировка по всем полям (включая группы) для объединения числителя/знаменателя
        grouped_by_week = {}
        for lesson in temp_lessons:
            key = (
                lesson['day'],
                lesson['pair_number'],
                lesson['time'],
                lesson['group'],
                lesson['subject'],
                lesson['teacher_clean'],
                lesson['lesson_type'],
                lesson['room']
            )

            if key not in grouped_by_week:
                grouped_by_week[key] = {
                    'day': lesson['day'],
                    'pair_number': lesson['pair_number'],
                    'time': lesson['time'],
                    'group': lesson['group'],
                    'subject': lesson['subject'],
                    'teacher': lesson['teacher'],
                    'teacher_clean': lesson['teacher_clean'],
                    'lesson_type': lesson['lesson_type'],
                    'room': lesson['room'],
                    'week_types': set(),
                    'full_text': lesson['full_text'],
                    'sheet': lesson['sheet'],
                    'file_name': lesson['file_name']
                }

            grouped_by_week[key]['week_types'].add(lesson['week_type'])

        final_lessons = []
        for key, val in grouped_by_week.items():
            week_types = sorted(val['week_types'])
            if len(week_types) == 2 and "числитель" in week_types and "знаменатель" in week_types:
                week_type = "Все"
            else:
                week_type = ', '.join(week_types)

            final_lessons.append({
                'day': val['day'],
                'pair_number': val['pair_number'],
                'time': val['time'],
                'group': val['group'],
                'subject': val['subject'],
                'teacher': val['teacher'],
                'teacher_clean': val['teacher_clean'],
                'lesson_type': val['lesson_type'],
                'room': val['room'],
                'week_type': week_type,
                'full_text': val['full_text'],
                'sheet': val['sheet'],
                'file_name': val['file_name']
            })

        return final_lessons

    def _update_results(self):
        self.result_tree.delete(*self.result_tree.get_children())
        if not self.all_lessons:
            self.result_info_label.config(text="Найдено занятий: 0 | Преподавателей: 0")
            return

        day_order = {'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4, 'Пятница': 5, 'Суббота': 6,
                     'Воскресенье': 7}

        teacher_lessons = {}
        for lesson in self.all_lessons:
            teacher_lessons.setdefault(lesson['teacher_clean'], []).append(lesson)

        for teacher in sorted(teacher_lessons.keys()):
            lessons_sorted = sorted(teacher_lessons[teacher],
                                    key=lambda x: (day_order.get(x['day'], 99), int(x['pair_number'])))
            for i, lesson in enumerate(lessons_sorted, 1):
                self.result_tree.insert("", tk.END, values=(
                    lesson['teacher_clean'], i, lesson['day'], lesson['pair_number'],
                    lesson['time'], lesson['group'], lesson['subject'],
                    lesson['lesson_type'], lesson['room'], lesson['week_type']
                ))

        self.result_info_label.config(
            text=f"Найдено занятий: {len(self.all_lessons)} | Преподавателей: {len(self.found_teachers)}")

    def _export_lessons_to_path(self, lessons, teacher_name, file_path):
        """Экспортирует занятия в Excel для отдельного преподавателя"""
        try:
            day_order = {
                'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4,
                'Пятница': 5, 'Суббота': 6, 'Воскресенье': 7,
                'Пн': 1, 'Вт': 2, 'Ср': 3, 'Чт': 4, 'Пт': 5, 'Сб': 6, 'Вс': 7
            }

            filtered_lessons = [l for l in lessons if "Русский язык" not in l.get('subject', '')]
            sorted_lessons = sorted(filtered_lessons,
                                    key=lambda x: (day_order.get(x['day'], 99), int(x['pair_number'])))

            from openpyxl import Workbook

            wb = Workbook()
            ws = wb.active
            ws.title = "Расписание"

            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'),
                                 bottom=Side(style='thin'))

            base_color = "E2EFDA"
            numerator_color = "FDE4D0"
            denominator_color = "FFF2CC"
            empty_color = "FFFFFF"
            header_color = "2E75B6"
            blue_color = "4472C4"

            title_font = Font(bold=True, size=18)
            header_font = Font(bold=True, size=14, color="FFFFFF")
            bold_large_font = Font(bold=True, size=14, color="FFFFFF")
            normal_font = Font(size=12)


            title_cell = ws.cell(row=1, column=1, value=f"Расписание преподавателя: {teacher_name}")
            title_cell.font = title_font
            ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=5)
            title_cell.alignment = Alignment(horizontal='center', vertical='center')
            title_cell.border = thin_border


            headers = ['День', 'Пара', 'Время', 'Группы', 'Дисциплина']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=4, column=col, value=header)
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
                cell.border = thin_border
                ws.merge_cells(start_row=4, start_column=col, end_row=5, end_column=col)


            grouped = defaultdict(list)
            for lesson in sorted_lessons:
                key = (lesson['day'], int(lesson['pair_number']), lesson['time'])
                grouped[key].append(lesson)

            current_row = 6
            row_data = []
            sorted_keys = sorted(grouped.keys(), key=lambda x: (day_order.get(x[0], 99), x[1]))

            for key in sorted_keys:
                day, pair_num, time = key
                lessons_in_group = grouped[key]


                numerator_lessons = [l for l in lessons_in_group if l.get('week_type') == 'числитель']
                denominator_lessons = [l for l in lessons_in_group if l.get('week_type') == 'знаменатель']
                all_lessons = [l for l in lessons_in_group if l.get('week_type') == 'Все']

                row_data.append({
                    'row': current_row,
                    'day': day,
                    'pair_num': pair_num,
                    'time': time,
                    'numerator': numerator_lessons[0] if numerator_lessons else None,
                    'denominator': denominator_lessons[0] if denominator_lessons else None,
                    'all': all_lessons[0] if all_lessons else None
                })

                blue_fill = PatternFill(start_color=blue_color, end_color=blue_color, fill_type="solid")


                for col, val in [(1, day), (2, pair_num), (3, time)]:
                    cell = ws.cell(row=current_row, column=col, value=val)
                    cell.font = bold_large_font
                    cell.fill = blue_fill
                    cell.border = thin_border
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


                def get_groups(lesson):
                    if not lesson:
                        return ""
                    # Проверяем поле 'groups'
                    if 'groups' in lesson and lesson['groups']:
                        return lesson['groups']
                    # Проверяем поле 'group'
                    if 'group' in lesson and lesson['group']:
                        return lesson['group']
                    # Проверяем поле 'group_name'
                    if 'group_name' in lesson and lesson['group_name']:
                        return lesson['group_name']
                    return ""


                if all_lessons:
                    lesson = all_lessons[0]
                    groups_str = get_groups(lesson)

                    discipline_text = lesson.get('subject', '')
                    if lesson.get('lesson_type'):
                        discipline_text += f" ({lesson['lesson_type']})"
                    if lesson.get('room'):
                        discipline_text += f"\nАуд. {lesson['room']}"
                    if groups_str:
                        discipline_text += f"\nГруппы: {groups_str}"


                    cell = ws.cell(row=current_row, column=4, value=groups_str)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=base_color, end_color=base_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border
                    ws.merge_cells(start_row=current_row, start_column=4, end_row=current_row + 1, end_column=4)


                    cell = ws.cell(row=current_row, column=5, value=discipline_text)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=base_color, end_color=base_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border
                    ws.merge_cells(start_row=current_row, start_column=5, end_row=current_row + 1, end_column=5)


                elif numerator_lessons and denominator_lessons:
                    num_lesson = numerator_lessons[0]
                    den_lesson = denominator_lessons[0]

                    num_groups = get_groups(num_lesson)
                    den_groups = get_groups(den_lesson)


                    num_text = num_lesson.get('subject', '')
                    if num_lesson.get('lesson_type'):
                        num_text += f" ({num_lesson['lesson_type']})"
                    if num_lesson.get('room'):
                        num_text += f"\nАуд. {num_lesson['room']}"
                    if num_groups:
                        num_text += f"\nГруппы: {num_groups}"


                    den_text = den_lesson.get('subject', '')
                    if den_lesson.get('lesson_type'):
                        den_text += f" ({den_lesson['lesson_type']})"
                    if den_lesson.get('room'):
                        den_text += f"\nАуд. {den_lesson['room']}"
                    if den_groups:
                        den_text += f"\nГруппы: {den_groups}"


                    cell = ws.cell(row=current_row, column=4, value=num_groups)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=numerator_color, end_color=numerator_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                    cell = ws.cell(row=current_row, column=5, value=num_text)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=numerator_color, end_color=numerator_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border


                    cell = ws.cell(row=current_row + 1, column=4, value=den_groups)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=denominator_color, end_color=denominator_color,
                                            fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                    cell = ws.cell(row=current_row + 1, column=5, value=den_text)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=denominator_color, end_color=denominator_color,
                                            fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border


                elif numerator_lessons:
                    lesson = numerator_lessons[0]
                    groups_str = get_groups(lesson)

                    discipline_text = lesson.get('subject', '')
                    if lesson.get('lesson_type'):
                        discipline_text += f" ({lesson['lesson_type']})"
                    if lesson.get('room'):
                        discipline_text += f"\nАуд. {lesson['room']}"
                    if groups_str:
                        discipline_text += f"\nГруппы: {groups_str}"


                    cell = ws.cell(row=current_row, column=4, value=groups_str)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=numerator_color, end_color=numerator_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                    cell = ws.cell(row=current_row, column=5, value=discipline_text)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=numerator_color, end_color=numerator_color, fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border


                    cell = ws.cell(row=current_row + 1, column=4, value="")
                    cell.fill = PatternFill(start_color=empty_color, end_color=empty_color, fill_type="solid")
                    cell.border = thin_border

                    cell = ws.cell(row=current_row + 1, column=5, value="")
                    cell.fill = PatternFill(start_color=empty_color, end_color=empty_color, fill_type="solid")
                    cell.border = thin_border


                elif denominator_lessons:
                    lesson = denominator_lessons[0]
                    groups_str = get_groups(lesson)

                    discipline_text = lesson.get('subject', '')
                    if lesson.get('lesson_type'):
                        discipline_text += f" ({lesson['lesson_type']})"
                    if lesson.get('room'):
                        discipline_text += f"\nАуд. {lesson['room']}"
                    if groups_str:
                        discipline_text += f"\nГруппы: {groups_str}"


                    cell = ws.cell(row=current_row, column=4, value="")
                    cell.fill = PatternFill(start_color=empty_color, end_color=empty_color, fill_type="solid")
                    cell.border = thin_border

                    cell = ws.cell(row=current_row, column=5, value="")
                    cell.fill = PatternFill(start_color=empty_color, end_color=empty_color, fill_type="solid")
                    cell.border = thin_border


                    cell = ws.cell(row=current_row + 1, column=4, value=groups_str)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=denominator_color, end_color=denominator_color,
                                            fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                    cell = ws.cell(row=current_row + 1, column=5, value=discipline_text)
                    cell.font = normal_font
                    cell.fill = PatternFill(start_color=denominator_color, end_color=denominator_color,
                                            fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                current_row += 2


            for item in row_data:
                row = item['row']
                for col in [1, 2, 3]:
                    try:
                        ws.merge_cells(start_row=row, start_column=col, end_row=row + 1, end_column=col)
                    except:
                        pass


            day_groups = []
            current_day = None
            start_row = 6
            for item in row_data:
                row = item['row']
                day = item['day']
                if current_day is None:
                    current_day = day
                    start_row = row
                elif day != current_day:
                    end_row = row - 2
                    if (end_row - start_row + 1) % 2 != 0:
                        end_row += 1
                    day_groups.append((start_row, end_row, current_day))
                    current_day = day
                    start_row = row

            if current_day is not None:
                end_row = row_data[-1]['row']
                if (end_row - start_row + 1) % 2 != 0:
                    end_row += 1
                day_groups.append((start_row, end_row, current_day))

            for start, end, day in day_groups:
                if start < end:
                    try:
                        for r in range(start, end + 1, 2):
                            try:
                                ws.unmerge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=1)
                            except:
                                pass
                        ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
                        cell = ws.cell(row=start, column=1)
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = thin_border
                    except:
                        pass


            max_height = 0
            for row in range(6, current_row):
                max_lines = 1
                for col in range(1, 6):
                    cell = ws.cell(row=row, column=col)
                    if cell.value:
                        lines = str(cell.value).count('\n') + 1
                        if lines > max_lines:
                            max_lines = lines
                    if row + 1 < current_row:
                        cell_bottom = ws.cell(row=row + 1, column=col)
                        if cell_bottom.value:
                            lines = str(cell_bottom.value).count('\n') + 1
                            if lines > max_lines:
                                max_lines = lines
                height = 30 + (max_lines - 1) * 15 + 10
                if height > max_height:
                    max_height = height

            for row in range(6, current_row):
                ws.row_dimensions[row].height = max_height
                if row + 1 < current_row:
                    ws.row_dimensions[row + 1].height = max_height


            column_widths = {'A': 20, 'B': 10, 'C': 18, 'D': 25, 'E': 55}
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width

            wb.save(file_path)

        except Exception as e:
            raise e

    def export_combined(self):
        """Экспортирует совместное расписание для всех выбранных преподавателей"""
        if not self.all_lessons:
            messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
            return

        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)

        teacher_names = sorted(self.found_teachers)
        if not teacher_names:
            messagebox.showwarning("Предупреждение", "Нет найденных преподавателей")
            return

        file_name = f"Совместное_расписание_кафедры.xlsx"
        file_path = os.path.join(self.export_folder, file_name)

        counter = 1
        while os.path.exists(file_path):
            file_name = f"Совместное_расписание_кафедры_{counter}.xlsx"
            file_path = os.path.join(self.export_folder, file_name)
            counter += 1

        try:
            day_order = {
                'Понедельник': 1, 'Вторник': 2, 'Среда': 3, 'Четверг': 4,
                'Пятница': 5, 'Суббота': 6, 'Воскресенье': 7,
                'Пн': 1, 'Вт': 2, 'Ср': 3, 'Чт': 4, 'Пт': 5, 'Сб': 6, 'Вс': 7
            }

            filtered_lessons = [l for l in self.all_lessons if "Русский язык" not in l.get('subject', '')]

            from openpyxl import Workbook

            wb = Workbook()
            ws = wb.active
            ws.title = "Расписание"

            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'),
                                 bottom=Side(style='thin'))

            base_color = "E2EFDA"
            numerator_color = "FDE4D0"
            denominator_color = "FFF2CC"
            empty_color = "FFFFFF"
            header_color = "2E75B6"
            blue_color = "4472C4"

            title_font = Font(bold=True, size=24)
            header_font = Font(bold=True, size=18, color="FFFFFF")
            bold_large_font = Font(bold=True, size=18, color="FFFFFF")
            normal_font = Font(size=16)


            title_cell = ws.cell(row=1, column=1, value=f"Совместное расписание")
            title_cell.font = title_font
            ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=3 + len(teacher_names))
            title_cell.alignment = Alignment(horizontal='center', vertical='center')
            title_cell.border = thin_border


            headers = ['День', 'Пара', 'Время'] + teacher_names
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=4, column=col, value=header)
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
                cell.border = thin_border
                ws.merge_cells(start_row=4, start_column=col, end_row=5, end_column=col)


            def get_groups(lesson):
                if not lesson:
                    return ""
                if 'groups' in lesson and lesson['groups']:
                    return lesson['groups']
                if 'group' in lesson and lesson['group']:
                    return lesson['group']
                if 'group_name' in lesson and lesson['group_name']:
                    return lesson['group_name']
                return ""


            grouped = defaultdict(list)
            for lesson in filtered_lessons:
                key = (lesson['day'], int(lesson['pair_number']), lesson['time'])
                grouped[key].append(lesson)

            current_row = 6
            row_data = []
            sorted_keys = sorted(grouped.keys(), key=lambda x: (day_order.get(x[0], 99), x[1]))

            for key in sorted_keys:
                day, pair_num, time = key
                lessons_in_group = grouped[key]
                row_data.append({
                    'row': current_row,
                    'day': day,
                    'pair_num': pair_num,
                    'time': time,
                    'lessons': lessons_in_group
                })

                blue_fill = PatternFill(start_color=blue_color, end_color=blue_color, fill_type="solid")

                for col, val in [(1, day), (2, pair_num), (3, time)]:
                    cell = ws.cell(row=current_row, column=col, value=val)
                    cell.font = bold_large_font
                    cell.fill = blue_fill
                    cell.border = thin_border
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


                col = 4
                for teacher in teacher_names:
                    teacher_lessons = [l for l in lessons_in_group if l['teacher_clean'] == teacher]

                    if not teacher_lessons:
                        cell = ws.cell(row=current_row, column=col, value="")
                        cell.fill = PatternFill(start_color=empty_color, end_color=empty_color, fill_type="solid")
                        cell.border = thin_border
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        ws.merge_cells(start_row=current_row, start_column=col, end_row=current_row + 1, end_column=col)
                    else:
                        # Разделяем на числитель и знаменатель
                        num = [l for l in teacher_lessons if l.get('week_type') == 'числитель']
                        den = [l for l in teacher_lessons if l.get('week_type') == 'знаменатель']
                        all_type = [l for l in teacher_lessons if l.get('week_type') == 'Все']

                        if all_type:
                            lesson = all_type[0]
                            groups_str = get_groups(lesson)

                            text = lesson.get('subject', '')
                            if lesson.get('lesson_type'):
                                text += f" ({lesson['lesson_type']})"
                            if lesson.get('room'):
                                text += f"\nАуд. {lesson['room']}"
                            if groups_str:
                                text += f"\nГруппы: {groups_str}"

                            cell = ws.cell(row=current_row, column=col, value=text)
                            cell.font = normal_font
                            cell.fill = PatternFill(start_color=base_color, end_color=base_color, fill_type="solid")
                            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                            cell.border = thin_border
                            ws.merge_cells(start_row=current_row, start_column=col, end_row=current_row + 1,
                                           end_column=col)

                        elif num and den:
                            num_lesson = num[0]
                            den_lesson = den[0]

                            num_groups = get_groups(num_lesson)
                            den_groups = get_groups(den_lesson)

                            num_text = num_lesson.get('subject', '')
                            if num_lesson.get('lesson_type'):
                                num_text += f" ({num_lesson['lesson_type']})"
                            if num_lesson.get('room'):
                                num_text += f"\nАуд. {num_lesson['room']}"
                            if num_groups:
                                num_text += f"\nГруппы: {num_groups}"

                            den_text = den_lesson.get('subject', '')
                            if den_lesson.get('lesson_type'):
                                den_text += f" ({den_lesson['lesson_type']})"
                            if den_lesson.get('room'):
                                den_text += f"\nАуд. {den_lesson['room']}"
                            if den_groups:
                                den_text += f"\nГруппы: {den_groups}"


                            cell_top = ws.cell(row=current_row, column=col, value=num_text)
                            cell_top.font = normal_font
                            cell_top.fill = PatternFill(start_color=numerator_color, end_color=numerator_color,
                                                        fill_type="solid")
                            cell_top.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                            cell_top.border = thin_border


                            cell_bottom = ws.cell(row=current_row + 1, column=col, value=den_text)
                            cell_bottom.font = normal_font
                            cell_bottom.fill = PatternFill(start_color=denominator_color,
                                                           end_color=denominator_color, fill_type="solid")
                            cell_bottom.alignment = Alignment(horizontal='center', vertical='center',
                                                              wrap_text=True)
                            cell_bottom.border = thin_border

                        elif num:
                            lesson = num[0]
                            groups_str = get_groups(lesson)

                            text = lesson.get('subject', '')
                            if lesson.get('lesson_type'):
                                text += f" ({lesson['lesson_type']})"
                            if lesson.get('room'):
                                text += f"\nАуд. {lesson['room']}"
                            if groups_str:
                                text += f"\nГруппы: {groups_str}"

                            cell_top = ws.cell(row=current_row, column=col, value=text)
                            cell_top.font = normal_font
                            cell_top.fill = PatternFill(start_color=numerator_color, end_color=numerator_color,
                                                        fill_type="solid")
                            cell_top.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                            cell_top.border = thin_border

                            cell_bottom = ws.cell(row=current_row + 1, column=col, value="")
                            cell_bottom.fill = PatternFill(start_color=empty_color, end_color=empty_color,
                                                           fill_type="solid")
                            cell_bottom.border = thin_border
                            cell_bottom.alignment = Alignment(horizontal='center', vertical='center',
                                                              wrap_text=True)

                        elif den:
                            lesson = den[0]
                            groups_str = get_groups(lesson)

                            text = lesson.get('subject', '')
                            if lesson.get('lesson_type'):
                                text += f" ({lesson['lesson_type']})"
                            if lesson.get('room'):
                                text += f"\nАуд. {lesson['room']}"
                            if groups_str:
                                text += f"\nГруппы: {groups_str}"

                            cell_top = ws.cell(row=current_row, column=col, value="")
                            cell_top.fill = PatternFill(start_color=empty_color, end_color=empty_color,
                                                        fill_type="solid")
                            cell_top.border = thin_border
                            cell_top.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

                            cell_bottom = ws.cell(row=current_row + 1, column=col, value=text)
                            cell_bottom.font = normal_font
                            cell_bottom.fill = PatternFill(start_color=denominator_color,
                                                           end_color=denominator_color, fill_type="solid")
                            cell_bottom.alignment = Alignment(horizontal='center', vertical='center',
                                                              wrap_text=True)
                            cell_bottom.border = thin_border

                    col += 1

                current_row += 2


            for item in row_data:
                row = item['row']
                for col in [2, 3]:
                    ws.merge_cells(start_row=row, start_column=col, end_row=row + 1, end_column=col)
                    cell = ws.cell(row=row, column=col)
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border


            day_groups = []
            current_day = None
            start_row = 6
            for item in row_data:
                row = item['row']
                day = item['day']
                if current_day is None:
                    current_day = day
                    start_row = row
                elif day != current_day:
                    end_row = row - 2
                    if (end_row - start_row + 1) % 2 != 0:
                        end_row += 1
                    day_groups.append((start_row, end_row, current_day))
                    current_day = day
                    start_row = row

            if current_day is not None:
                end_row = row_data[-1]['row']
                if (end_row - start_row + 1) % 2 != 0:
                    end_row += 1
                day_groups.append((start_row, end_row, current_day))

            for start, end, day in day_groups:
                if start < end:
                    try:
                        for r in range(start, end + 1, 2):
                            try:
                                ws.unmerge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=1)
                            except:
                                pass
                        ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
                        cell = ws.cell(row=start, column=1)
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = thin_border
                    except:
                        pass


            max_height = 0
            for row in range(6, current_row):
                max_lines = 1
                for col in range(1, 3 + len(teacher_names)):
                    cell = ws.cell(row=row, column=col)
                    if cell.value:
                        lines = str(cell.value).count('\n') + 1
                        if lines > max_lines:
                            max_lines = lines
                    if row + 1 < current_row:
                        cell_bottom = ws.cell(row=row + 1, column=col)
                        if cell_bottom.value:
                            lines = str(cell_bottom.value).count('\n') + 1
                            if lines > max_lines:
                                max_lines = lines
                height = 30 + (max_lines - 1) * 15 + 12
                if height > max_height:
                    max_height = height

            for row in range(6, current_row):
                ws.row_dimensions[row].height = max_height
                if row + 1 < current_row:
                    ws.row_dimensions[row + 1].height = max_height


            ws.column_dimensions[get_column_letter(1)].width = 22
            ws.column_dimensions[get_column_letter(2)].width = 10
            ws.column_dimensions[get_column_letter(3)].width = 15
            for col in range(4, 4 + len(teacher_names)):
                ws.column_dimensions[get_column_letter(col)].width = 55

            wb.save(file_path)

            messagebox.showinfo("Успешно", f"Совместное расписание сохранено:\n{file_path}")

            try:
                if sys.platform == 'win32':
                    os.startfile(self.export_folder)
                else:
                    os.system(
                        f'open "{self.export_folder}"' if sys.platform == 'darwin' else f'xdg-open "{self.export_folder}"')
            except:
                pass

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл: {e}")

    def export_individual(self):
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
                else:
                    os.system(
                        f'open "{self.export_folder}"' if sys.platform == 'darwin' else f'xdg-open "{self.export_folder}"')
            except:
                pass
        else:
            messagebox.showwarning("Предупреждение", "Не найдено занятий для экспорта")

    def change_schedule_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с расписаниями", initialdir=self.schedule_folder)
        if folder:
            self.schedule_folder = folder
            self.save_config()
            self.schedule_folder_label.config(text=f"Папка: {self.schedule_folder}")

    def change_export_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку для экспорта", initialdir=self.export_folder)
        if folder:
            self.export_folder = folder
            self.save_config()
            self.export_folder_label.config(text=f"Папка экспорта: {self.export_folder}")

    def open_export_folder(self):
        if not os.path.exists(self.export_folder):
            os.makedirs(self.export_folder)
        try:
            if sys.platform == 'win32':
                os.startfile(self.export_folder)
            else:
                os.system(
                    f'open "{self.export_folder}"' if sys.platform == 'darwin' else f'xdg-open "{self.export_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def open_docs_folder(self):
        if not os.path.exists(self.docs_folder):
            os.makedirs(self.docs_folder)
        try:
            if sys.platform == 'win32':
                os.startfile(self.docs_folder)
            else:
                os.system(
                    f'open "{self.docs_folder}"' if sys.platform == 'darwin' else f'xdg-open "{self.docs_folder}"')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")

    def increase_font_size(self):
        self.current_font_size += 1
        self.update_all_fonts()

    def decrease_font_size(self):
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

        self._update_widget_fonts(self.root, font_sizes)

        style = ttk.Style()
        style.configure("Treeview", rowheight=font_sizes['tree'] + 16, font=("Arial", font_sizes['tree']))
        style.configure("Treeview.Heading", font=("Arial", font_sizes['tree'], "bold"))

    def _update_widget_fonts(self, widget, font_sizes):
        """Обновляет шрифты всех виджетов"""
        if isinstance(widget, tk.LabelFrame):
            widget.config(font=("Arial", font_sizes['heading'], "bold"))
        elif isinstance(widget, tk.Label):
            if widget.cget('text') and 'Папка' not in widget.cget('text'):
                widget.config(font=("Arial", font_sizes['normal']))
            else:
                widget.config(font=("Arial", font_sizes['small']))
        elif isinstance(widget, tk.Button):
            widget.config(font=("Arial", font_sizes['button']))
        elif isinstance(widget, tk.Entry):
            widget.config(font=("Arial", font_sizes['normal']))
        elif isinstance(widget, tk.Listbox):
            widget.config(font=("Arial", font_sizes['listbox']))
        elif isinstance(widget, ttk.Treeview):
            style = ttk.Style()
            style.configure("Treeview", rowheight=font_sizes['tree'] + 16, font=("Arial", font_sizes['tree']))
            style.configure("Treeview.Heading", font=("Arial", font_sizes['tree'], "bold"))

        try:
            for child in widget.winfo_children():
                self._update_widget_fonts(child, font_sizes)
        except:
            pass

    def show_help(self):
        help_window = tk.Toplevel(self.root)
        help_window.title("Инструкция по использованию")
        help_window.geometry("600x500")

        tk.Label(help_window, text="Инструкция по использованию приложения", font=("Arial", 14, "bold")).pack(pady=10)

        text_frame = tk.Frame(help_window)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        scrollbar = tk.Scrollbar(text_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        help_text = tk.Text(text_frame, yscrollcommand=scrollbar.set, wrap=tk.WORD, font=("Arial", 10))
        help_text.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=help_text.yview)

        help_text.insert(tk.END, """
        ИНСТРУКЦИЯ ПО ИСПОЛЬЗОВАНИЮ
        ============================
        1. РАБОТА СО СПИСКОМ ПРЕПОДАВАТЕЛЕЙ
        - Все преподаватели загружаются из файла "Преподаватели_кафедры.xlsx"
        - Для добавления преподавателя откройте файл через кнопку "Открыть файл"
        - После редактирования нажмите "Обновить" для обновления списка

        2. ВЫБОР ПРЕПОДАВАТЕЛЕЙ
        - Выберите преподавателя из левого верхнего списка и нажмите "Добавить одного" для добавления одного преподавателя в список выбранных
        - Для добавления всех преподавателей в "Выбранные" нажмите "Добавить все"
        - Для удаления преподавателя из выбранных выберите его и нажмите "Удалить одного"
        - Для очищения всего списка выбранных преподавателей нажмите "Очистить все"

        3. ЗАГРУЗКА РАСПИСАНИЙ
        - Нажмите "Выбрать файлы" для загрузки отдельных файлов расписаний
        - Нажмите "Подгрузить из папки" для загрузки всех файлов из определенной папки
        - Нажмите "Открыть папку" в верхней части для открытия папки, в которой находятся расписания по направлениям
        - Нажмите "Изменить папку" в верхней части для изменения папки, в которой хранятся расписания по направлениям

        4. ГЕНЕРАЦИЯ РАСПИСАНИЯ
        - После загрузки файлов и выбора преподавателей нажмите "Сгенерировать"
        - Результаты отображаются в таблице ниже

        5. ЭКСПОРТ
        - Нажмите"Скачать отдельно по преподавателям" для создания отдельных файлов расписания для каждого преподавателя из списка выбранных
        - Нажмите "Скачать совместное для всех" для создания одного общего расписания для всех преподавателей из списка выбранных
        - Нажмите "Открыть папку" в нижней части для открытия папки, в которой хранятся все файлы расписаний преподавателей
        - Нажмите "Изменить папку" в нижней части для изменения папки, в которую будут сохраняться все файлы расписаний преподавателей
        """)
        help_text.config(state=tk.DISABLED)
        tk.Button(help_window, text="Закрыть", command=help_window.destroy, font=("Arial", 10), padx=20, pady=5).pack(
            pady=10)

    def create_widgets(self):
        """Создаёт все элементы интерфейса"""
        # Верхняя панель
        top_frame = tk.Frame(self.root, bg="#2c3e50", height=50)
        top_frame.pack(fill=tk.X)
        top_frame.pack_propagate(False)

        self.title_label = tk.Label(top_frame, text="Генератор личных расписаний преподавателей",
                                    font=("Arial", 14, "bold"), fg="white", bg="#2c3e50")
        self.title_label.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        font_frame = tk.Frame(top_frame, bg="#2c3e50")
        font_frame.pack(side=tk.RIGHT, padx=15, pady=5)

        for text, cmd in [("A−", self.decrease_font_size), ("A+", self.increase_font_size), ("?", self.show_help)]:
            btn = tk.Button(font_frame, text=text, command=cmd, bg="#34495e" if text != "?" else "#f39c12",
                            fg="white", font=("Arial", 11, "bold"), width=3, padx=5, pady=5)
            btn.pack(side=tk.LEFT, padx=3)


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
        self.all_teachers_listbox = tk.Listbox(all_list_frame, yscrollcommand=scrollbar_all.set, font=("Arial", 9))
        self.all_teachers_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_all.config(command=self.all_teachers_listbox.yview)

        all_btn_frame = tk.Frame(all_frame)
        all_btn_frame.pack(fill=tk.X, padx=5, pady=3)
        for text, cmd in [("Открыть файл", self.open_teachers_file), ("Обновить", self.refresh_teachers)]:
            tk.Button(all_btn_frame, text=text, command=cmd, font=("Arial", 9), pady=5).pack(side=tk.LEFT, padx=2)

        self.all_teachers_count_label = tk.Label(all_frame, text="Всего: 0", font=("Arial", 8))
        self.all_teachers_count_label.pack(anchor=tk.W, padx=5)

        add_btn_frame = tk.Frame(all_frame)
        add_btn_frame.pack(fill=tk.X, padx=5, pady=3)
        tk.Button(add_btn_frame, text="Добавить одного", command=self.add_selected_teacher,
                  bg="#3498db", fg="white", font=("Arial", 9), pady=6, width=18).pack(side=tk.LEFT, padx=2)
        tk.Button(add_btn_frame, text="Добавить все", command=self.add_all_teachers,
                  bg="#2ecc71", fg="white", font=("Arial", 9), pady=6, width=18).pack(side=tk.LEFT, padx=2)


        selected_frame = tk.LabelFrame(left_frame, text="Выбранные преподаватели", font=("Arial", 10, "bold"))
        selected_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))

        selected_list_frame = tk.Frame(selected_frame)
        selected_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=3)
        scrollbar_sel = tk.Scrollbar(selected_list_frame)
        scrollbar_sel.pack(side=tk.RIGHT, fill=tk.Y)
        self.selected_teachers_listbox = tk.Listbox(selected_list_frame, yscrollcommand=scrollbar_sel.set,
                                                    font=("Arial", 9))
        self.selected_teachers_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_sel.config(command=self.selected_teachers_listbox.yview)

        sel_btn_frame = tk.Frame(selected_frame)
        sel_btn_frame.pack(fill=tk.X, padx=5, pady=3)
        tk.Button(sel_btn_frame, text="Удалить одного", command=self.remove_selected_teacher,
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

        for text, cmd, color in [("Выбрать файлы", self.load_files, "#3498db"),
                                 ("Подгрузить из папки", self.load_files_from_folder, "#2ecc71"),
                                 ("Открыть папку", self.open_schedule_folder, "#f39c12"),
                                 ("Изменить папку", self.change_schedule_folder, "#9b59b6")]:
            tk.Button(btn_load_frame, text=text, command=cmd, bg=color, fg="white",
                      font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        self.files_label = tk.Label(btn_load_frame, text="Файлов: 0", font=("Arial", 8))
        self.files_label.pack(side=tk.LEFT, padx=10)

        tk.Button(btn_load_frame, text="Очистить", command=self.clear_files,
                  bg="#e74c3c", fg="white", font=("Arial", 8), pady=6).pack(side=tk.RIGHT)

        self.schedule_folder_label = tk.Label(load_frame, text=f"Папка: {self.schedule_folder}", font=("Arial", 7),
                                              fg="gray")
        self.schedule_folder_label.pack(anchor=tk.W, padx=5, pady=2)

        self.files_listbox = tk.Listbox(load_frame, height=2, font=("Arial", 9))
        self.files_listbox.pack(fill=tk.X, padx=5, pady=3)


        generate_frame = tk.Frame(right_frame)
        generate_frame.pack(fill=tk.X, pady=5)

        self.generate_btn = tk.Button(generate_frame, text="Сгенерировать", command=self.generate_schedule,
                                      bg="#2ecc71", fg="white", font=("Arial", 12, "bold"), padx=20, pady=10)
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

        col_widths = {"Преподаватель": 160, "№": 40, "День": 110, "Пара": 50, "Время": 110,
                      "Группы": 110, "Дисциплина": 200, "Тип": 80, "Ауд.": 60, "Неделя": 110}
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

        # Нижняя панель с экспортом
        bottom_frame = tk.Frame(right_frame)
        bottom_frame.pack(fill=tk.X, pady=3)

        export_btn_frame = tk.Frame(bottom_frame)
        export_btn_frame.pack(fill=tk.X, pady=2)

        for text, cmd, color in [("Скачать отдельно по преподавателям", self.export_individual, "#f39c12"),
                                 ("Скачать совместное для всех", self.export_combined, "#9b59b6")]:
            tk.Button(export_btn_frame, text=text, command=cmd, bg=color, fg="white",
                      font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        right_btn_frame = tk.Frame(export_btn_frame)
        right_btn_frame.pack(side=tk.RIGHT, padx=2)

        for text, cmd, color in [("Изменить папку", self.change_export_folder, "#e67e22"),
                                 ("Открыть папку", self.open_export_folder, "#1abc9c"),
                                 ("Документация", self.open_docs_folder, "#34495e")]:
            tk.Button(right_btn_frame, text=text, command=cmd, bg=color, fg="white",
                      font=("Arial", 9), padx=8, pady=6).pack(side=tk.LEFT, padx=2)

        self.export_folder_label = tk.Label(bottom_frame, text=f"Папка экспорта: {self.export_folder}",
                                            font=("Arial", 7), fg="gray")
        self.export_folder_label.pack(anchor=tk.W, padx=5, pady=2)


if __name__ == "__main__":
    root = tk.Tk()
    app = ScheduleApp(root)
    root.mainloop()