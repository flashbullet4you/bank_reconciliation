"""
Приложение для сверки банковских выписок 1С и ПланФакт
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime, timedelta
import os
import sys
import pandas as pd

from data_processor import (
    parse_1c_file,
    parse_planfact_file,
    validate_1c_columns,
    validate_planfact_columns
)
from reconciliation import reconcile, results_to_dataframe, filter_results
from export import export_results_to_excel


class BankReconciliationApp:
    """Основное приложение"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Сверка банковских выписок 1С и ПланФакт")
        self.root.geometry("900x700")
        
        # Переменные для хранения путей к файлам
        self.file_1c_path = tk.StringVar()
        self.file_pf_path = tk.StringVar()
        
        # Переменные для фильтров
        self.date_from = tk.StringVar()
        self.date_to = tk.StringVar()
        self.date_filter_type = tk.StringVar(value="all_dates")
        self.counterparty_filter = tk.StringVar()
        self.status_filter = tk.StringVar(value="all")
        
        # Данные для сверки
        self.df_1c = None
        self.df_pf = None
        self.results_df = None
        
        self._create_widgets()
    
    def _create_widgets(self):
        """Создание элементов интерфейса"""
        # Создаем notebook для вкладок
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Вкладка загрузки файлов
        upload_frame = ttk.Frame(notebook)
        notebook.add(upload_frame, text="Загрузка файлов")
        self._create_upload_tab(upload_frame)
        
        # Вкладка настроек и фильтров
        settings_frame = ttk.Frame(notebook)
        notebook.add(settings_frame, text="Настройки и фильтры")
        self._create_settings_tab(settings_frame)
        
        # Вкладка результатов
        results_frame = ttk.Frame(notebook)
        notebook.add(results_frame, text="Результаты")
        self._create_results_tab(results_frame)
        
        # Строка состояния
        self.status_var = tk.StringVar(value="Готов к работе")
        status_bar = ttk.Label(
            self.root,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W
        )
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def _create_upload_tab(self, parent):
        """Создание вкладки загрузки файлов"""
        # Заголовок
        title = ttk.Label(
            parent,
            text="Загрузка файлов для сверки",
            font=("Arial", 14, "bold")
        )
        title.pack(pady=10)
        
        # Фрейм для загрузки файла 1С
        frame_1c = ttk.LabelFrame(parent, text="Файл из 1С", padding=10)
        frame_1c.pack(fill=tk.X, padx=20, pady=10)
        
        ttk.Label(
            frame_1c,
            text="Выберите файл выписки из 1С (xlsx/xls):"
        ).pack(anchor=tk.W)
        
        entry_1c = ttk.Entry(frame_1c, textvariable=self.file_1c_path, width=60)
        entry_1c.pack(side=tk.LEFT, padx=(0, 10), fill=tk.X, expand=True)
        
        btn_browse_1c = ttk.Button(
            frame_1c,
            text="Обзор...",
            command=self._browse_1c_file
        )
        btn_browse_1c.pack(side=tk.RIGHT)
        
        # Фрейм для загрузки файла ПланФакт
        frame_pf = ttk.LabelFrame(parent, text="Файл ПланФакт", padding=10)
        frame_pf.pack(fill=tk.X, padx=20, pady=10)
        
        ttk.Label(
            frame_pf,
            text="Выберите файл выписки из ПланФакт (xlsx/xls):"
        ).pack(anchor=tk.W)
        
        entry_pf = ttk.Entry(frame_pf, textvariable=self.file_pf_path, width=60)
        entry_pf.pack(side=tk.LEFT, padx=(0, 10), fill=tk.X, expand=True)
        
        btn_browse_pf = ttk.Button(
            frame_pf,
            text="Обзор...",
            command=self._browse_pf_file
        )
        btn_browse_pf.pack(side=tk.RIGHT)
        
        # Кнопка запуска сверки
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(pady=20)
        
        btn_reconcile = ttk.Button(
            btn_frame,
            text="Запустить сверку",
            command=self._run_reconciliation,
            width=20
        )
        btn_reconcile.pack(side=tk.LEFT, padx=10)
        
        btn_clear = ttk.Button(
            btn_frame,
            text="Очистить",
            command=self._clear_files,
            width=15
        )
        btn_clear.pack(side=tk.LEFT, padx=10)
        
        # Информация о формате
        info_text = (
            "Требования к файлам:\n"
            "• 1С: должны присутствовать колонки 'Дата', 'Контрагент', 'Сумма'\n"
            "• ПланФакт: должны присутствовать колонки 'Дата оплаты', 'Контрагент'\n"
            "• Формат файлов: xlsx или xls"
        )
        info_label = ttk.Label(
            parent,
            text=info_text,
            justify=tk.LEFT,
            foreground="gray"
        )
        info_label.pack(pady=20)
    
    def _create_settings_tab(self, parent):
        """Создание вкладки настроек и фильтров"""
        # Заголовок
        title = ttk.Label(
            parent,
            text="Настройки фильтров для отчета",
            font=("Arial", 14, "bold")
        )
        title.pack(pady=10)
        
        # Фрейм фильтра по датам
        date_frame = ttk.LabelFrame(parent, text="Фильтр по датам", padding=10)
        date_frame.pack(fill=tk.X, padx=20, pady=10)
        
        # Тип фильтра дат
        ttk.Label(date_frame, text="Применять к:").grid(
            row=0, column=0, sticky=tk.W, pady=5
        )
        date_type_combo = ttk.Combobox(
            date_frame,
            textvariable=self.date_filter_type,
            values=[
                "all_dates - Ко всем записям",
                "1c - Дата операции 1С",
                "pf - Дата оплаты ПФ"
            ],
            width=35,
            state="readonly"
        )
        date_type_combo.grid(row=0, column=1, padx=10, pady=5)
        
        # Дата от
        ttk.Label(date_frame, text="Дата от:").grid(
            row=1, column=0, sticky=tk.W, pady=5
        )
        entry_from = ttk.Entry(date_frame, textvariable=self.date_from, width=40)
        entry_from.grid(row=1, column=1, padx=10, pady=5, sticky=tk.W)
        ttk.Label(
            date_frame,
            text="(дд.мм.гггг)",
            foreground="gray"
        ).grid(row=1, column=2, padx=5, pady=5)
        
        # Дата до
        ttk.Label(date_frame, text="Дата до:").grid(
            row=2, column=0, sticky=tk.W, pady=5
        )
        entry_to = ttk.Entry(date_frame, textvariable=self.date_to, width=40)
        entry_to.grid(row=2, column=1, padx=10, pady=5, sticky=tk.W)
        ttk.Label(
            date_frame,
            text="(дд.мм.гггг)",
            foreground="gray"
        ).grid(row=2, column=2, padx=5, pady=5)
        
        # Фрейм фильтра по контрагенту
        counterparty_frame = ttk.LabelFrame(
            parent, text="Фильтр по контрагенту", padding=10
        )
        counterparty_frame.pack(fill=tk.X, padx=20, pady=10)
        
        ttk.Label(
            counterparty_frame,
            text="Поиск по фрагменту названия:"
        ).grid(row=0, column=0, sticky=tk.W, pady=5)
        
        entry_counterparty = ttk.Entry(
            counterparty_frame,
            textvariable=self.counterparty_filter,
            width=60
        )
        entry_counterparty.grid(row=0, column=1, padx=10, pady=5)
        
        # Фрейм фильтра по статусу
        status_frame = ttk.LabelFrame(parent, text="Фильтр по статусу", padding=10)
        status_frame.pack(fill=tk.X, padx=20, pady=10)
        
        ttk.Label(status_frame, text="Выберите статус:").grid(
            row=0, column=0, sticky=tk.W, pady=5
        )
        
        status_values = [
            "all - Все статусы",
            "сверен",
            "расхождение в дате",
            "расхождение в сумме",
            "не найден в выписке",
            "не найден в ПФ",
            "отсутствует реквизит"
        ]
        status_combo = ttk.Combobox(
            status_frame,
            textvariable=self.status_filter,
            values=status_values,
            width=35,
            state="readonly"
        )
        status_combo.grid(row=0, column=1, padx=10, pady=5)
        
        # Кнопки действий
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(pady=20)
        
        btn_apply = ttk.Button(
            btn_frame,
            text="Применить фильтры",
            command=self._apply_filters,
            width=20
        )
        btn_apply.pack(side=tk.LEFT, padx=10)
        
        btn_export = ttk.Button(
            btn_frame,
            text="Выгрузить отчет",
            command=self._export_report,
            width=20
        )
        btn_export.pack(side=tk.LEFT, padx=10)
    
    def _create_results_tab(self, parent):
        """Создание вкладки результатов"""
        # Фрейм статистики
        stats_frame = ttk.Frame(parent)
        stats_frame.pack(fill=tk.X, padx=10, pady=5)
        
        self.stats_label = ttk.Label(
            stats_frame,
            text="Результаты сверки не загружены",
            font=("Arial", 10)
        )
        self.stats_label.pack(anchor=tk.W)
        
        # Таблица результатов
        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Создаем Treeview с полосой прокрутки
        columns = (
            "counterparty_1c",
            "counterparty_pf",
            "status",
            "amount_1c",
            "amount_pf",
            "amount_diff",
            "date_1c",
            "date_pf"
        )
        
        self.results_tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            height=20
        )
        
        # Настраиваем заголовки колонок
        self.results_tree.heading("counterparty_1c", text="Контрагент 1С")
        self.results_tree.heading("counterparty_pf", text="Контрагент ПФ")
        self.results_tree.heading("status", text="Статус")
        self.results_tree.heading("amount_1c", text="Сумма 1С")
        self.results_tree.heading("amount_pf", text="Сумма ПФ")
        self.results_tree.heading("amount_diff", text="Расхождение")
        self.results_tree.heading("date_1c", text="Дата 1С")
        self.results_tree.heading("date_pf", text="Дата ПФ")
        
        # Настраиваем ширину колонок
        self.results_tree.column("counterparty_1c", width=150)
        self.results_tree.column("counterparty_pf", width=150)
        self.results_tree.column("status", width=120)
        self.results_tree.column("amount_1c", width=80, anchor=tk.E)
        self.results_tree.column("amount_pf", width=80, anchor=tk.E)
        self.results_tree.column("amount_diff", width=80, anchor=tk.E)
        self.results_tree.column("date_1c", width=80, anchor=tk.CENTER)
        self.results_tree.column("date_pf", width=80, anchor=tk.CENTER)
        
        # Полосы прокрутки
        y_scrollbar = ttk.Scrollbar(
            tree_frame, orient=tk.VERTICAL, command=self.results_tree.yview
        )
        x_scrollbar = ttk.Scrollbar(
            tree_frame, orient=tk.HORIZONTAL, command=self.results_tree.xview
        )
        self.results_tree.configure(
            yscrollcommand=y_scrollbar.set,
            xscrollcommand=x_scrollbar.set
        )
        
        y_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        x_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.results_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    
    def _browse_1c_file(self):
        """Выбор файла 1С"""
        filename = filedialog.askopenfilename(
            title="Выберите файл 1С",
            filetypes=[
                ("Excel файлы", "*.xlsx *.xls"),
                ("Все файлы", "*.*")
            ]
        )
        if filename:
            self.file_1c_path.set(filename)
            self.status_var.set(f"Файл 1С выбран: {os.path.basename(filename)}")
    
    def _browse_pf_file(self):
        """Выбор файла ПланФакт"""
        filename = filedialog.askopenfilename(
            title="Выберите файл ПланФакт",
            filetypes=[
                ("Excel файлы", "*.xlsx *.xls"),
                ("Все файлы", "*.*")
            ]
        )
        if filename:
            self.file_pf_path.set(filename)
            self.status_var.set(f"Файл ПФ выбран: {os.path.basename(filename)}")
    
    def _clear_files(self):
        """Очистка выбранных файлов"""
        self.file_1c_path.set("")
        self.file_pf_path.set("")
        self.df_1c = None
        self.df_pf = None
        self.results_df = None
        self._clear_results()
        self.status_var.set("Файлы очищены")
    
    def _clear_results(self):
        """Очистка таблицы результатов"""
        for item in self.results_tree.get_children():
            self.results_tree.delete(item)
        self.stats_label.config(text="Результаты сверки не загружены")
    
    def _run_reconciliation(self):
        """Запуск сверки"""
        # Проверяем наличие файлов
        file_1c = self.file_1c_path.get()
        file_pf = self.file_pf_path.get()
        
        if not file_1c or not file_pf:
            messagebox.showerror(
                "Ошибка",
                "Необходимо выбрать оба файла для сверки"
            )
            return
        
        # Проверяем существование файлов
        if not os.path.exists(file_1c):
            messagebox.showerror("Ошибка", f"Файл 1С не найден: {file_1c}")
            return
        
        if not os.path.exists(file_pf):
            messagebox.showerror("Ошибка", f"Файл ПланФакт не найден: {file_pf}")
            return
        
        try:
            self.status_var.set("Проверка файлов...")
            self.root.update()
            
            # Проверяем колонки в файле 1С
            valid_1c, missing_1c = validate_1c_columns(file_1c)
            if not valid_1c:
                messagebox.showerror(
                    "Ошибка",
                    f"Файл 1С не может быть проанализирован.\n"
                    f"Отсутствуют колонки: {', '.join(missing_1c)}"
                )
                return
            
            # Проверяем колонки в файле ПланФакт
            valid_pf, missing_pf = validate_planfact_columns(file_pf)
            if not valid_pf:
                messagebox.showerror(
                    "Ошибка",
                    f"Файл ПланФакт не может быть проанализирован.\n"
                    f"Отсутствуют колонки: {', '.join(missing_pf)}"
                )
                return
            
            # Загружаем и обрабатываем файлы
            self.status_var.set("Загрузка файла 1С...")
            self.root.update()
            self.df_1c = parse_1c_file(file_1c)
            
            self.status_var.set("Загрузка файла ПланФакт...")
            self.root.update()
            self.df_pf = parse_planfact_file(file_pf)
            
            # Запускаем сверку
            self.status_var.set("Выполнение сверки...")
            self.root.update()
            
            results = reconcile(self.df_1c, self.df_pf)
            self.results_df = results_to_dataframe(results)
            
            # Отображаем результаты
            self._display_results()
            
            # Переключаемся на вкладку результатов
            notebook = self.root.winfo_children()[0]
            notebook.select(2)
            
            self.status_var.set(
                f"Сверка завершена. Найдено записей: {len(self.results_df)}"
            )
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Произошла ошибка: {str(e)}")
            self.status_var.set("Ошибка при выполнении сверки")
    
    def _display_results(self):
        """Отображение результатов в таблице"""
        self._clear_results()
        
        if self.results_df is None:
            return
        
        # Обновляем статистику
        stats_text = (
            f"Всего записей: {len(self.results_df)}\n"
            f"Сверено: {len(self.results_df[self.results_df['Статус'] == 'сверен'])}\n"
            f"Расхождение в дате: {len(self.results_df[self.results_df['Статус'] == 'расхождение в дате'])}\n"
            f"Расхождение в сумме: {len(self.results_df[self.results_df['Статус'] == 'расхождение в сумме'])}\n"
            f"Не найдено в 1С: {len(self.results_df[self.results_df['Статус'] == 'не найден в выписке'])}\n"
            f"Не найдено в ПФ: {len(self.results_df[self.results_df['Статус'] == 'не найден в ПФ'])}\n"
            f"Отсутствует реквизит: {len(self.results_df[self.results_df['Статус'] == 'отсутствует реквизит'])}"
        )
        self.stats_label.config(text=stats_text)
        
        # Заполняем таблицу
        for _, row in self.results_df.iterrows():
            self.results_tree.insert(
                "", tk.END,
                values=(
                    row.get('Контрагент 1С', ''),
                    row.get('Контрагент ПФ', ''),
                    row.get('Статус', ''),
                    f"{row.get('Сумма 1С', 0):,.2f}" if row.get('Сумма 1С') else "",
                    f"{row.get('Сумма ПФ', 0):,.2f}" if row.get('Сумма ПФ') else "",
                    f"{row.get('Расхождение суммы', 0):,.2f}" if row.get('Расхождение суммы') else "",
                    row.get('Дата 1С', '').strftime('%d.%m.%Y') if isinstance(row.get('Дата 1С'), datetime) else "",
                    row.get('Дата ПФ', '').strftime('%d.%m.%Y') if isinstance(row.get('Дата ПФ'), datetime) else ""
                )
            )
    
    def _apply_filters(self):
        """Применение фильтров"""
        if self.results_df is None:
            messagebox.showinfo(
                "Информация",
                "Сначала выполните сверку"
            )
            return
        
        try:
            # Парсим даты
            date_from_val = None
            date_to_val = None
            
            if self.date_from.get():
                try:
                    date_from_val = datetime.strptime(
                        self.date_from.get(), "%d.%m.%Y"
                    )
                except ValueError:
                    messagebox.showerror(
                        "Ошибка",
                        "Неверный формат даты от. Используйте дд.мм.гггг"
                    )
                    return
            
            if self.date_to.get():
                try:
                    date_to_val = datetime.strptime(
                        self.date_to.get(), "%d.%m.%Y"
                    )
                except ValueError:
                    messagebox.showerror(
                        "Ошибка",
                        "Неверный формат даты до. Используйте дд.мм.гггг"
                    )
                    return
            
            # Получаем тип фильтра дат
            date_type_map = {
                "all_dates - Ко всем записям": "all_dates",
                "1c - Дата операции 1С": "1c",
                "pf - Дата оплаты ПФ": "pf"
            }
            date_type = date_type_map.get(self.date_filter_type.get(), "all_dates")
            
            # Получаем статус
            status = self.status_filter.get()
            if status.startswith("all"):
                status = "all"
            
            # Применяем фильтры
            filtered_df = filter_results(
                self.results_df,
                date_from=date_from_val,
                date_to=date_to_val,
                date_filter_type=date_type,
                counterparty_filter=self.counterparty_filter.get(),
                status_filter=status
            )
            
            # Отображаем отфильтрованные результаты
            self._clear_results()
            
            # Обновляем статистику
            stats_text = (
                f"Найдено записей по фильтрам: {len(filtered_df)}\n"
                f"(всего: {len(self.results_df)})"
            )
            self.stats_label.config(text=stats_text)
            
            # Заполняем таблицу
            for _, row in filtered_df.iterrows():
                self.results_tree.insert(
                    "", tk.END,
                    values=(
                        row.get('Контрагент 1С', ''),
                        row.get('Контрагент ПФ', ''),
                        row.get('Статус', ''),
                        f"{row.get('Сумма 1С', 0):,.2f}" if row.get('Сумма 1С') else "",
                        f"{row.get('Сумма ПФ', 0):,.2f}" if row.get('Сумма ПФ') else "",
                        f"{row.get('Расхождение суммы', 0):,.2f}" if row.get('Расхождение суммы') else "",
                        row.get('Дата 1С', '').strftime('%d.%m.%Y') if isinstance(row.get('Дата 1С'), datetime) else "",
                        row.get('Дата ПФ', '').strftime('%d.%m.%Y') if isinstance(row.get('Дата ПФ'), datetime) else ""
                    )
                )
            
            self.status_var.set(
                f"Применены фильтры. Найдено: {len(filtered_df)} записей"
            )
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при применении фильтров: {str(e)}")
    
    def _export_report(self):
        """Выгрузка отчета"""
        if self.results_df is None:
            messagebox.showinfo(
                "Информация",
                "Сначала выполните сверку"
            )
            return
        
        # Получаем отфильтрованные данные из таблицы
        visible_items = self.results_tree.get_children()
        if not visible_items:
            messagebox.showwarning(
                "Предупреждение",
                "Таблица пуста. Примените фильтры или выполните сверку."
            )
            return
        
        # Создаем DataFrame из видимых записей
        data = []
        for item_id in visible_items:
            values = self.results_tree.item(item_id, 'values')
            data.append({
                'Контрагент 1С': values[0],
                'Контрагент ПФ': values[1],
                'Статус': values[2],
                'Сумма 1С': float(values[3].replace(',', '')) if values[3] else 0,
                'Сумма ПФ': float(values[4].replace(',', '')) if values[4] else 0,
                'Расхождение суммы': float(values[5].replace(',', '')) if values[5] else 0,
                'Дата 1С': values[6],
                'Дата ПФ': values[7],
            })
        
        export_df = pd.DataFrame(data)
        
        # Выбираем файл для сохранения
        default_filename = f"report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filename = filedialog.asksaveasfilename(
            title="Сохранить отчет как",
            defaultextension=".xlsx",
            initialfile=default_filename,
            filetypes=[
                ("Excel файл", "*.xlsx"),
                ("Все файлы", "*.*")
            ]
        )
        
        if filename:
            try:
                export_results_to_excel(export_df, filename)
                messagebox.showinfo(
                    "Успешно",
                    f"Отчет успешно сохранен:\n{filename}"
                )
                self.status_var.set(f"Отчет выгружен: {os.path.basename(filename)}")
            except Exception as e:
                messagebox.showerror(
                    "Ошибка",
                    f"Ошибка при сохранении отчета: {str(e)}"
                )


def main():
    """Точка входа приложения"""
    root = tk.Tk()
    
    # Пробуем установить современный стиль
    try:
        style = ttk.Style()
        if 'clam' in style.theme_names():
            style.theme_use('clam')
    except:
        pass
    
    app = BankReconciliationApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
