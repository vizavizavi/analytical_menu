import tkinter as tk
from tkinter import ttk, Menu, filedialog, messagebox
import sys
from PIL import Image, ImageTk
import os
from pathlib import Path
import pandas as pd
import datetime
import configparser

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.append(str(BASE_DIR))
from library.reports import (
    load_pickle_data,
    plot_sales_by_category,
    plot_price_distribution,
    plot_sales_trend,
    generate_products_report,
    generate_suppliers_report,
    generate_pivot_table
)

from library.convert_to_pickle import ensure_data_exists


if not ensure_data_exists():
    print("Не удалось подготовить данные. Проверьте наличие файла sport_goods_db.xlsx")
    exit(1)

class AddEditDialog(tk.Toplevel):
    def __init__(self, parent, title, columns, data_types, values=None):
        super().__init__(parent)
        self.title(title)
        self.result = None
        self.columns = columns
        self.data_types = data_types
        self.parent = parent
        
        self.app_config = parent.app_config
        
        input_frame = ttk.Frame(self)
        input_frame.pack(fill=tk.BOTH, padx=10, pady=10, expand=True)
        
        self.entries = {}
        font_spec = (self.app_config['Font']['family'], self.app_config['Font'].getint('size'))
        
        for i, col in enumerate(columns):
            label = ttk.Label(input_frame, text=f"{col}:", font=font_spec)
            label.grid(row=i, column=0, sticky="e", padx=5, pady=5)
            
            if data_types[col] == bool:
                var = tk.BooleanVar()
                cb = ttk.Checkbutton(input_frame, variable=var)
                cb.grid(row=i, column=1, sticky="w", padx=5, pady=5)
                self.entries[col] = var
                
                if values is not None:
                    var.set(bool(values[i]))
            else:
                entry = ttk.Entry(input_frame, font=font_spec)
                entry.grid(row=i, column=1, sticky="we", padx=5, pady=5)
                self.entries[col] = entry
                
                if values is not None:
                    entry.insert(0, str(values[i]))
        
        button_frame = ttk.Frame(self)
        button_frame.pack(fill=tk.X, padx=10, pady=10)
    
        ttk.Button(
            button_frame, 
            text="Сохранить", 
            command=self.on_save, 
            style="Blue.TButton"
        ).pack(side=tk.RIGHT, padx=5)
        
        ttk.Button(
            button_frame, 
            text="Отмена", 
            command=self.on_cancel, 
            style="Blue.TButton"
        ).pack(side=tk.RIGHT, padx=5)
        
        self.geometry("400x300")
        self.transient(parent)
        self.grab_set()
        self.focus_set()
        
        self.wait_window(self)
    
    def on_save(self):
        self.result = []
        for col in self.columns:
            entry = self.entries[col]
            
            if isinstance(entry, ttk.Entry):
                value = entry.get().strip()
            elif isinstance(entry, tk.BooleanVar):
                value = entry.get()
            else:
                value = ""
                
            if self.data_types[col] == bool:
                self.result.append(value)
                continue
                
            if value == "":
                if self.data_types[col] in [int, float]:
                    value = 0
                else:
                    messagebox.showwarning("Ошибка", f"Поле '{col}' не может быть пустым")
                    return
                    
            try:
                if self.data_types[col] == int:
                    value = int(value)
                elif self.data_types[col] == float:
                    value = float(value)
            except ValueError:
                messagebox.showwarning("Ошибка", f"Некорректное значение в поле '{col}'")
                return
                
            self.result.append(value)
        self.destroy()
    
    def on_cancel(self):
        self.result = None
        self.destroy()

class ReportApp(tk.Tk):
    def __init__(self):
        super().__init__()
        
        self.app_config = self.load_config()
        
        self.title(self.app_config['Window']['title'])  
        self.geometry(f"{self.app_config['Window'].getint('width')}x{self.app_config['Window'].getint('height')}") 
        
        self.BASE_DIR = Path(__file__).resolve().parent.parent
        
        self.GRAPHICS_DIR = self.BASE_DIR / self.app_config['Paths']['graphics'] 
        self.OUTPUTS_DIR = self.BASE_DIR / self.app_config['Paths']['outputs']  
        self.DATA_DIR = self.BASE_DIR / self.app_config['Paths']['data']
        
        self.GRAPHICS_DIR.mkdir(exist_ok=True)
        self.OUTPUTS_DIR.mkdir(exist_ok=True)
        self.DATA_DIR.mkdir(exist_ok=True)
        
        self.style = ttk.Style()
        self.configure_styles()
        
        try:
            self.data = load_pickle_data()
            self.status_text = "Данные успешно загружены"
        except Exception as e:
            self.status_text = f"Ошибка загрузки: {str(e)}"
            self.data = None
            messagebox.showerror("Ошибка", 
                f"Не удалось загрузить данные:\n{str(e)}\n\n"
                "Убедитесь что файлы данных существуют в папке ./data")
        
        self.create_menu()
        
        font_spec = (self.app_config['Font']['family'], self.app_config['Font'].getint('size'))
        self.status_bar = ttk.Label(
            self, 
            text=self.status_text,
            font=font_spec
        )
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        self.content_frame = ttk.Frame(self)
        self.content_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.clear_content()
    
    def load_config(self):
        config = configparser.ConfigParser()
    
        defaults = {
            'Window': {
                'width': '1000',
                'height': '700',
                'title': 'Аналитика продаж'
            },
            'Font': {
                'family': 'Arial',
                'size': '10',
                'title_size': '14'
            },
            'Colors': {
                'background': '#FFFFFF',
                'foreground': '#000000',
                'button_bg': '#003153',
                'button_fg': '#FFFFFF',
                'button_active_bg': '#004184',
                'button_pressed_bg': '#002040'
            },
            'Paths': {
                'graphics': 'graphics',
                'outputs': 'outputs',
                'data': 'data'
            }
        }
    
        config.read_dict(defaults)
    
        encodings = ['utf-8', 'utf-8-sig', 'cp1251', 'latin1']
        for encoding in encodings:
            try:
                config.read('config.ini', encoding=encoding)
                break
            except:
                continue
        else:
            config.read('config.ini')
    
        return config
    
    def configure_styles(self):
        for theme in ['clam', 'alt', 'default']:
            if theme in self.style.theme_names():
                self.style.theme_use(theme)
                break
        
        bg_color = self.app_config['Colors']['background'] 
        fg_color = self.app_config['Colors']['foreground']  
        
        button_bg = self.app_config['Colors']['button_bg'] 
        button_fg = self.app_config['Colors']['button_fg'] 
        button_active_bg = self.app_config['Colors']['button_active_bg'] 
        button_pressed_bg = self.app_config['Colors']['button_pressed_bg'] 
        
        self.style.configure(
            "Blue.TButton", 
            background=button_bg,
            foreground=button_fg,
            font=(self.app_config['Font']['family'], self.app_config['Font'].getint('size'), "bold"),
            borderwidth=0
        )
        self.style.map(
            "Blue.TButton",
            background=[
                ('active', button_active_bg),
                ('pressed', button_pressed_bg)
            ],
            foreground=[
                ('active', button_fg),
                ('pressed', button_fg)
            ]
        )
        
        self.configure(background=bg_color)
        
        font_spec = (self.app_config['Font']['family'], self.app_config['Font'].getint('size'))
        
        title_font = (self.app_config['Font']['family'], self.app_config['Font'].getint('title_size'), "bold")
        
        self.style.configure("TLabel", font=font_spec, background=bg_color, foreground=fg_color)
        self.style.configure("TFrame", background=bg_color)
        self.style.configure("Treeview", font=font_spec, rowheight=25)
        self.style.configure("Title.TLabel", font=title_font, background=bg_color, foreground=fg_color)
    def create_menu(self):
        menubar = Menu(self)
        
        report_menu = Menu(menubar, tearoff=0)
        report_menu.add_command(
            label="Продажи по категориям",
            command=lambda: self.show_report("sales_by_category")
        )
        report_menu.add_command(
            label="Распределение цен",
            command=lambda: self.show_report("price_distribution")
        )
        report_menu.add_command(
            label="Динамика продаж",
            command=lambda: self.show_report("sales_trend")
        )
        menubar.add_cascade(label="Графические отчеты", menu=report_menu)
        
        ref_menu = Menu(menubar, tearoff=0)
        ref_menu.add_command(label="Товары", command=lambda: self.show_reference("Товары"))
        ref_menu.add_command(label="Заказы", command=lambda: self.show_reference("Заказы"))
        ref_menu.add_command(label="Заказчики", command=lambda: self.show_reference("Заказчики"))
        ref_menu.add_command(label="Поставщики", command=lambda: self.show_reference("Поставщики"))
        menubar.add_cascade(label="Справочники", menu=ref_menu)
        
        text_menu = Menu(menubar, tearoff=0)
        text_menu.add_command(label="Отчет по товарам", command=self.show_products_report)
        text_menu.add_command(label="Сводная таблица", command=self.show_pivot_table)
        text_menu.add_command(label="Отчет по поставщикам", command=self.show_suppliers_report)
        menubar.add_cascade(label="Текстовые отчеты", menu=text_menu)
        
        file_menu = Menu(menubar, tearoff=0)
        file_menu.add_command(label="Выход", command=self.quit)
        menubar.add_cascade(label="Файл", menu=file_menu)
        
        self.configure(menu=menubar)
    
    def clear_content(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()
    
    def show_reference(self, table_name):
        if not self.data or table_name not in self.data:
            self.status_bar.config(text=f"Ошибка: таблица {table_name} не загружена")
            return
        
        self.clear_content()
        self.current_table = table_name
        
        self.df = self.data[table_name].copy()
        
        self.data_types = {}
        for col in self.df.columns:
            sample = self.df[col].dropna()
            if not sample.empty:
                if sample.dtype == bool:
                    self.data_types[col] = bool
                else:
                    self.data_types[col] = type(sample.iloc[0])
            else:
                if col == 'id' or 'id' in col.lower():
                    self.data_types[col] = int
                else:
                    self.data_types[col] = str
        
        toolbar = ttk.Frame(self.content_frame)
        toolbar.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Button(toolbar, text="Добавить", command=self.on_add, style="Blue.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="Изменить", command=self.on_edit, style="Blue.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="Удалить", command=self.on_delete, style="Blue.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="Экспорт в Excel", 
                  command=lambda: self.export_excel(self.df, table_name), style="Blue.TButton").pack(side=tk.LEFT, padx=2)
        
        filter_frame = ttk.Frame(self.content_frame)
        filter_frame.pack(fill=tk.X, padx=5, pady=5)
        
        ttk.Label(filter_frame, text="Фильтр по столбцу:").pack(side=tk.LEFT)
        self.filter_column_var = tk.StringVar()
        self.filter_column = ttk.Combobox(filter_frame, textvariable=self.filter_column_var, 
                                         values=["Все"] + list(self.df.columns))
        self.filter_column.pack(side=tk.LEFT, padx=5)
        self.filter_column.current(0)
        
        ttk.Label(filter_frame, text="Значение:").pack(side=tk.LEFT, padx=(10, 0))
        self.filter_value_var = tk.StringVar()
        self.filter_value = ttk.Entry(filter_frame, textvariable=self.filter_value_var, width=20)
        self.filter_value.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(filter_frame, text="Применить", command=self.apply_filter, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(filter_frame, text="Сбросить", command=self.reset_filter, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        
        tree_frame = ttk.Frame(self.content_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree = ttk.Treeview(tree_frame, yscrollcommand=scrollbar.set, show="headings")
        self.tree.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.tree.yview)
        
        self.tree["columns"] = list(self.df.columns)
        for col in self.df.columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100)
        
        self.update_treeview(self.df)
        
        self.status_bar.config(text=f"Таблица '{table_name}': {len(self.df)} записей")
    
    def update_treeview(self, df):
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        for idx, row in df.iterrows():
            values = [str(row[col]) for col in df.columns]
            self.tree.insert("", "end", values=values)
    
    def apply_filter(self):
        if not hasattr(self, 'current_table') or not hasattr(self, 'df'):
            return
            
        column = self.filter_column_var.get()
        value = self.filter_value_var.get().strip()
        
        if column == "Все" or not value:
        
            self.update_treeview(self.df)
            self.status_bar.config(text=f"Фильтр сброшен. Записей: {len(self.df)}")
            return
        
        try:
            filtered_df = self.df.copy()
            try:
                num_value = float(value)
                filtered_df = filtered_df[filtered_df[column].apply(lambda x: abs(x - num_value) < 0.001)]
            except (ValueError, TypeError):
                filtered_df = filtered_df[filtered_df[column].astype(str).str.contains(value, case=False)]
            
            self.update_treeview(filtered_df)
            self.status_bar.config(text=f"Применен фильтр: {column} содержит '{value}'. Найдено записей: {len(filtered_df)}")
        
        except KeyError:
            messagebox.showerror("Ошибка", f"Столбец '{column}' не существует")
    
    def reset_filter(self):
        if not hasattr(self, 'current_table') or not hasattr(self, 'df'):
            return
            
        self.filter_column_var.set("Все")
        self.filter_value_var.set("")
        self.update_treeview(self.df)
        self.status_bar.config(text=f"Фильтр сброшен. Записей: {len(self.df)}")
    
    def on_add(self):
        if not hasattr(self, 'current_table') or not hasattr(self, 'df'):
            return
            
        columns = self.df.columns.tolist()
        
        dialog = AddEditDialog(self, "Добавить запись", columns, self.data_types)
        
        if dialog.result:
            new_data = dict(zip(columns, dialog.result))
            
            if 'id' in self.df.columns:
                if 'id' in new_data and new_data['id'] == 0:
                    new_id = self.df['id'].max() + 1 if not self.df.empty else 1
                    new_data['id'] = new_id
                elif 'id' not in new_data:
                    new_id = self.df['id'].max() + 1 if not self.df.empty else 1
                    new_data['id'] = new_id
            
            new_df = pd.DataFrame([new_data])
            self.df = pd.concat([self.df, new_df], ignore_index=True)
        
            self.data[self.current_table] = self.df
            
            self.update_treeview(self.df)
            self.status_bar.config(text=f"Добавлена новая запись. Всего записей: {len(self.df)}")
    
    def on_edit(self):
        if not hasattr(self, 'current_table') or not hasattr(self, 'df'):
            return
            
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для редактирования")
            return
            
        selected_index = self.tree.index(selected[0])
        
        columns = self.df.columns.tolist()
        
        if selected_index < 0 or selected_index >= len(self.df):
            messagebox.showerror("Ошибка", "Запись не найдена в данных")
            return
        
        row_values = self.df.iloc[selected_index].tolist()
    
        dialog = AddEditDialog(self, "Редактировать запись", columns, self.data_types, row_values)
        
        if dialog.result:
            for col, value in zip(columns, dialog.result):
                self.df.at[selected_index, col] = value
            
            self.data[self.current_table] = self.df
            
            self.update_treeview(self.df)
            self.status_bar.config(text=f"Запись успешно обновлена")
    
    def on_delete(self):
        if not hasattr(self, 'current_table') or not hasattr(self, 'df'):
            return
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для удаления")
            return
            
        if not messagebox.askyesno("Подтверждение", "Вы уверены, что хотите удалить выбранную запись?"):
            return
            
        selected_index = self.tree.index(selected[0])
        
        self.df = self.df.drop(selected_index).reset_index(drop=True)
        
        self.data[self.current_table] = self.df
        
        self.update_treeview(self.df)
        self.status_bar.config(text=f"Запись удалена. Осталось записей: {len(self.df)}")
    
    def show_products_report(self):
        if not self.data or 'Товары' not in self.data:
            self.status_bar.config(text="Ошибка: данные не загружены")
            return
        
        self.clear_content()
        
        params_frame = ttk.Frame(self.content_frame)
        params_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(params_frame, text="Категория:").grid(row=0, column=0, sticky="w")
        self.category_var = tk.StringVar()
        categories = ["Все категории"] + list(self.data['Товары']['category'].unique())
        ttk.Combobox(params_frame, textvariable=self.category_var, 
                    values=categories, state="readonly").grid(row=0, column=1, sticky="we", padx=5)
        self.category_var.set("Все категории")
        
        ttk.Label(params_frame, text="Цена от:").grid(row=1, column=0, sticky="w")
        self.min_price_var = tk.StringVar(value="0")
        ttk.Entry(params_frame, textvariable=self.min_price_var, width=10).grid(row=1, column=1, sticky="w", padx=5)
        
        ttk.Label(params_frame, text="до:").grid(row=1, column=2, sticky="w")
        self.max_price_var = tk.StringVar(value="100000")
        ttk.Entry(params_frame, textvariable=self.max_price_var, width=10).grid(row=1, column=3, sticky="w", padx=5)
        
        btn_frame = ttk.Frame(self.content_frame)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Button(btn_frame, text="Сформировать отчет", 
                  command=self.generate_products_report, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в Excel", 
                  command=self.export_products_report, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в CSV", 
                  command=self.export_products_csv, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        
        tree_frame = ttk.Frame(self.content_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.products_tree = ttk.Treeview(tree_frame, yscrollcommand=scrollbar.set, show="headings")
        self.products_tree.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.products_tree.yview)
        
        self.generate_products_report()
    
    def generate_products_report(self):
        try:
            min_price = float(self.min_price_var.get())
            max_price = float(self.max_price_var.get())
            category = self.category_var.get() if self.category_var.get() != "Все категории" else None
            
            df = generate_products_report(
                self.data, 
                price_range=(min_price, max_price),
                category=category
            )
            
            self.products_tree.delete(*self.products_tree.get_children())
            self.products_tree["columns"] = list(df.columns)
            
            for col in df.columns:
                self.products_tree.heading(col, text=col)
                self.products_tree.column(col, width=100)
            
            for _, row in df.iterrows():
                self.products_tree.insert("", "end", values=list(row))
            
            self.status_bar.config(text=f"Отчет по товарам: {len(df)} записей")
        
        except ValueError:
            messagebox.showerror("Ошибка", "Некорректные значения цен")
    
    def show_suppliers_report(self):
        if not self.data or 'Товары' not in self.data or 'Поставщики' not in self.data:
            self.status_bar.config(text="Ошибка: данные не загружены")
            return
        
        self.clear_content()
        
        params_frame = ttk.Frame(self.content_frame)
        params_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(params_frame, text="Минимальный остаток:").grid(row=0, column=0, sticky="w")
        self.min_stock_var = tk.StringVar(value="0")
        ttk.Entry(params_frame, textvariable=self.min_stock_var, width=10).grid(row=0, column=1, sticky="w", padx=5)
        
        btn_frame = ttk.Frame(self.content_frame)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Button(btn_frame, text="Сформировать отчет", 
                  command=self.generate_suppliers_report, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в Excel", 
                  command=self.export_suppliers_report, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в CSV", 
                  command=self.export_suppliers_csv, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        
        tree_frame = ttk.Frame(self.content_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.suppliers_tree = ttk.Treeview(tree_frame, yscrollcommand=scrollbar.set, show="headings")
        self.suppliers_tree.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.suppliers_tree.yview)
        
        self.generate_suppliers_report()
    
    def generate_suppliers_report(self):
        try:
            min_stock = int(self.min_stock_var.get())
            
            df = generate_suppliers_report(self.data, min_stock)
            
            self.suppliers_tree.delete(*self.suppliers_tree.get_children())
            self.suppliers_tree["columns"] = list(df.columns)
            
            for col in df.columns:
                self.suppliers_tree.heading(col, text=col)
                self.suppliers_tree.column(col, width=100)
            
            for _, row in df.iterrows():
                self.suppliers_tree.insert("", "end", values=list(row))
            
            self.status_bar.config(text=f"Отчет по поставщикам: {len(df)} записей")
        
        except ValueError:
            messagebox.showerror("Ошибка", "Некорректное значение остатка")
    
    def show_pivot_table(self):
        if not self.data:
            self.status_bar.config(text="Ошибка: данные не загружены")
            return
        
        self.clear_content()
        
        tables_frame = ttk.LabelFrame(self.content_frame, text="Выбор таблиц")
        tables_frame.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(tables_frame, text="Левая таблица:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.left_table = ttk.Combobox(tables_frame, values=list(self.data.keys()), state="readonly")
        self.left_table.grid(row=0, column=1, padx=5, pady=5, sticky="we")
        
        ttk.Label(tables_frame, text="Правая таблица:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.right_table = ttk.Combobox(tables_frame, values=list(self.data.keys()), state="readonly")
        self.right_table.grid(row=1, column=1, padx=5, pady=5, sticky="we")
    
        keys_frame = ttk.LabelFrame(self.content_frame, text="Ключи для объединения")
        keys_frame.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(keys_frame, text="Ключ левой таблицы:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.left_key = ttk.Combobox(keys_frame, state="readonly")
        self.left_key.grid(row=0, column=1, padx=5, pady=5, sticky="we")
        
        ttk.Label(keys_frame, text="Ключ правой таблицы:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.right_key = ttk.Combobox(keys_frame, state="readonly")
        self.right_key.grid(row=1, column=1, padx=5, pady=5, sticky="we")
        
        self.left_table.bind("<<ComboboxSelected>>", self.update_keys)
        self.right_table.bind("<<ComboboxSelected>>", self.update_keys)
        
        btn_frame = ttk.Frame(self.content_frame)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Button(btn_frame, text="Сформировать отчет", 
                  command=self.generate_pivot_table, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в Excel", 
                  command=self.export_pivot_report, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Экспорт в CSV", 
                  command=self.export_pivot_csv, style="Blue.TButton").pack(side=tk.LEFT, padx=5)
        
        tree_frame = ttk.Frame(self.content_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.pivot_tree = ttk.Treeview(tree_frame, yscrollcommand=scrollbar.set, show="headings")
        self.pivot_tree.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.pivot_tree.yview)
    
    def update_keys(self, event):
        table = event.widget.get()
        if table and table in self.data:
            columns = list(self.data[table].columns)
            if event.widget == self.left_table:
                self.left_key['values'] = columns
            else:
                self.right_key['values'] = columns
    
    def generate_pivot_table(self):
        try:
            left = self.left_table.get()
            right = self.right_table.get()
            left_key = self.left_key.get()
            right_key = self.right_key.get()
            
            if not all([left, right, left_key, right_key]):
                messagebox.showerror("Ошибка", "Заполните все поля")
                return
                
            df = generate_pivot_table(
                self.data, 
                left_table=left, 
                right_table=right, 
                left_on=left_key, 
                right_on=right_key
            )
            
            self.pivot_tree.delete(*self.pivot_tree.get_children())
            self.pivot_tree["columns"] = list(df.columns)
            
            for col in df.columns:
                self.pivot_tree.heading(col, text=col)
                self.pivot_tree.column(col, width=100)
            
            for _, row in df.iterrows():
                self.pivot_tree.insert("", "end", values=list(row))
            
            self.status_bar.config(text=f"Сводная таблица: {len(df)} записей")
        
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))
    
    def show_report(self, report_type):
        if not self.data:
            self.status_bar.config(text="Ошибка: данные не загружены")
            return
        
        self.clear_content()
    
        try:
            if report_type == "sales_by_category":
                plot_sales_by_category(self.data)
                img_name = 'sales_by_category.png'
                title = "Продажи по категориям"
            elif report_type == "price_distribution":
                plot_price_distribution(self.data)
                img_name = 'price_distribution.png'
                title = "Распределение цен по категориям"
            elif report_type == "sales_trend":
                plot_sales_trend(self.data)
                img_name = 'sales_trend.png'
                title = "Динамика продаж по месяцам"
            else:
                return
        
            ttk.Label(
                self.content_frame, 
                text=title, 
                style="Title.TLabel" 
            ).pack(pady=10)
        
            btn_frame = ttk.Frame(self.content_frame)
            btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
            ttk.Button(
                btn_frame, 
                text="Обновить график", 
                command=lambda: self.update_report(report_type),
                style="Blue.TButton"
            ).pack(side=tk.LEFT, padx=5)
        
            ttk.Button(
                btn_frame, 
                text="Сохранить как...", 
                command=lambda: self.save_image(img_name), 
                style="Blue.TButton"
            ).pack(side=tk.LEFT, padx=5)
        
            
            self.display_image(img_name)  
        
            self.status_bar.config(text="График успешно построен")
        
        except Exception as e:
            self.status_bar.config(text=f"Ошибка: {str(e)}")
            
        
    
    def update_report(self, report_type):
        self.show_report(report_type)
        self.status_bar.config(text="График обновлен")
    
    def display_image(self, img_path):
        try:
        
            corrected_path = self.GRAPHICS_DIR / Path(img_path).name
        
            if not corrected_path.exists():
                raise FileNotFoundError(f"Файл {corrected_path} не найден")
            
            image = Image.open(corrected_path)
            
            
            frame_width = self.content_frame.winfo_width() - 40
            frame_height = self.content_frame.winfo_height() - 100
            
            if frame_width < 100:
                frame_width = 800
            if frame_height < 100:
                frame_height = 500
                
            
            img_ratio = image.width / image.height
            new_width = min(frame_width, image.width)
            new_height = int(new_width / img_ratio)
            
            if new_height > frame_height:
                new_height = frame_height
                new_width = int(new_height * img_ratio)
                
            image = image.resize((new_width, new_height), Image.LANCZOS)
            photo = ImageTk.PhotoImage(image)
            
            
            img_label = ttk.Label(self.content_frame, image=photo)
            img_label.image = photo 
            img_label.pack(pady=10)
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка загрузки изображения: {str(e)}")
    
    
    def save_image(self, img_path):
        try:
            corrected_path = self.GRAPHICS_DIR / Path(img_path).name
        
            if not corrected_path.exists():
                self.status_bar.config(text=f"Файл {corrected_path} не найден")
                return
            
            file_path = filedialog.asksaveasfilename(
                initialdir=self.OUTPUTS_DIR, 
                defaultextension=".png",
                filetypes=[("PNG files", "*.png"), ("All files", "*.*")]
            )
        
            if file_path:
                with open(corrected_path, 'rb') as src, open(file_path, 'wb') as dst:
                    dst.write(src.read())
                self.status_bar.config(text=f"Файл сохранен: {file_path}")
        except Exception as e:
            self.status_bar.config(text=f"Ошибка сохранения: {str(e)}")
    
    def export_excel(self, df, name):
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if not file_path:
            return

        try:
            directory = os.path.dirname(file_path)
            if directory: 
                os.makedirs(directory, exist_ok=True)
            
            df.to_excel(file_path, index=False)
            
            if os.path.exists(file_path):
                self.status_bar.config(text=f"Данные экспортированы в {file_path}")
            else:
                self.status_bar.config(text=f"Ошибка: файл не создан {file_path}")
                
        except ImportError as e:
            if "openpyxl" in str(e).lower():
                msg = "Требуется установить openpyxl: pip install openpyxl"
            else:
                msg = f"Ошибка импорта: {str(e)}"
            self.status_bar.config(text=msg)
        except PermissionError:
            self.status_bar.config(text=f"Ошибка: нет доступа для записи в {file_path}")
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
    
    def export_products_report(self):
        try:
            min_price = float(self.min_price_var.get())
            max_price = float(self.max_price_var.get())
            category = self.category_var.get() if self.category_var.get() != "Все категории" else None
            
            df = generate_products_report(
                self.data, 
                price_range=(min_price, max_price),
                category=category
            )
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            
            df.to_excel(file_path, index=False)
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
            
            
    
    def export_products_csv(self):
        try:
            min_price = float(self.min_price_var.get())
            max_price = float(self.max_price_var.get())
            category = self.category_var.get() if self.category_var.get() != "Все категории" else None
            
            df = generate_products_report(
                self.data, 
                price_range=(min_price, max_price),
                category=category
            )
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            self.save_to_csv(df, file_path)
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
            
            
            
                
    def export_suppliers_report(self):
        try:
            min_stock = int(self.min_stock_var.get())
            
            df = generate_suppliers_report(self.data, min_stock)
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            df.to_excel(file_path, index=False)
            
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
    
    def export_suppliers_csv(self):
        try:
            min_stock = int(self.min_stock_var.get())
            
            df = generate_suppliers_report(self.data, min_stock)
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            self.save_to_csv(df, file_path)
            
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
            
        
                
        
    
    def export_pivot_report(self):
        try:
            left = self.left_table.get()
            right = self.right_table.get()
            left_key = self.left_key.get()
            right_key = self.right_key.get()
            
            if not all([left, right, left_key, right_key]):
                messagebox.showerror("Ошибка", "Заполните все поля")
                return
                
            df = generate_pivot_table(
                self.data, 
                left_table=left, 
                right_table=right, 
                left_on=left_key, 
                right_on=right_key
            )
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            
            df.to_excel(file_path, index=False)
            
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
            
            
    
    def export_pivot_csv(self):
        try:
            left = self.left_table.get()
            right = self.right_table.get()
            left_key = self.left_key.get()
            right_key = self.right_key.get()
            
            if not all([left, right, left_key, right_key]):
                messagebox.showerror("Ошибка", "Заполните все поля")
                return
                
            df = generate_pivot_table(
                self.data, 
                left_table=left, 
                right_table=right, 
                left_on=left_key, 
                right_on=right_key
            )
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Отчет_по_товарам_{timestamp}.xlsx"
            file_path = self.OUTPUTS_DIR / filename
            
            self.save_to_csv(df, file_path)
            
            self.status_bar.config(text=f"Отчет сохранен: {file_path}")
            
        except Exception as e:
            self.status_bar.config(text=f"Ошибка экспорта: {str(e)}")
            
            
                 
            
    def save_to_csv(self, df, file_path):
        try:
            directory = os.path.dirname(file_path)
            if directory:
                os.makedirs(directory, exist_ok=True)
            
            df.to_csv(file_path, sep=';', index=False, encoding='utf-8-sig')
        except Exception as e:
            raise Exception(f"Ошибка сохранения CSV: {str(e)}")

if __name__ == "__main__":
    app = ReportApp()
    app.mainloop()