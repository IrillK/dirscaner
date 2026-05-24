import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import subprocess
import sys
import os
import threading
from pathlib import Path

# ----------------------------------------------------------------------
# ВСТРОЕННЫЙ КОД АНАЛИЗАТОРА (если хотим без отдельных файлов)
# Но для простоты вызовем отдельные скрипты, которые лежат в той же папке.
# Однако для портативности можно встроить код анализа и визуализации прямо сюда.
# Сделаем так: при нажатии кнопки создаём временные Python-скрипты и запускаем их.
# Это проще, чем требовать от пользователя иметь отдельные файлы.
# ----------------------------------------------------------------------


class DiskAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Анализатор диска и визуализатор")
        self.root.geometry("850x450")
        self.root.resizable(True, True)

        # Создаём вкладки
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Вкладка 1: Анализ директории
        self.tab_analyze = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_analyze, text="📁 Анализ директории")

        # Вкладка 2: Визуализация Excel
        self.tab_visualize = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_visualize, text="📊 Визуализация Excel")

        self.setup_analyze_tab()
        self.setup_visualize_tab()

        # Общий лог
        self.log = scrolledtext.ScrolledText(
            root, height=10, width=100, state=tk.NORMAL
        )
        self.log.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.log.config(state=tk.DISABLED)

    def log_message(self, msg):
        self.log.config(state=tk.NORMAL)
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)
        self.log.config(state=tk.DISABLED)
        self.root.update_idletasks()

    # ------------------------------------------------------------------
    # Вкладка "Анализ директории"
    # ------------------------------------------------------------------
    def setup_analyze_tab(self):
        frame = self.tab_analyze
        # Параметры анализа
        lbl_path = tk.Label(
            frame,
            text="Путь для анализа (директория или диск, например C:\\ или D:\\Папка):",
        )
        lbl_path.grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.analyze_path = tk.Entry(frame, width=60)
        self.analyze_path.grid(row=0, column=1, padx=5, pady=5)
        self.analyze_path.insert(0, "C:\\")
        btn_browse = tk.Button(frame, text="Обзор", command=self.browse_directory)
        btn_browse.grid(row=0, column=2, padx=5, pady=5)

        lbl_excel = tk.Label(
            frame, text="Имя Excel-файла (будет создан в текущей папке):"
        )
        lbl_excel.grid(row=3, column=0, sticky=tk.W, padx=5, pady=5)
        self.excel_name = tk.Entry(frame, width=30)
        self.excel_name.insert(0, "disk_analysis.xlsx")
        self.excel_name.grid(row=3, column=1, sticky=tk.W, padx=5, pady=5)

        btn_run = tk.Button(
            frame,
            text="🚀 Запустить анализ",
            command=self.start_analysis,
            bg="lightgreen",
            font=("Arial", 10, "bold"),
        )
        btn_run.grid(row=4, column=0, columnspan=2, pady=20)

        # Подсказки
        info = tk.Label(
            frame,
            text="Примечание: анализ может занять несколько минут.\n",
            fg="gray",
            justify=tk.LEFT,
        )
        info.grid(row=5, column=0, columnspan=3, pady=10)

    def browse_directory(self):
        path = filedialog.askdirectory(title="Выберите папку для анализа")
        if path:
            self.analyze_path.delete(0, tk.END)
            self.analyze_path.insert(0, path)

    def start_analysis(self):
        target_path = self.analyze_path.get().strip()
        if not target_path:
            messagebox.showerror("Ошибка", "Укажите путь для анализа")
            return
        excel_file = self.excel_name.get().strip()
        if not excel_file.endswith(".xlsx"):
            excel_file += ".xlsx"

        # Запускаем анализ в отдельном потоке, чтобы не блокировать GUI
        thread = threading.Thread(
            target=self.run_analysis, args=(target_path, excel_file), daemon=True
        )
        thread.start()

    def run_analysis(self, path, excel_file):
        self.log_message(f"Запуск анализа директории: {path}")

        from disk_analyzer import analyze_disk

        analyze_disk(path=path, excel_file=excel_file, logger_func=self.log_message)

    # ------------------------------------------------------------------
    # Вкладка "Визуализация Excel"
    # ------------------------------------------------------------------
    def setup_visualize_tab(self):
        frame = self.tab_visualize
        lbl = tk.Label(
            frame,
            text="Выберите Excel-файл с результатами анализа (должен содержать колонки path, size_bytes, depth, size_str, parent):",
        )
        lbl.pack(anchor=tk.W, padx=5, pady=5)

        # Выбор файла
        file_frame = tk.Frame(frame)
        file_frame.pack(fill=tk.X, padx=5)
        self.vis_file_path = tk.Entry(file_frame, width=70)
        self.vis_file_path.pack(side=tk.LEFT, fill=tk.X, expand=True)
        btn_browse = tk.Button(file_frame, text="Обзор", command=self.browse_excel)
        btn_browse.pack(side=tk.LEFT, padx=5)

        # Настройки фильтра по размеру
        self.vis_options_frame = ttk.LabelFrame(
            frame, text="Фильтр по размеру (показывать папки больше или равные)"
        )
        self.vis_options_frame.pack(fill=tk.X, padx=5, pady=10)

        # Числовое поле
        tk.Label(self.vis_options_frame, text="Количество:").grid(
            row=0, column=0, padx=5, pady=5, sticky=tk.E
        )
        self.min_size_value = tk.Entry(self.vis_options_frame, width=10)
        self.min_size_value.insert(0, "1")
        self.min_size_value.grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)

        # Выпадающий список единиц
        tk.Label(self.vis_options_frame, text="Единица измерения:").grid(
            row=0, column=2, padx=5, pady=5, sticky=tk.E
        )
        self.min_size_unit = ttk.Combobox(
            self.vis_options_frame, values=["B", "KB", "MB", "GB", "TB"], width=5
        )
        self.min_size_unit.set("GB")  # По умолчанию гигабайты
        self.min_size_unit.grid(row=0, column=3, padx=5, pady=5, sticky=tk.W)

        # Кнопка запуска
        btn_run = tk.Button(
            frame,
            text="📈 Визуализировать",
            command=self.start_visualization,
            bg="lightblue",
            font=("Arial", 10, "bold"),
        )
        btn_run.pack(pady=20)

    def browse_excel(self):
        filepath = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filepath:
            self.vis_file_path.delete(0, tk.END)
            self.vis_file_path.insert(0, filepath)

    def start_visualization(self):
        excel_path = self.vis_file_path.get().strip()
        if not excel_path or not os.path.exists(excel_path):
            messagebox.showerror("Ошибка", "Укажите существующий Excel-файл")
            return
        try:
            value = float(self.min_size_value.get())
        except ValueError:
            messagebox.showerror("Ошибка", "Количество должно быть числом")
            return
        unit = self.min_size_unit.get()
        # Переводим в байты
        multipliers = {"B": 1, "KB": 1024, "MB": 1024**2, "GB": 1024**3, "TB": 1024**4}
        min_bytes = value * multipliers.get(unit, 1)

        thread = threading.Thread(
            target=self.run_visualizer,
            args=(excel_path, value, unit, min_bytes),
            daemon=True,
        )
        thread.start()

    def run_visualizer(
        self, excel_path: str, value: int, unit: str, min_size_byte: int
    ):
        filter_name = f"{value} {unit}"
        self.log_message(
            f"Запуск визуализации Excel: {excel_path} (мин. размер: {filter_name})"
        )
        from visualise_dir_tree import visualyser

        visualyser(
            excel_path=excel_path,
            min_size_byte=min_size_byte,
            filter_name=filter_name,
            logger_func=self.log_message,
        )

    def run_embedded_visualizer(self, excel_path, min_size_gb):
        # Используем plotly для визуализации (интерактивные sunburst/icicle/таблица)
        import pandas as pd
        import plotly.express as px
        import plotly.graph_objects as go
        from pathlib import Path
        import os

        df = pd.read_excel(excel_path, engine="openpyxl")
        required = ["path", "size_bytes", "depth", "size_str"]
        if not all(col in df.columns for col in required):
            self.log_message(
                "Ошибка: Excel не содержит необходимых колонок (path, size_bytes, depth, size_str, parent)"
            )
            return
        df["size_bytes"] = pd.to_numeric(df["size_bytes"], errors="coerce")
        df.dropna(subset=["path", "size_bytes"], inplace=True)

        # Фильтр по размеру
        min_bytes = min_size_gb * 1024**3
        if min_bytes > 0:
            df = df[df["size_bytes"] >= min_bytes]

        # Восстанавливаем parent, если нет
        if "parent" not in df.columns or df["parent"].isna().all():
            df["parent"] = df["path"].apply(
                lambda p: os.path.dirname(p) if p and os.path.dirname(p) else ""
            )
            df.loc[df["depth"] == 0, "parent"] = ""

        # Подготовка данных для plotly
        df["size_gb"] = df["size_bytes"] / (1024**3)
        df["name"] = df["path"].apply(lambda p: Path(p).name or p)
        df["parent_fill"] = df["parent"].fillna("")

        # Sunburst
        fig_sun = px.sunburst(
            df,
            ids="path",
            names="name",
            parents="parent_fill",
            values="size_gb",
            title=f"Sunburst - папки > {min_size_gb} ГБ",
            hover_data={"size_str": True},
        )
        fig_sun.show()

        # Icicle
        fig_ici = px.icicle(
            df,
            ids="path",
            names="name",
            parents="parent_fill",
            values="size_gb",
            title=f"Icicle - папки > {min_size_gb} ГБ",
            hover_data={"size_str": True},
        )
        fig_ici.show()

        # Таблица топ-100
        df_top = df.nlargest(100, "size_bytes")[
            ["name", "size_str", "size_gb", "depth", "path"]
        ]
        fig_table = go.Figure(
            data=[
                go.Table(
                    header=dict(values=["Папка", "Размер", "ГБ", "Глубина", "Путь"]),
                    cells=dict(
                        values=[
                            df_top["name"],
                            df_top["size_str"],
                            df_top["size_gb"].round(2),
                            df_top["depth"],
                            df_top["path"],
                        ]
                    ),
                )
            ]
        )
        fig_table.show()
        self.log_message("Визуализация завершена. Графики открыты в браузере.")


# ----------------------------------------------------------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = DiskAnalyzerApp(root)
    root.mainloop()
