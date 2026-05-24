import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from tkinter import filedialog, Tk
from pathlib import Path
import sys
import os

# ---------- НАСТРОЙКИ ----------
# MIN_SIZE_BYTES = 1 * 1024**3  # * 20 # 1 * 1024**3   # 1 ГБ
# Если хотите показывать ТОЛЬКО папки >1ГБ без родителей (дерево может распасться),
# установите SHOW_ONLY_LARGE = True (не рекомендуется)
# SHOW_ONLY_LARGE = False


# ---------- ЗАГРУЗКА ----------
def load_excel():
    if len(sys.argv) > 1:
        filepath = sys.argv[1]
        if Path(filepath).exists():
            return filepath
    root = Tk()
    root.withdraw()
    filepath = filedialog.askopenfilename(
        title="Выберите Excel-файл", filetypes=[("Excel", "*.xlsx")]
    )
    root.destroy()
    return filepath


# ---------- ВОССТАНОВЛЕНИЕ РОДИТЕЛЕЙ ----------
def ensure_parent_column(df, logger_func=print):
    if "parent" in df.columns and not df["parent"].isna().all():
        return df
    logger_func("Восстанавливаю связи 'parent' из пути...")
    df["parent"] = df["path"].apply(
        lambda p: os.path.dirname(p) if p and os.path.dirname(p) else ""
    )
    df.loc[df["depth"] == 0, "parent"] = ""
    return df


# ---------- ФИЛЬТРАЦИЯ: ОСТАВЛЯЕМ ТОЛЬКО ПАПКИ > 1 ГБ + ИХ ПРЕДКОВ ----------
def filter_by_size_with_parents(df, min_bytes):
    # Папки, которые больше порога
    large_mask = df["size_bytes"] >= min_bytes
    large_paths = set(df.loc[large_mask, "path"])

    # Добавляем всех предков для каждой большой папки
    parent_map = dict(zip(df["path"], df["parent"]))
    needed_paths = set(large_paths)
    for p in list(large_paths):
        cur = parent_map.get(p)
        while cur and cur not in needed_paths and cur != "":
            needed_paths.add(cur)
            cur = parent_map.get(cur)
    return df[df["path"].isin(needed_paths)]


# ---------- ПОДГОТОВКА ДЛЯ PLOTLY ----------
def prepare_data(df):
    data = []
    for _, row in df.iterrows():
        parent = row.get("parent", "")
        if pd.isna(parent) or parent == "":
            parent = ""
        else:
            parent = str(parent)
        size_gb = row["size_bytes"] / (1024**3)
        data.append(
            {
                "id": str(row["path"]),
                "parent": parent,
                "name": Path(row["path"]).name or row["path"],
                "size_bytes": row["size_bytes"],
                "size_str": row["size_str"],
                "size_gb": size_gb,
                "depth": row["depth"],
            }
        )
    return pd.DataFrame(data)


# ---------- ВИЗУАЛИЗАЦИИ ----------
def create_sunburst(df_plot, filter_name):
    fig = px.sunburst(
        df_plot,
        ids="id",
        names="name",
        parents="parent",
        values="size_gb",
        title=f"📁 Только папки > {filter_name} (Sunburst) — кликните для погружения",
        hover_data={"size_gb": ":.2f", "size_str": True},
        color="size_gb",
        color_continuous_scale="Viridis",
    )
    fig.update_layout(margin=dict(t=30, l=0, r=0, b=0))
    return fig


def create_icicle(df_plot, filter_name):
    fig = px.icicle(
        df_plot,
        ids="id",
        names="name",
        parents="parent",
        values="size_gb",
        title=f"❄️ Только папки > {filter_name} (Icicle) — кликните для спуска",
        hover_data={"size_gb": ":.2f", "size_str": True},
        color="size_gb",
        color_continuous_scale="Viridis",
    )
    fig.update_layout(margin=dict(t=30, l=0, r=0, b=0))
    return fig


# ---------- ГЛАВНАЯ ----------
def visualyser(
    excel_path: str, min_size_byte: int, filter_name: str, logger_func=print
):
    if not excel_path:
        logger_func("Файл не выбран. Ошибка.")
        return
    logger_func(f"Загрузка {excel_path}...")
    df = pd.read_excel(excel_path, engine="openpyxl")

    # Приведение типов
    df["size_bytes"] = pd.to_numeric(df["size_bytes"], errors="coerce")
    df["depth"] = pd.to_numeric(df["depth"], errors="coerce")
    df.dropna(subset=["path", "size_bytes", "depth"], inplace=True)
    df["path"] = df["path"].astype(str)
    df["depth"] = df["depth"].astype(int)

    # Восстанавливаем parent
    df = ensure_parent_column(df, logger_func=logger_func)

    logger_func(f"Всего папок в Excel: {len(df)}")
    # Фильтруем: оставляем папки >1 ГБ и их предков
    df_filtered = filter_by_size_with_parents(df, min_size_byte)
    large_count = len(df_filtered[df_filtered["size_bytes"] >= min_size_byte])
    logger_func(f"Папок размером > {filter_name}: {large_count}")
    logger_func(f"Всего узлов в дереве (включая родителей): {len(df_filtered)}")

    if large_count == 0:
        logger_func(f"Нет папок размером > {filter_name}. Завершение.")
        return

    df_plot = prepare_data(df_filtered)
    logger_func("Открываю интерактивные графики...")
    create_sunburst(df_plot, filter_name).show()
    create_icicle(df_plot, filter_name).show()

    logger_func("Готово. Кликайте на секторах для углубления в структуру.")


if __name__ == "__main__":
    visualyser()
