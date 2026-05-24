import os
import math
import pandas as pd
from pathlib import Path


# ===== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ =====
def format_size(size_bytes: int) -> str:
    if size_bytes == 0:
        return "0 B"
    units = ["B", "KB", "MB", "GB", "TB"]
    idx = int(math.log(size_bytes, 1024))
    idx = min(idx, len(units) - 1)
    return f"{size_bytes / (1024 ** idx):.2f} {units[idx]}"


def get_folder_size_and_scan(
    path: Path, depth: int, parent_path: str = None, all_folders: list = None
):
    total = 0
    try:
        with os.scandir(path) as it:
            entries = list(it)
            for entry in entries:
                if entry.is_file(follow_symlinks=False):
                    try:
                        total += entry.stat().st_size
                    except OSError:
                        continue
            for entry in entries:
                if entry.is_dir(follow_symlinks=False):
                    sub_size = get_folder_size_and_scan(
                        Path(entry.path), depth + 1, str(path), all_folders
                    )
                    total += sub_size
    except (PermissionError, OSError, FileNotFoundError):
        pass

    if all_folders is not None:
        all_folders.append(
            {
                "path": str(path),
                "depth": depth,
                "size_bytes": total,
                "size_str": format_size(total),
                "parent": parent_path,
            }
        )
    return total


# ===== ОСНОВНАЯ ФУНКЦИЯ =====
def analyze_disk(path="C://", excel_file="disk_analysis.xlsx", logger_func=print):
    root_path = Path(f"{path}")
    if not root_path.exists():
        logger_func(f"Дирктория {path} не найдена.")
        return

    logger_func(f"Сканирование {path}... (может занять несколько минут)")
    all_folders = []
    total_root_size = get_folder_size_and_scan(root_path, 0, None, all_folders)
    logger_func(f"Общий размер: {format_size(total_root_size)}")
    logger_func(f"Найдено папок: {len(all_folders)}")

    # Сохраняем Excel
    df = pd.DataFrame(all_folders)[["path", "depth", "size_bytes", "size_str"]]
    df.to_excel(excel_file, index=False, engine="openpyxl")
    logger_func(f"Данные сохранены в {excel_file}")


if __name__ == "__main__":
    import sys

    drive = sys.argv[1] if len(sys.argv) > 1 else "C"
    analyze_disk(drive)
