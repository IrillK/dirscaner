import os
import math
import pandas as pd
from pathlib import Path

# ===== НАСТРОЙКИ =====
THRESHOLD_BYTES = 1 * 1024 * 1024   # 1 MB
MAX_DEPTH_VIS = 4
EXCEL_FILE = "disk_analysis.xlsx"
TOP_N = 15                         # количество папок в столбчатой диаграмме
MIN_PERCENT_FOR_PIE = 3.0          # минимальная доля в круговой диаграмме (%)

# ===== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ =====
def format_size(size_bytes: int) -> str:
    if size_bytes == 0:
        return "0 B"
    units = ["B", "KB", "MB", "GB", "TB"]
    idx = int(math.log(size_bytes, 1024))
    idx = min(idx, len(units)-1)
    return f"{size_bytes / (1024 ** idx):.2f} {units[idx]}"

def get_folder_size_and_scan(path: Path, depth: int, parent_path: str = None, all_folders: list = None):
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
                    sub_size = get_folder_size_and_scan(Path(entry.path), depth+1, str(path), all_folders)
                    total += sub_size
    except (PermissionError, OSError, FileNotFoundError):
        pass

    if all_folders is not None:
        all_folders.append({
            'path': str(path),
            'depth': depth,
            'size_bytes': total,
            'size_str': format_size(total),
            'parent': parent_path
        })
    return total

def prune_small_branches(folders: list, threshold: int):
    size_map = {f['path']: f['size_bytes'] for f in folders}
    to_remove = set()
    for f in folders:
        parent = f['parent']
        if parent and size_map.get(parent, 0) < threshold:
            to_remove.add(f['path'])
    return [f for f in folders if f['path'] not in to_remove]


# ===== ОСНОВНАЯ ФУНКЦИЯ =====
def analyze_disk(drive="C"):
    root_path = Path(f"{drive}:\\")
    if not root_path.exists():
        print(f"Диск {drive} не найден.")
        return

    print(f"Сканирование {drive}... (может занять несколько минут)")
    all_folders = []
    total_root_size = get_folder_size_and_scan(root_path, 0, None, all_folders)
    print(f"Общий размер: {format_size(total_root_size)}")
    print(f"Найдено папок: {len(all_folders)}")

    filtered = prune_small_branches(all_folders, THRESHOLD_BYTES)
    print(f"После фильтрации: {len(filtered)}")

    # Сохраняем Excel
    df = pd.DataFrame(filtered)[['path', 'depth', 'size_bytes', 'size_str']]
    df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
    print(f"Данные сохранены в {EXCEL_FILE}")



if __name__ == "__main__":
    import sys
    drive = sys.argv[1] if len(sys.argv) > 1 else "C"
    analyze_disk(drive)