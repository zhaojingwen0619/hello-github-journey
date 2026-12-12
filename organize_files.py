from pathlib import Path
import shutil

# 1. 基础配置
TARGET_DIR = Path("test_messy_files")
PROJECT_PREFIX = "20261212_施德普踏勘记录"
DRY_RUN = False  # True=只演习预览不真动文件；确认无误后改成 False 才会真整理！

# 2. 定义每种后缀归属的文件夹
CATEGORIES = {
    "图片影像": [".jpg", ".jpeg", ".png"],
    "文档报告": [".pdf", ".doc", ".docx", ".txt"],
    "数据表格": [".csv", ".xlsx", ".xls"],
}

def get_category(suffix: str) -> str:
    suffix = suffix.lower()
    for folder_name, ext_list in CATEGORIES.items():
        if suffix in ext_list:
            return folder_name
    return "其他文件"

photo_count = 1

# 3. 用 for 循环逐一处理文件夹里的每一个文件
for file_path in sorted(TARGET_DIR.iterdir()):
    if not file_path.is_file():
        continue

    category = get_category(file_path.suffix)
    dest_folder = TARGET_DIR / category

    # 如果是图片影像，自动按“项目前缀_01/02/03”规范重命名
    if category == "图片影像":
        new_name = f"{PROJECT_PREFIX}_{photo_count:02d}{file_path.suffix.lower()}"
        photo_count += 1
    else:
        new_name = file_path.name

    dest_path = dest_folder / new_name

    if DRY_RUN:
        print(f"[演习预览] {file_path.name}  --->  {category}/{new_name}")
    else:
        dest_folder.mkdir(exist_ok=True)
        shutil.move(str(file_path), str(dest_path))
        print(f"[已整理] {file_path.name}  --->  {category}/{new_name}")