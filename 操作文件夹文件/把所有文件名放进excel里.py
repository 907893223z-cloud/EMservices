from pathlib import Path
import pandas as pd

# 收集 Sorted_RH 下各子文件夹的文件名并写入 Excel（两列：Folder、Document）

BASE_DIR = Path(r"C:\Users\RichardZuoYueming\Desktop\Sorted_RH")
OUTPUT_EXCEL = Path.home() / "Desktop" / "folder_file_list.xlsx"


def collect_folder_files(base_dir: Path):
    """Return list of (folder_name, document_name) for immediate subfolders."""
    # 只处理一级子文件夹，不递归更深层
    rows = []
    for child in base_dir.iterdir():
        if not child.is_dir():
            continue
        folder_name = child.name
        for item in child.iterdir():
            if item.is_file():
                rows.append((folder_name, item.name))
    return rows


def write_to_excel(rows, excel_path: Path):
    """Write rows to Excel with columns Folder, Document."""
    # 若无文件也写出空表头，便于检查
    df = pd.DataFrame(rows, columns=["Folder", "Document"])
    df.sort_values(["Folder", "Document"], inplace=True, ignore_index=True)
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(excel_path, index=False)


def main():
    # 基础路径存在性检查，避免路径写错
    if not BASE_DIR.exists():
        raise FileNotFoundError(f"Base folder not found: {BASE_DIR}")

    rows = collect_folder_files(BASE_DIR)
    write_to_excel(rows, OUTPUT_EXCEL)
    print(f"Excel saved to: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()
