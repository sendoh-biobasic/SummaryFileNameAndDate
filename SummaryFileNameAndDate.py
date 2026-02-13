import os
import datetime
from openpyxl import Workbook

def generate_summary_excel(folder_path, output_file="Summary.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Files Summary"

    ws.append(["File Name", "Creation Date"])

    for filename in os.listdir(folder_path):
        # 跳过 Excel 临时文件
        if filename.startswith("~$"):
            continue

        file_path = os.path.join(folder_path, filename)
        if os.path.isfile(file_path):
            creation_time = os.path.getctime(file_path)
            creation_date = datetime.datetime.fromtimestamp(creation_time).strftime("%Y-%m-%d %H:%M:%S")
            ws.append([filename, creation_date])

    wb.save(os.path.join(folder_path, output_file))
    print(f"✅ Summary saved as {output_file} in {folder_path}")

# 示例
if __name__ == "__main__":
    folder = r"X:\ISO Documents-All\2025 THERMO OEM\Production_interface\1. Standardized Templates\Preparing"  # 修改为你的文件夹路径
    generate_summary_excel(folder)
