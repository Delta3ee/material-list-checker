"""Check a material-list workbook for missing drawing references and quantities.

Usage:
    python check_material_list.py sample.xlsx

The workbook is expected to contain a sheet named 材料表 with a header row
containing 品項, 數量 and 對應圖號. Rows that cannot be checked are reported
instead of guessed.
"""
import sys
from openpyxl import load_workbook

def main(path):
    wb = load_workbook(path, data_only=True)
    ws = wb["材料表"] if "材料表" in wb.sheetnames else wb.active
    headers = {}
    header_row = None
    for r in range(1, min(10, ws.max_row) + 1):
        vals = [c.value for c in ws[r]]
        if "品項" in vals:
            header_row = r
            headers = {v: i for i, v in enumerate(vals) if v}
            break
    if header_row is None:
        print("找不到表頭（品項），請確認工作表格式。")
        return 1
    issues = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        item = row[headers["品項"]]
        if not item:
            continue
        qty = row[headers.get("數量", -1)] if "數量" in headers else None
        drawing = row[headers.get("對應圖號", -1)] if "對應圖號" in headers else None
        if not drawing or str(drawing).strip() in ("", "—", "-"):
            issues.append(f"{item}：缺少對應圖號")
        if qty is None or str(qty).strip() in ("", "—", "-", "待圖面補齊"):
            issues.append(f"{item}：數量待確認")
    if issues:
        print(f"待確認 {len(issues)} 項：")
        for i in issues:
            print("-", i)
    else:
        print("檢查完成：每項都有對應圖號與數量。")
    return 0

if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        raise SystemExit(2)
    raise SystemExit(main(sys.argv[1]))
