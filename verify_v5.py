import pandas as pd
import os

file_path = r"c:\Users\KCCShopVn\Desktop\Bách\Phieu_Linh_Hoan_Hao_V5.xlsx"

def check_v5(path):
    import openpyxl
    wb = openpyxl.load_workbook(path)
    print(f"File: {path}")
    print(f"Total Sheets: {len(wb.sheetnames)}")
    
    sheet = wb[wb.sheetnames[0]]
    print(f"\nSheet '{wb.sheetnames[0]}' preview:")
    # Print some cells
    for row in range(1, 15):
        line = []
        for col in range(1, 8):
            val = sheet.cell(row=row, column=col).value
            line.append(str(val)[:15] if val else "")
        print(line)

if __name__ == "__main__":
    check_v5(file_path)
