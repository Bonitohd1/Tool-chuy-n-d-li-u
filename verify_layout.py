import pandas as pd
import os

file_path = r"c:\Users\KCCShopVn\Desktop\Bách\Phieu_Linh_Dinh_Dang_Chuan.xlsx"

def check_layout_output(path):
    xl = pd.ExcelFile(path)
    # Read first sheet with original formatting (no headers)
    df = pd.read_excel(path, sheet_name=xl.sheet_names[0], header=None)
    print(f"Sample data from sheet {xl.sheet_names[0]} (Grid View):")
    # Show first 15 rows and 10 columns to see layout
    print(df.iloc[:20, :12])

if __name__ == "__main__":
    check_layout_output(file_path)
