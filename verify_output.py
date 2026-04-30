import pandas as pd
import os

file_path = r"c:\Users\KCCShopVn\Desktop\Bách\Ket_Qua_Chuyen_Doi.xlsx"

def check_excel(path):
    if not os.path.exists(path):
        print("File not found")
        return
        
    xl = pd.ExcelFile(path)
    print(f"Sheets found: {len(xl.sheet_names)}")
    print(f"Sample sheets: {xl.sheet_names[:5]}")
    
    # Read first sheet
    df = pd.read_excel(path, sheet_name=xl.sheet_names[0])
    print(f"\nContent of first sheet ({xl.sheet_names[0]}):")
    print(df.head(10))

if __name__ == "__main__":
    check_excel(file_path)
