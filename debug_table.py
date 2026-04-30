import pdfplumber
import os

pdf_path = r"c:\Users\KCCShopVn\Desktop\Bách\Desktop\Tháng 4\2550.PDF"

def debug_table(path):
    with pdfplumber.open(path) as pdf:
        page = pdf.pages[0]
        # Try standard find
        tables = page.find_tables()
        print(f"Standard detection: {len(tables)} tables")
        
        # Try with custom settings
        ts = {
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "snap_tolerance": 3,
            "join_tolerance": 3,
        }
        tables_v2 = page.find_tables(table_settings=ts)
        print(f"Custom detection (lines): {len(tables_v2)} tables")
        
        # Try with text strategy (good for poor lines)
        ts_text = {
            "vertical_strategy": "text",
            "horizontal_strategy": "text",
        }
        tables_v3 = page.find_tables(table_settings=ts_text)
        print(f"Custom detection (text): {len(tables_v3)} tables")
        
        if tables:
            print("\nTable 0 (Standard) preview:")
            for row in tables[0].extract()[:5]:
                print(row)

if __name__ == "__main__":
    debug_table(pdf_path)
