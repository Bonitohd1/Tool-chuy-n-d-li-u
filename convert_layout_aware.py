import pdfplumber
import pandas as pd
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

def map_pdf_to_excel_grid(pdf_path, writer, sheet_name):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            # We combine all pages into one sheet for simplicity, or just first page if it's a 1-page form
            all_words = []
            for page in pdf.pages:
                words = page.extract_words()
                # Apply an offset for multi-page PDF if needed (page height * page_index)
                # But usually these are 1 page.
                all_words.extend(words)
            
            if not all_words:
                return

            # Determine grid scaling
            # Standard row height in PDF points is ~12-15
            # We'll use 13 as a base row height unit
            row_height_unit = 13 
            # Standard col width is more variable, let's use 25 points as a base unit
            col_width_unit = 25

            # Map words to grid coordinates
            grid = {}
            for word in all_words:
                row_idx = int(word['top'] // row_height_unit)
                col_idx = int(word['x0'] // col_width_unit)
                
                if row_idx not in grid:
                    grid[row_idx] = {}
                
                # If there's already text in this cell, append it
                if col_idx in grid[row_idx]:
                    grid[row_idx][col_idx] += " " + word['text']
                else:
                    grid[row_idx][col_idx] = word['text']

            # Convert grid to DataFrame
            max_row = max(grid.keys()) if grid else 0
            max_col = max(max(r.keys()) for r in grid.values()) if grid else 0
            
            data = [["" for _ in range(max_col + 1)] for _ in range(max_row + 1)]
            for r, cols in grid.items():
                for c, text in cols.items():
                    data[r][c] = text
            
            df = pd.DataFrame(data)
            
            # Write to Excel
            df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
            
            # Autofit column widths (rough estimate)
            worksheet = writer.sheets[sheet_name]
            for idx, col in enumerate(worksheet.columns):
                max_len = 0
                for cell in col:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                worksheet.column_dimensions[get_column_letter(idx+1)].width = max_len + 2

    except Exception as e:
        print(f"Error mapping {pdf_path}: {e}")

from openpyxl.utils import get_column_letter

def process_all_with_layout(root_dir, output_file):
    pdf_files = glob.glob(os.path.join(root_dir, "**", "*.pdf"), recursive=True)
    pdf_files.extend(glob.glob(os.path.join(root_dir, "**", "*.PDF"), recursive=True))
    pdf_files = list(set(pdf_files))
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for pdf_path in pdf_files:
            file_name = os.path.basename(pdf_path)
            sheet_name = os.path.splitext(file_name)[0][:31]
            for char in "[]:*?/\\":
                sheet_name = sheet_name.replace(char, "_")
            
            print(f"Layout Processing: {file_name}")
            map_pdf_to_excel_grid(pdf_path, writer, sheet_name)

if __name__ == "__main__":
    root_directory = r"c:\Users\KCCShopVn\Desktop\Bách"
    output_excel = os.path.join(root_directory, "Phieu_Linh_Dinh_Dang_Chuan.xlsx")
    process_all_with_layout(root_directory, output_excel)
