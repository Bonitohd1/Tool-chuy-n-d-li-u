import pdfplumber
import pandas as pd
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

def format_excel_sheet(writer, sheet_name, pdf_path):
    workbook = writer.book
    worksheet = workbook[sheet_name]
    
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        width = page.width
        height = page.height
        
        # 1. Identify Tables
        tables = page.find_tables()
        table_bbox = None
        if tables:
            # We assume the main table is the largest one or the first one detected
            table_bbox = tables[0].bbox # (x0, top, x1, bottom)
        
        # 2. Extract Text with Layout
        words = page.extract_words()
        
        # 3. Define Grid Scaling
        # We'll use a more generous grid: 1 row per 15 pts, but we'll merge headers
        row_unit = 15
        
        header_data = [] # Text above table
        table_data = []  # Text inside table (we'll use extract_table for this)
        footer_data = [] # Text below table
        
        if tables:
            # Extract main table data
            raw_table = tables[0].extract()
            # Clean table data
            table_rows = []
            for r in raw_table:
                table_rows.append([str(c).replace('\n', ' ').strip() if c else "" for c in r])
        else:
            table_rows = []

        # Write data with styles
        # Let's set some default column widths
        for i in range(1, 20):
            worksheet.column_dimensions[chr(64+i) if i <= 26 else 'A'+chr(64+i-26)].width = 12

        current_row = 1
        
        # Helper to write centered headers
        header_words = [w for w in words if not table_bbox or w['top'] < table_bbox[1]]
        # Group header words by lines (approximate)
        header_lines = {}
        for w in header_words:
            line_idx = int(w['top'] // 14)
            if line_idx not in header_lines: header_lines[line_idx] = []
            header_lines[line_idx].append(w)
        
        for idx in sorted(header_lines.keys()):
            line = header_lines[idx]
            line.sort(key=lambda x: x['x0'])
            full_text = " ".join([w['text'] for w in line])
            
            # Determine if it's left, center or right based on average x0
            avg_x = sum((w['x0'] + w['x1'])/2 for w in line) / len(line)
            
            worksheet.cell(row=current_row, column=1, value=full_text)
            
            # Formatting logic
            if "PHIẾU LĨNH" in full_text.upper():
                worksheet.cell(row=current_row, column=1).font = Font(bold=True, size=14)
                worksheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=10)
                worksheet.cell(row=current_row, column=1).alignment = Alignment(horizontal='center')
            elif avg_x > width * 0.6: # Right side
                worksheet.cell(row=current_row, column=1).alignment = Alignment(horizontal='right')
                worksheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=10)
            elif avg_x < width * 0.3: # Left side
                worksheet.cell(row=current_row, column=1).alignment = Alignment(horizontal='left')
            else: # Center
                worksheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=10)
                worksheet.cell(row=current_row, column=1).alignment = Alignment(horizontal='center')
            
            current_row += 1

        current_row += 1 # Gap before table
        
        # Write Table
        if table_rows:
            start_table_row = current_row
            for r_idx, row_vals in enumerate(table_rows):
                for c_idx, val in enumerate(row_vals):
                    cell = worksheet.cell(row=current_row, column=c_idx + 1, value=val)
                    cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                                         top=Side(style='thin'), bottom=Side(style='thin'))
                    if r_idx == 0: # Header of table
                        cell.font = Font(bold=True)
                        cell.alignment = Alignment(horizontal='center')
                current_row += 1
        
        # Footer
        footer_words = [w for w in words if table_bbox and w['top'] > table_bbox[3]]
        footer_lines = {}
        for w in footer_words:
            line_idx = int(w['top'] // 14)
            if line_idx not in footer_lines: footer_lines[line_idx] = []
            footer_lines[line_idx].append(w)
            
        current_row += 1
        for idx in sorted(footer_lines.keys()):
            line = footer_lines[idx]
            line.sort(key=lambda x: x['x0'])
            # Place words approximately in columns
            for w in line:
                col_idx = int(w['x0'] // 60) + 1
                existing = worksheet.cell(row=current_row, column=col_idx).value
                worksheet.cell(row=current_row, column=col_idx, value=f"{existing} {w['text']}" if existing else w['text'])
            current_row += 1

def process_v3_premium(root_dir, output_file):
    pdf_files = glob.glob(os.path.join(root_dir, "**", "*.pdf"), recursive=True)
    pdf_files.extend(glob.glob(os.path.join(root_dir, "**", "*.PDF"), recursive=True))
    pdf_files = list(set(pdf_files))
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for pdf_path in pdf_files:
            file_name = os.path.basename(pdf_path)
            sheet_name = os.path.splitext(file_name)[0][:31]
            for char in "[]:*?/\\":
                sheet_name = sheet_name.replace(char, "_")
            
            print(f"Premium Processing: {file_name}")
            # Create sheet first
            pd.DataFrame().to_excel(writer, sheet_name=sheet_name)
            format_excel_sheet(writer, sheet_name, pdf_path)

if __name__ == "__main__":
    root_directory = r"c:\Users\KCCShopVn\Desktop\Bách"
    output_excel = os.path.join(root_directory, "Phieu_Linh_Premium_V3.xlsx")
    process_v3_premium(root_directory, output_excel)
