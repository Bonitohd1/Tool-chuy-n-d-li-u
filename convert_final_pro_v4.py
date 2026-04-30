import pdfplumber
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

def create_professional_excel(pdf_path, wb, sheet_name):
    worksheet = wb.create_sheet(sheet_name)
    
    # 1. Styles
    default_font = Font(name='Times New Roman', size=11)
    bold_font = Font(name='Times New Roman', size=11, bold=True)
    title_font = Font(name='Times New Roman', size=14, bold=True)
    italic_font = Font(name='Times New Roman', size=10, italic=True)
    
    thin_side = Side(style='thin')
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # Column Widths (A=STT, B=Tên thuốc, C=HL, D=ĐVT, E=Yc, F=Phát, G=Ghi chú)
    columns_widths = {'A': 5, 'B': 45, 'C': 12, 'D': 10, 'E': 8, 'F': 8, 'G': 15}
    for col, width in columns_widths.items():
        worksheet.column_dimensions[col].width = width

    try:
        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[0]
            text_lines = page.extract_text().split('\n')
            tables = page.extract_tables()
            
            # Use raw words for dynamic header detection
            words = page.extract_words()
            
            # Sort words into lines
            line_map = {}
            for w in words:
                top = int(w['top'] // 14)
                if top not in line_map: line_map[top] = []
                line_map[top].append(w)
            
            current_row = 1
            hospital_info_lines = []
            form_info_lines = []
            
            # Reconstruct layout
            sorted_tops = sorted(line_map.keys())
            for top in sorted_tops[:10]:
                line_words = sorted(line_map[top], key=lambda x: x['x0'])
                full_text = " ".join([w['text'] for w in line_words])
                avg_x = sum((w['x0'] + w['x1'])/2 for w in line_words) / len(line_words)
                
                if "PHIẾU LĨNH" in full_text.upper():
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    cell = worksheet.cell(row=current_row, column=1, value=full_text)
                    cell.font = title_font
                    cell.alignment = Alignment(horizontal='center')
                elif "NGÀY" in full_text.upper() and "/" in full_text:
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    cell = worksheet.cell(row=current_row, column=1, value=full_text)
                    cell.font = italic_font
                    cell.alignment = Alignment(horizontal='center')
                elif avg_x < page.width * 0.4: # Left side
                    worksheet.cell(row=current_row, column=1, value=full_text).font = bold_font if "BỘ" in full_text.upper() else default_font
                elif avg_x > page.width * 0.6: # Right side
                    worksheet.cell(row=current_row, column=5, value=full_text).font = default_font
                
                current_row += 1

            # Labels
            for line in text_lines:
                if "NHẬN TỪ:" in line.upper():
                    cell = worksheet.cell(row=current_row, column=1, value=line)
                    cell.font = bold_font
                    current_row += 1
                if "GHI CHÚ:" in line.upper():
                    cell = worksheet.cell(row=current_row, column=1, value=line)
                    cell.font = default_font
                    current_row += 1

            current_row += 1
            # Table Header
            table_header_row = current_row
            headers = ["STT", "Tên thuốc", "HL", "ĐVT", "Số lượng", "", "Ghi chú"]
            for i, h in enumerate(headers):
                if i in [0, 1, 2, 3, 6]: # Vertical merges
                    worksheet.merge_cells(start_row=table_header_row, start_column=i+1, end_row=table_header_row+1, end_column=i+1)
                    cell = worksheet.cell(row=table_header_row, column=i+1, value=h)
                    cell.font = bold_font
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border
                    worksheet.cell(row=table_header_row+1, column=i+1).border = border
                elif i == 4: # Horizontal merge "Số lượng"
                    worksheet.merge_cells(start_row=table_header_row, start_column=5, end_row=table_header_row, end_column=6)
                    cell = worksheet.cell(row=table_header_row, column=5, value="Số lượng")
                    cell.font = bold_font
                    cell.alignment = Alignment(horizontal='center')
                    cell.border = border
                    worksheet.cell(row=table_header_row, column=6).border = border
                    
                    # Sub-headers
                    for sub_idx, sub_val in enumerate(["Yc", "Phát"]):
                        sub_cell = worksheet.cell(row=table_header_row+1, column=5+sub_idx, value=sub_val)
                        sub_cell.font = bold_font
                        sub_cell.alignment = Alignment(horizontal='center')
                        sub_cell.border = border

            current_row += 2
            # Data
            if tables:
                main_table = tables[0]
                # Filter out rows that look like headers
                for pdf_row in main_table:
                    if not pdf_row or not any(pdf_row): continue
                    if "STT" in str(pdf_row[0]) or "Tên" in str(pdf_row[1]): continue
                    
                    for c_idx, val in enumerate(pdf_row[:7]):
                        cell = worksheet.cell(row=current_row, column=c_idx+1, value=str(val).replace('\n', ' '))
                        cell.border = border
                        cell.font = default_font
                        if c_idx != 1: cell.alignment = Alignment(horizontal='center')
                    current_row += 1
            
            # Footer - Signatures
            current_row += 1
            # We add a generic footer based on the template
            worksheet.merge_cells(start_row=current_row, start_column=5, end_row=current_row, end_column=7)
            worksheet.cell(row=current_row, column=5, value="Ngày ... tháng ... năm ...").font = italic_font
            worksheet.cell(row=current_row, column=5).alignment = Alignment(horizontal='center')
            
            current_row += 1
            sigs = [("Phòng VTTBYT", 1), ("Người giao", 3), ("Người nhận", 5), ("Trưởng khoa ĐT", 6)]
            for s_text, col in sigs:
                cell = worksheet.cell(row=current_row, column=col, value=s_text)
                cell.font = bold_font
                cell.alignment = Alignment(horizontal='center')
                if s_text == "Trưởng khoa ĐT":
                    worksheet.merge_cells(start_row=current_row, start_column=6, end_row=current_row, end_column=7)

    except Exception as e:
        print(f"Error on {pdf_path}: {e}")

def run_fix():
    root_dir = r"c:\Users\KCCShopVn\Desktop\Bách"
    output_file = os.path.join(root_dir, "Phieu_Linh_Final_Pro_V4.xlsx")
    pdf_files = glob.glob(os.path.join(root_dir, "**", "*.pdf"), recursive=True)
    pdf_files.extend(glob.glob(os.path.join(root_dir, "**", "*.PDF"), recursive=True))
    pdf_files = list(set(pdf_files))
    
    wb = Workbook()
    wb.remove(wb.active) # Remove default sheet
    
    for pdf_path in pdf_files:
        name = os.path.basename(pdf_path)
        sheet_name = os.path.splitext(name)[0][:31]
        for char in "[]:*?/\\": sheet_name = sheet_name.replace(char, "_")
        print(f"Final Processing: {name}")
        create_professional_excel(pdf_path, wb, sheet_name)
    
    wb.save(output_file)
    print("Done!")

if __name__ == "__main__":
    run_fix()
