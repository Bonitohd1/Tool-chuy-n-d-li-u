import pdfplumber
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

def create_professional_excel(pdf_path, writer, sheet_name):
    workbook = writer.book
    worksheet = workbook.create_sheet(sheet_name)
    
    # 1. Basic Setup
    default_font = Font(name='Times New Roman', size=11)
    bold_font = Font(name='Times New Roman', size=11, bold=True)
    title_font = Font(name='Times New Roman', size=14, bold=True)
    italic_font = Font(name='Times New Roman', size=10, italic=True)
    
    thin_side = Side(style='thin')
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # Set Column Widths (A=STT, B=Tên thuốc, C=HL, D=ĐVT, E=Số lượng Yc, F=Phát, G=Ghi chú)
    columns_widths = {'A': 5, 'B': 45, 'C': 12, 'D': 10, 'E': 8, 'F': 8, 'G': 15}
    for col, width in columns_widths.items():
        worksheet.column_dimensions[col].width = width

    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        text_lines = page.extract_text().split('\n')
        tables = page.extract_tables()
        
        # 2. Header Section (Lines 1-4)
        # We find typical content by keywords
        hospital_info = []
        form_info = []
        title = "PHIẾU LĨNH HÓA CHẤT"
        date_line = ""
        
        for line in text_lines[:10]:
            u_line = line.upper()
            if "BỘ Y TẾ" in u_line or "BỆNH VIỆN" in u_line or "KHOA" in u_line:
                hospital_info.append(line)
            elif "LIÊN:" in u_line or "SỐ PHIẾU" in u_line or "LƯU TRỮ" in u_line:
                form_info.append(line)
            elif "PHIẾU LĨNH" in u_line:
                title = line
            elif "NGÀY" in u_line and "/" in line:
                date_line = line

        # Write Hospital Info (Left)
        for i, info in enumerate(hospital_info[:3]):
            cell = worksheet.cell(row=i+1, column=1, value=info)
            cell.font = bold_font if i < 2 else default_font
            worksheet.merge_cells(start_row=i+1, start_column=1, end_row=i+1, end_column=4)
            cell.alignment = Alignment(horizontal='center')

        # Write Form Info (Right)
        for i, info in enumerate(form_info[:3]):
            cell = worksheet.cell(row=i+1, column=5, value=info)
            cell.font = default_font
            worksheet.merge_cells(start_row=i+1, start_column=5, end_row=i+1, end_column=7)
            cell.alignment = Alignment(horizontal='left')

        # Main Title
        worksheet.merge_cells('A5:G5')
        cell_title = worksheet['A5']
        cell_title.value = title
        cell_title.font = title_font
        cell_title.alignment = Alignment(horizontal='center')

        # Date
        worksheet.merge_cells('A6:G6')
        cell_date = worksheet['A6']
        cell_date.value = date_line
        cell_date.font = italic_font
        cell_date.alignment = Alignment(horizontal='center')

        # Labels "Nhận từ", "Ghi chú"
        for line in text_lines:
            if "NHẬN TỪ:" in line.upper():
                worksheet.cell(row=8, column=1, value=line).font = bold_font
            if "GHI CHÚ:" in line.upper():
                worksheet.cell(row=9, column=1, value=line).font = default_font

        # 3. Table Header (2-layer)
        # STT, Tên thuốc, HL, ĐVT, Số lượng (Yc, Phát), Ghi chú
        headers = ["STT", "Tên thuốc", "HL", "ĐVT", "Số lượng", "", "Ghi chú"]
        header_row = 10
        
        # Merge vertical headers
        for col_idx in [1, 2, 3, 4, 7]: # A, B, C, D, G
            worksheet.merge_cells(start_row=header_row, start_column=col_idx, end_row=header_row+1, end_column=col_idx)
            cell = worksheet.cell(row=header_row, column=col_idx, value=headers[col_idx-1])
            cell.font = bold_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
            worksheet.cell(row=header_row+1, column=col_idx).border = border

        # Merge horizontal header "Số lượng"
        worksheet.merge_cells('E10:F10')
        cell_sq = worksheet['E10']
        cell_sq.value = "Số lượng"
        cell_sq.font = bold_font
        cell_sq.alignment = Alignment(horizontal='center')
        cell_sq.border = border
        worksheet['F10'].border = border
        
        # Sub-headers "Yc", "Phát"
        for i, val in enumerate(["Yc", "Phát"]):
            cell = worksheet.cell(row=11, column=5+i, value=val)
            cell.font = bold_font
            cell.alignment = Alignment(horizontal='center')
            cell.border = border

        # 4. Table Content
        data_rows = []
        if tables:
            # We skip the header rows of the detected table
            raw_data = tables[0][1:] # Assuming first row is header
            for r in raw_data:
                if r and any(r):
                    # Clean and format row
                    data_rows.append([str(c).replace('\n', ' ').strip() if c else "" for c in r])

        current_row = 12
        for r in data_rows:
            # We need to map the output to our 7-column structure
            # PDF table might have different # of columns, we pick the best fit
            for c_idx, val in enumerate(r[:7]): # Cap at 7
                cell = worksheet.cell(row=current_row, column=c_idx+1, value=val)
                cell.border = border
                cell.font = default_font
                if c_idx != 1: # Center everything except "Tên thuốc"
                    cell.alignment = Alignment(horizontal='center')
            current_row += 1

        # 5. Footer (Signatures)
        current_row += 1
        footer_line = ""
        for line in text_lines:
            if "NGÀY" in line.upper() and ("THÁNG" in line.upper()):
                footer_line = line
        
        if footer_line:
            worksheet.merge_cells(start_row=current_row, start_column=5, end_row=current_row, end_column=7)
            cell_f = worksheet.cell(row=current_row, column=5, value=footer_line)
            cell_f.font = italic_font
            cell_f.alignment = Alignment(horizontal='center')
            current_row += 1

        # Signature names
        sigs = ["Phòng VTTBYT", "Người giao", "Người nhận", "Trưởng khoa ĐT"]
        col_pos = [1, 3, 5, 6] # Approximate
        for s, col in zip(sigs, col_pos):
             cell = worksheet.cell(row=current_row+1, column=col, value=s)
             cell.font = bold_font
             cell.alignment = Alignment(horizontal='center')
             # For long signature names
             if s == "Trưởng khoa ĐT":
                 worksheet.merge_cells(start_row=current_row+1, start_column=6, end_row=current_row+1, end_column=7)

def run_professional_task(root_dir, output_file):
    pdf_files = glob.glob(os.path.join(root_dir, "**", "*.pdf"), recursive=True)
    pdf_files.extend(glob.glob(os.path.join(root_dir, "**", "*.PDF"), recursive=True))
    pdf_files = list(set(pdf_files))
    
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        writer.book = wb
        for pdf_path in pdf_files:
            file_name = os.path.basename(pdf_path)
            sheet_name = os.path.splitext(file_name)[0][:31]
            for char in "[]:*?/\\": sheet_name = sheet_name.replace(char, "_")
            
            print(f"Professional Formatting: {file_name}")
            create_professional_excel(pdf_path, writer, sheet_name)
        
        wb.save(output_file)

if __name__ == "__main__":
    root_directory = r"c:\Users\KCCShopVn\Desktop\Bách"
    output_excel = os.path.join(root_directory, "Phieu_Linh_Chuyen_Nghiep_Final.xlsx")
    run_professional_task(root_directory, output_excel)
