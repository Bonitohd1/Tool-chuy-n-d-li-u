import pdfplumber
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

def create_pro_excel_final(pdf_path, wb, sheet_name):
    # Ensure unique sheet name
    base_name = sheet_name
    counter = 1
    final_name = base_name
    while final_name in wb.sheetnames:
        suffix = f"_{counter}"
        final_name = base_name[:(31-len(suffix))] + suffix
        counter += 1
    
    worksheet = wb.create_sheet(final_name)
    
    # Styles
    font_name = 'Times New Roman'
    font_reg = Font(name=font_name, size=11)
    font_bold = Font(name=font_name, size=11, bold=True)
    font_title = Font(name=font_name, size=14, bold=True)
    font_italic = Font(name=font_name, size=11, italic=True)
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    
    # Column widths
    widths = {'A': 6, 'B': 45, 'C': 10, 'D': 8, 'E': 10, 'F': 10, 'G': 15}
    for col, w in widths.items(): worksheet.column_dimensions[col].width = w

    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_page = pdf.pages[0]
            # STICK TO LIÊN 1 ONLY: Crop left half (Slip 1)
            # Standard landscape A4 is ~842 pts wide. Slip 1 is the left ~421 pts.
            page = full_page.crop((0, 0, full_page.width * 0.5, full_page.height))
            
            # 1. Detect Main Table to separate Header/Footer
            tables = page.find_tables()
            main_table_bbox = None
            main_table_data = None
            
            for t in tables:
                data = t.extract()
                if not data: continue
                flat = " ".join([str(c) for r in data[:2] for c in r if c])
                if any(k in flat for k in ["Tên thuốc", "Số lượng", "STT"]):
                    main_table_data = data
                    main_table_bbox = t.bbox
                    break
            
            words = page.extract_words()
            
            # 2. Process Header (Above Table)
            header_words = [w for w in words if not main_table_bbox or w['top'] < main_table_bbox[1] - 5]
            line_map = {}
            for w in header_words:
                top = int(w['top'] // 5) * 5
                if top not in line_map: line_map[top] = []
                line_map[top].append(w)
            
            current_row = 1
            # Split point between Hospital info (Left) and Slip info (Right)
            # Typically Hospital is 0-250, Slip is 250-420
            head_split = page.width * 0.6
            
            for top in sorted(line_map.keys()):
                ln = sorted(line_map[top], key=lambda x: x['x0'])
                full_text = " ".join([w['text'] for w in ln]).strip()
                if not full_text: continue
                
                # Title and Date are centered
                if "PHIẾU LĨNH" in full_text.upper():
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    c = worksheet.cell(row=current_row, column=1, value=full_text)
                    c.font = font_title; c.alignment = Alignment(horizontal='center')
                    current_row += 1
                elif "NGÀY" in full_text.upper() and "/" in full_text:
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    c = worksheet.cell(row=current_row, column=1, value=full_text)
                    c.font = font_italic; c.alignment = Alignment(horizontal='center')
                    current_row += 1
                else:
                    # Parallel info: Left vs Right
                    left_p = [w['text'] for w in ln if w['x0'] < head_split]
                    right_p = [w['text'] for w in ln if w['x0'] >= head_split]
                    
                    if left_p:
                        txt = " ".join(left_p).strip()
                        is_bold = any(k in txt.upper() for k in ["BỘ", "BỆNH", "KHOA", "NHẬN TỪ"])
                        c = worksheet.cell(row=current_row, column=1, value=txt)
                        c.font = font_bold if is_bold else font_reg
                    if right_p:
                        txt = " ".join(right_p).strip()
                        # Target specific "Số phiếu", "Liên", "Mẫu số"
                        c = worksheet.cell(row=current_row, column=5, value=txt)
                        c.font = font_bold if any(k in txt.upper() for k in ["SỐ", "LIÊN"]) else font_reg
                    
                    if left_p or right_p:
                        current_row += 1

            current_row += 1 # Gap before table
            
            # 3. Render Table
            if main_table_data:
                h_row = current_row
                labels = ["STT", "Tên thuốc", "HL", "ĐVT", "Số lượng", "", "Ghi chú"]
                for i, label in enumerate(labels):
                    if i in [0, 1, 2, 3, 6]:
                         worksheet.merge_cells(start_row=h_row, start_column=i+1, end_row=h_row+1, end_column=i+1)
                         c = worksheet.cell(row=h_row, column=i+1, value=label)
                         c.font = font_bold; c.alignment = Alignment(horizontal='center', vertical='center'); c.border = border
                         worksheet.cell(row=h_row+1, column=i+1).border = border
                    elif i == 4:
                        worksheet.merge_cells(start_row=h_row, start_column=5, end_row=h_row, end_column=6)
                        c = worksheet.cell(row=h_row, column=5, value="Số lượng")
                        c.font = font_bold; c.alignment = Alignment(horizontal='center'); c.border = border
                        worksheet.cell(row=h_row, column=6).border = border
                        for idx, v in enumerate(["Yc", "Phát"]):
                            sub = worksheet.cell(row=h_row+1, column=5+idx, value=v)
                            sub.font = font_bold; sub.alignment = Alignment(horizontal='center'); sub.border = border
                current_row += 2
                
                started = False
                for r in main_table_data:
                    if not any(r): continue
                    if "STT" in str(r[0]) or "Tên thuốc" in str(r[1]):
                        started = True
                        continue
                    if started:
                        row_str = " ".join([str(x) for x in r if x])
                        if "Cộng khoản" in row_str:
                            worksheet.cell(row=current_row, column=1, value=row_str).font = font_bold
                            current_row += 1
                            continue
                        for c_idx, val in enumerate(r[:7]):
                            val = str(val).replace('\n', ' ').strip() if val else ""
                            cell = worksheet.cell(row=current_row, column=c_idx+1, value=val)
                            cell.font = font_reg; cell.border = border
                            if c_idx != 1: cell.alignment = Alignment(horizontal='center')
                        current_row += 1
                
            # 4. Footer
            footer_words = [w for w in words if main_table_bbox and w['top'] > main_table_bbox[3] - 2]
            f_map = {}
            for w in footer_words:
                top = int(w['top'] // 5) * 5
                if top not in f_map: f_map[top] = []
                f_map[top].append(w)
            
            for top in sorted(f_map.keys()):
                ln = sorted(f_map[top], key=lambda x: x['x0'])
                txt = " ".join([w['text'] for w in ln]).strip()
                if "CỘNG KHOẢN" in txt.upper():
                    worksheet.cell(row=current_row, column=1, value=txt).font = font_bold
                    current_row += 1
                elif "NGÀY" in txt.upper() and ("THÁNG" in txt.upper() or "202" in txt):
                    worksheet.cell(row=current_row, column=5, value=txt).font = font_italic
                    worksheet.merge_cells(f'E{current_row}:G{current_row}')
                    current_row += 1

            current_row += 1
            sigs = [("Phòng VTTBYT", 1), ("Người giao", 3), ("Người nhận", 5), ("Trưởng khoa ĐT", 6)]
            for s, col in sigs:
                cell = worksheet.cell(row=current_row, column=col, value=s)
                cell.font = font_bold; cell.alignment = Alignment(horizontal='center')
                if col == 6: worksheet.merge_cells(start_row=current_row, start_column=6, end_row=current_row, end_column=7)
            
    except Exception as e:
        print(f"Error {pdf_path}: {e}")

def main():
    root = r"c:\Users\KCCShopVn\Desktop\Bách\Desktop"
    output_path = r"c:\Users\KCCShopVn\Desktop\Bách\Phieu_Linh_Hoan_Hao_40_File_V3.xlsx"
    
    pdfs = glob.glob(os.path.join(root, "**", "*.pdf"), recursive=True) + \
           glob.glob(os.path.join(root, "**", "*.PDF"), recursive=True)
    pdfs = list(set(pdfs))
    
    print(f"Found {len(pdfs)} PDF files.")
    
    wb = Workbook()
    wb.remove(wb.active) # Remove default sheet
    
    for pdf_path in sorted(pdfs):
        folder = os.path.basename(os.path.dirname(pdf_path))
        file_name = os.path.basename(pdf_path)
        sheet_name = f"{folder}_{os.path.splitext(file_name)[0]}"
        # Sanitize sheet name
        for char in "[]:*?/\\": sheet_name = sheet_name.replace(char, "_")
        sheet_name = sheet_name[:31]
        
        print(f"Processing: {file_name} -> {sheet_name}")
        create_pro_excel_final(pdf_path, wb, sheet_name)
    
    wb.save(output_path)
    print(f"\nSuccessfully created: {output_path}")

if __name__ == "__main__":
    main()
