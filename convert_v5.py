import pdfplumber
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

def create_pro_excel_v5(pdf_path, wb, sheet_name):
    worksheet = wb.create_sheet(sheet_name)
    
    # --- 1. SET UP STANDARDS (Based on xu-ly-van-phong) ---
    font_name = 'Times New Roman'
    font_reg = Font(name=font_name, size=11)
    font_bold = Font(name=font_name, size=11, bold=True)
    font_title = Font(name=font_name, size=14, bold=True)
    font_italic = Font(name=font_name, size=10, italic=True)
    
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    
    # Column Widths
    # A=STT, B=Tên thuốc, C=HL, D=ĐVT, E=Yc, F=Phát, G=Ghi chú
    widths = {'A': 6, 'B': 40, 'C': 12, 'D': 8, 'E': 10, 'F': 10, 'G': 15}
    for col, w in widths.items():
        worksheet.column_dimensions[col].width = w

    try:
        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[0]
            
            # --- 2. FIND THE MAIN DATA TABLE ---
            tables = page.find_tables()
            main_table = None
            main_table_bbox = None
            
            # Search for table containing "Tên thuốc" or "Số lượng"
            for t in tables:
                data = t.extract()
                if not data: continue
                # Flatten first two rows to check headers
                header_flat = " ".join([str(c) for r in data[:2] for c in r if c])
                if "Tên thuốc" in header_flat or "Số lượng" in header_flat or "STT" in header_flat:
                    main_table = data
                    main_table_bbox = t.bbox
                    break
            
            # --- 3. EXTRACT HEADER TEXT (Stuff above table) ---
            # Use extract_words to avoid duplicating lines
            words = page.extract_words()
            line_map = {}
            for w in words:
                if main_table_bbox and w['top'] >= main_table_bbox[1]: continue
                top = int(w['top'] // 14) # Group into ~14pt lines
                if top not in line_map: line_map[top] = []
                line_map[top].append(w)
            
            current_row = 1
            for top in sorted(line_map.keys()):
                line_words = sorted(line_map[top], key=lambda x: x['x0'])
                # Avoid repeat words in same line if overlapping
                txt_parts = []
                last_x1 = -1
                for w in line_words:
                    if w['x0'] > last_x1 - 2: # 2pt tolerance
                        txt_parts.append(w['text'])
                        last_x1 = w['x1']
                
                full_text = " ".join(txt_parts)
                avg_x = sum((w['x0'] + w['x1'])/2 for w in line_words) / len(line_words)
                
                if "PHIẾU LĨNH" in full_text.upper():
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    c = worksheet.cell(row=current_row, column=1, value=full_text)
                    c.font = font_title
                    c.alignment = Alignment(horizontal='center')
                elif "NGÀY" in full_text.upper() and "/" in full_text:
                    worksheet.merge_cells(f'A{current_row}:G{current_row}')
                    c = worksheet.cell(row=current_row, column=1, value=full_text)
                    c.font = font_italic
                    c.alignment = Alignment(horizontal='center')
                elif avg_x < page.width * 0.4: # Left (Hospital Info)
                    worksheet.cell(row=current_row, column=1, value=full_text).font = font_bold if "BỘ" in full_text or "BỆNH" in full_text else font_reg
                elif avg_x > page.width * 0.6: # Right (Requisition Info)
                    worksheet.cell(row=current_row, column=5, value=full_text).font = font_reg
                
                current_row += 1

            # Labels (Nhận từ, Ghi chú)
            for line in page.extract_text().split('\n'):
                if "NHẬN TỪ:" in line.upper() or "KHO HÓA CHẤT" in line.upper():
                    worksheet.cell(row=current_row, column=1, value=line).font = font_bold
                    current_row += 1
                elif "GHI CHÚ:" in line.upper():
                    worksheet.cell(row=current_row, column=1, value=line).font = font_reg
                    current_row += 1

            current_row += 1
            # --- 4. RENDER PROFESSIONAL TABLE HEADER ---
            table_h_row = current_row
            header_labels = ["STT", "Tên thuốc", "HL", "ĐVT", "Số lượng", "", "Ghi chú"]
            for i, label in enumerate(header_labels):
                if i in [0, 1, 2, 3, 6]: # Vertical merges
                    worksheet.merge_cells(start_row=table_h_row, start_column=i+1, end_row=table_h_row+1, end_column=i+1)
                    cell = worksheet.cell(row=table_h_row, column=i+1, value=label)
                    cell.font = font_bold
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border
                    worksheet.cell(row=table_h_row+1, column=i+1).border = border
                elif i == 4: # Horizontal merge "Số lượng"
                    worksheet.merge_cells(start_row=table_h_row, start_column=5, end_row=table_h_row, end_column=6)
                    cell = worksheet.cell(row=table_h_row, column=5, value="Số lượng")
                    cell.font = font_bold
                    cell.alignment = Alignment(horizontal='center')
                    cell.border = border
                    worksheet.cell(row=table_h_row, column=6).border = border
                    # Sub-headers
                    for sub_idx, sub_val in enumerate(["Yc", "Phát"]):
                        sub_cell = worksheet.cell(row=table_h_row+1, column=5+sub_idx, value=sub_val)
                        sub_cell.font = font_bold
                        sub_cell.alignment = Alignment(horizontal='center')
                        sub_cell.border = border

            current_row += 2
            # --- 5. POPULATE DATA ---
            if main_table:
                # Find the first data row (skip headers)
                start_extract = False
                for row_data in main_table:
                    if not any(row_data): continue
                    # Heuristic: the row following "STT" or numeric row
                    if "STT" in str(row_data[0]) or "Tên thuốc" in str(row_data[1]):
                        start_extract = True
                        continue
                    
                    if start_extract:
                        # Clean and map to columns
                        for col_idx, val in enumerate(row_data[:7]):
                            cell_v = str(val).replace('\n', ' ').strip() if val else ""
                            cell = worksheet.cell(row=current_row, column=col_idx+1, value=cell_v)
                            cell.border = border
                            cell.font = font_reg
                            if col_idx != 1: # Center everything except name
                                cell.alignment = Alignment(horizontal='center')
                        current_row += 1
            
            # --- 6. FOOTER / SIGNATURES ---
            current_row += 1
            worksheet.merge_cells(start_row=current_row, start_column=5, end_row=current_row, end_column=7)
            worksheet.cell(row=current_row, column=5, value="Ngày ... tháng ... năm ...").font = font_italic
            worksheet.cell(row=current_row, column=5).alignment = Alignment(horizontal='center')
            
            current_row += 1
            sigs = [("Phòng VTTBYT", 1), ("Người giao", 3), ("Người nhận", 5), ("Trưởng khoa ĐT", 6)]
            for s, col in sigs:
                cell = worksheet.cell(row=current_row, column=col, value=s)
                cell.font = font_bold
                cell.alignment = Alignment(horizontal='center')
                if s == "Trưởng khoa ĐT":
                    worksheet.merge_cells(start_row=current_row, start_column=6, end_row=current_row, end_column=7)

    except Exception as e:
        print(f"Error processing {pdf_path}: {e}")

def main_v5():
    root = r"c:\Users\KCCShopVn\Desktop\Bách"
    out = os.path.join(root, "Phieu_Linh_Hoan_Hao_V5.xlsx")
    pdfs = glob.glob(os.path.join(root, "**", "*.pdf"), recursive=True)
    pdfs.extend(glob.glob(os.path.join(root, "**", "*.PDF"), recursive=True))
    pdfs = list(set(pdfs))
    
    wb = Workbook()
    wb.remove(wb.active)
    
    for p in pdfs:
        name = os.path.basename(p)
        sheet_name = os.path.splitext(name)[0][:31]
        for c in "[]:*?/\\": sheet_name = sheet_name.replace(c, "_")
        print(f"V5 Implementation: {name}")
        create_pro_excel_v5(p, wb, sheet_name)
    
    wb.save(out)
    print(f"File saved: {out}")

if __name__ == "__main__":
    main_v5()
