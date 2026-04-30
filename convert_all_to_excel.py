import pdfplumber
import pandas as pd
import os
import glob
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

def convert_pdfs_to_excel(root_dir, output_file):
    # Find all PDF files recursively
    pdf_files = glob.glob(os.path.join(root_dir, "**", "*.pdf"), recursive=True)
    pdf_files.extend(glob.glob(os.path.join(root_dir, "**", "*.PDF"), recursive=True))
    pdf_files = list(set(pdf_files)) # Remove duplicates
    
    print(f"Found {len(pdf_files)} PDF files.")
    
    # Create an Excel writer
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for pdf_path in pdf_files:
            file_name = os.path.basename(pdf_path)
            # Sheet names in Excel have a 31 char limit and no special characters
            sheet_name = os.path.splitext(file_name)[0][:31]
            # Replace invalid chars if any
            for char in "[]:*?/\\":
                sheet_name = sheet_name.replace(char, "_")
            
            print(f"Processing: {file_name} -> Sheet: {sheet_name}")
            
            try:
                all_data = []
                with pdfplumber.open(pdf_path) as pdf:
                    for page in pdf.pages:
                        # Extract all tables
                        tables = page.extract_tables()
                        if tables:
                            for table in tables:
                                # Filter out None values and clean data
                                cleaned_table = []
                                for row in table:
                                    if any(row): # only if row is not empty
                                        cleaned_table.append([str(cell).strip() if cell is not None else "" for cell in row])
                                
                                if cleaned_table:
                                    # Convert to DF and add to list
                                    df = pd.DataFrame(cleaned_table)
                                    all_data.append(df)
                                    # Add a blank row between tables
                                    all_data.append(pd.DataFrame([[""]]))
                        else:
                            # If no tables, just extract text
                            text = page.extract_text()
                            if text:
                                lines = [[line] for line in text.split('\n')]
                                all_data.append(pd.DataFrame(lines))
                
                if all_data:
                    # Merge all DFs for this PDF
                    final_df = pd.concat(all_data, ignore_index=True)
                    # Write to sheet
                    final_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
                else:
                    print(f"Warning: No content found in {file_name}")
                    
            except Exception as e:
                print(f"Error processing {file_name}: {e}")

    print(f"\nDone! Excel file saved as: {output_file}")

if __name__ == "__main__":
    root_directory = r"c:\Users\KCCShopVn\Desktop\Bách"
    output_excel = os.path.join(root_directory, "Ket_Qua_Chuyen_Doi.xlsx")
    convert_pdfs_to_excel(root_directory, output_excel)
