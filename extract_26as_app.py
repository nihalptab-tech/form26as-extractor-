import pdfplumber
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import os

def extract_26as(pdf_path, output_excel):
    all_tables = []
    sheet_names = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            tables = page.extract_tables()

            for table in tables:
                df = pd.DataFrame(table)
                df = df.dropna(how="all").dropna(axis=1, how="all")
                if not df.empty:
                    # Detect section from PDF text
                    section_name = "Other_Data"
                    if "Part A -" in text:
                        section_name = "TDS by Deductor"
                    elif "Part A1 -" in text:
                        section_name = "TDS Other than Salary"
                    elif "Part B -" in text:
                        section_name = "TCS Details"
                    elif "Part C -" in text:
                        section_name = "Tax Paid / Self Assessment"
                    elif "Part D -" in text:
                        section_name = "Refund Details"
                    elif "Part E -" in text:
                        section_name = "SFT Transactions"
                    elif "Part F -" in text:
                        section_name = "TDS on Property Sale"
                    elif "Part G -" in text:
                        section_name = "TDS Defaults"
                    
                    all_tables.append(df)
                    sheet_names.append(section_name)

    # Write all tables into Excel
    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        for i, df in enumerate(all_tables):
            sheet_name = sheet_names[i]
            # Ensure sheet name is unique and <= 31 chars
            if sheet_names.count(sheet_name) > 1:
                sheet_name = f"{sheet_name}_{i+1}"
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)

def select_pdf():
    pdf_path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
    if pdf_path:
        output_excel = os.path.splitext(pdf_path)[0] + "_Extracted.xlsx"
        try:
            extract_26as(pdf_path, output_excel)
            messagebox.showinfo("Success", f"Data extracted!\nSaved to:\n{output_excel}")
        except Exception as e:
            messagebox.showerror("Error", str(e))

# GUI Setup
root = tk.Tk()
root.title("26AS PDF to Excel Extractor")
root.geometry("400x200")

label = tk.Label(root, text="Select your Form 26AS PDF", font=("Arial", 12))
label.pack(pady=20)

browse_btn = tk.Button(root, text="Browse PDF", command=select_pdf, width=20, height=2)
browse_btn.pack()

root.mainloop()
