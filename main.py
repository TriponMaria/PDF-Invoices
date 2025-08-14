from fpdf import FPDF
from pathlib import Path
import pandas as pd
import os

filepaths = os.listdir("invoices")

for path in filepaths:
    # Extract data from Excel file
    df = pd.read_excel(f"invoices/{path}", sheet_name="Sheet 1")

    # Create a PDF for each Excel file
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.add_page()

    path = path.replace(".xlsx", "")
    invoice_nr, invoice_date = path.split("-")

    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=8, txt=f"Invoice nr.{invoice_nr}", ln=1)

    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=8, txt=f"{invoice_date}", ln=1)


    for column in df.columns:
        pdf.set_font(family="Times", size=10)
        pdf.cell(w=39, h=8, txt=f"{column}", border=1, align='C')

    pdf.ln()
    nr_rows = df.shape[0]
    for i in range(nr_rows):
        for value in df.iloc[i]:
            pdf.set_font(family="Times", size=10)
            pdf.cell(w=39, h=10, txt=f"{value}", border=1, align='C')
        pdf.ln()

    # Make a directory for PDF invoices if it doesn't exist
    PDFs_dir = Path("PDFs")
    PDFs_dir.mkdir(parents=True, exist_ok=True)

    pdf.output(f"PDFs/{path}.pdf")
