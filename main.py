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

    # Add invoice number and invoice date to PDF
    path = path.replace(".xlsx", "")
    invoice_nr, invoice_date = path.split("-")

    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=8, txt=f"Invoice nr.{invoice_nr}", ln=1)

    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=8, txt=f"{invoice_date}", ln=1)

    # Add table from Excel to PDF
    for column in df.columns:
        pdf.set_font(family="Times", size=10)
        pdf.cell(w=39, h=8, txt=f"{column}", border=1, align='C')

    pdf.ln()
    nr_rows = df.shape[0]
    nr_columns = df.shape[1]
    for i in range(nr_rows):
        for value in df.iloc[i]:
            pdf.set_font(family="Times", size=10)
            pdf.cell(w=39, h=10, txt=f"{value}", border=1, align='C')
        pdf.ln()

    # Add total price
    total = sum(df["total_price"].to_list())
    last_row = ["" for _ in range(nr_columns)]
    last_row[-1] = total
    for value in last_row:
        pdf.set_font(family="Times", size=10)
        pdf.cell(w=39, h=10, txt=f"{value}", border=1, align='C')

    pdf.ln()
    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=50, h=15, txt=f"The total price is {total}.")

    # Add company name and logo
    pdf.ln()
    pdf.set_font(family="Times", size=16, style="B")
    pdf.cell(w=40, h=15, txt="Python Project")
    pdf.image("python.png", h=12)

    # Make a directory for PDF invoices if it doesn't exist
    PDFs_dir = Path("PDFs")
    PDFs_dir.mkdir(parents=True, exist_ok=True)

    pdf.output(f"PDFs/{path}.pdf")
