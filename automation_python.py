import os
from datetime import datetime

import pandas as pd
from PIL import Image
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader


# =========================
# INPUT FOLDER PATH
# =========================
input_folder = r"C:\Users\piyus\OneDrive\Desktop\python\Assignment\capistone.project\input folder"

# =========================
# STAMP IMAGE PATH
# =========================
stamp_file = r"C:\Users\piyus\OneDrive\Desktop\python\Assignment\capistone.project\stamp.png"

# =========================
# OUTPUT FOLDER
# =========================
output_folder = r"C:\Users\piyus\OneDrive\Desktop\python\Assignment\capistone.project\stamped_pdfs"

# Create output folder
os.makedirs(output_folder, exist_ok=True)

# Excel report path
report_path = r"C:\Users\piyus\OneDrive\Desktop\python\Assignment\capistone.project\report.xlsx"

# Store report data
report = []


# =========================
# CHECK STAMP FILE
# =========================
if not os.path.exists(stamp_file):
    print("Stamp file not found")
    exit()

# Validate image
try:
    Image.open(stamp_file)
except:
    print("Invalid stamp image")
    exit()


# =========================
# GET ALL PDF FILES
# =========================
pdf_files = [
    f for f in os.listdir(input_folder)
    if f.lower().endswith(".pdf")
]

print("\n==============================")
print("PDF STAMPING STARTED")
print("==============================")

print("\nTotal PDFs Found:", len(pdf_files))


# =========================
# PROCESS PDFs
# =========================
for file in pdf_files:

    print(f"\nProcessing: {file}")

    pdf_path = os.path.join(input_folder, file)

    try:

        reader = PdfReader(pdf_path)

        # Empty PDF check
        if len(reader.pages) == 0:
            raise Exception("Empty PDF")

        writer = PdfWriter()

        total_pages = len(reader.pages)

        for i, page in enumerate(reader.pages):

            # Last page only
            if i == total_pages - 1:

                width = float(page.mediabox.width)
                height = float(page.mediabox.height)

                temp_pdf = "temp_stamp.pdf"

                # Create temporary PDF for stamp
                c = canvas.Canvas(temp_pdf, pagesize=(width, height))

                stamp = ImageReader(stamp_file)

                # Bottom-right position
                c.drawImage(
                    stamp,
                    width - 170,
                    20,
                    width=150,
                    height=150,
                    mask='auto'
                )

                c.save()

                # Merge stamp with last page
                overlay_reader = PdfReader(temp_pdf)
                overlay_page = overlay_reader.pages[0]

                page.merge_page(overlay_page)

                # Delete temp file
                os.remove(temp_pdf)

            writer.add_page(page)

        # Output file name
        output_name = file.replace(".pdf", "_stamped.pdf")
        output_name = output_name.replace(".PDF", "_stamped.pdf")

        output_path = os.path.join(output_folder, output_name)

        # Save stamped PDF
        with open(output_path, "wb") as output_file:
            writer.write(output_file)

        print("SUCCESS")
        print("Saved To:", output_path)

        report.append({
            "File Name": file,
            "Stamped": True,
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Remarks": "Success"
        })

    except Exception as e:

        print("FAILED:", e)

        report.append({
            "File Name": file,
            "Stamped": False,
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Remarks": str(e)
        })


# =========================
# CREATE EXCEL REPORT
# =========================
df = pd.DataFrame(report)

df.to_excel(report_path, index=False)

print("\n==============================")
print("PROCESS COMPLETED")
print("==============================")

print("\nExcel Report Saved:")
print(report_path)

print("\nStamped PDFs Folder:")
print(output_folder)

print("\nDONE")