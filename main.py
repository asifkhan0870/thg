import pandas as pd
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.lib.pagesizes import A4
from PIL import Image as PILImage
import numpy as np
import os

# ===============================
# SETTINGS
# ===============================
LOGO_PATH = "logo.png"
SIGNATURE_PATH = "signature.jpeg"
EXCEL_FILE = "Greentech.xlsx"
OUTPUT_FOLDER = "generated_invoices"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ===============================
# CLEAN SIGNATURE
# ===============================
def clean_signature(input_path, output_path):
    img = PILImage.open(input_path).convert("RGB")
    np_img = np.array(img)

    gray = np.mean(np_img, axis=2)

    clean_img = np.ones_like(np_img) * 255

    threshold = 100
    clean_img[gray < threshold] = [0, 0, 0]

    final_img = PILImage.fromarray(clean_img.astype(np.uint8))
    final_img.save(output_path, "PNG")

CLEAN_SIGNATURE = "clean_signature.png"
clean_signature(SIGNATURE_PATH, CLEAN_SIGNATURE)

# ===============================
# READ EXCEL
# ===============================
df = pd.read_excel(EXCEL_FILE, header=None)
df.columns = ["Company Name", "Country", "Amount", "Date", "Invoice Number"]

styles = getSampleStyleSheet()
normal = styles['Normal']

# ===============================
# GENERATE INVOICES
# ===============================
for index, row in df.iterrows():

    invoice_number = str(row["Invoice Number"])
    file_path = os.path.join(OUTPUT_FOLDER, f"{invoice_number}.pdf")

    doc = SimpleDocTemplate(file_path, pagesize=A4)
    elements = []

    # DATE FORMAT
    date_value = pd.to_datetime(row["Date"], errors="coerce")
    if pd.notnull(date_value):
        formatted_date = date_value.strftime("%A, %B %d, %Y")
    else:
        formatted_date = str(row["Date"])

    # LOGO
    logo = Image(LOGO_PATH, width=1.6*inch, height=1.6*inch)
    logo.hAlign = 'CENTER'
    elements.append(logo)
    elements.append(Spacer(1, 0.4 * inch))

    # BILLING
    billing_data = [
        ["Billing To:", "", formatted_date],
        [row["Company Name"], "", invoice_number],
        [row["Country"], "", ""],
    ]

    billing_table = Table(billing_data, colWidths=[2.5*inch, 1*inch, 2*inch])
    billing_table.setStyle(TableStyle([
        ('ALIGN',(2,0),(2,-1),'RIGHT'),
    ]))

    elements.append(billing_table)
    elements.append(Spacer(1, 0.4 * inch))

    # HEADER
    desc_header = [["Description", "Total"]]
    desc_table = Table(desc_header, colWidths=[4*inch, 1.5*inch])
    desc_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor("#184D8A")),
        ('TEXTCOLOR',(0,0),(-1,-1),colors.white),
        ('ALIGN',(1,0),(1,0),'RIGHT'),
    ]))
    elements.append(desc_table)

    # AMOUNT
    amount = pd.to_numeric(row["Amount"], errors="coerce") or 0
    amount_formatted = "${:,.2f}".format(amount)

    service_data = [["Business Consulting", amount_formatted]]
    service_table = Table(service_data, colWidths=[4*inch, 1.5*inch])
    service_table.setStyle(TableStyle([
        ('ALIGN',(1,0),(1,0),'RIGHT'),
        ('LINEBELOW',(0,0),(-1,0),0.5,colors.black),
    ]))
    elements.append(service_table)
    elements.append(Spacer(1, 0.3 * inch))

    # TOTAL
    total_data = [["Total", amount_formatted]]
    total_table = Table(total_data, colWidths=[4*inch, 1.5*inch])
    total_table.setStyle(TableStyle([
        ('ALIGN',(1,0),(1,0),'RIGHT'),
        ('LINEABOVE',(0,0),(-1,0),1,colors.black),
        ('LINEBELOW',(0,0),(-1,0),1,colors.black),
    ]))
    elements.append(total_table)

    # ===============================
    # 🔥 SIGNATURE (MORE LEFT)
    # ===============================
    sign = Image(CLEAN_SIGNATURE, width=2.2*inch, height=0.9*inch)

    sign_table = Table([[sign]], colWidths=[6.0*inch])
    sign_table.setStyle(TableStyle([
        ('LEFTPADDING', (0,0), (0,0), -20),  # 👈 shift more left
        ('TOPPADDING', (0,0), (-1,-1), 12),
        ('BOTTOMPADDING', (0,0), (-1,-1), 0),
    ]))

    elements.append(sign_table)

    # SMALL GAP
    elements.append(Spacer(1, 0.05 * inch))

    # FOOTER
    elements.append(Paragraph("<b>SERVICE NOTE:</b>", normal))
    elements.append(Paragraph("Due Diligence Consulting", normal))
    elements.append(Paragraph("(SUPPLY MEANT FOR EXPORT UNDER BOND WITHOUT PAYMENT OF INTEGRATED TAX)", normal))
    elements.append(Spacer(1, 0.2 * inch))

    elements.append(Paragraph("The Hashmi Group", normal))
    elements.append(Paragraph("Address: RZ-1707, Tughlakabad Extension, New Delhi, 110019", normal))
    elements.append(Paragraph("Phone: +91 9311353705", normal))
    elements.append(Paragraph("For Support: admin@thehashmigroup.com", normal))
    elements.append(Paragraph("GSTN Number: 07BGDPH6530G1ZN", normal))
    elements.append(Paragraph("HSN/SAC 998311", normal))

    doc.build(elements)

print("✅ Invoices generated successfully!")