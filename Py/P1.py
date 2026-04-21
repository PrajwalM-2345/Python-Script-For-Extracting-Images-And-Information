import pandas as pd
import requests
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import re

excel_file = "data.xlsx"

df = pd.read_excel(excel_file)
df.columns = df.columns.str.strip()

doc = Document()

if not os.path.exists("images"):
    os.makedirs("images")

def extract_drive_file_id(url):
    if pd.isna(url):
        return None
    
    url = str(url)

    # handle different drive formats
    patterns = [
        r'/d/(.*?)/',
        r'id=(.*?)&',
        r'id=(.*)'
    ]

    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    
    return None

for i, row in df.iterrows():
    email = str(row["Email Address"])
    achievement = str(row["Achievement Title"])
    image_url = row["Certificate Photo"]

    # TEXT
    p1 = doc.add_paragraph()
    p1.add_run("Email: ").bold = True
    p1.add_run(email)

    p2 = doc.add_paragraph()
    p2.add_run("Achievement Title: ").bold = True
    p2.add_run(achievement)

    doc.add_paragraph("")

    # IMAGE
    try:
        file_id = extract_drive_file_id(image_url)

        if file_id:
            download_url = f"https://drive.google.com/uc?export=download&id={file_id}"
            response = requests.get(download_url)

            if response.status_code == 200:
                img_path = f"images/{i}.jpg"
                with open(img_path, "wb") as f:
                    f.write(response.content)

                doc.add_picture(img_path, width=Inches(2.5))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                doc.add_paragraph("⚠️ Image download failed")
        else:
            doc.add_paragraph("⚠️ Invalid or empty link")

    except Exception as e:
        doc.add_paragraph("⚠️ Error loading image")

    doc.add_paragraph("")
    doc.add_paragraph("-" * 40)
    doc.add_paragraph("")

doc.save("output.docx")

print("✅ Done — images should now appear")