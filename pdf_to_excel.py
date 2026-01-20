import pdfplumber
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
import os
import re

# =========================
# PATH CONFIG
# =========================
PDF_PATH = r"C:\Users\shubhamkargeti\OneDrive - Nagarro\Desktop\Pdf to Excel\Voter Pdf\BCD voter List..AVADH PRATAP SINGH ADDL.SECRETARY SBA KKD COURT .pdf"
OUTPUT_DIR = r"C:\Users\shubhamkargeti\OneDrive - Nagarro\Desktop\Pdf to Excel\Excel"
OUTPUT_EXCEL = os.path.join(OUTPUT_DIR, "BCD_Voter_Page1_FINAL_ORDERED_IMAGES.xlsx")
IMAGE_DIR = os.path.join(OUTPUT_DIR, "images")

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(IMAGE_DIR, exist_ok=True)

# =========================
# EXCEL SETUP
# =========================
wb = Workbook()
ws = wb.active
ws.title = "Page 1"

ws.append([
    "Serial No",
    "Name",
    "Enrollment No",
    "Contact",
    "Address",
    "Photo"
])

# =========================
# RECORD PARSER (UNCHANGED)
# =========================
ENROLL_PATTERN = r"D\/\d+(?:-[A-Z])?\/\d{4}"

def parse_record(record: str) -> dict:
    enroll_match = re.search(ENROLL_PATTERN, record)
    contact_match = re.search(r"Contact:\s*(\d{10})", record)

    if not enroll_match:
        return None

    enroll = enroll_match.group()
    after_enroll = record.split(enroll, 1)[1]

    name = after_enroll.split("Contact:", 1)[0]
    name = name.split("Address:", 1)[0].strip()

    address = ""
    if "Address:" in record:
        address = record.split("Address:", 1)[1].strip()
        address = re.sub(r"\s+\d{1,2}$", "", address)

    return {
        "name": name,
        "enroll": enroll,
        "contact": contact_match.group(1) if contact_match else "",
        "address": address
    }

# =========================
# PDF PROCESSING
# =========================
rows_buffer = []

with pdfplumber.open(PDF_PATH) as pdf:
    page = pdf.pages[0]

    page_width = page.width
    page_height = page.height

    words = page.extract_words(use_text_flow=True)

    left_words, right_words = [], []

    for w in words:
        if w["x0"] < page_width / 2:
            left_words.append((w["top"], w["x0"], w["text"]))
        else:
            right_words.append((w["top"], w["x0"], w["text"]))

    left_words.sort()
    right_words.sort()

    full_text = " ".join(w[2] for w in left_words + right_words)

    full_text = re.sub(r"BAR COUNCIL OF DELHI.*?2026", "", full_text, flags=re.I)
    full_text = re.sub(r"\b1-2000\b.*?\b2,000\b", "", full_text)

    raw_records = re.split(rf"(?={ENROLL_PATTERN})", full_text)
    records = [r.strip() for r in raw_records if re.search(ENROLL_PATTERN, r)]

    # IMAGE GRID
    top_margin = 90
    bottom_margin = 40
    rows = 8
    box_height = (page_height - top_margin - bottom_margin) / rows

    used_images = set()  # ✅ CRITICAL FIX

    for idx, record in enumerate(records):
        data = parse_record(record)
        if not data or not data["name"]:
            continue

        # PDF serial mapping (UNCHANGED)
        if idx < 8:
            pdf_serial = idx * 2 + 1
            col = "left"
            r_index = idx
        else:
            pdf_serial = (idx - 8) * 2 + 2
            col = "right"
            r_index = idx - 8

        x0 = 20 if col == "left" else page_width / 2 + 10
        x1 = page_width / 2 - 30 if col == "left" else page_width - 20
        top = top_margin + r_index * box_height
        bottom = top + box_height

        best_img = None
        best_area = 0

        for img in page.images:
            if id(img) in used_images:
                continue

            ix0, ix1 = img["x0"], img["x1"]
            itop, ibottom = img["top"], img["bottom"]

            inter_x0 = max(ix0, x0)
            inter_x1 = min(ix1, x1)
            inter_y0 = max(itop, top)
            inter_y1 = min(ibottom, bottom)

            if inter_x1 > inter_x0 and inter_y1 > inter_y0:
                area = (inter_x1 - inter_x0) * (inter_y1 - inter_y0)
                if area > best_area:
                    best_area = area
                    best_img = img

        img_path = None
        if best_img:
            used_images.add(id(best_img))

            img_crop = page.crop((
                best_img["x0"],
                best_img["top"],
                best_img["x1"],
                best_img["bottom"]
            ))

            img_path = os.path.join(IMAGE_DIR, f"person_{pdf_serial}.png")
            img_crop.to_image(resolution=200).save(img_path)

        rows_buffer.append({
            "serial": pdf_serial,
            "data": data,
            "img_path": img_path
        })

# =========================
# SORT & WRITE (FINAL)
# =========================
rows_buffer.sort(key=lambda x: x["serial"])

row = 2
for item in rows_buffer:
    ws.cell(row=row, column=1, value=item["serial"])
    ws.cell(row=row, column=2, value=item["data"]["name"])
    ws.cell(row=row, column=3, value=item["data"]["enroll"])
    ws.cell(row=row, column=4, value=item["data"]["contact"])
    ws.cell(row=row, column=5, value=item["data"]["address"])

    if item["img_path"]:
        xl_img = XLImage(item["img_path"])
        xl_img.width = 80
        xl_img.height = 100
        ws.add_image(xl_img, f"F{row}")

    row += 1

wb.save(OUTPUT_EXCEL)
print("✅ PAGE 1 — ROWS AND IMAGES PERFECTLY ALIGNED")
