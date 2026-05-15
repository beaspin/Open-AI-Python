"""
embed_images.py
---------------
Reads PDP_URL_Analysis_Results.xlsx, embeds screenshots from the
"URL immagine principale" column into a new Excel file.

Run from the folder that CONTAINS the "PDP analysis" folder:
    python embed_images.py
"""

import os
import shutil
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────
INPUT_FILE   = "PDP_URL_Analysis_Results.xlsx"
OUTPUT_FILE  = "PDP_URL_Analysis_with_Images.xlsx"
IMAGE_COL    = "URL immagine principale"   # column holding PNG paths
IMG_W        = 160    # image width  in pixels
IMG_H        = 110    # image height in pixels
ROW_HEIGHT   = 85     # row height   in points (≈ image height)
# ─────────────────────────────────────────────────────────────────────────────

# 1. Read data and write a clean copy (so openpyxl opens a fresh file)
df = pd.read_excel(INPUT_FILE, sheet_name="Analisi PDP")
shutil.copy(INPUT_FILE, OUTPUT_FILE)

wb = load_workbook(OUTPUT_FILE)
ws = wb["Analisi PDP"]

# 2. Find which Excel column holds the image paths
header_row   = 1
img_col_idx  = df.columns.get_loc(IMAGE_COL) + 1          # 1-based
img_col_letter = get_column_letter(img_col_idx)

# 3. Add a new column header "Screenshot" right after the path column
insert_col_idx    = img_col_idx + 1
insert_col_letter = get_column_letter(insert_col_idx)

# Shift existing columns to the right to make room
ws.insert_cols(insert_col_idx)
ws.cell(row=header_row, column=insert_col_idx, value="Screenshot")
ws.column_dimensions[insert_col_letter].width = IMG_W / 7  # approximate pts

# 4. Embed images
missing, embedded = [], 0

for row_idx, path in enumerate(df[IMAGE_COL], start=2):   # row 2 = first data row
    if pd.isna(path) or str(path).strip() == "":
        continue

    # Resolve path: try as-is, then relative to script location
    full_path = str(path).strip()
    if not os.path.isabs(full_path):
        full_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), full_path)
        # fallback: relative to cwd
        if not os.path.exists(full_path):
            full_path = os.path.join(os.getcwd(), str(path).strip())

    if not os.path.exists(full_path):
        missing.append((row_idx, path))
        continue

    img = XLImage(full_path)
    img.width  = IMG_W
    img.height = IMG_H
    ws.add_image(img, f"{insert_col_letter}{row_idx}")
    ws.row_dimensions[row_idx].height = ROW_HEIGHT
    embedded += 1

wb.save(OUTPUT_FILE)

# 5. Summary
print(f"\n✅  Done — saved: {OUTPUT_FILE}")
print(f"   Embedded : {embedded} images")
print(f"   Skipped  : {len(missing)} paths not found")
if missing:
    print("\n   Missing files (first 10):")
    for r, p in missing[:10]:
        print(f"     row {r}: {p}")
