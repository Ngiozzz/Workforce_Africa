from openpyxl import load_workbook
from pathlib import Path

# =============================
# CONFIG
# =============================
EXCEL_PATH = Path("ATS_Brain_Data.xlsx")
BASE_CV_DIR = Path("data")

PERSON_FOLDERS = {
    "Robert": BASE_CV_DIR / "Robert",
    "Aggneta": BASE_CV_DIR / "Aggneta",
    "Glenn": BASE_CV_DIR / "Glenn",
    "Rahab": BASE_CV_DIR / "Rahab",
}

# =============================
# LOAD WORKBOOK
# =============================
wb = load_workbook(EXCEL_PATH)
ground_truth = wb["Ground_Truth"]

# =============================
# BUILD FILENAME → OWNER MAPPING
# =============================
file_to_owner = {}
for owner, folder in PERSON_FOLDERS.items():
    if not folder.exists():
        continue
    for file in folder.iterdir():
        if file.suffix.lower() in {".pdf", ".docx", ".doc"}:
            file_to_owner[file.name] = owner

# =============================
# UPDATE GROUND_TRUTH SHEET
# =============================
for row in ground_truth.iter_rows(min_row=2):
    file_cell = row[0]
    location_cell = row[1]

    if not location_cell.value and file_cell.value in file_to_owner:
        location_cell.value = file_to_owner[file_cell.value]

# =============================
# SAVE
# =============================
wb.save(EXCEL_PATH)
print("✅ Ground_Truth cv_location column updated successfully.")
