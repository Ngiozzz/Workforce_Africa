import shutil
from pathlib import Path
from random import shuffle
from openpyxl import Workbook, load_workbook
from datetime import date

# =============================
# CONFIGURATION
# =============================
EXCEL_PATH = Path("ATS_Brain_Data.xlsx")
BASE_CV_DIR = Path("data")
UNASSIGNED_FOLDER = BASE_CV_DIR / "unassigned"

PERSON_FOLDERS = {
    "Robert": BASE_CV_DIR / "Robert",
    "Aggneta": BASE_CV_DIR / "Aggneta",
    "Glenn": BASE_CV_DIR / "Glenn",
    "Rahab": BASE_CV_DIR / "Rahab",
}

ALLOWED_EXTENSIONS = {".pdf", ".docx", ".doc"}
CVS_PER_FOLDER = 185
TODAY = date.today().isoformat()

# Ensure target folders exist
for folder in PERSON_FOLDERS.values():
    folder.mkdir(parents=True, exist_ok=True)

# =============================
# STEP 1: RANDOMLY DISTRIBUTE CVs
# =============================
all_cvs = [f for f in UNASSIGNED_FOLDER.iterdir() if f.suffix.lower() in ALLOWED_EXTENSIONS]
shuffle(all_cvs)  # randomize

start = 0
for person, folder in PERSON_FOLDERS.items():
    end = start + CVS_PER_FOLDER
    for cv in all_cvs[start:end]:
        shutil.move(str(cv), folder / cv.name)
    start = end

print("✅ CVs distributed randomly to folders.")

# =============================
# STEP 2: POPULATE EXCEL
# =============================
def get_existing_filenames(sheet):
    return {
        row[0].value
        for row in sheet.iter_rows(min_row=2, max_col=1)
        if row[0].value
    }

def collect_cvs():
    """Returns list of (file_name, owner)"""
    records = []
    for owner, folder in PERSON_FOLDERS.items():
        if not folder.exists():
            continue
        for file in folder.iterdir():
            if file.suffix.lower() in ALLOWED_EXTENSIONS:
                records.append((file.name, owner))
    return records

# Load or create workbook
if EXCEL_PATH.exists():
    wb = load_workbook(EXCEL_PATH)
else:
    wb = Workbook()
    wb.remove(wb.active)

    wb.create_sheet("Document_Index").append(
        ["file_name", "source", "ingestion_date", "data_split", "status"]
    )
    wb.create_sheet("Ground_Truth").append(
        ["file_name", "cv_location"]
    )
    wb.create_sheet("Predictions_And_Metrics").append(
        ["file_name"]
    )
    wb.create_sheet("Resume_Level_Metrics").append(
        ["file_name"]
    )
    wb.create_sheet("Error_And_Feedback").append(
        ["file_name"]
    )

# Sheet references
doc_index = wb["Document_Index"]
ground_truth = wb["Ground_Truth"]
predictions = wb["Predictions_And_Metrics"]
resume_metrics = wb["Resume_Level_Metrics"]
errors = wb["Error_And_Feedback"]

existing_doc = get_existing_filenames(doc_index)
existing_gt = get_existing_filenames(ground_truth)
existing_pred = get_existing_filenames(predictions)
existing_resume = get_existing_filenames(resume_metrics)
existing_errors = get_existing_filenames(errors)

# Populate sheets
for file_name, owner in collect_cvs():

    # Sheet 1
    if file_name not in existing_doc:
        doc_index.append([
            file_name,
            "Uploaded",
            TODAY,
            "train",
            ""
        ])

    # Sheet 2
    if file_name not in existing_gt:
        ground_truth.append([
            file_name,
            owner
        ])

    # Sheets 3–5
    if file_name not in existing_pred:
        predictions.append([file_name])
    if file_name not in existing_resume:
        resume_metrics.append([file_name])
    if file_name not in existing_errors:
        errors.append([file_name])

# Save workbook
wb.save(EXCEL_PATH)
print("✅ ATS Brain Excel updated successfully with ownership.")
