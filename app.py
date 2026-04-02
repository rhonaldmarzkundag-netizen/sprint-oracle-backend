from fastapi import FastAPI, UploadFile, Form, HTTPException
from fastapi.responses import FileResponse
import pandas as pd
import re
from openpyxl import load_workbook
import shutil
import os
import uuid

app = FastAPI()

# =========================
# CONFIG
# =========================

from fastapi.middleware.cors import CORSMiddleware

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
``
OWNER_SHEET_MAP = {
    "Ronald Undag": "RONALD",
    "Mike Sara": "MIKE",
    "Mark Aguinaldo": "MARK",
    "Jonathan Jara": "JONATHAN"
}

TEMP_DIR = "temp"
os.makedirs(TEMP_DIR, exist_ok=True)


# =========================
# HELPERS (UNCHANGED LOGIC)
# =========================

def extract_owners(owner_field):
    if pd.isna(owner_field):
        return []

    text = owner_field.split("<")[0]
    chunks = re.split(r"\)\s*", text)

    owners = []
    for chunk in chunks:
        name = chunk.split("(")[0].strip()
        if name:
            owners.append(name)

    return owners


def find_start_row(ws, target_sprint):
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and str(cell.value).strip().upper() == target_sprint:
                return cell.row + 1

    raise ValueError(f"'{target_sprint}' not found in sheet {ws.title}")


def write_to_sheet(ws, start_row, task, points, owner, status):
    row = start_row
    while ws.cell(row=row, column=2).value:
        row += 1

    ws.cell(row=row, column=2, value=task)
    ws.cell(row=row, column=3, value=points)
    ws.cell(row=row, column=4, value=owner)
    ws.cell(row=row, column=5, value=status)


# =========================
# MAIN ENDPOINT
# =========================

@app.post("/generate")
async def generate_report(
    sprint: str = Form(...),
    csv_file: UploadFile = Form(...),
    excel_file: UploadFile = Form(...)
):
    job_id = str(uuid.uuid4())

    csv_path = os.path.join(TEMP_DIR, f"{job_id}.csv")
    excel_path = os.path.join(TEMP_DIR, f"{job_id}.xlsx")
    output_path = os.path.join(TEMP_DIR, f"Generated_{sprint}.xlsx")

    # Save uploaded files
    with open(csv_path, "wb") as f:
        shutil.copyfileobj(csv_file.file, f)

    with open(excel_path, "wb") as f:
        shutil.copyfileobj(excel_file.file, f)

    # Read CSV
    df = pd.read_csv(csv_path)
    df["Sprint_clean"] = df["Sprint"].astype(str).str.upper().str.strip()
    df = df[df["Sprint_clean"].str.contains(sprint.upper())]

    if df.empty:
        raise HTTPException(status_code=400, detail="No rows found for selected sprint")

    wb = load_workbook(excel_path)

    insert_counter = {sheet: 0 for sheet in OWNER_SHEET_MAP.values()}

    for _, r in df.iterrows():
        task = r["Oracle HCM Migration"]
        points = r["Story Points"]
        status = r["Stage"]

        owners = extract_owners(r["Owner"])
        if not owners:
            continue

        for owner in owners:
            if owner not in OWNER_SHEET_MAP:
                continue

            sheet_name = OWNER_SHEET_MAP[owner]
            if sheet_name not in wb.sheetnames:
                continue

            ws = wb[sheet_name]

            try:
                start_row = find_start_row(ws, sprint.upper())
            except ValueError:
                continue

            write_to_sheet(ws, start_row, task, points, owner, status)
            insert_counter[sheet_name] += 1

    wb.save(output_path)

    return FileResponse(
        output_path,
        filename=f"Generated_{sprint}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )