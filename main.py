# main.py
import os
import uuid
from fastapi import FastAPI, UploadFile, File, BackgroundTasks, HTTPException, Form
from fastapi.responses import JSONResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from processor import split_records_keep_then_topup, load_contacts, send_email_with_attachment
import pandas as pd

app = FastAPI(title="Bank Distribution Service")

# Ensure outputs directory
os.makedirs("outputs", exist_ok=True)
app.mount("/files", StaticFiles(directory="outputs"), name="files")
app.mount("/static", StaticFiles(directory="static"), name="static")

# Environment SMTP settings (set these on Render or locally)
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = os.getenv("SMTP_PORT", "587")
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")
SEND_EMAILS_FLAG = os.getenv("SEND_EMAILS", "true").lower() != "false"

@app.get("/", response_class=HTMLResponse)
def index():
    index_path = os.path.join("static", "index.html")
    if os.path.exists(index_path):
        with open(index_path, "r", encoding="utf-8") as f:
            return HTMLResponse(f.read())
    return HTMLResponse("<h3>Upload UI not found. Please add static/index.html</h3>")

@app.post("/run")
async def run_job(
    background_tasks: BackgroundTasks,
    master: UploadFile = File(...),
    contacts: UploadFile = File(...),
    sender_email: str | None = Form(None)
):
    # Use env sender unless overridden in form
    effective_sender = sender_email or SENDER_EMAIL
    if not (effective_sender and SENDER_PASSWORD) and SEND_EMAILS_FLAG:
        raise HTTPException(status_code=500, detail="SMTP credentials not configured on server.")

    # Save uploads
    job_id = str(uuid.uuid4())[:8]
    job_folder = os.path.join("outputs", job_id)
    os.makedirs(job_folder, exist_ok=True)
    master_path = os.path.join(job_folder, master.filename)
    contacts_path = os.path.join(job_folder, contacts.filename)

    with open(master_path, "wb") as f:
        f.write(await master.read())
    with open(contacts_path, "wb") as f:
        f.write(await contacts.read())

    # Known banks (can be made dynamic later)
    known_banks = [
        "BANK OF BARODA", "BANK OF INDIA", "CANARA BANK", "CENTRAL BANK OF INDIA",
        "ICICI BANK LTD", "IDBI LTD.", "INDIAN BANK",
        "INDIAN OVERSEAS BANK", "KARNATAKA BANK LTD", "KOTAK MAHINDRA BANK LTD",
        "PUNJAB NATIONAL BANK", "STATE BANK OF INDIA", "UCO BANK", "UNION BANK OF INDIA"
    ]

    # Run distribution
    try:
        summary_file, per_bank_files = split_records_keep_then_topup(master_path, job_folder, known_banks, summary_filename="bank_summary.xlsx")
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))

    # Load contacts
    try:
        bank_emails = load_contacts(contacts_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Contacts error: {e}")

    # background email worker
    def email_worker():
        if not SEND_EMAILS_FLAG:
            print("SEND_EMAILS is false — skipping actual email sends.")
            return

        for bank in known_banks:
            safe_bank = "".join(c if c.isalnum() else "_" for c in str(bank))
            file_path = os.path.join(job_folder, f"{safe_bank}.xlsx")
            bank_lookup = bank.strip().lower().replace(".", "").replace("limited", "ltd")
            recipient = bank_emails.get(bank_lookup)
            if recipient and pd.notna(recipient):
                subject = f"Beneficiaries Details for sanction of Home Loan for {bank}"
                body = f"Dear {bank},\n\nPlease find attached excel sheet (automated send).\n\nRegards,\nTeam"
                try:
                    send_email_with_attachment(SMTP_SERVER, SMTP_PORT, effective_sender, SENDER_PASSWORD, recipient, subject, body, file_path)
                except Exception as e:
                    print(f"Failed to send to {recipient}: {e}")
            else:
                print(f"No email for {bank}, skipping.")

        # send summary to operator
        try:
            send_email_with_attachment(SMTP_SERVER, SMTP_PORT, effective_sender, SENDER_PASSWORD, effective_sender, "Bank Summary", "Attached is bank summary", summary_file)
        except Exception as e:
            print("Failed to email summary:", e)

    background_tasks.add_task(email_worker)

    relative_summary = os.path.relpath(summary_file, "outputs")
    summary_url = f"/files/{relative_summary.replace(os.path.sep, '/')}"
    return JSONResponse({"job_id": job_id, "summary_url": summary_url, "message": "Files created and emails queued in background."})
