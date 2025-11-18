# processor.py
import pandas as pd
import os
import math
from collections import defaultdict

def send_email_with_attachment(
    smtp_server, smtp_port, sender_email, sender_password,
    recipient_email, subject, body, attachment_path
):
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.base import MIMEBase
    from email.mime.text import MIMEText
    from email import encoders

    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = recipient_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    with open(attachment_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(attachment_path)}")
    msg.attach(part)

    with smtplib.SMTP(smtp_server, int(smtp_port)) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, recipient_email, msg.as_string())

    print(f"Sent email to {recipient_email} with {os.path.basename(attachment_path)}")

def split_records_keep_then_topup(input_file, output_folder, known_banks, summary_filename="bank_summary.xlsx"):
    df = pd.read_excel(input_file)
    if 'Bankname' not in df.columns:
        raise ValueError("The sheet must have a column named 'Bankname'")

    os.makedirs(output_folder, exist_ok=True)
    total_records = len(df)
    num_known = len(known_banks)
    target_per_bank = math.ceil(total_records / num_known)

    distributed_data = defaultdict(list)
    pool = []

    for bank, bank_df in df.groupby("Bankname"):
        records = bank_df.to_dict("records")
        if bank in known_banks:
            if len(records) <= target_per_bank:
                distributed_data[bank].extend(records)
            else:
                distributed_data[bank].extend(records[:target_per_bank])
                pool.extend(records[target_per_bank:])
        else:
            pool.extend(records)

    pool_idx = 0
    for bank in known_banks:
        current_count = len(distributed_data[bank])
        needed = target_per_bank - current_count
        if needed > 0 and pool_idx < len(pool):
            take = pool[pool_idx: pool_idx + needed]
            distributed_data[bank].extend(take)
            pool_idx += len(take)

    # Save per-bank files
    saved_files = []
    for bank in known_banks:
        safe_bank = "".join(c if c.isalnum() else "_" for c in str(bank))
        output_file = os.path.join(output_folder, f"{safe_bank}.xlsx")
        pd.DataFrame(distributed_data[bank]).to_excel(output_file, index=False)
        saved_files.append(output_file)

    # Summaries
    summary_file = os.path.join(output_folder, summary_filename)
    with pd.ExcelWriter(summary_file, engine="openpyxl") as writer:
        full_summary = df.groupby("Bankname").size().reset_index(name="Original Records")
        total_full = pd.DataFrame([{"Bankname": "TOTAL", "Original Records": full_summary["Original Records"].sum()}])
        full_summary = pd.concat([full_summary, total_full], ignore_index=True)
        full_summary.to_excel(writer, sheet_name="Full_Summary_All_Banks", index=False)

        balanced_summary = pd.DataFrame(
            [{"Bankname": bank, "Final Records": len(distributed_data[bank])} for bank in known_banks]
        )
        total_balanced = pd.DataFrame([{"Bankname": "TOTAL", "Final Records": balanced_summary["Final Records"].sum()}])
        balanced_summary = pd.concat([balanced_summary, total_balanced], ignore_index=True)
        balanced_summary.to_excel(writer, sheet_name="Balanced_Summary_Known_Banks", index=False)

    return summary_file, saved_files

def load_contacts(contacts_path):
    contacts_df = pd.read_excel(contacts_path)
    if not {"Bankname", "Email"}.issubset(contacts_df.columns):
        raise ValueError("Contacts file must have columns: Bankname, Email")
    def normalize_name(name: str) -> str:
        return (str(name).strip().lower().replace(".", "").replace("limited", "ltd"))
    bank_emails = {
        normalize_name(row["Bankname"]): row["Email"]
        for _, row in contacts_df.iterrows()
    }
    return bank_emails
