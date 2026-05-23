"""
Family Law Petition Intake System — NY Law Esq.
Flow: client fills form → server emails .docx to attorney → client sees thank-you page.
"""
import os, io, smtplib, traceback
from email.message import EmailMessage
from datetime import datetime
import openpyxl
from flask import Flask, render_template, request
from generators import (
    generate_custody_petition,
    generate_modification_custody_petition,
    generate_enforcement_custody_petition,
    generate_child_support_petition,
    generate_modification_support_petition,
    generate_financial_disclosure,
)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "nylawesq-intake-secret")

ATTORNEY_EMAIL = os.environ.get("ATTORNEY_EMAIL", "dawud@nylawesq.com")
EMAIL_USER     = os.environ.get("EMAIL_USER",     "")
EMAIL_PASSWORD = os.environ.get("EMAIL_PASSWORD", "")
SMTP_HOST      = os.environ.get("SMTP_HOST",      "smtp.gmail.com")
SMTP_PORT      = int(os.environ.get("SMTP_PORT",  "465"))

DATA_DIR   = os.path.join(os.path.dirname(__file__), "data")
EXCEL_FILE = os.path.join(DATA_DIR, "clients.xlsx")


# ── Excel storage ─────────────────────────────────────────────────────────────
def _init_excel():
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Clients"
        ws.append([
            "Submission Date", "Petition Type",
            "Client Name", "Client DOB", "Client Address",
            "Client Phone", "Client Email", "Client Occupation", "Client SSN",
            "Other Parent Name", "Other Parent DOB", "Other Parent Address",
            "Other Parent Phone", "Other Parent Email", "Other Parent Occupation", "Other Parent SSN",
            "Children Names", "Children DOBs", "Children Addresses",
        ])
        wb.save(EXCEL_FILE)

_init_excel()

def _save_to_excel(petition_type, data):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Clients"]
        ws.append([
            datetime.now().strftime("%Y-%m-%d %H:%M"), petition_type,
            data.get("petitioner_name", ""), data.get("petitioner_dob", ""),
            data.get("petitioner_address", ""), data.get("petitioner_phone", ""),
            data.get("petitioner_email", ""), data.get("petitioner_occupation", ""),
            data.get("petitioner_ssn", ""),
            data.get("respondent_name", ""), data.get("respondent_dob", ""),
            data.get("respondent_address", ""), data.get("respondent_phone", ""),
            data.get("respondent_email", ""), data.get("respondent_occupation", ""),
            data.get("respondent_ssn", ""),
            "; ".join(data.get("child_names", [])),
            "; ".join(data.get("child_dobs",  [])),
            "; ".join(data.get("child_addresses", [])),
        ])
        wb.save(EXCEL_FILE)
    except Exception as e:
        print(f"[Excel] Save error: {e}")


# ── Email delivery ────────────────────────────────────────────────────────────
def _send_petition_email(petition_type, client_name, doc_bytes, filename):
    if not EMAIL_USER or not EMAIL_PASSWORD:
        print("[Email] No credentials set — skipping. Set EMAIL_USER and EMAIL_PASSWORD.")
        return False
    try:
        msg = EmailMessage()
        msg["Subject"] = f"New Intake: {petition_type} — {client_name}"
        msg["From"]    = EMAIL_USER
        msg["To"]      = ATTORNEY_EMAIL
        msg.set_content(
            f"A new client intake has been submitted.\n\n"
            f"Petition Type : {petition_type}\n"
            f"Client Name   : {client_name}\n"
            f"Submitted At  : {datetime.now().strftime('%B %d, %Y at %I:%M %p')}\n\n"
            f"The completed petition is attached.\n\n"
            f"— NY Law Esq. Intake System"
        )
        msg.add_attachment(
            doc_bytes,
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.wordprocessingml.document",
            filename=filename,
        )
        with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as smtp:
            smtp.login(EMAIL_USER, EMAIL_PASSWORD)
            smtp.send_message(msg)
        print(f"[Email] Sent '{filename}' to {ATTORNEY_EMAIL}")
        return True
    except Exception:
        print(f"[Email] Failed:\n{traceback.format_exc()}")
        return False

# ── Form parsing ──────────────────────────────────────────────────────────────
def _parse_children(form):
    return {
        "child_names":     [n.strip() for n in form.getlist("child_name")    if n.strip()],
        "child_dobs":      [d.strip() for d in form.getlist("child_dob")     if d.strip()],
        "child_addresses": [a.strip() for a in form.getlist("child_address") if a.strip()],
        "child_genders":   [g.strip() for g in form.getlist("child_gender")  if g.strip()],
    }

def _handle_submission(petition_type, generator_fn, data, filename_prefix):
    _save_to_excel(petition_type, data)
    doc_bytes   = generator_fn(data)
    client_name = data.get("petitioner_name", "Client")
    filename    = f"{filename_prefix}_{client_name.replace(' ', '_')}.docx"
    _send_petition_email(petition_type, client_name, doc_bytes, filename)
    return render_template("thankyou.html", petition_type=petition_type,
                           client_name=client_name.title())


# ── Routes ────────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/custody", methods=["GET", "POST"])
def custody():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Custody/Visitation Petition",
                                  generate_custody_petition, data, "Custody_Petition")
    return render_template("custody.html")

@app.route("/modification-custody", methods=["GET", "POST"])
def modification_custody():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Modification of Custody/Visitation",
                                  generate_modification_custody_petition, data, "Modification_Custody")
    return render_template("modification_custody.html")

@app.route("/enforcement-custody", methods=["GET", "POST"])
def enforcement_custody():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Enforcement of Custody/Visitation",
                                  generate_enforcement_custody_petition, data, "Enforcement_Custody")
    return render_template("enforcement_custody.html")

@app.route("/child-support", methods=["GET", "POST"])
def child_support():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Child Support Petition",
                                  generate_child_support_petition, data, "Child_Support")
    return render_template("child_support.html")

@app.route("/modification-support", methods=["GET", "POST"])
def modification_support():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Modification of Child Support",
                                  generate_modification_support_petition, data, "Modification_Support")
    return render_template("modification_support.html")

@app.route("/financial-disclosure", methods=["GET", "POST"])
def financial_disclosure():
    if request.method == "POST":
        data = {**request.form.to_dict(), **_parse_children(request.form)}
        return _handle_submission("Financial Disclosure Affirmation",
                                  generate_financial_disclosure, data, "Financial_Disclosure")
    return render_template("financial_disclosure.html")

# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("\n" + "="*60)
    print("  NY Law Esq. — Family Law Intake System")
    print("  Open your browser to: http://localhost:5000")
    if not EMAIL_USER:
        print("\n  NOTE: EMAIL_USER not set — submissions won't be emailed.")
        print("  Set EMAIL_USER and EMAIL_PASSWORD to enable email delivery.")
    print("="*60 + "\n")
    app.run(debug=False, host="0.0.0.0", port=5000)
