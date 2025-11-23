from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
import uvicorn
from openpyxl import Workbook, load_workbook
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

app = FastAPI()

# ----------------------------------------
# STATIC FILES (HTML)
# ----------------------------------------
app.mount("/static", StaticFiles(directory="static"), name="static")


# ----------------------------------------
# SERVE FRONTEND
# ----------------------------------------
@app.get("/", response_class=HTMLResponse)
async def landing_page():
    return FileResponse("static/index.html")


# ----------------------------------------
# EXCEL (CREATE IF NOT EXISTS)
# ----------------------------------------
EXCEL_FILE = "submissions.xlsx"

if not os.path.exists(EXCEL_FILE):
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Email", "Message"])
    wb.save(EXCEL_FILE)

# ----------------------------------------
# EMAIL CONFIG
# ----------------------------------------

YOUR_EMAIL = "sansup7@gmail.com"
YOUR_PASSWORD = "hrop czlp adew holm"  # Use App Password (not your real password)
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587


def send_email(name, email, message):
    subject = "New Landing Page Submission"

    body = f"""
    You have a new submission:

    Name: {name}
    Email: {email}
    Message:
    {message}
    """

    msg = MIMEMultipart()
    msg["From"] = YOUR_EMAIL
    msg["To"] = YOUR_EMAIL
    msg["Subject"] = subject

    msg.attach(MIMEText(body, "plain"))

    try:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(YOUR_EMAIL, YOUR_PASSWORD)
        server.sendmail(YOUR_EMAIL, YOUR_EMAIL, msg.as_string())
        server.quit()
        return True
    except Exception as e:
        print("Email error:", e)
        return False


# ----------------------------------------
# RECEIVE FORM DATA
# ----------------------------------------
@app.post("/contact")
async def save_contact(request: Request):
    data = await request.json()

    name = data.get("name")
    email = data.get("email")
    message = data.get("message")

    # Save to Excel
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append([name, email, message])
    wb.save(EXCEL_FILE)

    # Send email
    email_sent = send_email(name, email, message)

    return {
        "message": "Thank you! Saved to Excel & Email sent.",
        "email_status": email_sent
    }


# ----------------------------------------
# RUN
# ----------------------------------------
if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8000)
