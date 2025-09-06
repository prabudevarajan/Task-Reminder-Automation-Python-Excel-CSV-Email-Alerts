import pandas as pd
import smtplib
from email.mime.text import MIMEText
from datetime import datetime
import schedule, time, json, os

FILE_NAME = "task.xlsx"
CONFIG_FILE = "config.json"
LOG_FILE = "log.txt"

# Reminder days
reminder_days = [15, 7, 3, 1, 0]

# Load SMTP settings
def load_config():
    if not os.path.exists(CONFIG_FILE):
        raise FileNotFoundError("SMTP config.json missing! Run ui.py first.")
    with open(CONFIG_FILE, "r") as f:
        return json.load(f)

config = load_config()
SMTP_SERVER = config["SMTP_SERVER"]
SMTP_PORT = config["SMTP_PORT"]
SMTP_EMAIL = config["SMTP_EMAIL"]
SMTP_USER = config["SMTP_EMAIL"]
SMTP_PASSWORD = config["SMTP_PASSWORD"]

# Logging
def log(message):
    with open(LOG_FILE, "a") as f:
        f.write(f"{datetime.now()} - {message}\n")

# Send email
def send_email(to_email, subject, body):
    msg = MIMEText(body)
    msg['Subject'] = subject
    msg['From'] = SMTP_EMAIL
    msg['To'] = to_email

    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(SMTP_USER, SMTP_PASSWORD)
            server.sendmail(SMTP_EMAIL, [to_email], msg.as_string())
        log(f"✅ Email sent to {to_email}: {subject}")
    except Exception as e:
        log(f"❌ Error sending email to {to_email}: {e}")

# Check tasks
def check_and_send_reminders():
    tasks = pd.read_excel(FILE_NAME)
    today = datetime.now().date()

    for _, row in tasks.iterrows():
        task_name = row["task_name"]
        due_date = pd.to_datetime(row["due_date"]).date()
        assigned_to = row["assigned_to"]
        email = row["email"]
        template = row["template"]

        days_left = (due_date - today).days

        if days_left in reminder_days:
            subject = f"Reminder: {task_name} is due in {days_left} day(s)"
            body = template.replace("{task_name}", task_name) \
                           .replace("{due_date}", due_date.strftime("%Y-%m-%d")) \
                           .replace("{days_left}", str(days_left)) \
                           .replace("{assigned_to}", assigned_to)
            send_email(email, subject, body)

# Run once at start
check_and_send_reminders()

# Schedule daily
schedule.every().day.at("09:00").do(check_and_send_reminders)

print("✅ Scheduler started... (press Ctrl+C to stop)")
while True:
    schedule.run_pending()
    time.sleep(60)
