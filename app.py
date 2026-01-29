import os
import imaplib
import email
import sqlite3
from datetime import datetime
from io import BytesIO
from flask import Flask, render_template, request, redirect, send_file
import pandas as pd

app = Flask(__name__)
DB = "database.db"

# ---------- ENV ----------
GMAIL_EMAIL = os.environ.get("GMAIL_EMAIL")
GMAIL_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD")

if not GMAIL_EMAIL or not GMAIL_PASSWORD:
    print("⚠️ Gmail environment variables not set yet")

# ---------- DATABASE ----------
def get_db():
    return sqlite3.connect(DB, timeout=10)

def init_db():
    conn = get_db()
    c = conn.cursor()
    c.execute("PRAGMA journal_mode=WAL;")
    c.execute("""
        CREATE TABLE IF NOT EXISTS requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sender TEXT,
            subject TEXT,
            details TEXT,
            status TEXT,
            assigned TEXT,
            timestamp TEXT,
            received_time TEXT,
            source TEXT,
            message_id TEXT UNIQUE
        )
    """)
    conn.commit()
    conn.close()

init_db()

# ---------- EMAIL FETCH ----------
def fetch_emails():
    if not GMAIL_EMAIL or not GMAIL_PASSWORD:
        print("⚠️ Skipping email fetch: env vars missing")
        return

    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com")
        mail.login(GMAIL_EMAIL, GMAIL_PASSWORD)
        mail.select("inbox")

        status, messages = mail.search(None, "UNSEEN")
        if status != "OK" or not messages[0]:
            mail.logout()
            return

        conn = get_db()
        c = conn.cursor()

        for num in messages[0].split():
            try:
                _, msg_data = mail.fetch(num, "(RFC822)")
                msg = email.message_from_bytes(msg_data[0][1])

                sender = email.utils.parseaddr(msg.get("From"))[1]
                subject = msg.get("Subject", "No Subject")
                message_id = msg.get("Message-ID")

                # received time
                raw_date = msg.get("Date")
                try:
                    received_time = datetime.strptime(
                        raw_date[:25], "%a, %d %b %Y %H:%M:%S"
                    ).strftime("%d %b %Y, %I:%M %p")
                except:
                    received_time = datetime.now().strftime("%d %b %Y, %I:%M %p")

                body = ""
                if msg.is_multipart():
                    for part in msg.walk():
                        if part.get_content_type() == "text/plain":
                            body = part.get_payload(decode=True).decode(errors="ignore")
                            break
                else:
                    body = msg.get_payload(decode=True).decode(errors="ignore")

                c.execute("""
                    INSERT INTO requests
                    (sender, subject, details, status, assigned, timestamp, received_time, source, message_id)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    sender,
                    subject,
                    body.strip(),
                    "Requested",
                    "",
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                    received_time,
                    "Email",
                    message_id
                ))

                mail.store(num, '+FLAGS', '\\Seen')

            except sqlite3.IntegrityError:
                mail.store(num, '+FLAGS', '\\Seen')

        conn.commit()
        conn.close()
        mail.logout()

    except Exception as e:
        print("❌ Email fetch error:", e)

# ---------- ROUTES ----------
@app.route("/")
def home():
    return render_template("home.html")

@app.route("/manager")
def manager():
    conn = get_db()
    c = conn.cursor()
    data = c.execute("SELECT * FROM requests ORDER BY id DESC").fetchall()

    analytics = {
        "total": len(data),
        "requested": 0,
        "in_progress": 0,
        "completed": 0,
        "per_employee": {}
    }

    for r in data:
        if r[4] == "Requested":
            analytics["requested"] += 1
        elif r[4] == "In Progress":
            analytics["in_progress"] += 1
        elif r[4] == "Completed":
            analytics["completed"] += 1

    for emp in ["Employee 1", "Employee 2", "Employee 3"]:
        analytics["per_employee"][emp] = {
            "completed": sum(1 for r in data if r[5] == emp and r[4] == "Completed"),
            "active": sum(1 for r in data if r[5] == emp and r[4] != "Completed")
        }

    conn.close()
    return render_template("manager.html", data=data, analytics=analytics)

@app.route("/refresh")
def refresh():
    fetch_emails()
    return redirect("/manager")

@app.route("/assign", methods=["POST"])
def assign():
    conn = get_db()
    c = conn.cursor()
    c.execute(
        "UPDATE requests SET assigned=?, status='Assigned' WHERE id=?",
        (request.form["employee"], request.form["id"])
    )
    conn.commit()
    conn.close()
    return redirect("/manager")

@app.route("/employee/<name>")
def employee(name):
    conn = get_db()
    c = conn.cursor()
    data = c.execute(
        "SELECT * FROM requests WHERE assigned=? ORDER BY id DESC",
        (name,)
    ).fetchall()
    conn.close()
    return render_template("employee.html", data=data, name=name)

@app.route("/status", methods=["POST"])
def update_status():
    conn = get_db()
    c = conn.cursor()
    c.execute(
        "UPDATE requests SET status=? WHERE id=?",
        (request.form["status"], request.form["id"])
    )
    conn.commit()
    conn.close()
    return redirect(request.referrer)

@app.route("/download")
def download():
    conn = get_db()
    df = pd.read_sql("SELECT * FROM requests", conn)
    conn.close()

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Creative Requests")

    output.seek(0)
    return send_file(
        output,
        download_name="creative_requests.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# ---------- RUN ----------
if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=False
    )
