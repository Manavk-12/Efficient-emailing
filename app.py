import csv
from io import StringIO, BytesIO
from openpyxl import load_workbook
from flask import Flask, render_template, request, jsonify
from email_validator import validate_email, EmailNotValidError

from services.email_service import (
    get_gmail_service,
    send_single_email
)

app = Flask(__name__)


def process_recipients(raw_text):

    emails = []
    invalid_emails = []
    seen = set()

    raw_emails = (
        raw_text.replace(",", "\n")
        .replace(";", "\n")
        .splitlines()
    )

    for item in raw_emails:

        email = item.strip()

        if not email:
            continue

        try:
            result = validate_email(
                email,
                check_deliverability=False
            )

            normalized = result.normalized.lower()

            if normalized not in seen:
                seen.add(normalized)
                emails.append(normalized)

        except EmailNotValidError:
            invalid_emails.append(email)

    return emails, invalid_emails


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/validate", methods=["POST"])
def validate_recipients():

    data = request.get_json(silent=True) or {}

    raw_text = data.get("recipients", "")

    if not raw_text.strip():
        return jsonify({
            "success": False,
            "message": "Please enter email addresses."
        }), 400

    valid, invalid = process_recipients(raw_text)

    return jsonify({
        "success": True,
        "valid": valid,
        "invalid": invalid,
        "valid_count": len(valid),
        "invalid_count": len(invalid)
    })


@app.route("/upload_recipients", methods=["POST"])
def upload_recipients():

    if "file" not in request.files:
        return jsonify({"message": "Please select a file."}), 400

    file = request.files["file"]

    if not file.filename:
        return jsonify({"message": "No file selected."}), 400

    filename = file.filename.lower()

    try:
        if filename.endswith(".csv"):
            content = file.read().decode("utf-8-sig")
            reader = csv.reader(StringIO(content))
            rows = list(reader)

        elif filename.endswith(".xlsx"):
            workbook = load_workbook(
                BytesIO(file.read()),
                read_only=True,
                data_only=True
            )
            sheet = workbook.active
            rows = list(sheet.iter_rows(values_only=True))
            workbook.close()

        else:
            return jsonify({
                "message": "Only CSV and XLSX files are supported."
            }), 400

        if not rows:
            return jsonify({"message": "The uploaded file is empty."}), 400

        # Use the Email column if present; otherwise use the first column.
        first_row = rows[0]
        email_column = next(
            (
                index for index, value in enumerate(first_row)
                if str(value or "").strip().lower() in
                ("email", "email address", "email id")
            ),
            None
        )

        if email_column is None:
            email_column = 0
            data_rows = rows
        else:
            data_rows = rows[1:]

        recipients = []

        for row in data_rows:
            if len(row) > email_column:
                value = row[email_column]

                if value is not None:
                    email = str(value).strip()

                    if email:
                        recipients.append(email)

            if len(recipients) > 1000:
                return jsonify({
                    "message": "Maximum 1000 email addresses per upload."
                }), 400

        if not recipients:
            return jsonify({
                "message": "No email addresses found in the file."
            }), 400

        return jsonify({
            "success": True,
            "recipients": recipients,
            "count": len(recipients),
            "message": "Recipients uploaded successfully."
        })

    except Exception:
        app.logger.exception("Recipient file upload failed")
        return jsonify({
            "message": "Unable to read the file. Please check its format."
        }), 400

@app.route("/send", methods=["POST"])
def send_emails():

    data = request.get_json(silent=True) or {}

    raw_text = data.get("recipients", "")
    subject = data.get("subject", "").strip()
    body = data.get("message", "").strip()

    if not raw_text.strip() or not subject or not body:
        return jsonify({
            "success": False,
            "message": "Recipients, subject and message are required."
        }), 400

    recipients, invalid = process_recipients(raw_text)

    if invalid:
        return jsonify({
            "success": False,
            "message": "Please correct invalid email addresses before sending.",
            "invalid": invalid
        }), 400

    if not recipients:
        return jsonify({
            "success": False,
            "message": "No valid recipients found."
        }), 400

    # Initial safety limit for testing
    if len(recipients) > 25:
        return jsonify({
            "success": False,
            "message": "Maximum 25 recipients per request during initial testing."
        }), 400

    try:
        service = get_gmail_service()

    except Exception:
        app.logger.exception("Gmail authentication failed")

        return jsonify({
            "success": False,
            "message": "Gmail authentication failed. Check your OAuth setup."
        }), 500

    results = []

    for recipient in recipients:

        try:
            message_id = send_single_email(
                service,
                recipient,
                subject,
                body
            )

            results.append({
                "email": recipient,
                "status": "Sent",
                "message_id": message_id
            })

        except Exception:
            app.logger.exception(
                "Email sending failed for %s", recipient
            )

            results.append({
                "email": recipient,
                "status": "Failed"
            })

    sent_count = sum(
        item["status"] == "Sent" for item in results
    )

    return jsonify({
        "success": sent_count == len(recipients),
        "sent_count": sent_count,
        "failed_count": len(recipients) - sent_count,
        "results": results
    })


if __name__ == "__main__":
    app.run(debug=True)
