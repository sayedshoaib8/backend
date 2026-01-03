from flask import Flask, request, jsonify
import os
import requests
from datetime import datetime, timezone
import threading
from pathlib import Path

# openpyxl is used for Excel fallback storage
try:
    from openpyxl import Workbook, load_workbook
except Exception:
    Workbook = None
    load_workbook = None

app = Flask(__name__)

# Simple in-process lock to avoid concurrent write collisions
_excel_lock = threading.Lock()
EXCEL_PATH = Path('enquiries.xlsx')
EXCEL_SHEET = 'Leads'
EXCEL_HEADERS = ['Timestamp', 'Name', 'Email', 'Phone', 'Message', 'Source', 'EmailStatus', 'FailureReason']


# Optional: load .env if python-dotenv is available
try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass


@app.after_request
def add_cors_headers(response):
    # Allow simple cross-origin testing from different ports (localhost)
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET,POST,OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization'
    return response


@app.route('/send-mail', methods=['POST', 'OPTIONS'])
def send_mail():
    # Respond to CORS preflight immediately
    if request.method == 'OPTIONS':
        return jsonify(success=True), 200

    try:
        data = request.get_json(force=True)
    except Exception:
        data = {}

    name = (data.get('name') or '').strip()
    email = (data.get('email') or '').strip()
    phone = (data.get('phone') or '').strip()
    message = (data.get('message') or '').strip()

    # Basic validation
    if not name or not email or not message:
        return jsonify(success=False, error='Missing required fields'), 400

    # Detect source safely; default to 'Website Enquiry' when missing
    raw_source = data.get('source')
    source = (raw_source or 'Website Enquiry')
    source_norm = (source or '').strip().lower()

    phone_display = phone if phone else 'Not provided'

    # Plain-text body
    # Prepend Source line and use a human-friendly intro based on source
    body_intro = source if source else 'Website Enquiry'
    body = f"Source: {source}\n\n{body_intro}:\n\nName:\n{name}\n\nEmail:\n{email}\n\nPhone:\n{phone_display}\n\nMessage:\n{message}\n"

    # HTML body (ADMIN)
    html_body = f"""
    <html>
        <body style="margin:0;padding:20px;background:#f4f6f8;font-family:Arial,Helvetica,sans-serif;">
            <div style="max-width:680px;margin:0 auto;background:#ffffff;border-radius:8px;box-shadow:0 2px 8px rgba(16,24,40,0.08);overflow:hidden;">
                  <div style="background:linear-gradient(90deg,#b8860b,#ffd700);padding:20px 24px;color:#fff;">
                    <h1 style="margin:0;font-size:18px">Vartistic Studio</h1>
                    <p style="margin:6px 0 0;font-size:13px;opacity:0.9">{body_intro}</p>
                    <p style="margin:6px 0 0;font-size:13px;opacity:0.9"><b>Source:</b> {source}</p>
                </div>
                <div style="padding:24px;color:#0f172a;font-size:14px;">
                    <table width="100%">
                        <tr><td><b>Name</b></td><td>{name}</td></tr>
                        <tr><td><b>Email</b></td><td>{email}</td></tr>
                        <tr><td><b>Phone</b></td><td>{phone_display}</td></tr>
                    </table>
                    <div style="margin-top:16px;padding:16px;background:#f8fafc;border-radius:6px;">
                        {message}
                    </div>
                </div>
            </div>
        </body>
    </html>
    """

    # Brevo configuration
    BREVO_API_KEY = os.environ.get('BREVO_API_KEY')
    SENDER_EMAIL = os.environ.get('SENDER_EMAIL')

    headers = {
        'api-key': BREVO_API_KEY,
        'Content-Type': 'application/json'
    }

    # ---------------- ADMIN EMAIL ----------------
    # Choose subject based on the provided source (defaults handled above)
    if source_norm == 'portfolio submission':
        admin_subject = '📁 New Portfolio Submission – Vartistic Studio'
    else:
        admin_subject = '🌐 New Website Enquiry – Vartistic Studio'

    admin_payload = {
        'sender': {'email': SENDER_EMAIL},
        'to': [{'email': 'vartisticstudio@gmail.com'}],
        'subject': admin_subject,
        'htmlContent': html_body,
        'textContent': body,
    }

    # Helper: save lead to Excel fallback
    def save_lead_to_excel(email_status: str, failure_reason: str = ''):
        if Workbook is None or load_workbook is None:
            app.logger.error('openpyxl not installed; cannot write to Excel fallback')
            return

        row = [
            datetime.now(timezone.utc).isoformat(),
            name,
            email,
            phone,
            message,
            source,
            email_status,
            failure_reason or ''
        ]

        try:
            with _excel_lock:
                if not EXCEL_PATH.exists():
                    wb = Workbook()
                    ws = wb.active
                    ws.title = EXCEL_SHEET
                    ws.append(EXCEL_HEADERS)
                else:
                    wb = load_workbook(EXCEL_PATH)
                    if EXCEL_SHEET in wb.sheetnames:
                        ws = wb[EXCEL_SHEET]
                    else:
                        ws = wb.create_sheet(EXCEL_SHEET)
                        ws.append(EXCEL_HEADERS)

                ws.append(row)
                wb.save(EXCEL_PATH)
            app.logger.info('Lead saved to Excel fallback: %s', EXCEL_PATH)
        except Exception as e:
            app.logger.error('Failed to write lead to Excel fallback: %s', str(e))

    # If credentials missing, treat as Brevo failure and persist lead
    if not BREVO_API_KEY or not SENDER_EMAIL:
        reason = 'BREVO credentials missing'
        app.logger.error('Brevo configuration missing: %s', reason)
        save_lead_to_excel('Failed', reason)
        return jsonify(success=True, message='Thanks! Your enquiry has been received.'), 200

    try:
        resp = requests.post(
            'https://api.brevo.com/v3/smtp/email',
            json=admin_payload,
            headers=headers,
            timeout=15
        )
    except requests.RequestException as e:
        # Network / API error -> save to Excel and return success to frontend
        app.logger.error('Brevo admin email request failed: %s', str(e))
        save_lead_to_excel('Failed', str(e))
        return jsonify(success=True, message='Thanks! Your enquiry has been received.'), 200

    if not (200 <= resp.status_code < 300):
        # API returned non-success (e.g., daily limit exceeded)
        app.logger.error('Brevo admin email returned error: %s %s', resp.status_code, resp.text)
        save_lead_to_excel('Failed', f'{resp.status_code} {resp.text}')
        return jsonify(success=True, message='Thanks! Your enquiry has been received.'), 200

    # ---------------- USER CONFIRMATION EMAIL (ADDED ONLY) ----------------
    user_payload = {
        'sender': {'email': SENDER_EMAIL, 'name': 'Vartistic Studio'},
        'to': [{'email': email}],
        'subject': 'Vartistic Studio – We received your enquiry',
        'htmlContent': f"""
        <p>Hi {name},</p>

        <p>Thank you for contacting <b>Vartistic Studio</b>.</p>

        <p>We have received your enquiry and our team will contact you shortly.</p>

        <hr>

        <p><b>Your submission:</b></p>
        <p><b>Name:</b> {name}</p>
        <p><b>Email:</b> {email}</p>
        <p><b>Phone:</b> {phone_display}</p>
        <p><b>Message:</b><br>{message}</p>

        <br>
        <p>Best regards,<br><b>Vartistic Studio Team</b></p>
        """
    }

    try:
        requests.post(
            'https://api.brevo.com/v3/smtp/email',
            json=user_payload,
            headers=headers,
            timeout=15
        )
    except Exception:
        pass  # user mail failure should not break admin mail

    # Admin mail succeeded; mark as sent in Excel for record-keeping
    try:
        save_lead_to_excel('Sent', '')
    except Exception:
        app.logger.error('Failed saving sent lead to Excel (non-fatal)')

    # Always return friendly generic success message
    return jsonify(success=True, message='Thanks! Your enquiry has been received.'), 200


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
