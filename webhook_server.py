"""
Kamalapuram Vision Center - Response Webhook
================================================================
This small web server receives a callback from Exotel every time
a patient presses a key during the IVR call, and logs their choice
into patient_call_tracker.xlsx automatically.

You must deploy this somewhere with a public URL (see the setup
guide for a free-hosting walkthrough) -- Exotel needs to be able
to reach it over the internet, which is why it can't just run on
your own laptop unless you use a tunneling tool like ngrok.

Once deployed, its public URL (e.g. https://yourapp.onrender.com/exotel-callback)
is what you paste into the "Passthru" step of your Exotel App Bazaar Flow.
"""

import time
import threading
import openpyxl
from flask import Flask, request

app = Flask(__name__)

TRACKER_FILE = "patient_call_tracker.xlsx"
SHEET_NAME = "Call Tracker"

# Map each keypress digit to the response category your staff asked for
DIGIT_TO_CATEGORY = {
    "1": "Will Come",
    "2": "Not Coming",
    "3": "Not Interested",
    "4": "Few Days",
    "5": "Few Weeks",
    "6": "Few Months",
    "7": "Out of Station",
    "8": "Busy",
    "9": "Already Done - Suggest Other Eye",
}

# A simple lock so two simultaneous calls don't corrupt the Excel file
_write_lock = threading.Lock()


def log_response(phone_number, digit):
    category = DIGIT_TO_CATEGORY.get(digit, f"Unknown ({digit})")
    last10 = phone_number[-10:]

    with _write_lock:
        wb = openpyxl.load_workbook(TRACKER_FILE)
        ws = wb[SHEET_NAME]
        matched = False
        for row in ws.iter_rows(min_row=2):
            mobile_cell = row[2]
            if str(mobile_cell.value or "").strip()[-10:] == last10:
                row[7].value = category                                   # Response Category
                row[8].value = time.strftime("%Y-%m-%d %H:%M:%S")         # Call Timestamp
                matched = True
                break
        wb.save(TRACKER_FILE)
    return matched, category


@app.route("/exotel-callback", methods=["POST", "GET"])
def exotel_callback():
    # Exotel's Passthru applet sends call details as form fields or query params.
    # Field names can vary slightly by flow config -- check the payload Exotel
    # actually sends in your account's call logs and adjust these keys if needed.
    data = request.values
    phone_number = data.get("CallFrom") or data.get("From") or ""
    digit = data.get("digits") or data.get("Digits") or ""

    if not phone_number or not digit:
        return {"status": "ignored", "reason": "missing phone or digit"}, 200

    matched, category = log_response(phone_number, digit)
    return {"status": "ok", "matched": matched, "category": category}, 200


@app.route("/", methods=["GET"])
def health_check():
    return {"status": "running"}, 200


if __name__ == "__main__":
    # For local testing only. In production, deploy with gunicorn
    # (see exotel_ivr_setup_guide.md for the exact hosting steps).
    app.run(host="0.0.0.0", port=5000)
