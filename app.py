import re
import pandas as pd
from flask import Flask, request, send_file
from twilio.twiml.messaging_response import MessagingResponse
from twilio.rest import Client
import openai
import os

app = Flask(__name__)

# Excel file
EXCEL_FILE = "sample_accounts.xlsx"

# Twilio setup
TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN")
TWILIO_WHATSAPP_NUMBER = "whatsapp:+14155238886"  # Twilio Sandbox number
client = Client(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN)

# OpenAI setup
openai.api_key = os.getenv("OPENAI_API_KEY")

# temporary storage until fetch
data_store = []

@app.route("/whatsapp", methods=["POST"])
def whatsapp_reply():
    incoming_msg = request.form.get("Body").strip()
    from_number = request.form.get("From")
    resp = MessagingResponse()

    # Regex extraction
    account = re.search(r"Account:\s*(\d+)", incoming_msg, re.I)
    name = re.search(r"Name:\s*([A-Za-z\s]+)", incoming_msg, re.I)
    balance = re.search(r"Balance:\s*(\d+)", incoming_msg, re.I)

    if account or name or balance:
        record = {
            "Account": account.group(1) if account else None,
            "Name": name.group(1) if name else None,
            "Balance": balance.group(1) if balance else None
        }
        data_store.append(record)
        resp.message("✅ Data captured!")

    elif incoming_msg.lower() == "fetch data":
        if data_store:
            # Load existing Excel
            try:
                existing_df = pd.read_excel(EXCEL_FILE)
            except FileNotFoundError:
                existing_df = pd.DataFrame(columns=["Account", "Name", "Balance"])

            # Append new rows
            new_df = pd.DataFrame(data_store)
            updated_df = pd.concat([existing_df, new_df], ignore_index=True)
            updated_df.to_excel(EXCEL_FILE, index=False)

            # Clear memory
            data_store.clear()

            resp.message("📊 Data saved! Sending updated file...")

            # Public file URL via /download
            file_url = request.url_root + "download"

            # Send file back to user
            client.messages.create(
                from_=TWILIO_WHATSAPP_NUMBER,
                to=from_number,
                body="Here’s your updated Excel 📎",
                media_url=[file_url]
            )
        else:
            resp.message("⚠️ No new data captured yet.")

    else:
        # AI fallback
        ai_reply = chat_with_ai(incoming_msg)
        resp.message(ai_reply)

    return str(resp)

def chat_with_ai(user_input):
    try:
        completion = openai.ChatCompletion.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": user_input}]
        )
        return completion.choices[0].message.content
    except Exception as e:
        return f"⚠️ AI error: {str(e)}"

# Route to serve file
@app.route("/download", methods=["GET"])
def download_file():
    return send_file(EXCEL_FILE, as_attachment=True)

if __name__ == "__main__":
    app.run(port=5000, debug=True)
