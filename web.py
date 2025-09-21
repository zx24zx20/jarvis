import time
import re
from selenium import webdriver
from selenium.webdriver.common.by import By
from openpyxl import load_workbook
from selenium.common.exceptions import NoSuchElementException

# ========== Excel Setup ==========
file_path = "BULK_DDMMYYYY_SERIAL (1).xlsx"
sheet_name = "Input File"

wb = load_workbook(file_path)
ws = wb[sheet_name]
headers = [cell.value for cell in ws[1]]

default_values = {
    "Payment Type": "NEFT",
    "Narration": "ok"
}

important_fields = [
    "Beneficiary Name",
    "Bene Account number",
    "Bene Bank IFSC",
    "Narration",
    "Amount(₹)"
]

# ========== Helper: Parse WhatsApp message ==========
def clean_name(text):
    """Remove special chars and filter out non-name words"""
    banned_words = {
        "acc","a/c","ac","account","no","name","nam","ifsc","ifc","code","detail",
        "amt","amount","rs","inr","bank","bene","beneficiary","detail"
    }
    parts = re.split(r"\s+", text.strip())
    clean_parts = []
    for p in parts:
        word = re.sub(r"[^A-Za-z&.]", "", p)  # keep only letters, &, .
        if not word:
            continue
        if word.lower() in banned_words:
            continue
        clean_parts.append(word)
    return " ".join(clean_parts).title() if clean_parts else "Unknown"

def parse_message(msg):
    account_number = None
    amount = None
    ifsc = None
    name = None

    words = msg.split()

    for w in words:
        clean = re.sub(r'[^A-Za-z0-9]', '', w)  # remove special chars

        # IFSC (alphanumeric, must have 6+ length)
        if re.match(r"^[A-Za-z]{4}[0-9A-Za-z]{2,}$", clean):
            ifsc = clean

        # Account Number (>8 digits)
        elif clean.isdigit() and len(clean) > 8:
            account_number = clean

        # Amount (<7 digits)
        elif clean.isdigit() and len(clean) <= 6:
            amount = clean

    # Beneficiary Name via keywords
    lowered = msg.lower()
    name_patterns = [
        r"(?:name|nam|a/c name|beneficiary|beneficiary detail)\s*[:\-]?\s*([A-Za-z0-9\s&.]+)"
    ]
    for pat in name_patterns:
        match = re.search(pat, lowered)
        if match:
            candidate = match.group(1).strip()
            name = clean_name(candidate)
            break

    if not name:
        name = "Unknown"

    return {
        "Beneficiary Name": name,
        "Bene Account number": account_number,
        "Bene Bank IFSC": ifsc,
        "Amount(₹)": amount,
        "Narration": "ok",
        "Payment Type": "NEFT"
    }

# ========== Edge WebDriver ==========
options = webdriver.EdgeOptions()
options.add_argument("start-maximized")
driver = webdriver.Edge(options=options)  # requires msedgedriver.exe

driver.get("https://web.whatsapp.com/")
print("👉 Scan the QR code in Edge to log in to WhatsApp Web.")
input("✅ After scanning QR code and WhatsApp loaded, press Enter here...")

# Keep trying to open Jarvis group
group_name = "Jarvis"
group = None
print("🔎 Looking for Jarvis group...")
while group is None:
    try:
        group = driver.find_element(By.XPATH, f"//span[@title='{group_name}']")
        group.click()
        print("✅ Jarvis group opened.")
    except NoSuchElementException:
        print("⏳ Still loading... retrying in 5 seconds...")
        time.sleep(5)

print("🟢 Capture mode enabled. Listening for messages...")

# ========== Capture Loop ==========
seen_messages = set()

while True:
    try:
        # Only read messages inside the opened chat
        messages = driver.find_elements(By.CSS_SELECTOR, "div.message-in span.selectable-text")
        if not messages:
            time.sleep(2)
            continue

        for elem in messages[-5:]:  # check last few messages
            msg = elem.text.strip()
            if not msg or msg in seen_messages:
                continue
            seen_messages.add(msg)

            # Stop command
            if msg.lower() == "finish":
                print("⏹ Capture stopped by 'finish' command.")
                wb.save(file_path)
                driver.quit()
                print("✅ Excel saved. WhatsApp closed.")
                exit()

            # Parse message
            parsed = parse_message(msg)

            # ✅ Find last row with data
            last_data_row = 1
            for row in range(2, ws.max_row + 1):
                if any(
                    ws.cell(row=row, column=headers.index(field) + 1).value not in (None, "")
                    for field in important_fields if field in headers
                ):
                    last_data_row = row

            next_row = last_data_row + 1

            # Write row
            for col_index, header in enumerate(headers, start=1):
                value = parsed.get(header, None) if header else None
                ws.cell(row=next_row, column=col_index, value=value)

            wb.save(file_path)
            print(f"✅ Row {next_row} saved: {parsed}")

        time.sleep(2)

    except Exception as e:
        print(f"⚠️ Error: {e}. Retrying in 5 seconds...")
        time.sleep(5)
