import os
import sys
import re
import time
import logging
import json
from datetime import datetime

import pdfplumber
import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

# =========================
# CONFIG & LOGGING SETUP
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(BASE_DIR, "mileage.log")
USER_FILE = os.path.join(BASE_DIR, "users.json")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, mode="a", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)

log = logging.getLogger("mileage")
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

# RegEx Patterns
INVOICE_ID_RE = re.compile(r"\b(\d+-\d+)\b")
LOCATION_RE = re.compile(r"Location:\s*(.+?)$", re.MULTILINE)
DATE_RE = re.compile(r"(\d{2}/\d{2}/\d{4})")

HEADERS = {"User-Agent": "MileageCalculator/1.0 (local, no-email)"}
GEOCODE_CACHE = {}
RATE_LIMIT_SECONDS = 1.2

# =========================
# USER MANAGEMENT
# =========================
def load_users():
    if not os.path.exists(USER_FILE):
        return {}
    try:
        with open(USER_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        log.error(f"Failed to load users: {e}")
        return {}

def save_users(users):
    try:
        with open(USER_FILE, "w", encoding="utf-8") as f:
            json.dump(users, f, indent=4)
    except Exception as e:
        log.error(f"Failed to save users: {e}")

def get_session_user():
    users = load_users()
    
    while True:
        if not users:
            print("\nNo users found. Let's create one.")
            name = input("Enter your name: ").strip()
            origin = input(f"Enter default origin address for {name}: ").strip()
            users[name] = {"default_origin": origin}
            save_users(users)
            return name, origin

        print("\n--- Select User ---")
        user_list = list(users.keys())
        for i, name in enumerate(user_list, 1):
            print(f"{i}. {name}")
        print(f"{len(user_list) + 1}. Create New User")
        
        choice = input("\nSelect an option: ").strip()
        
        if choice.isdigit():
            idx = int(choice)
            if 1 <= idx <= len(user_list):
                selected_name = user_list[idx-1]
                default_origin = users[selected_name]["default_origin"]
                
                print(f"\nWelcome back, {selected_name}!")
                print(f"Default Location: {default_origin}")
                use_def = input("Use default location? (Y/n) or type a new one: ").strip()
                
                if not use_def or use_def.lower() == 'y':
                    return selected_name, default_origin
                else:
                    # If they typed something else, use that as the temporary origin
                    return selected_name, use_def
            
            elif idx == len(user_list) + 1:
                name = input("Enter new user name: ").strip()
                origin = input(f"Enter default origin address for {name}: ").strip()
                users[name] = {"default_origin": origin}
                save_users(users)
                return name, origin
        
        print("Invalid selection. Try again.")

# =========================
# GEOLOCATION & ROUTING
# =========================
def geocode(address):
    if address in GEOCODE_CACHE:
        return GEOCODE_CACHE[address]

    url = "https://nominatim.openstreetmap.org/search"
    params = {"q": address, "format": "json", "limit": 1}

    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=15)
        time.sleep(RATE_LIMIT_SECONDS)
        data = r.json()
        if not data:
            return None
        coords = (float(data[0]["lat"]), float(data[0]["lon"]))
        GEOCODE_CACHE[address] = coords
        return coords
    except Exception as e:
        log.error(f"Geocode failed for {address}: {e}")
        return None

def route_distance(origin, destination):
    if not destination or destination.startswith("<"):
        return 0

    o = geocode(origin)
    d = geocode(destination)

    if not o or not d:
        return 0

    url = f"http://router.project-osrm.org/route/v1/driving/{o[1]},{o[0]};{d[1]},{d[0]}"
    try:
        r = requests.get(url, params={"overview": "false"}, timeout=15)
        time.sleep(RATE_LIMIT_SECONDS)
        data = r.json()
        if data.get("code") != "Ok":
            return 0
        miles = round(data["routes"][0]["distance"] / 1609.344, 1)
        return miles
    except Exception as e:
        log.error(f"Routing failed: {e}")
        return 0

# =========================
# PROCESSING FUNCTIONS
# =========================
def extract_pdf_assignments(pdf_path, user_name):
    log.info(f"Extracting PDF: {pdf_path}")
    created_filenames = set()
    workbooks = {}
    all_text = ""
    
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ""
            all_text += text + "\n"
    
    invoice_matches = list(INVOICE_ID_RE.finditer(all_text))
    
    for i, match in enumerate(invoice_matches):
        invoice_id = match.group(1)
        start_pos = match.start()
        end_pos = invoice_matches[i + 1].start() if i + 1 < len(invoice_matches) else len(all_text)
        
        chunk = all_text[start_pos:end_pos]
        loc_match = LOCATION_RE.search(chunk)
        date_match = DATE_RE.search(chunk)
        
        if not date_match:
            continue
            
        location = loc_match.group(1).strip() if loc_match else "<missing or unreadable>"
        loc_flag = True if not loc_match else False
        date_str = date_match.group(1)
        year = datetime.strptime(date_str, "%m/%d/%Y").year
        
        if year not in workbooks:
            # Added username to filename for better organization
            fname = f"mileage-{user_name}-{year}.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["assignment_id", "location", "date", "mileage"])
            workbooks[year] = (wb, ws, fname)
            created_filenames.add(fname)
        
        wb, ws, fname = workbooks[year]
        ws.append([invoice_id, location, date_str, 0])
        
        if loc_flag:
            ws.cell(row=ws.max_row, column=2).fill = YELLOW_FILL
            ws.cell(row=ws.max_row, column=4).fill = YELLOW_FILL
        
        wb.save(fname)

    return list(created_filenames)

def enrich_xlsx(xlsx_path, origin):
    log.info(f"Enriching mileage for: {xlsx_path}")
    wb = load_workbook(xlsx_path)
    ws = wb.active

    headers = [str(c.value).lower() for c in ws[1]]
    try:
        loc_col = headers.index("location") + 1
        mil_col = headers.index("mileage") + 1
    except ValueError:
        return

    for row in range(2, ws.max_row + 1):
        loc_val = ws.cell(row=row, column=loc_col).value
        mil_cell = ws.cell(row=row, column=mil_col)

        if mil_cell.value in (None, 0, "0"):
            miles = route_distance(origin, str(loc_val))
            mil_cell.value = miles
            if miles == 0:
                mil_cell.fill = YELLOW_FILL
            wb.save(xlsx_path)

    # Add total
    total_row = ws.max_row + 1
    ws.cell(row=total_row, column=1).value = "TOTAL"
    mil_col_letter = ws.cell(row=1, column=mil_col).column_letter
    ws.cell(row=total_row, column=mil_col).value = f"=SUM({mil_col_letter}2:{mil_col_letter}{total_row-1})"
    wb.save(xlsx_path)

# =========================
# MAIN EXECUTION
# =========================
def main():
    print("--- Mileage Calculator ---")
    
    # User Handling
    user_name, origin = get_session_user()
    
    path = input("\nDrag-and-drop or enter PDF/XLSX path: ").strip().strip('"')
    if not os.path.exists(path):
        print(f"Error: File not found at {path}")
        return

    if path.lower().endswith(".pdf"):
        xlsx_files = extract_pdf_assignments(path, user_name)
        for f in xlsx_files:
            enrich_xlsx(f, origin)
    elif path.lower().endswith(".xlsx"):
        enrich_xlsx(path, origin)
    else:
        print("Error: Unsupported file type.")

    print(f"\nProcessing complete for {user_name}. Files are in the script folder.")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nScript stopped by user.")
    except Exception as e:
        log.critical("The script crashed unexpectedly:", exc_info=True)
        print(f"\nFATAL ERROR: {e}")