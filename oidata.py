from nsepython import nse_optionchain_scrapper
import pandas as pd
import time
from datetime import datetime
from openpyxl import Workbook, load_workbook
import os

EXCEL_FILE = "NSE_OI_Totals.xlsx"

# ---------------------------
# Fetch OI totals for nearest expiry
# ---------------------------
def get_totals_for_expiry(symbol="NIFTY", expiry=None):
    oc = nse_optionchain_scrapper(symbol)

    expiry_list = oc["records"]["expiryDates"]
    selected_expiry = expiry or expiry_list[0]  # nearest expiry

    rows = [r for r in oc["records"]["data"] if r.get("expiryDate") == selected_expiry]

    call_oi = sum(r["CE"]["openInterest"] for r in rows if "CE" in r)
    put_oi = sum(r["PE"]["openInterest"] for r in rows if "PE" in r)

    return {
        "Time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "Expiry": selected_expiry,
        "Total Call OI": call_oi,
        "Total Put OI": put_oi,
        "Difference (Put-Call)": put_oi - call_oi
    }

# ---------------------------
# Save a single row to Excel (safe append)
# ---------------------------
def save_to_excel(row_data):
    df = pd.DataFrame([row_data])

    if not os.path.exists(EXCEL_FILE):
        # Create new workbook
        df.to_excel(EXCEL_FILE, index=False)
    else:
        try:
            book = load_workbook(EXCEL_FILE)
            sheet = book.active
            for r in df.to_numpy().tolist():
                sheet.append(r)
            book.save(EXCEL_FILE)
        except Exception as e:
            # If file is invalid/corrupted, recreate it
            print(f"[{datetime.now()}] ⚠ Excel file invalid — recreating. Error: {e}")
            df.to_excel(EXCEL_FILE, index=False)

# ---------------------------
# Main loop: fetch every 5 min, save every 5 sec
# ---------------------------
def run_tracker():
    last_fetch_time = 0
    fetch_interval = 300  # 5 minutes
    save_interval = 5     # 5 seconds
    last_data = None

    while True:
        now = time.time()

        # Fetch from NSE every 5 minutes
        if now - last_fetch_time >= fetch_interval or last_data is None:
            try:
                last_data = get_totals_for_expiry("NIFTY")
                last_fetch_time = now
                print(f"[{last_data['Time']}] ✅ Fetched new data from NSE")
            except Exception as e:
                print(f"[{datetime.now()}] ❌ Fetch error: {e}")

        # Save to Excel every 5 seconds
        if last_data:
            try:
                save_to_excel(last_data)
                print(f"[{datetime.now().strftime('%H:%M:%S')}] 💾 Saved | Call OI={last_data['Total Call OI']} | Put OI={last_data['Total Put OI']} | Diff={last_data['Difference (Put-Call)']}")
            except Exception as e:
                print(f"[{datetime.now()}] ❌ Save error: {e}")

        time.sleep(save_interval)

if __name__ == "__main__":
    run_tracker()