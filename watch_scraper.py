import requests
from bs4 import BeautifulSoup
import re
import pandas as pd
import datetime
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# Step 1: Fetch HTML from Flipkart
url = "https://www.flipkart.com/search?q=mens%20watch%20under%202000&otracker=search&otracker1=search&marketplace=FLIPKART&as-show=on&as=off"

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/91.0.4472.124 Safari/537.36"
}

response = requests.get(url, headers=headers)

if response.status_code == 200:
    with open("flipkart_watches_page.txt", "w", encoding="utf-8") as f:
        f.write(response.text)
    print("✅ HTML content saved as flipkart_watches_page.txt")
else:
    print("❌ Failed to fetch page")
    exit()

# Step 2: Load saved file
with open("flipkart_watches_page.txt", "r", encoding="utf-8") as f:
    html_content = f.read()

soup = BeautifulSoup(html_content, "html.parser")

# Step 3: Product cards
cards = soup.select("div[data-id]")
print(f"Found {len(cards)} product cards")

# Step 4: Helper functions
def extract_name(card):
    name_el = card.select_one("a.WKTcLC") or card.select_one("a.hl05eU")
    return name_el.get_text(strip=True) if name_el else None

def extract_brand(name):
    return name.split()[0] if name else None

def extract_price(card):
    price_el = card.select_one("div.Nx9bqj")
    if not price_el:
        return None
    digits = re.sub(r"[^\d]", "", price_el.get_text())
    return int(digits) if digits else None

def extract_availability(card):
    text = card.get_text(" ", strip=True).lower()
    return "Out of Stock" if "out of stock" in text else "In Stock"

# Step 5: Collect data (filter ≤ 2000)
watches = []

for card in cards:
    name = extract_name(card)
    price = extract_price(card)

    if not name or price is None:
        continue

    if price > 2000:  # filter expensive
        continue

    watches.append({
        "Watch Name": name,
        "Brand": extract_brand(name),
        "Price": price,
        "Availability": extract_availability(card)
    })

print(f"✅ Collected {len(watches)} watches priced ≤ 2000")

# Step 6: Save results to CSV + Excel
if watches:
    df = pd.DataFrame(watches)

    # Save CSV
    df.to_csv("watches_under_2000.csv", index=False, encoding="utf-8")
    print("📁 Data saved to watches_under_2000.csv")

    # Save Excel with timestamped filename
    filename = f"watches_under_2000_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    df.to_excel(filename, index=False, engine="openpyxl")
    print(f"📊 Data saved to {filename}")

    # Apply formatting with openpyxl
    wb = load_workbook(filename)
    ws = wb.active

    # Style header row
    header_fill = PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid")  # Yellow header
    for cell in ws[1]:
        cell.font = Font(bold=True, color="000000")  # Bold black font
        cell.fill = header_fill

    # Autofit column widths
    for column in ws.columns:
        max_length = 0
        col = column[0].column_letter
        for cell in column:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col].width = max_length + 2

    wb.save(filename)

    # Auto-open Excel file
    try:
        os.startfile(filename)  # Windows only
        print("🚀 Excel file opened automatically with formatting!")
    except Exception as e:
        print("⚠️ Could not open Excel file automatically:", e)
