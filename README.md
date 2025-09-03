# ⌚ Flipkart Watch Scraper

A Python project that scrapes **men's watches under ₹2000** from Flipkart and exports the results to **CSV** and **Excel** with formatted headers.

---

## 🚀 Features
- Scrapes product **name, brand, price, and availability**
- Filters only watches **priced ≤ ₹2000**
- Saves results in:
  - CSV file (`watches_under_2000.csv`)
  - Excel file (with timestamp in filename, e.g. `watches_under_2000_20250903_181000.xlsx`)
- Excel file has:
  - Bold yellow header row
  - Auto-fit column widths
- Automatically opens Excel file after saving (on Windows)

---

## 📂 Project Structure
flipkart-watch-scraper/
│── watch_scraper.py # main scraper script
│── flipkart_watches_page.txt # raw HTML (ignored in .gitignore)
│── watches_under_2000.csv # sample CSV output (ignored in .gitignore)
│── watches_under_2000_*.xlsx # sample Excel output (ignored in .gitignore)
│── README.md # project documentation
│── .gitignore # ignored files


## ⚙️ Installation
pip install requests beautifulsoup4 pandas openpyxl lxml

▶️ Usage

Run the scraper:

python watch_scraper.py



| Watch Name                         | Brand     | Price | Availability |
| ---------------------------------- | --------- | ----- | ------------ |
| Endurance Series Digital Analog... | Endurance | 1519  | In Stock     |
| Fastrack Casual Analog Watch       | Fastrack  | 999   | In Stock     |



## 📊 Example Output

**Excel Output:**

<img src="images/excel.png" alt="Excel Output" width="600">

**Terminal Output:**

<img src="images/output.png" alt="Terminal Output" width="600">

## 👨‍💻 Author
Made with ❤️ by [Krushnapalsinh Vaghela](https://github.com/KRUSHNAPALSINHH)
