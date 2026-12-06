# Python Inventory Automation

A Python automation script that reads product inventory data from an Excel spreadsheet, calculates supplier metrics and low-stock alerts, and writes calculated row totals to a new Excel workbook using `openpyxl`.

## Features
- **Product Count per Supplier:** Tallies how many unique products each supplier provides.
- **Total Inventory Value per Supplier:** Calculates the combined monetary value of stock held per supplier.
- **Low-Stock Detection:** Identifies products with fewer than 10 units remaining in stock.
- **Automated Spreadsheet Output:** Calculates the total inventory value for each row and saves the updated data to `inventory_with_total_value.xlsx`.

## Project Structure
```text
├── inventory.xlsx                  # Input spreadsheet with raw product data
├── inventory_with_total_value.xlsx # Generated output spreadsheet with row totals
├── main.py                         # Main Python automation script
└── requirements.txt                # Project dependencies (openpyxl)
```

## Setup & Usage

1. **Clone the repository:**
   ```bash
   git clone https://github.com/Aminu-dev/python-inventory-automation.git
   cd python-inventory-automation
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python3 -m venv venv
   source venv/bin/activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Run the script:**
   ```bash
   python main.py
   ```
