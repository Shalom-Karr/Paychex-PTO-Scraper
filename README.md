# Paychex PTO Scraper

An automated Python tool engineered to securely extract Paid Time Off (PTO) balances from the Paychex Flex portal for an entire organization.

## 🎯 Purpose

Manually checking and consolidating PTO balances for every employee inside a clunky corporate HR portal is an excruciating waste of administrative time. This script leverages **Selenium WebDriver** to automate the entire extraction pipeline, formatting the unstructured web data into a clean, analytical `.xlsx` spreadsheet in minutes.

## 🏗️ Architecture & Stack

*   **Language:** Python 3.10+
*   **Browser Engine:** Selenium WebDriver (Chrome)
*   **Data Processing:** Pandas (for parsing, sorting, and writing to Excel).
*   **Environment Variables:** `.env` via `python-dotenv` for secure credential injection.

## 🚀 Setup & Execution

### 1. Install Dependencies
Ensure you have Python installed, then run:
```bash
pip install selenium pandas python-dotenv openpyxl
```

### 2. Chrome Driver
Download the `chromedriver.exe` that matches your current Google Chrome version and place it in the project root directory.

### 3. Environment Configuration
Create a `.env` file in the root directory (use `.env.example` as a template):
```env
PAYCHEX_USERNAME=your_admin_username
PAYCHEX_PASSWORD=your_admin_password
```

### 4. Run the Extractor
Execute the Python script to launch the headless browser session:
```bash
python paychex_pto_checker.py
```
Upon successful completion, the script will dump a generated `employee_pto_data.xlsx` containing the structured PTO metrics.

> **Disclaimer:** Built as an internal utility. Paychex may update its DOM structures at any time, requiring adjustments to the XPath selectors inside the script.
