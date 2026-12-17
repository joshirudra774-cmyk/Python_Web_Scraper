
# Medical Pricing Scraper

A Python Flask-based web application that extracts medical imaging service pricing from publicly accessible healthcare websites.

## Features

- Scrape multiple healthcare websites.
- Process up to 20 URLs per request.
- Upload CSV and Excel files containing website URLs.
- Extract medical service names and prices.
- Generate individual CSV reports.
- Generate a combined Excel report.
- View website status and extracted pricing records.
- Download results directly from the application.

## Technologies Used

- Python
- Flask
- Requests
- BeautifulSoup4
- PDFPlumber
- OpenPyXL
- HTML
- CSS
- JavaScript

## Project Structure

Python_Web_Scraper/
│
├── app.py
├── dynamic_scraper.py
├── requirements.txt
├── README.md
│
├── templates/
│   └── index.html
│
├── static/
│   ├── style.css
│   └── script.js
│
└── output/

## Installation

### 1. Open the project folder

Open the project folder in the terminal.

### 2. Create a virtual environment

    python -m venv venv

### 3. Activate the virtual environment

Windows PowerShell:

    .\venv\Scripts\Activate.ps1

### 4. Install dependencies

    python -m pip install -r requirements.txt

### 5. Run the application

    python app.py

### 6. Open in browser

    http://127.0.0.1:5000

## How to Use

1. Open the application in your browser.
2. Enter healthcare website URLs, one per line.
3. Alternatively, upload a CSV or XLSX file.
4. Click Start Scraping.
5. Wait for the scraping process to complete.
6. Review the extracted pricing records.
7. Download individual CSV files or the combined Excel report.

## Output

The application generates:

- Individual CSV files for websites with extracted pricing.
- A combined Excel workbook containing:
  - Pricing Comparison
  - Detailed Records

All generated reports are saved in the output folder.

## Important Notes

- Only publicly accessible website content is processed.
- Some websites may block automated requests.
- JavaScript-rendered content may not be extracted.
- Scanned PDFs requiring OCR are not supported by the current PDF extraction method.
- HTTP access does not guarantee that pricing information will be found.
- Extracted prices should be verified against the original website.

## Developer

Medical Pricing Scraper Project
