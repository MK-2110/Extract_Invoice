# Shipping Bill Extractor

Extracts data in bulk from Indian Customs Shipping Bill PDFs, without external APIs.

## Features
- Reads invoice number, currency, exchange rate, consignee and line items
- Exports the results to Excel
- Runs locally

## Built with
Python, pdfplumber, pandas, openpyxl, Streamlit

## Run it
```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```
