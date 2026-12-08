<div align="center">

# 📄 Shipping Bill Extractor

**Indian Customs Shipping Bill PDFs to Excel, with no external APIs**

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white) ![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?logo=streamlit&logoColor=white)

</div>

## ✨ Features
- Bulk processing of PDFs
- Reads invoice number, currency, exchange rate, consignee and line items
- Runs on your own machine

## 🔄 How it works
```mermaid
flowchart LR
  A[Shipping bill PDFs] --> B[pdfplumber: text and tables] --> C[Field parsers] --> D[Excel file]
```

## 📁 Project layout
```
streamlit_app.py            web interface
extract_shipping_bill.py    parsing and Excel output
requirements.txt
```

## 🚀 Run it
```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

---
<div align="center"><sub>Made by <a href="https://github.com/MK-2110">Mithun Kumar N</a></sub></div>
