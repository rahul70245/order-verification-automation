# Order Verification Automation

### First Task at AiSensy

This project focuses on automating the customer order verification process at AiSensy using Python.

The objective is to reduce manual verification efforts, improve accuracy, and make the order validation process faster and more efficient. This is created as a temporary solution, with this i am creating a MySQL database for the data and pipelines to automate fetching of all data using api's rather than checking from images.

### Project Overview

The automation verifies customer order details using data available in Google Sheets, CRM lead records, call history, and payment screenshots.

### Key Verification Checks

- **Customer Details:** Verify customer name and contact number against CRM records.
- **Call Verification:** Check whether the customer call happened before the order placement and lasted more than 3 minutes.
- **Payment Screenshot:** Check whether the payment screenshot is available and readable.
- **Payment ID Verification:** Match the Payment ID entered in Google Sheets with the ID visible in the payment screenshot, whenever an ID is provided.
- **Payment Amount Verification:** Validate the screenshot amount against the expected amount calculated using the payment amount and applicable 1.18 multiplier.

### Technologies Used

- Python
- Google Sheets API
- Playwright
- OCR / AI-based Image Analysis
- Python-based Validation Logic

### Project Goal

To build a reliable automation workflow that identifies valid orders, flags mismatches, and highlights records requiring manual review.

This project is being developed incrementally, starting with a temporary MVP and progressing towards a more automated verification system.

### Note

This repository contains the project code and documentation. Customer information, payment screenshots, credentials, and other sensitive data are excluded.
