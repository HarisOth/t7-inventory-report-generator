# Automated Inventory Report Generator

A Google Apps Script web app portfolio demo for consolidating Excel inventory exports, matching inventory records with master data, identifying duplicate HU + SKU records across warehouses, and generating formatted Google Sheets reports.

> **Portfolio / confidentiality notice:** This repository uses generic warehouse labels and synthetic sample data. It is an anonymized demonstration based on a workflow concept. Anonymization does not grant permission to publish employer-owned code, processes, schemas, or derivative work. Obtain written approval from the relevant company/code owner before making this repository public. Do not upload real operational data.

## Features

- Upload four `.xlsx` inventory files and one master-data file through a web interface.
- Normalize identifiers, quantities, and date values.
- Match handling unit + item identifiers against master data to retrieve delivery information.
- Consolidate inventory into a main report and warehouse-specific tabs.
- Identify HU + SKU combinations appearing in multiple warehouses.
- Generate formatted Google Sheets with filters, frozen headers, and readable column widths.
- Export the generated spreadsheet to `.xlsx` on demand.

## Repository structure

```text
t7-inventory-report-generator/
├── Code.gs
├── Index.html
├── README.md
├── sample-data/
│   └── sample-inventory.xlsx
└── screenshots/
    └── README.md
```

## Technology

- Google Apps Script (JavaScript)
- HTML, CSS, and browser JavaScript
- Google Sheets service
- Google Drive API v3 Advanced Service
- Excel `.xlsx` input files

## Sample data

`sample-data/sample-inventory.xlsx` contains synthetic examples only. It has five worksheets: `Warehouse A`, `Warehouse B`, `Warehouse C`, `Warehouse F`, and `Master Data`. The web app expects five separate `.xlsx` uploads. To test it, open the sample workbook and export each of those five tabs as its own Excel workbook, then upload the four warehouse exports and the Master Data export in the matching fields.

The sample inventory sheets include the columns required by the demo backend, including `Owner`, `Item`, `Location`, `Lottable 03`, `LPN`, and `On Hand`. The master data sheet includes `Handling Unit`, `Material no.`, and `Delivery`. The sample owner value is `SAMPLE_OWNER`.

## Setup in Google Apps Script

1. Create a new project at [Google Apps Script](https://script.google.com/).
2. Add the contents of `Code.gs` as a script file.
3. Add an HTML file named exactly `Index` and paste the contents of `Index.html`.
4. In **Services**, add the **Drive API** Advanced Google Service (v3).
5. In the linked Google Cloud project, ensure the Google Drive API is enabled if prompted.
6. Review the code and permissions, then deploy as a web app using an appropriate access setting for your test environment.
7. Upload the five separate synthetic `.xlsx` files through the web app.

The script creates a Google Sheets report in a Drive folder named `Automated Inventory Reports`. The account deploying/running the app must have the required Drive and Sheets permissions.

## Important implementation notes

- This demo backend processes four inventory uploads (`warehouseA`, `warehouseB`, `warehouseC`, `warehouseF`) plus `master`.
- The master-data worksheet is expected to be named `Master Data` when loaded by the Apps Script code.
- Inventory rows are filtered using the generic owner value `SAMPLE_OWNER`.
- Warehouse C location routing can classify records into Warehouse D or Warehouse E when those labels appear in the location field.
- This repository is a portfolio demo, not a production-ready WMS integration. Review validation, access controls, file-size limits, error handling, and data governance before any real deployment.

## Screenshots

The `screenshots/` folder is reserved for sanitized screenshots of the demo interface and generated report. Add only screenshots created with synthetic data. Never include company names, customer information, real inventory, personal email addresses, internal URLs, or other confidential details.

## Suggested portfolio description

> Developed an inventory reporting automation prototype using Google Apps Script, HTML, CSS, and Google Sheets. The application consolidates multiple Excel inventory exports, matches handling-unit and item records against master data, detects duplicate inventory across warehouse locations, and generates structured reports to reduce repetitive manual reporting.
