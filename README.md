# CA & IPO Excel-to-TXT Converter

A Streamlit application that converts Excel allocation data into fixed-width TXT records.

## Features
- CA and IPO conversion modes
- Excel worksheet selection and preview
- Field validation and row-level error reporting
- Fixed-width TXT output

## Required Excel columns

### CA
`BOID`, `ISIN`, `Qty`, `Lockin`, `Reason`, `Lockintype`, `Expiry Date`

### IPO
`BOID`, `Qty`, `Lockin`, `Reason`, `Lockintype`, `Expiry Date`

## Run locally
```bash
python -m pip install -r requirements.txt
python -m streamlit run ca_ipo_file.py
```

## Streamlit Community Cloud
Deploy `ca_ipo_file.py` from this GitHub repository and set the main file path to `ca_ipo_file.py`.

## Data security
Do not commit customer Excel files, BOID/ISIN data, generated TXT files, credentials, or confidential information.
A public app can be accessed by anyone. Uploaded files are processed by the hosted app environment.
Do not use a public demo for real customer/confidential production data unless the required security,
privacy, access-control, and organizational approvals are in place.
