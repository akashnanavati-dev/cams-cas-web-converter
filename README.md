# CAMS CAS Web Converter

Convert your password-protected **CAMS Consolidated Account Statement (CAS)** PDF into a clean, structured Excel workbook — built with Streamlit, runs entirely on your own machine.

![Python](https://img.shields.io/badge/python-3.9%2B-blue)
![Streamlit](https://img.shields.io/badge/streamlit-app-FF4B4B)
![License: MIT](https://img.shields.io/badge/license-MIT-green)

## What it does

Mutual fund CAS statements (the PDFs you download from [camsonline.com](https://www.camsonline.com)) are dense, password-protected, and hard to analyze. This tool decrypts your CAS PDF locally and turns it into a ready-to-use Excel workbook with separate sheets for:

| Sheet | Contents |
|---|---|
| **Investor Details** | Name, email, mobile, and other investor-level info |
| **Portfolio Summary** | Holdings rolled up by AMC — units, cost value, market value, gain/loss |
| **Scheme Summary** | Per-scheme breakdown — folio, ISIN, NAV, NAV date, gain/loss |
| **Holdings** | Current scheme-wise holdings snapshot |
| **Transactions** | Full transaction history — purchases, SIPs, redemptions, switches, stamp duty, taxes |
| **SIP Tracker** | SIP-only transactions, isolated for tracking systematic investments |
| **Summary** | Top-line portfolio metrics — total cost, total market value, overall gain/loss |

## Why

CAS PDFs are great for record-keeping but painful to actually analyze — no sorting, no pivoting, no charts. This converts that PDF into a format you can actually work with: filter by AMC, chart your SIP growth, track gain/loss per scheme, or feed it into your own budgeting/analysis sheets.

## Getting Started

### Prerequisites
- Python 3.9+
- A CAMS CAS PDF (and its password — usually your PAN, set when you requested the statement)

### Installation

```bash
git clone https://github.com/<your-username>/cams-cas-web-converter.git
cd cams-cas-web-converter
pip install -r requirements.txt
```

### Run it

```bash
streamlit run web_app.py
```

This opens the app in your browser at `http://localhost:8501`. Upload your CAS PDF, enter the password, and download the generated Excel file.

## Privacy & Security

- The app runs **entirely on your local machine** — nothing is uploaded to a server.
- Your CAS PDF and password are processed in-memory for the duration of the session and are not persisted to disk or sent anywhere.
- Since this handles sensitive financial data, avoid running this on a shared or untrusted machine, and don't deploy a public-facing version without adding proper safeguards (HTTPS, no logging of passwords, etc.).

> If you do deploy a hosted version later, update this section accordingly — the guarantees above only hold for local-only usage.

## Sample Output

A sample of the generated Excel structure (sheet names, columns) is included in [`/examples`](./examples) for reference. *(Add the example workbook here — strip out personal details first.)*

## Roadmap / Ideas

- [ ] Support KFintech (Karvy) CAS in addition to CAMS
- [ ] Add XIRR / annualized return calculation per scheme
- [ ] Chart view for SIP growth over time
- [ ] Export to Google Sheets

## Disclaimer

This is an independent, unofficial tool and is **not affiliated with, endorsed by, or connected to CAMS, AMFI, or any mutual fund house**. It's built for personal portfolio tracking convenience. Always cross-verify figures against your official CAS before making financial decisions.

## License

This project is licensed under the [MIT License](./LICENSE).

## Contributing

Issues and PRs are welcome. If you hit a parsing bug on your own CAS (e.g. an AMC name or transaction type that doesn't get categorized correctly), please open an issue with the relevant CAS section redacted of personal info.
