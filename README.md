# Clinic Dashboard Automation

**Status:** prototype · Google Apps Script

A small spreadsheet automation that turns appointment rows into a clinic dashboard. It counts daily and weekly appointments, tracks reminder status, colour-codes rows, and summarizes appointments by doctor.

## What it demonstrates

- Google Sheets automation with a custom menu
- Defensive handling for missing sheets and empty data
- `DD/MM/YYYY` appointment parsing
- Deterministic dashboard generation from a single source sheet

## Try it

1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Paste `Code.gs`, save, and reload the sheet.
3. Use **Clinic Tools → Setup Dummy Data (Testing)**, then **Update Dashboard**.

The script runs inside the spreadsheet account that installs it. Review Google account permissions before authorizing it, and do not use the included dummy data as real patient data.

## Limitations

This is a prototype, not a clinical system. It does not send messages, manage consent, provide access controls, or meet healthcare-compliance requirements.
