# Module 01: Advanced Excel Cleaner

Automates the sanitization of unstructured, messy, or corrupted corporate spreadsheets.

### Features & Operational Pipeline:
1. **Header Normalization:** Converts columns to lower_snake_case, stripping ghost trailing spaces.
2. **Duplicate Scrubbing:** Multi-column evaluation layers to drop redundant rows based on business logic keys.
3. **Missing Values Fallback:** Auto-identifies data types to populate string nulls with `N/A` and numeric blanks with `0.0`.
4. **ISO 8601 Date Standardization:** Parses mixed text date formats into an international strict standard `YYYY-MM-DD`.
5. **International Layout Auto-Fit:** Dynamically adjusts spreadsheet dimension widths to avoid clipped text.

### How to Run:
python advanced_excel_cleaner.py