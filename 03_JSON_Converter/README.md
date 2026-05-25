# Module 03: JSON Structural Flattening Converter

Converts complex, nested web API JSON responses or database NoSQL exports into structured flat spreadsheet matrices.

### Features & Operational Pipeline:
- **Matrix Normalization:** Automated flattening of multi-layered nested object parameters.
- **Dot Notation Mapping:** Translates parent objects into standard readable headers (e.g., converting `contacts -> email` into `contacts.email`).
- **Excel BOM Safety Signature:** Saves the output using `utf-8-sig` encoding, ensuring non-Western languages (such as Georgian, Japanese, or Arabic) load flawlessly in Excel without text corruption.

### How to Run:
python json_to_csv_converter.py