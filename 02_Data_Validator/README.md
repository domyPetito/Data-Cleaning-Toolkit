# Module 02: Global Contact Data Validator

Validates outbound marketing contact arrays and lead sheets securely before CRM ingestion or sales reachout.

### Features & Operational Pipeline:
- **Email Filtering:** Implements an RFC 5322 compliant regular expression targeting modern top-level domains (.digital, .solutions, .photography).
- **Google Phone Parsing Engine:** Leverages raw geographic carrier metadata to verify physical length validity and prefix accuracy across any country.
- **True/False Flag Assertions:** Generates independent `is_email_valid` and `is_phone_valid` evaluation columns without altering the original client data rows.

### How to Run:
python data_validator.py