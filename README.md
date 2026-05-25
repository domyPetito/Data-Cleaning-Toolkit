# Production-Grade Data Cleaning & Optimization Toolkit

An enterprise-ready, Object-Oriented Python toolkit designed to automate data sanitization, structural formatting, and global contact validation. Built using pipeline architectures (Method Chaining), this repository provides robust solutions for corporate marketing datasets, database migrations, and CRM synchronization.

## 📁 Repository Structure


Data-Cleaning-Toolkit/
│
├── 📁 01_Excel_Cleaner/          # Automated structural sorting & date formatting
│   ├── 📄 advanced_excel_cleaner.py
│   └── 📁 Files/
│
├── 📁 02_Data_Validator/         # RFC 5322 Email regex & Google phone validation
│   ├── 📄 data_validator.py
│   └── 📁 Files/
│
└── 📁 03_JSON_Converter/          # JSON flattening and dot-notation mapping
    ├── 📄 json_to_csv_converter.py
    └── 📁 Files/


## 🛠️ Core Technology Stack
- **Language:** Python 3.10+
- **Core Libraries:** `pandas` (Data manipulation), `openpyxl` (Excel Engine), `phonenumbers` (Google Phone Metadata Utility), `re` (Regular Expressions Engine).

## 🚀 Key Features
- **Global Compliance:** Full multi-language support (UTF-8 with BOM character preservation) for Eastern European (Georgian), Asian (Japanese/Chinese), and Western datasets.
- **Fail-Safe Robustness:** Granular local exception handling to intercept malformed file data, missing columns, or parsing discrepancies without disrupting execution streams.
- **Architectural Design:** Clean pipeline patterns (`Method Chaining`) maximizing maintainability and operational scaling.

## 🔧 Quick Start & Setup
1. **Clone the repository:**
   ```bash
   git clone [https://github.com/YOUR_USERNAME/Data-Cleaning-Toolkit.git](https://github.com/domyPetito/Data-Cleaning-Toolkit.git)
   cd Data-Cleaning-Toolkit

2. **Install core dependencies:**
   ```bash
   pip install pandas openpyxl phonenumbers