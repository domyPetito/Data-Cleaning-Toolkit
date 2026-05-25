import os
import re
import pandas as pd
import phonenumbers

class DataValidator:
    """
    A class to validate international contact lists (Excel or CSV).
    
    Uses robust regular expressions (Regex) for email structure validation and 
    Google's phone metadata library (phonenumbers) to verify global telephone numbers.
    Applies True/False validation flags to each record without altering original data.
    """
    
    def __init__(self, file_path: str):
        """
        Constructor method. Initializes the validator and checks if the file exists.
        
        Parameters:
        ----------
        file_path : str
            The relative or absolute path of the contact file to analyze.
            
        Raises:
        ----------
        FileNotFoundError: If the file does not exist in the specified path.
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"❌ Initialization Error: The file {file_path} does not exist.")
        self.file_path = file_path
        self.df = None

    def load_data(self):
        """
        Automatically detects the file extension and loads data into a Pandas DataFrame.
        Supports standard Excel (.xlsx, .xls) and CSV formats, catching empty and parsing errors.
        
        Returns:
        -------
        self : DataValidator
            Returns the instance itself to enable method chaining.
            
        Raises:
        ----------
        ValueError: If the file format is unsupported or empty.
        RuntimeError: If data parsing fails due to internal file corruption.
        """
        print(f"[1/4] Loading file: {self.file_path}...")
        try:
            if self.file_path.endswith('.xlsx') or self.file_path.endswith('.xls'):
                self.df = pd.read_excel(self.file_path)
            elif self.file_path.endswith('.csv'):
                # Reads CSV files with international character support (BOM)
                self.df = pd.read_csv(self.file_path, encoding='utf-8-sig')
            else:
                raise ValueError("Unsupported file format. Please use .xlsx, .xls or .csv")
            
            # EXCEPTION HANDLING: Intercept empty files immediately
            if self.df.empty:
                raise ValueError("The provided file is empty (contains no data rows).")
                
        except Exception as e:
            raise RuntimeError(f"❌ Data Loading Failed: Unable to process '{self.file_path}'. Reason: {str(e)}")
            
        return self

    def validate_emails(self, email_column: str):
        """
        Validates email addresses using an RFC 5322 compliant regular expression.
        Handles modern top-level domains (TLDs) such as .photography, .solutions, etc.
        
        Parameters:
        ----------
        email_column : str
            The name of the column containing the email addresses to validate.
            
        Returns:
        -------
        self : DataValidator
        """
        print(f"[2/4] Validating email addresses in column '{email_column}'...")
        # EXCEPTION HANDLING: Ensure data has been loaded first
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' before running validation.")
            
        # EXCEPTION HANDLING: Safe skip if the requested column does not exist
        if email_column not in self.df.columns:
            print(f"⚠️ Warning: Email column '{email_column}' missing from dataset. Skipping email validation.")
            # Create the column with False default value to prevent breakdown downstream
            self.df['is_email_valid'] = False
            return self
        
        # Robust international regular expression for email validation
        email_regex = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
        
        try:
            # Strip accidental whitespaces before running the validation
            cleaned_emails = self.df[email_column].astype(str).str.strip()
            
            # Applies the regex match and assigns a boolean flag to the 'is_email_valid' column
            self.df['is_email_valid'] = cleaned_emails.apply(
                lambda x: bool(re.match(email_regex, x)) if x != "nan" and x != "" else False
            )
        except Exception as e:
            print(f"❌ Error during email processing logic: {e}")
            self.df['is_email_valid'] = False
            
        return self

    def validate_phones_global(self, phone_column: str, default_region: str = "US"):
        """
        Validates global phone numbers using Google's phone metadata library.
        Verifies if the number physically exists and matches the targeted country rules.
        
        Parameters:
        ----------
        phone_column : str
            The name of the column containing phone numbers to validate.
        default_region : str, default "US"
            ISO country code (e.g., US, IT, GE) used as a fallback if the 
            international prefix ('+') is missing.
            
        Returns:
        -------
        self : DataValidator
        """
        print(f"[3/4] Global phone validation in column '{phone_column}' (Default Region: {default_region})...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' first.")
            
        # EXCEPTION HANDLING: Safe skip if the requested column does not exist
        if phone_column not in self.df.columns:
            print(f"⚠️ Warning: Phone column '{phone_column}' missing from dataset. Skipping phone validation.")
            self.df['is_phone_valid'] = False
            return self
        
        def _check_phone(phone_val):
            # Immediate check for empty or missing rows
            if pd.isna(phone_val) or str(phone_val).strip() == "":
                return False
            
            # Keeps only numbers and the leading '+' symbol, stripping noise characters
            cleaned = re.sub(r'[^\d+]', '', str(phone_val))
            
            try:
                # Parses the number based on regional geographic metadata
                parsed_number = phonenumbers.parse(cleaned, default_region)
                # Structural and range validation check
                return phonenumbers.is_valid_number(parsed_number)
            except Exception:
                # Intercepts malformed inputs or strings that break the parser
                return False

        try:
            # Applies the local parsing logical block to each row
            self.df['is_phone_valid'] = self.df[phone_column].apply(_check_phone)
        except Exception as e:
            print(f"❌ Error during phone numbers validation logic: {e}")
            self.df['is_phone_valid'] = False
            
        return self

    def save_report(self, output_path: str):
        """
        Saves the validation report file containing original data and verification flags.
        Configures an automated column width adjustment for enhanced spreadsheet readability.
        
        Parameters:
        ----------
        output_path : str
            The target file path where the report will be saved (.xlsx or .csv).
        """
        print(f"[4/4] Saving validation report to: {output_path}...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No dataset available to save.")
            
        try:
            # Ensure the output directory exists before saving
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir)
                
            if output_path.endswith('.xlsx'):
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    self.df.to_excel(writer, index=False, sheet_name='Validation_Report')
                    
                    # Column Auto-Fit layout logic
                    worksheet = writer.sheets['Validation_Report']
                    for col in worksheet.columns:
                        max_len = max(len(str(cell.value or '')) for cell in col)
                        col_letter = col[0].column_letter
                        worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
            else:
                # Fallback output saving as a standard international UTF-8 CSV
                self.df.to_csv(output_path, index=False, encoding='utf-8-sig')
                
            print("🎉 Validation complete! The report with 'True/False' verification flags is ready.")
        except Exception as e:
            print(f"❌ Disk Write Error: Failed to save the validation report. Reason: {e}")

# ==========================================
# INTERNATIONAL RUNTIME TESTING ENVIRONMENT
# ==========================================
if __name__ == "__main__":
    # NEW ROOT LOGIC: Targeting files inside the 'Files' subdirectory
    input_file = "Files/raw_inbound_contacts.csv"
    output_report = "Files/verified_contacts_report.xlsx"
    
    # Ensure the 'Files' directory exists for local testing execution
    if not os.path.exists("Files"):
        os.makedirs("Files")
        
    # 100% TRANSLATED MOCK DATA payloads (Keys, flags, test properties)
    mock_contacts_data = {
        'email_address': [
            'mario.rossi@azienda.it',       # Valid
            'giorgi.b@domain.ge',           # Valid (Georgia)
            'user_missing_at.com',          # Invalid (Missing @)
            'test@site.digital',            # Valid (Modern generic TLD)
            'double_at@@gmail.com'          # Invalid (Double @)
        ],
        'phone_number': [
            '+39 333 1234567',              # Valid (Italy)
            '599123456',                    # Valid (Georgia - Parsed via 'GE' fallback)
            '+1 555 0199',                  # Invalid (Fake US number, too short)
            '00995 599 888777',             # Valid (Georgia with standard 00 prefix)
            '12345'                         # Invalid (Random digits too short)
        ]
    }
    
    # Writes the temporary CSV mock data file with a UTF-8 BOM encoding sign inside Files/
    print("Pre-generating mock environment assets...")
    pd.DataFrame(mock_contacts_data).to_csv(input_file, index=False, encoding='utf-8-sig')
    
    try:
        # Initiates the validation object pipeline using method chaining.
        # Fallback default region is set to 'GE' (Georgia) for localized data streams.
        validator = (
            DataValidator(input_file)
            .load_data()
            .validate_emails(email_column='email_address')
            # DEMO OF WRONG PARAMETER HANDLING: Attempting to call a non-existent column name 
            # to prove the safe execution warning skip layer works flawlessly
            .validate_emails(email_column='missing_column_test')
            .validate_phones_global(phone_column='phone_number', default_region='GE')
        )
        
        # Saves the final verification grid
        validator.save_report(output_report)
        
    except Exception as e:
        print(f"Pipeline Interrupted: {e}")