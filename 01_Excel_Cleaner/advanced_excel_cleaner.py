import os
import re
import pandas as pd
import phonenumbers

class AdvancedExcelCleaner:
    """
    A class to automate Data Cleaning and normalization pipelines 
    for corporate Excel datasets on an international scale.
    
    Implements Object-Oriented Programming (OOP) patterns with a pipeline 
    architecture (Method Chaining) for sequential and reusable data processing.
    """
    
    def __init__(self, file_path: str):
        """
        Constructor method. Initializes the instance and verifies file path integrity.
        
        Parameters:
        ----------
        file_path : str
            The relative or absolute path of the source Excel file.
            
        Raises:
        ----------
        FileNotFoundError: If the specified file does not exist in the file system.
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"❌ Initialization Error: The file {file_path} does not exist.")
        self.file_path = file_path
        self.df = None  # DataFrame is initialized as None and dynamically populated in load_data()
        
    def load_data(self, sheet_name: str = 0):
        """
        Loads the Excel sheet data into a Pandas DataFrame with format verification 
        and corruption handling.
        
        Parameters:
        ----------
        sheet_name : str or int, default 0
            The name or index of the Excel worksheet to import.
            
        Returns:
        -------
        self : AdvancedExcelCleaner
            Returns the instance itself to enable method chaining.
            
        Raises:
        -------
        ValueError: If the file is empty or parsing fails due to corruption.
        """
        print(f"[1/6] Loading Excel file: {self.file_path}...")
        try:
            self.df = pd.read_excel(self.file_path, sheet_name=sheet_name)
            
            # EXCEPTION HANDLING: Intercept empty datasets immediately
            if self.df.empty:
                raise ValueError("The provided Excel file is empty (contains no rows).")
                
        except Exception as e:
            raise RuntimeError(f"❌ Data Loading Failed: Unable to parse '{self.file_path}'. Reason: {str(e)}")
            
        return self
    
    def clean_column_names(self):
        """
        Normalizes DataFrame headers by applying string formatting standards 
        to prevent KeyErrors caused by hidden spaces or case-sensitivity issues.
        
        Returns:
        -------
        self : AdvancedExcelCleaner
        """
        print("[2/6] Normalizing column names...")
        # EXCEPTION HANDLING: Ensure data has been loaded before running transformations
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' before cleaning column names.")
            
        self.df.columns = (
            self.df.columns
            .str.strip()
            .str.lower()
            .str.replace(r'\s+', '_', regex=True)
        )
        return self

    def remove_duplicates(self, subset_columns: list = None):
        """
        Identifies and removes duplicate records from the dataset to ensure 
        row uniqueness and data quality.
        
        Parameters:
        ----------
        subset_columns : list, optional
            List of specific columns to check for duplicates. 
            If None, the entire row is evaluated.
            
        Returns:
        -------
        self : AdvancedExcelCleaner
        """
        print("[3/6] Removing duplicate records...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' first.")
            
        # EXCEPTION HANDLING: Verify that the required subset columns actually exist in the data
        if subset_columns:
            missing_cols = [col for col in subset_columns if col not in self.df.columns]
            if missing_cols:
                print(f"⚠️ Warning: Duplicate removal skipped. Columns {missing_cols} not found. Available: {list(self.df.columns)}")
                return self

        try:
            initial_rows = len(self.df)
            self.df.drop_duplicates(subset=subset_columns, keep='first', inplace=True)
            print(f"--> Removed {initial_rows - len(self.df)} duplicate records.")
        except Exception as e:
            print(f"❌ Error during duplicate removal: {e}")
            
        return self

    def handle_missing_values(self, text_fill: str = "N/A", numeric_fill: float = 0.0):
        """
        Massively handles missing or null values (NaN/None) by differentiating 
        the fallback action based on the column's native data type.
        
        Parameters:
        ----------
        text_fill : str, default "N/A"
            Fallback value to insert into text/string columns (object).
        numeric_fill : float, default 0.0
            Fallback value to insert into numeric columns (int/float).
            
        Returns:
        -------
        self : AdvancedExcelCleaner
        """
        print("[4/6] Handling missing values (NaN)...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' first.")
            
        try:
            for col in self.df.columns:
                # Type check for text/string columns
                if self.df[col].dtype == 'object':
                    self.df[col] = self.df[col].fillna(text_fill).astype(str).str.strip()
                # Type check for numeric columns
                elif self.df[col].dtype in ['int64', 'float64']:
                    self.df[col] = self.df[col].fillna(numeric_fill)
        except Exception as e:
            print(f"❌ Error handling missing values: {e}")
            
        return self

    def normalize_dates(self, date_columns: list, target_format: str = "%Y-%m-%d"):
        """
        Parses and standardizes date columns, converting them from mixed 
        or corrupted formats into the international ISO 8601 standard.
        
        Parameters:
        ----------
        date_columns : list
            List of column names containing dates to be processed.
        target_format : str, default "%Y-%m-%d" (ISO format YYYY-MM-DD)
            The desired final string format for the dates.
            
        Returns:
        -------
        self : AdvancedExcelCleaner
        """
        print(f"[5/6] Standardizing dates for columns: {date_columns}...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' first.")
            
        for col in date_columns:
            # EXCEPTION HANDLING: Safe skip if a client provides a wrong date column name
            if col not in self.df.columns:
                print(f"⚠️ Warning: Date column '{col}' missing from dataset. Skipping normalization for this column.")
                continue
                
            try:
                # errors='coerce' turns non-convertible strings or random text into NaT (Not a Time)
                self.df[col] = pd.to_datetime(self.df[col], errors='coerce')
                # Formats valid dates; if the value is NaT, inserts the global business fallback "N/A"
                self.df[col] = self.df[col].dt.strftime(target_format).fillna("N/A")
            except Exception as e:
                print(f"❌ Critical Error parsing dates in column '{col}': {e}")
                
        return self

    def clean_phone_numbers_global(self, phone_column: str, default_region: str = "IT"):
        """
        Cleans, validates, and formats raw phone numbers on a global scale 
        using Google's phone metadata library (phonenumbers).
        
        Parameters:
        ----------
        phone_column : str
            The name of the column containing the phone numbers.
        default_region : str, default "IT"
            ISO country code (e.g., IT, US, GE) to use as a fallback prefix 
            if the provided number lacks an international prefix.
            
        Returns:
        -------
        self : AdvancedExcelCleaner
        """
        print(f"[6/6] Global phone cleaning and validation (Default Region: {default_region})...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data loaded. Call 'load_data()' first.")
            
        # EXCEPTION HANDLING: Safe skip if the targeted phone column is missing
        if phone_column not in self.df.columns:
            print(f"⚠️ Warning: Phone column '{phone_column}' missing from dataset. Skipping phone cleaning.")
            return self
        
        def _parse_phone(phone_str):
            if pd.isna(phone_str) or phone_str == "N/A":
                return "N/A"
            
            # String sanitization: removes spaces, letters, or dashes, keeping only digits and the leading '+'
            cleaned = re.sub(r'[^\d+]', '', str(phone_str))
            
            try:
                parsed_number = phonenumbers.parse(cleaned, default_region)
                
                if phonenumbers.is_valid_number(parsed_number):
                    return phonenumbers.format_number(parsed_number, phonenumbers.PhoneNumberFormat.INTERNATIONAL)
                else:
                    return "N/A"
            except Exception:
                return "N/A"

        try:
            self.df[phone_column] = self.df[phone_column].apply(_parse_phone)
        except Exception as e:
            print(f"❌ Error during phone numbers formatting: {e}")
            
        return self

    def save_to_excel(self, output_path: str):
        """
        Exports the normalized DataFrame into a new Excel file with column auto-fit spacing.
        
        Parameters:
        ----------
        output_path : str
            The destination path for the final polished Excel file.
        """
        print(f"Saving final file to: {output_path}...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No data available to save. Pipeline must be executed first.")
            
        try:
            # Ensure the output directory structure exists before saving
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir)
                
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                self.df.to_excel(writer, index=False, sheet_name='Cleaned_Data')
                
                # Auto-Fit algorithm for column dimensions
                worksheet = writer.sheets['Cleaned_Data']
                for col in worksheet.columns:
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    col_letter = col[0].column_letter
                    worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
                    
            print("🎉 The file has been successfully cleaned and is ready for client delivery!")
        except Exception as e:
            print(f"❌ Disk Write Error: Failed to save the final report. Reason: {e}")

# ==========================================
# RUNTIME ENVIRONMENT & PIPELINE SIMULATION
# ==========================================
if __name__ == "__main__":
    # NEW ROOT LOGIC: Targeting files inside your 'Files' subdirectory layout
    test_file = "Files/raw_dirty_dataset.xlsx"
    output_file = "Files/final_clean_dataset.xlsx"
    
    # Check and generate the 'Files' subdirectory if it doesn't exist locally
    if not os.path.exists("Files"):
        os.makedirs("Files")
    
    # 100% TRANSLATED MOCK DATA dictionary keys and customer entry values
    mock_test_data = {
        ' Full Name ': ['  Mario Rossi', 'Luigi Bianchi ', 'Mario Rossi', 'Giorgi Beridze'],
        'Date of Birth': ['2026/05/15', '12-04-2025', '2026/05/15', 'Invalid Date Text'],
        'Phone Number': ['333 1234567', '+995599123456', '333 1234567', '599 987 654'], 
        'Total Revenue': [2500.00, None, 2500.00, 120.50]
    }
    
    # Writing the temporary source Excel file for simulation inside the Files/ directory
    print("Pre-generating mock environment assets...")
    pd.DataFrame(mock_test_data).to_excel(test_file, index=False)
    
    try:
        # Sequential execution of the data cleaning pipeline (Method Chaining).
        # Note: Column names passed after clean_column_names() are in lowercase_snake_case.
        cleaner = (
            AdvancedExcelCleaner(test_file)
            .load_data()
            .clean_column_names()
            .remove_duplicates(subset_columns=['full_name', 'phone_number'])
            .handle_missing_values(text_fill="N/A", numeric_fill=0.0)
            .normalize_dates(date_columns=['date_of_birth'])
            # DEMO OF WRONG PARAMETER HANDLING: We intentionally try to target a missing date column 
            # to verify that the script skips it gracefully instead of crashing the process
            .normalize_dates(date_columns=['missing_column_test'])
            .clean_phone_numbers_global(phone_column='phone_number', default_region="GE")
        )
        
        # Writing the normalized and formatted file to disk
        cleaner.save_to_excel(output_file)
        
    except Exception as e:
        print(f"Pipeline Interrupted: {e}")