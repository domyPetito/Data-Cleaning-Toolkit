import os
import json
import pandas as pd

class JsonConverter:
    """
    A class to handle international data stream conversions from complex 
    hierarchical JSON objects into flat, clean, and structured CSV/Excel files.
    
    Includes automated structural flattening (normalization) and multi-language 
    character encoding safety layers (UTF-8 with BOM) for enterprise integration.
    """
    
    def __init__(self, json_file_path: str):
        """
        Constructor method. Initializes the converter and validates input file availability.
        
        Parameters:
        ----------
        json_file_path : str
            The relative or absolute file path of the source JSON dataset.
            
        Raises:
        ----------
        FileNotFoundError: If the specified JSON file is missing from the file system.
        """
        if not os.path.exists(json_file_path):
            raise FileNotFoundError(f"❌ Initialization Error: The file {json_file_path} does not exist.")
        self.json_file_path = json_file_path
        self.raw_data = None
        self.df = None

    def load_json(self):
        """
        Loads the source JSON file handling potential encoding issues and syntax errors.
        Ensures proper handling of international alphabets and special characters.
        
        Returns:
        -------
        self : JsonConverter
            Returns the instance itself to enable method chaining pipelines.
            
        Raises:
        -------
        ValueError: If the file contains invalid JSON syntax or decoding fails.
        RuntimeError: For other general system or disk read errors.
        """
        print(f"[1/4] Reading JSON file: {self.json_file_path}...")
        try:
            with open(self.json_file_path, 'r', encoding='utf-8') as f:
                self.raw_data = json.load(f)
        # EXCEPTION HANDLING: Catch syntax errors inside the JSON structure
        except json.JSONDecodeError as je:
            raise ValueError(f"❌ JSON Syntax Error on line {je.lineno}, column {je.colno}: {je.msg}")
        # EXCEPTION HANDLING: Catch encoding violations (e.g., file isn't valid UTF-8)
        except UnicodeDecodeError:
            raise ValueError(f"❌ Encoding Error: The file '{self.json_file_path}' is not encoded in valid UTF-8 format.")
        except Exception as e:
            raise RuntimeError(f"❌ File Access Failed: Unable to read '{self.json_file_path}'. Reason: {str(e)}")
            
        return self

    def flatten_and_convert(self, record_path: str = None, meta: list = None):
        """
        Flattens multi-layered nested JSON objects into a structured 2D table (DataFrame).
        Nested dictionary keys are automatically separated using dot notation (e.g., parent.child).
        
        Parameters:
        ----------
        record_path : str, optional
            Path within the JSON object to the record list. Used for deeply nested lists.
        meta : list, optional
            List of metadata fields to keep as columns when flattening a nested record path.
            
        Returns:
        -------
        self : JsonConverter
        """
        print("[2/4] Flattening nested JSON data structures...")
        # EXCEPTION HANDLING: Ensure data has been loaded before running flattening routines
        if self.raw_data is None:
            raise ValueError("❌ Runtime Error: No JSON data loaded. Call 'load_json()' before flattening.")
            
        try:
            # Evaluates structural type to determine the appropriate json_normalize parsing technique
            if isinstance(self.raw_data, dict) and record_path is not None:
                self.df = pd.json_normalize(self.raw_data, record_path=record_path, meta=meta)
            else:
                self.df = pd.json_normalize(self.raw_data)
        except Exception as e:
            print(f"❌ Normalization Failure: Could not flatten JSON schema. Details: {e}")
            # Initialize an empty DataFrame to prevent complete pipeline breakdown
            self.df = pd.DataFrame()
            
        return self

    def clean_missing_data(self, fill_value: str = "N/A"):
        """
        Cleans the dataset by intercepting null or missing values that frequently 
        occur due to asymmetric schemas or missing keys across JSON elements.
        
        Parameters:
        ----------
        fill_value : str, default "N/A"
            The fallback text or marker to replace NaN/None entries.
            
        Returns:
        -------
        self : JsonConverter
        """
        print("[3/4] Cleaning missing entries and structural null fields...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No DataFrame available. Flatten data before cleaning.")
            
        try:
            self.df = self.df.fillna(fill_value)
        except Exception as e:
            print(f"❌ Error while handling missing values fallback: {e}")
            
        return self

    def save_to_csv_international(self, output_csv_path: str, separator: str = ','):
        """
        Exports the processed data into a production-ready CSV file using 'utf-8-sig'.
        This injects a Byte Order Mark (BOM) signature at the beginning of the stream, 
        forcing Microsoft Excel to correctly read non-Western characters without corruption.
        
        Parameters:
        ----------
        output_csv_path : str
            The destination path for the exported CSV file.
        separator : str, default ','
            The character token used to delimit data fields.
        """
        print(f"[4/4] Exporting to international CSV format: {output_csv_path}...")
        if self.df is None:
            raise ValueError("❌ Runtime Error: No processed data available to save.")
            
        try:
            # Ensure the output directory exists before saving
            output_dir = os.path.dirname(output_csv_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir)
                
            # Full international text compatibility save operation
            self.df.to_csv(output_csv_path, index=False, sep=separator, encoding='utf-8-sig')
            print("🎉 JSON to CSV conversion successfully finalized!")
        except Exception as e:
            print(f"❌ Disk Write Error: Failed to save the final CSV report. Reason: {e}")

# ==========================================
# INTERNATIONAL PRODUCTION-LEVEL SIMULATION
# ==========================================
if __name__ == "__main__":
    # NEW ROOT LOGIC: Targeting files inside the 'Files' subdirectory
    input_json = "Files/raw_international_customers.json"
    output_csv = "Files/final_clean_customers_report.csv"
    
    # Ensure the 'Files' directory exists for local testing execution
    if not os.path.exists("Files"):
        os.makedirs("Files")
    
    # 100% TRANSLATED MOCK DATA payloads (Keys, countries, values)
    mock_complex_json = [
        {
            "id": 101,
            "full_name": "Mario Rossi",
            "country": "Italy",
            "contacts": {
                "email": "mario@rossi.it",
                "phone": "+39 333 123456"
            },
            "tags": ["premium", "active"]
        },
        {
            "id": 102,
            "full_name": "გიორგი ბერიძე",  # Georgian characters retained for international proofing
            "country": "Georgia",
            "contacts": {
                "email": "giorgi@beridze.ge",
                "phone": "+995 599 123456"
            },
            "tags": ["standard"]
        },
        {
            "id": 103,
            "full_name": "田中 太郎",       # Japanese characters retained for international proofing
            "country": "Japan",
            "contacts": {
                "email": "tanaka@taro.jp",
                "phone": None       # Missing database value to test the fallback handler
            },
            "tags": []
        }
    ]
    
    # Pre-generating the raw mock file inside the 'Files/' directory
    print("Pre-generating mock environment assets...")
    with open(input_json, 'w', encoding='utf-8') as f:
        json.dump(mock_complex_json, f, indent=4, ensure_ascii=False)
        
    try:
        # Executing the object-oriented sequence execution stream (Method Chaining)
        converter = (
            JsonConverter(input_json)
            .load_json()
            .flatten_and_convert()
            .clean_missing_data(fill_value="N/A")
        )
        
        # Saves the final document using a standard comma separator
        converter.save_to_csv_international(output_csv, separator=',')
        
    except Exception as e:
        print(f"Pipeline Interrupted: {e}")