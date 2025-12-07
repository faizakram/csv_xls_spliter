#!/usr/bin/env python3
"""
CSV/Excel File Splitter with Unique Phone Number Filtering

This script splits large CSV/Excel files into smaller chunks (100,000 records each) while ensuring
only unique phone numbers are included. The first occurrence of each phone number is kept.

Output format: 001-31Jan2025-100000.csv (file number - date - max records)

Usage:
    python csv_splitter.py --source /path/to/source --target /path/to/target
"""

import os
import csv
import argparse
import re
import time
import requests
from pathlib import Path
from typing import Set, Optional, Dict
from datetime import datetime
from urllib.parse import quote
try:
    import openpyxl
    EXCEL_SUPPORT = True
except ImportError:
    EXCEL_SUPPORT = False


class CSVSplitter:
    # Output template fields - simplified to 2 phone columns
    OUTPUT_FIELDS = ['SR. NO.', 'BUSINESS NAME', 'PHONES', 'OTHER PHONES', 'STREET ADDRESS', 'CITY', 'STATE', 'ZIPCODE', 'CATEGORIES']
    MAX_ROWS_PER_FILE = 100000  # 1 lakh records
    
    def __init__(self, source_dir: str, target_dir: str, chunk_size_mb: int = 50):
        """
        Initialize CSV Splitter
        
        Args:
            source_dir: Directory containing CSV files
            target_dir: Directory where split files will be saved
            chunk_size_mb: Maximum size of each output file in MB (not used, kept for compatibility)
        """
        self.source_dir = Path(source_dir)
        self.target_dir = Path(target_dir)
        self.chunk_size_bytes = chunk_size_mb * 1024 * 1024
        self.seen_phones: Set[str] = set()  # Global unique phone tracking across all files
        self.linkedin_cache: Dict[str, Dict] = {}
        self.global_file_counter = 1
        
        # Logging
        self.log_file = None
        self.session_start = datetime.now()
        self.file_stats = []  # Track stats per file
        
        # Create target directory if it doesn't exist
        self.target_dir.mkdir(parents=True, exist_ok=True)
        
        # Initialize log file
        log_filename = self.session_start.strftime('processing_log_%Y%m%d_%H%M%S.txt')
        self.log_file = open(self.target_dir / log_filename, 'w', encoding='utf-8')
        self.log(f"{'='*70}")
        self.log(f"CSV/Excel Splitter - Processing Session Started")
        self.log(f"Session Start: {self.session_start.strftime('%Y-%m-%d %H:%M:%S')}")
        self.log(f"Source: {self.source_dir}")
        self.log(f"Target: {self.target_dir}")
        self.log(f"{'='*70}\n")
    
    def log(self, message):
        """Write message to log file and console"""
        print(message)
        if self.log_file:
            self.log_file.write(message + '\n')
            self.log_file.flush()
    
    def get_output_fields(self):
        """Return fixed output fields"""
        return self.OUTPUT_FIELDS
    
    def scrape_linkedin_profile(self, linkedin_url: str) -> Dict[str, str]:
        """
        Attempt to extract basic information from LinkedIn profile URL
        
        NOTE: LinkedIn actively blocks automated scraping (returns 999 status).
        This function is included for potential future use with proper authentication
        or API access. Currently, it will preserve the LinkedIn URL in the output
        for manual review or future processing.
        
        Args:
            linkedin_url: LinkedIn profile URL
            
        Returns:
            Dict with scraped data: company, location, city, state (usually empty due to blocking)
        """
        if not linkedin_url or linkedin_url in self.linkedin_cache:
            return self.linkedin_cache.get(linkedin_url, {})
        
        result = {
            'company': '',
            'location': '',
            'city': '',
            'state': ''
        }
        
        # LinkedIn blocks automated scraping - this is here for documentation
        # and potential future enhancement with proper API access
        
        # Cache empty result to avoid repeated attempts
        self.linkedin_cache[linkedin_url] = result
        return result
    
    @staticmethod
    def normalize_mobile(mobile: str) -> Optional[str]:
        """
        Normalize mobile number by removing +1 prefix and non-digits
        Returns 10-digit number if valid, None otherwise
        
        Args:
            mobile: Raw mobile number string
            
        Returns:
            Normalized 10-digit mobile number or None if invalid
        """
        if not mobile:
            return None
        
        # Remove all non-digit characters
        digits = re.sub(r'\D', '', mobile)
        
        # Remove leading '1' if present (US country code)
        if digits.startswith('1') and len(digits) == 11:
            digits = digits[1:]
        
        # Validate: must be exactly 10 digits
        if len(digits) == 10:
            return digits
        
        return None
    
    @staticmethod
    def find_column(headers, *possible_names):
        """Find column by trying multiple possible names (case-insensitive)"""
        for header in headers:
            for name in possible_names:
                if header.lower() == name.lower():
                    return header
        return None
    
    def extract_all_phone_numbers(self, phone_str: str, mobile_str: str):
        """
        Extract and normalize all phone numbers from phone and mobile fields
        Returns list of unique valid 10-digit numbers
        Priority: Phone field first, then Mobile field
        """
        all_numbers = []
        
        # Process Phone field first (priority)
        if phone_str:
            # Split by comma to handle multiple numbers
            phone_parts = phone_str.split(',')
            for part in phone_parts:
                normalized = self.normalize_mobile(part.strip())
                if normalized and normalized not in all_numbers:
                    all_numbers.append(normalized)
        
        # Process Mobile field second
        if mobile_str:
            mobile_parts = mobile_str.split(',')
            for part in mobile_parts:
                normalized = self.normalize_mobile(part.strip())
                if normalized and normalized not in all_numbers:
                    all_numbers.append(normalized)
        
        return all_numbers
    
    def extract_template_data(self, row, headers):
        """
        Extract only template fields from the source row
        Splits multiple phone/mobile numbers into PHONES and OTHER PHONES columns
        
        Returns:
            Dict with template fields or None if no valid phone found
        """
        # Find columns (case-insensitive)
        company_col = self.find_column(headers, 'Company Name', 'Company', 'Business Name')
        fname_col = self.find_column(headers, 'First Name', 'FirstName')
        lname_col = self.find_column(headers, 'Last Name', 'LastName')
        title_col = self.find_column(headers, 'Job title', 'Title', 'Job Title', 'Categories', 'Category')
        street_col = self.find_column(headers, 'Street Address', 'Street', 'Address')
        city_col = self.find_column(headers, 'City', 'Locality')
        state_col = self.find_column(headers, 'State', 'Region')
        zip_col = self.find_column(headers, 'Zip Code', 'Zipcode', 'Postal Code')
        phone_col = self.find_column(headers, 'Phone numbers', 'Phone', 'Phone Number', 'Phones')
        mobile_col = self.find_column(headers, 'Mobile', 'Mobile Phone')
        linkedin_col = self.find_column(headers, 'LinkedIn Url', 'LinkedIn URL', 'LinkedIn', 'Linkedin Url')
        
        # Get values
        company = row.get(company_col, '') if company_col else ''
        first_name = row.get(fname_col, '') if fname_col else ''
        last_name = row.get(lname_col, '') if lname_col else ''
        title = row.get(title_col, '') if title_col else ''
        street = row.get(street_col, '') if street_col else ''
        city = row.get(city_col, '') if city_col else ''
        state = row.get(state_col, '') if state_col else ''
        zipcode = row.get(zip_col, '') if zip_col else ''
        phone = row.get(phone_col, '') if phone_col else ''
        mobile = row.get(mobile_col, '') if mobile_col else ''
        linkedin_url = row.get(linkedin_col, '') if linkedin_col else ''
        
        # Build business name from company or first+last name
        business_name = company.strip() if company else f"{first_name} {last_name}".strip()
        
        # Extract all unique phone numbers (Phone field has priority)
        all_phone_numbers = self.extract_all_phone_numbers(phone, mobile)
        
        if not all_phone_numbers:
            return None  # Skip if no valid numbers
        
        # First phone is PHONES (unique key), rest go to OTHER PHONES
        primary_phone = all_phone_numbers[0]
        other_phones = ', '.join(all_phone_numbers[1:]) if len(all_phone_numbers) > 1 else ''
        
        # Build template data
        template_data = {
            'SR. NO.': '',  # Will be filled during write
            'BUSINESS NAME': business_name,
            'PHONES': primary_phone,
            'OTHER PHONES': other_phones,
            'STREET ADDRESS': street.strip() if street else '',
            'CITY': city.strip() if city else '',
            'STATE': state.strip() if state else '',
            'ZIPCODE': zipcode.strip() if zipcode else '',
            'CATEGORIES': title.strip() if title else ''
        }
        
        return template_data, primary_phone  # Use first number for uniqueness check
    
    def process_all_csv_files(self):
        """Process all CSV and Excel files in the source directory"""
        csv_files = list(self.source_dir.glob("*.csv"))
        xlsx_files = list(self.source_dir.glob("*.xlsx")) if EXCEL_SUPPORT else []
        all_files = csv_files + xlsx_files
        
        if not all_files:
            self.log(f"No CSV or Excel files found in {self.source_dir}")
            if not EXCEL_SUPPORT and self.source_dir.glob("*.xlsx"):
                self.log("Note: Excel support not available. Install openpyxl: pip install openpyxl")
            return
        
        self.log(f"Found {len(all_files)} file(s) to process")
        
        # Use a global file counter to avoid filename conflicts
        self.global_file_counter = 1
        
        for file in all_files:
            if file.suffix.lower() == '.xlsx':
                self.split_excel_file(file)
            else:
                self.split_csv_file(file)
        
        # Print final summary
        self.log(f"\n{'='*70}")
        self.log("PROCESSING COMPLETE - FINAL SUMMARY")
        self.log(f"{'='*70}")
        self.log(f"Files processed: {len(self.file_stats)}")
        self.log(f"Total unique phone numbers across all files: {len(self.seen_phones)}")
        
        # Per-file summary
        self.log("\nPer-File Statistics:")
        total_read = 0
        total_unique = 0
        total_duplicates = 0
        total_invalid = 0
        total_written = 0
        
        for stat in self.file_stats:
            self.log(f"\n  File: {stat['filename']}")
            self.log(f"    Rows read: {stat['rows_read']}")
            self.log(f"    Unique records: {stat['unique_in_file']}")
            self.log(f"    Duplicates: {stat['duplicates']}")
            self.log(f"    Invalid: {stat['invalid']}")
            self.log(f"    Written: {stat['written']}")
            
            total_read += stat['rows_read']
            total_unique += stat['unique_in_file']
            total_duplicates += stat['duplicates']
            total_invalid += stat['invalid']
            total_written += stat['written']
        
        # Grand totals
        self.log(f"\n{'='*70}")
        self.log("GRAND TOTALS:")
        self.log(f"  Total rows read: {total_read}")
        self.log(f"  Total unique records: {total_unique}")
        self.log(f"  Total duplicates skipped: {total_duplicates}")
        self.log(f"  Total invalid numbers: {total_invalid}")
        self.log(f"  Total rows written: {total_written}")
        self.log(f"  Cross-file unique phone numbers: {len(self.seen_phones)}")
        self.log(f"\nSession end: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.log(f"{'='*70}")
        
        # Close log file
        if self.log_file:
            self.log_file.close()
    
    def split_csv_file(self, input_file: Path):
        """
        Split a single CSV file into chunks with unique phone numbers
        Each file limited to 100,000 records
        
        Args:
            input_file: Path to the input CSV file
        """
        self.log(f"\n{'='*70}")
        self.log(f"Processing CSV file: {input_file.name}")
        self.log(f"Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        rows_in_current_file = 0
        duplicates_skipped = 0
        invalid_numbers = 0
        total_rows_written = 0
        sr_no = 1  # Global serial number across all files
        rows_read = 0
        unique_in_file = 0
        
        output_file = None
        csv_writer = None
        output_fields = None  # Will be set after first pass
        all_template_rows = []  # Store all valid rows for second pass
        
        try:
            # FIRST PASS: Extract all data and determine max phones
            with open(input_file, 'r', encoding='utf-8', errors='replace') as infile:
                csv_reader = csv.DictReader(infile, restkey='_extra_fields')
                headers = csv_reader.fieldnames
                
                if not headers:
                    print(f"Error: No headers found in {input_file.name}")
                    return
                
                for row in csv_reader:
                    rows_read += 1
                    result = self.extract_template_data(row, headers)
                    
                    if not result:
                        invalid_numbers += 1
                        continue
                    
                    template_row, phone_number = result
                    
                    # Skip duplicate phone numbers
                    if phone_number in self.seen_phones:
                        duplicates_skipped += 1
                        continue
                    
                    # Mark this phone number as seen
                    self.seen_phones.add(phone_number)
                    unique_in_file += 1
                    
                    # Store for second pass
                    all_template_rows.append(template_row)
            
            # Use fixed output fields
            output_fields = self.OUTPUT_FIELDS
            
            # SECOND PASS: Write all rows to output files
            for template_row in all_template_rows:
                # Create new output file if needed (100k rows limit)
                if output_file is None or rows_in_current_file >= self.MAX_ROWS_PER_FILE:
                    if output_file:
                        output_file.close()
                        print(f"  ✓ Created: {output_filename} ({rows_in_current_file} rows)")
                    
                    output_filename = self._generate_output_filename()
                    self.global_file_counter += 1
                    output_path = self.target_dir / output_filename
                    output_file = open(output_path, 'w', newline='', encoding='utf-8')
                    csv_writer = csv.DictWriter(output_file, fieldnames=output_fields)
                    csv_writer.writeheader()
                    
                    rows_in_current_file = 0
                
                # Add serial number
                template_row['SR. NO.'] = sr_no
                sr_no += 1
                
                # Ensure all output fields are present (fill missing with empty string)
                row_to_write = {field: template_row.get(field, '') for field in output_fields}
                
                # Write the template row
                csv_writer.writerow(row_to_write)
                rows_in_current_file += 1
                total_rows_written += 1
            
            # Close the last file
            if output_file:
                output_file.close()
                self.log(f"  ✓ Created: {output_filename} ({rows_in_current_file} rows)")
            
            # Log summary
            self.log("\nFile Statistics:")
            self.log(f"  Total rows read: {rows_read}")
            self.log(f"  Unique records in file: {unique_in_file}")
            self.log(f"  Duplicates within file: {duplicates_skipped}")
            self.log(f"  Invalid phone numbers: {invalid_numbers}")
            self.log(f"  Rows written: {total_rows_written}")
            self.log(f"Completed at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            
            # Store file statistics
            self.file_stats.append({
                'filename': input_file.name,
                'rows_read': rows_read,
                'unique_in_file': unique_in_file,
                'duplicates': duplicates_skipped,
                'invalid': invalid_numbers,
                'written': total_rows_written
            })
            
        except Exception as e:
            self.log(f"ERROR processing {input_file.name}: {str(e)}")
            if output_file:
                output_file.close()
    
    def split_excel_file(self, input_file: Path):
        """
        Split an Excel file into CSV chunks with unique phone numbers
        Each file limited to 100,000 records
        
        Args:
            input_file: Path to the input Excel file
        """
        if not EXCEL_SUPPORT:
            self.log("  ERROR: Excel support not available. Install: pip install openpyxl")
            return
        
        self.log(f"\n{'='*70}")
        self.log(f"Processing Excel file: {input_file.name}")
        self.log(f"Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        rows_in_current_file = 0
        duplicates_skipped = 0
        invalid_numbers = 0
        total_rows_written = 0
        sr_no = 1  # Global serial number across all files
        rows_read = 0
        unique_in_file = 0
        
        output_file = None
        csv_writer = None
        
        try:
            # Load Excel file
            wb = openpyxl.load_workbook(input_file, read_only=True)
            ws = wb.active
            
            # Get headers from first row
            headers = [cell.value for cell in ws[1]]
            
            if not headers:
                print(f"Error: No headers found in {input_file.name}")
                return
            
            # Process rows
            for row_cells in ws.iter_rows(min_row=2, values_only=True):
                rows_read += 1
                # Convert row to dict
                row = dict(zip(headers, row_cells))
                
                # Extract template data
                result = self.extract_template_data(row, headers)
                
                if not result:
                    invalid_numbers += 1
                    continue
                
                template_row, phone_number = result
                
                # Skip duplicate phone numbers
                if phone_number in self.seen_phones:
                    duplicates_skipped += 1
                    continue
                
                # Mark this phone number as seen
                self.seen_phones.add(phone_number)
                unique_in_file += 1
                
                # Create new output file if needed (100k rows limit)
                if output_file is None or rows_in_current_file >= self.MAX_ROWS_PER_FILE:
                    if output_file:
                        output_file.close()
                        print(f"  ✓ Created: {output_filename} ({rows_in_current_file} rows)")
                    
                    output_filename = self._generate_output_filename()
                    self.global_file_counter += 1
                    output_path = self.target_dir / output_filename
                    output_file = open(output_path, 'w', newline='', encoding='utf-8')
                    csv_writer = csv.DictWriter(output_file, fieldnames=self.OUTPUT_FIELDS)
                    csv_writer.writeheader()
                    
                    rows_in_current_file = 0
                
                # Add serial number
                template_row['SR. NO.'] = sr_no
                sr_no += 1
                
                # Write the template row
                csv_writer.writerow(template_row)
                rows_in_current_file += 1
                total_rows_written += 1
            
            wb.close()
            
            # Close the last file
            if output_file:
                output_file.close()
                self.log(f"  ✓ Created: {output_filename} ({rows_in_current_file} rows)")
            
            # Log summary
            self.log("\nFile Statistics:")
            self.log(f"  Total rows read: {rows_read}")
            self.log(f"  Unique records in file: {unique_in_file}")
            self.log(f"  Duplicates within file: {duplicates_skipped}")
            self.log(f"  Invalid phone numbers: {invalid_numbers}")
            self.log(f"  Rows written: {total_rows_written}")
            self.log(f"Completed at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            
            # Store file statistics
            self.file_stats.append({
                'filename': input_file.name,
                'rows_read': rows_read,
                'unique_in_file': unique_in_file,
                'duplicates': duplicates_skipped,
                'invalid': invalid_numbers,
                'written': total_rows_written
            })
            
        except Exception as e:
            self.log(f"ERROR processing {input_file.name}: {str(e)}")
            if output_file:
                output_file.close()
    
    def _generate_output_filename(self) -> str:
        """Generate output filename with date and counter"""
        today = datetime.now().strftime('%d%b%Y')
        filename = f"{self.global_file_counter:03d}-{today}-{self.MAX_ROWS_PER_FILE}.csv"
        return filename


def main():
    parser = argparse.ArgumentParser(
        description='Split large CSV/Excel files into 100k record chunks with unique phone numbers',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Use default directories (source/ and target/)
  python csv_splitter.py
  
  # Specify custom directories
  python csv_splitter.py --source ./data --target ./output
  
  # Process files from current directory, output to 'seller' folder
  python csv_splitter.py --source . --target seller

Output format: 001-07Dec2025-100000.csv (file# - date - max records)
Output columns: SR. NO., BUSINESS NAME, PHONES, OTHER PHONES, STREET ADDRESS, CITY, STATE, ZIPCODE, CATEGORIES

Features:
  - Deduplicates phone numbers across all files
  - Validates 10-digit US phone numbers
  - Handles multiple phone numbers per record
  - Supports both CSV and Excel (.xlsx) files
  - Creates detailed processing log
        """
    )
    
    parser.add_argument(
        '--source',
        default='source',
        help='Source directory containing CSV/Excel files (default: ./source)'
    )
    
    parser.add_argument(
        '--target',
        default='target',
        help='Target directory for output files (default: ./target)'
    )
    
    parser.add_argument(
        '--size',
        type=int,
        default=50,
        help='Ignored (kept for compatibility). Files split by 100k records.'
    )
    
    args = parser.parse_args()
    
    # Validate inputs
    source_path = Path(args.source)
    if not source_path.exists():
        print(f"Error: Source directory '{args.source}' does not exist")
        return
    
    if not source_path.is_dir():
        print(f"Error: Source path '{args.source}' is not a directory")
        return
    
    print("=" * 70)
    print("CSV/Excel Splitter - Unique Phone Number Filter")
    print("=" * 70)
    print(f"Source directory: {args.source}")
    print(f"Target directory: {args.target}")
    print("Max records per file: 100,000")
    print(f"Output format: 001-{datetime.now().strftime('%d%b%Y')}-100000.csv")
    print("=" * 70)
    
    # Create splitter and process files
    splitter = CSVSplitter(args.source, args.target, args.size)
    splitter.process_all_csv_files()


if __name__ == "__main__":
    main()
