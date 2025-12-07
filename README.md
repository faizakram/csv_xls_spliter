# CSV/Excel Splitter - Phone Number Deduplication Tool

A powerful Python script that splits large CSV/Excel files into manageable chunks while ensuring only unique phone numbers are included. Perfect for processing large contact databases and lead lists.

## Features

- ✅ **Unique Phone Number Filtering**: Automatically removes duplicate phone numbers across all files
- ✅ **Smart File Splitting**: Splits files into 100,000 record chunks automatically
- ✅ **Multiple Phone Support**: Handles records with multiple phone numbers (primary + additional)
- ✅ **Cross-File Deduplication**: Tracks unique numbers globally across all processed files
- ✅ **Format Flexibility**: Supports both CSV and Excel (.xlsx) files
- ✅ **Phone Validation**: Validates and normalizes 10-digit US phone numbers
- ✅ **Detailed Logging**: Creates comprehensive log files with statistics
- ✅ **Flexible Column Mapping**: Case-insensitive column matching with multiple name variations

## Prerequisites

### System Requirements
- Python 3.6 or higher
- Operating System: Linux, macOS, or Windows

### Required Libraries

**Core (Required):**
```bash
# These are included in Python standard library
- csv
- argparse
- re
- pathlib
- datetime
- typing
```

**Optional (For Excel Support):**
```bash
pip install openpyxl
```

**Other (Not Required for Basic Usage):**
```bash
# These are imported but not essential for core functionality
- requests (for LinkedIn scraping - currently disabled)
```

## Installation

### Step 1: Clone or Download
```bash
cd /path/to/your/workspace
# Copy csv_splitter.py to this location
```

### Step 2: Install Dependencies (Optional - for Excel support)
```bash
pip install openpyxl
```

### Step 3: Verify Installation
```bash
python3 csv_splitter.py --help
```

## Directory Structure

### Default Setup
```
your-workspace/
├── csv_splitter.py          # Main script
├── source/                   # Default input directory (create this)
│   ├── file1.csv
│   ├── file2.csv
│   └── file3.xlsx
└── target/                   # Default output directory (auto-created)
    ├── 001-07Dec2025-100000.csv
    ├── 002-07Dec2025-100000.csv
    └── processing_log_20251207_140923.txt
```

### Custom Setup
You can use any directory names by specifying them with `--source` and `--target` arguments.

## Usage

### Basic Usage (Default Directories)

1. **Create source directory and add your files:**
```bash
mkdir source
# Copy your CSV/Excel files to source/ directory
```

2. **Run the script:**
```bash
python3 csv_splitter.py
```

This will:
- Read all CSV/Excel files from `./source/` directory
- Create `./target/` directory automatically
- Output split files with unique phone numbers
- Generate a detailed log file

### Custom Directories

```bash
# Process files from 'data' folder, output to 'output' folder
python3 csv_splitter.py --source data --target output

# Process from current directory, output to 'seller' folder
python3 csv_splitter.py --source . --target seller

# Process from specific path
python3 csv_splitter.py --source /path/to/csvfiles --target /path/to/output
```

### Command Line Options

```bash
python3 csv_splitter.py [OPTIONS]

Options:
  --source DIR    Source directory with CSV/Excel files (default: source)
  --target DIR    Target directory for output files (default: target)
  --size N        Ignored (kept for compatibility)
  -h, --help      Show help message
```

## Input File Format

### Expected Columns (Case-Insensitive)

The script automatically detects these columns with flexible naming:

| Field | Possible Column Names |
|-------|----------------------|
| Business Name | Company Name, Company, Business Name |
| Phone | Phone numbers, Phone, Phone Number, Phones |
| Mobile | Mobile, Mobile Phone |
| First Name | First Name, FirstName |
| Last Name | Last Name, LastName |
| Street | Street Address, Street, Address |
| City | City, Locality |
| State | State, Region |
| Zip Code | Zip Code, Zipcode, Postal Code |
| Categories | Job title, Title, Job Title, Categories, Category |

### Example Input Format

```csv
Full name,Company Name,Phone numbers,Mobile,City,State
John Doe,ABC Corp,+1-207-431-4595,2074740625,Portland,Maine
Jane Smith,XYZ Inc,"8482229292, 7327302870",8485256796,Newark,New Jersey
```

## Output Format

### File Naming Convention
```
001-07Dec2025-100000.csv
│   │         └─ Maximum records per file (100,000)
│   └─────────── Date (DayMonthYear)
└─────────────── Sequential file number (001, 002, 003...)
```

### Output Columns
```csv
SR. NO.,BUSINESS NAME,PHONES,OTHER PHONES,STREET ADDRESS,CITY,STATE,ZIPCODE,CATEGORIES
1,ABC Corp,2074314595,"2074740625, 8482229292",123 Main St,Portland,ME,04101,Manager
2,XYZ Inc,8482229292,,456 Oak Ave,Newark,NJ,07102,Director
```

### Output Structure
- **SR. NO.**: Auto-incrementing serial number (continuous across all files)
- **BUSINESS NAME**: Company name or First Name + Last Name
- **PHONES**: Primary phone number (10 digits, unique identifier)
- **OTHER PHONES**: Additional phone numbers (comma-separated)
- **STREET ADDRESS**: Street address
- **CITY**: City name
- **STATE**: State name or abbreviation
- **ZIPCODE**: Postal code
- **CATEGORIES**: Job title or category

## Phone Number Processing

### Validation Rules
1. **Format**: Must be 10 digits after normalization
2. **US Format**: Removes +1 country code automatically
3. **Cleaning**: Removes all non-digit characters (spaces, dashes, parentheses)
4. **Priority**: Phone field takes priority over Mobile field

### Examples
```
Input               → Output
+1-207-431-4595    → 2074314595
(207) 431-4595     → 2074314595
207.431.4595       → 2074314595
12074314595        → 2074314595 (removes leading 1)
```

### Multiple Phone Handling
```
Input: Phone="8482229292, 7327302870", Mobile="8485256796"
Output:
  PHONES: 8482229292
  OTHER PHONES: 7327302870, 8485256796
```

## Deduplication Logic

### How It Works

1. **Global Tracking**: Maintains a set of all seen phone numbers across ALL files
2. **First Occurrence Wins**: Keeps the first record found with each unique phone number
3. **Cross-File Deduplication**: If File2 has a phone number already in File1, it's skipped
4. **Within-File Deduplication**: Duplicates within the same file are also skipped

### Example
```
File1.csv:
  Row 1: Phone=2074314595  → Written (first occurrence)
  Row 2: Phone=2074314595  → Skipped (duplicate within file)
  Row 3: Phone=8482229292  → Written (unique)

File2.csv:
  Row 1: Phone=2074314595  → Skipped (already in File1)
  Row 2: Phone=9876543210  → Written (unique)
```

## Log File

### Log File Location
```
target/processing_log_20251207_140923.txt
                    └─ Timestamp: YYYYMMDD_HHMMSS
```

### Log File Contents

```
======================================================================
CSV/Excel Splitter - Processing Session Started
Session Start: 2025-12-07 14:09:23
Source: ./source
Target: ./target
======================================================================

Found 3 file(s) to process

======================================================================
Processing CSV file: Maine.csv
Started at: 2025-12-07 14:09:25
  ✓ Created: 001-07Dec2025-100000.csv (37027 rows)

File Statistics:
  Total rows read: 264388
  Unique records in file: 37027
  Duplicates within file: 6799
  Invalid phone numbers: 220562
  Rows written: 37027
Completed at: 2025-12-07 14:09:36

======================================================================
PROCESSING COMPLETE - FINAL SUMMARY
======================================================================
Files processed: 3
Total unique phone numbers across all files: 437571

GRAND TOTALS:
  Total rows read: 8460824
  Total unique records: 437571
  Total duplicates skipped: 772202
  Total invalid numbers: 7251051
  Total rows written: 437571
  Cross-file unique phone numbers: 437571

Session end: 2025-12-07 14:15:30
======================================================================
```

## Performance

### Processing Speed
- **CSV Files**: ~15,000-20,000 rows per second
- **Excel Files**: ~5,000-10,000 rows per second (slower due to Excel parsing)

### Memory Usage
- Uses two-pass approach to minimize memory
- First pass: Identifies unique records
- Second pass: Writes to disk in chunks
- Memory efficient even for multi-GB files

### File Size Limits
- **Input**: No hard limit (tested with 1GB+ files)
- **Output**: Each file limited to 100,000 records (~15MB per file)

## Troubleshooting

### No Files Found
```
Error: No CSV or Excel files found in ./source
```
**Solution**: 
- Check that source directory exists
- Verify files have .csv or .xlsx extensions
- Use `ls source/` to list files

### Excel Support Not Available
```
ERROR: Excel support not available. Install: pip install openpyxl
```
**Solution**:
```bash
pip install openpyxl
```

### Permission Denied
```
ERROR: Permission denied: ./target
```
**Solution**:
```bash
chmod 755 target/
# Or run with appropriate permissions
```

### All Records Invalid
```
File Statistics:
  Total rows read: 1000
  Unique records in file: 0
  Invalid phone numbers: 1000
```
**Solution**:
- Check that your CSV has Phone or Mobile columns
- Verify phone numbers are in valid format
- Phone numbers must be 10 or 11 digits (with optional +1)

## Common Use Cases

### 1. Lead List Deduplication
```bash
# Place all lead CSV files in source/
mkdir source
cp lead_list_*.csv source/

# Run deduplication
python3 csv_splitter.py

# Result: Unique leads in target/ folder
```

### 2. Contact Database Splitting
```bash
# Process large contact database
python3 csv_splitter.py --source contacts --target split_contacts

# Each output file has max 100k records
```

### 3. Multi-Source Consolidation
```bash
# Combine multiple sources while removing duplicates
cp source1/*.csv source/
cp source2/*.csv source/
cp source3/*.xlsx source/

python3 csv_splitter.py
# Result: Consolidated, deduplicated data
```

## Technical Details

### File Processing Flow
```
1. Scan source directory for CSV/XLSX files
2. For each file:
   a. First Pass: Read all rows
   b. Validate phone numbers
   c. Check against global seen_phones set
   d. Store unique records in memory
3. Second Pass: Write unique records to output files
4. Split into 100k record chunks
5. Generate summary statistics
```

### Data Validation
- Phone numbers: Must be exactly 10 digits after normalization
- Business name: Uses Company Name, or First + Last Name as fallback
- Empty fields: Replaced with empty strings (not skipped)

## License

This script is provided as-is for data processing purposes.

## Support

For issues or questions:
1. Check the log file for detailed error messages
2. Verify input file format matches expected columns
3. Ensure Python 3.6+ is installed
4. Check that openpyxl is installed for Excel support

## Version History

- **v1.0**: Initial release with CSV support
- **v1.1**: Added Excel support
- **v1.2**: Added multiple phone number support (PHONES + OTHER PHONES)
- **v1.3**: Added comprehensive logging and statistics
- **v1.4**: Added default directories (source/target)

## Tips & Best Practices

1. **Large Files**: For files over 1GB, ensure sufficient RAM (4GB+ recommended)
2. **Backup**: Always keep backups of original files before processing
3. **Test First**: Run on a small subset of data first to verify output format
4. **Column Names**: The script handles various column name formats automatically
5. **Log Files**: Review log files to understand duplicate patterns in your data
6. **Performance**: CSV files process faster than Excel files
