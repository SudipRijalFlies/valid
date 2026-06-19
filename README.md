# Excel/CSV Validation Tool

A rule-based data validation system built in Python to automatically check and report inconsistencies in large Excel and CSV datasets.

## Overview
This tool validates structured product/data sheets against a predefined schema and business rules.  
It detects formatting issues, missing values, structural inconsistencies, and rule violations across multiple Excel sheets or CSV files.
The system is designed to reduce manual data checking effort and ensure data consistency in large-scale datasets.

## Features
- Schema validation for Excel/CSV files
- Strict column order and structure checking
- Spec-group completeness validation (multi-column blocks)
- Data rule enforcement (allowed values, constants, required fields)
- Cross-column consistency checks
- Detection of:
  - Empty or missing required values
  - Forbidden characters and Excel errors
  - Duplicate records
  - Invalid formatting rules
- Automatic validation report generation in Excel format

## Tech Stack
- Python
- pandas
- openpyxl
- regex
- datetime
- glob / os

## How It Works
1. Scans a folder for Excel/CSV files
2. Identifies valid sheets based on required headers
3. Loads datasets into pandas DataFrames
4. Runs multiple validation layers:
   - File-level schema validation
   - Column-level rule validation
   - Cross-column relationship checks
5. Generates a detailed Excel report with:
   - Error type
   - Cell location
   - Affected value
   - Description of issue

## Validation Rules Include
- Strict column ordering
- Required field enforcement
- Allowed value constraints
- Constant column consistency
- Spec-group structural validation
- Unit consistency rules
- English-only field validation
- Duplicate detection
- Cross-field dependency rules (e.g., params vs part_number rules)

## Output
The tool generates a timestamped report:


Columns include:
- SN
- File Name
- Sheet Name
- Cell Location
- Value
- Error Description

## Project Motivation
This project was built to automate repetitive manual validation tasks in large Excel-based workflows.  
It improves accuracy, reduces human error, and speeds up data quality checks for structured datasets.

## Author
Sudip Rijal  
Kathmandu, Nepal  
GitHub: https://github.com/SudipRijalFlies


## License
This project is for academic and portfolio use.
