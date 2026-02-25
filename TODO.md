# Project Plan: Excel and Word Table Comparison Web Application

## Project Structure
```
excel_compare_app/
├── app.py          # Main Streamlit UI
├── utils.py        # Business logic (file handling, comparison, report generation)
└── requirements.txt
```

## Files to Create

### 1. requirements.txt
- streamlit
- pandas
- openpyxl
- python-docx

### 2. utils.py - Business Logic
Functions needed:
- `read_excel_file(file, sheet_name)` - Read Excel file and return DataFrame
- `get_excel_sheets(file)` - Get list of sheet names from Excel file
- `read_word_tables(file)` - Extract tables from Word document
- `compare_dataframes(old_df, new_df, primary_key)` - Core comparison logic
  - Perform key
  - outer merge using primary Detect Added, Deleted, Modified rows
  - Detect modified cells with old/new values
- `generate_excel_report(comparison_results)` - Generate downloadable Excel report
- `get_column_names(df)` - Get column names from DataFrame

### 3. app.py - Streamlit UI
- File upload section (Old File, New File)
- File type validation
- Excel: Sheet selection, Primary key selection
- Word: Table selection, Primary key selection
- Compare button with spinner
- Summary display (Total rows, Added, Deleted, Modified)
- Download button for report

## Comparison Algorithm (detailed)
1. Perform outer merge on primary key: `pd.merge(old_df, new_df, on=primary_key, how='outer', indicator=True)`
2. For each row:
   - If `_merge == "left_only"` → Deleted row (Old Value = row data, New Value = empty)
   - If `_merge == "right_only"` → Added row (Old Value = empty, New Value = row data)
   - If `_merge == "both"` → Compare each column:
     - If value differs → Modified (record column name, old value, new value)
3. Build result list with columns: Primary Key, Status, Column Name, Old Value, New Value

## Validation Rules
- Both files must be same type (.xlsx/.xls or .docx)
- File type must be supported
- Both files must be uploaded
- Primary key must be selected
- Primary key must exist in both files
- Handle empty files gracefully
- Use try/except for error handling

## Implementation Steps
1. Create requirements.txt
2. Create utils.py with all business logic
3. Create app.py with complete UI
4. Install dependencies
5. Test the application
