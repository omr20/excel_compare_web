"""
Business logic for Excel and Word Table Comparison Application.

This module handles:
- Excel file reading
- Word table extraction
- DataFrame comparison (row-level and cell-level)
- Excel report generation
"""

import pandas as pd
import io
from typing import Tuple, List, Optional, Dict, Any


# =============================================================================
# Excel File Handling
# =============================================================================

def get_excel_sheets(file) -> List[str]:
    """
    Get list of sheet names from an Excel file.
    
    Args:
        file: Streamlit uploaded file object (Excel)
        
    Returns:
        List of sheet names
    """
    try:
        # Read Excel file to get sheet names
        excel_file = pd.ExcelFile(file)
        return excel_file.sheet_names
    except Exception as e:
        raise ValueError(f"Error reading Excel file: {str(e)}")


def read_excel_file(file, sheet_name: str) -> pd.DataFrame:
    """
    Read an Excel file and return a DataFrame for the specified sheet.
    
    Args:
        file: Streamlit uploaded file object (Excel)
        sheet_name: Name of the sheet to read
        
    Returns:
        DataFrame containing the sheet data
    """
    try:
        df = pd.read_excel(file, sheet_name=sheet_name)
        return df
    except Exception as e:
        raise ValueError(f"Error reading sheet '{sheet_name}': {str(e)}")


# =============================================================================
# Word File Handling
# =============================================================================

def read_word_tables(file) -> List[pd.DataFrame]:
    """
    Extract all tables from a Word document and convert to DataFrames.
    
    Uses the first row of each table as the header.
    
    Args:
        file: Streamlit uploaded file object (Word .docx)
        
    Returns:
        List of DataFrames, one for each table in the document
    """
    try:
        from docx import Document
        
        # Open the Word document
        doc = Document(file)
        
        tables = []
        
        # Extract each table from the document
        for table in doc.tables:
            # Convert table to list of lists
            data = []
            for row in table.rows:
                row_data = [cell.text.strip() for cell in row.cells]
                data.append(row_data)
            
            # Check if table has data
            if len(data) == 0:
                continue
            
            # Use first row as header
            headers = data[0]
            rows = data[1:] if len(data) > 1 else []
            
            # Create DataFrame with headers
            if len(rows) > 0:
                df = pd.DataFrame(rows, columns=headers)
            else:
                # Empty table with just headers
                df = pd.DataFrame(columns=headers)
            
            tables.append(df)
        
        return tables
        
    except Exception as e:
        raise ValueError(f"Error reading Word file: {str(e)}")


def get_word_table_count(file) -> int:
    """
    Get the number of tables in a Word document.
    
    Args:
        file: Streamlit uploaded file object (Word .docx)
        
    Returns:
        Number of tables in the document
    """
    try:
        from docx import Document
        doc = Document(file)
        return len(doc.tables)
    except Exception as e:
        raise ValueError(f"Error reading Word file: {str(e)}")


# =============================================================================
# Comparison Logic
# =============================================================================

def compare_dataframes(old_df: pd.DataFrame, new_df: pd.DataFrame, 
                       primary_key: str) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    Compare two DataFrames and detect added, deleted, and modified rows/cells.
    
    This function performs:
    - Row-level comparison using outer merge on the primary key
    - Cell-level comparison for rows that exist in both DataFrames
    
    Args:
        old_df: DataFrame containing old data
        new_df: DataFrame containing new data
        primary_key: Column name to use as primary key for comparison
        
    Returns:
        Tuple containing:
        - List of dictionaries with comparison results
        - Dictionary with summary statistics
    """
    results = []
    summary = {
        'total_old_rows': len(old_df),
        'total_new_rows': len(new_df),
        'added_rows': 0,
        'deleted_rows': 0,
        'modified_cells': 0
    }
    
    # Validate primary key exists in both DataFrames
    if primary_key not in old_df.columns:
        raise ValueError(f"Primary key '{primary_key}' not found in old file")
    if primary_key not in new_df.columns:
        raise ValueError(f"Primary key '{primary_key}' not found in new file")
    
    # Handle duplicate primary keys - keep first occurrence
    old_df = old_df.drop_duplicates(subset=[primary_key], keep='first')
    new_df = new_df.drop_duplicates(subset=[primary_key], keep='first')
    
    # Get all columns except primary key for comparison
    all_columns = list(old_df.columns)
    common_columns = [col for col in new_df.columns if col in all_columns]
    
    # Perform outer merge on primary key
    # indicator=True adds '_merge' column showing which dataframe the row came from
    merged_df = pd.merge(
        old_df, 
        new_df, 
        on=primary_key, 
        how='outer', 
        indicator=True,
        suffixes=('_old', '_new')
    )
    
    # Determine which columns to compare (common columns, excluding primary key)
    compare_columns = [col for col in common_columns if col != primary_key]
    
    # Process each row in the merged DataFrame
    for idx, row in merged_df.iterrows():
        merge_type = row['_merge']
        key_value = row[primary_key]
        
        if merge_type == "left_only":
            # Row exists only in old file - DELETED
            summary['deleted_rows'] += 1
            
            # Get old values
            old_values = {}
            for col in common_columns:
                old_values[col] = row.get(f"{col}_old", row.get(col, ""))
            
            # Create deleted entry
            result_row = {
                'Primary result row for Key': key_value,
                'Status': 'Deleted',
                'Column Name': '',
                'Old Value': str(old_values),
                'New Value': ''
            }
            results.append(result_row)
            
        elif merge_type == "right_only":
            # Row exists only in new file - ADDED
            summary['added_rows'] += 1
            
            # Get new values
            new_values = {}
            for col in common_columns:
                new_values[col] = row.get(f"{col}_new", row.get(col, ""))
            
            # Create result row for added entry
            result_row = {
                'Primary Key': key_value,
                'Status': 'Added',
                'Column Name': '',
                'Old Value': '',
                'New Value': str(new_values)
            }
            results.append(result_row)
            
        else:
            # Row exists in both files - Check for MODIFIED cells
            for col in compare_columns:
                old_val = row.get(f"{col}_old", row.get(col, ""))
                new_val = row.get(f"{col}_new", row.get(col, ""))
                
                # Compare values (handle NaN, None, etc.)
                old_str = "" if pd.isna(old_val) else str(old_val)
                new_str = "" if pd.isna(new_val) else str(new_val)
                
                if old_str != new_str:
                    # Cell is modified
                    summary['modified_cells'] += 1
                    
                    result_row = {
                        'Primary Key': key_value,
                        'Status': 'Modified',
                        'Column Name': col,
                        'Old Value': old_str,
                        'New Value': new_str
                    }
                    results.append(result_row)
    
    return results, summary


# =============================================================================
# Report Generation
# =============================================================================

def generate_excel_report(comparison_results: List[Dict[str, Any]], 
                          summary: Dict[str, int]) -> bytes:
    """
    Generate an Excel report from comparison results.
    
    Args:
        comparison_results: List of dictionaries containing comparison data
        summary: Dictionary with summary statistics
        
    Returns:
        Bytes representing the Excel file content
    """
    try:
        # Create DataFrame from results
        results_df = pd.DataFrame(comparison_results)
        
        # Ensure columns are in correct order
        column_order = ['Primary Key', 'Status', 'Column Name', 'Old Value', 'New Value']
        if len(results_df) > 0:
            results_df = results_df[column_order]
        
        # Create output Excel file in memory
        output = io.BytesIO()
        
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            # Write comparison results
            results_df.to_excel(writer, sheet_name='Comparison Results', index=False)
            
            # Create summary sheet
            summary_data = {
                'Metric': [
                    'Total Rows in Old File',
                    'Total Rows in New File',
                    'Added Rows',
                    'Deleted Rows',
                    'Modified Cells'
                ],
                'Count': [
                    summary['total_old_rows'],
                    summary['total_new_rows'],
                    summary['added_rows'],
                    summary['deleted_rows'],
                    summary['modified_cells']
                ]
            }
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        # Get the value
        output.seek(0)
        return output.getvalue()
        
    except Exception as e:
        raise ValueError(f"Error generating Excel report: {str(e)}")


# =============================================================================
# Utility Functions
# =============================================================================

def get_column_names(df: pd.DataFrame) -> List[str]:
    """
    Get list of column names from a DataFrame.
    
    Args:
        df: DataFrame to get columns from
        
    Returns:
        List of column names
    """
    return list(df.columns)


def is_excel_file(filename: str) -> bool:
    """
    Check if the file is an Excel file.
    
    Args:
        filename: Name of the file
        
    Returns:
        True if file is Excel, False otherwise
    """
    return filename.lower().endswith(('.xlsx', '.xls'))


def is_word_file(filename: str) -> bool:
    """
    Check if the file is a Word document.
    
    Args:
        filename: Name of the file
        
    Returns:
        True if file is Word, False otherwise
    """
    return filename.lower().endswith('.docx')


def get_file_type(filename: str) -> Optional[str]:
    """
    Get the file type from filename.
    
    Args:
        filename: Name of the file
        
    Returns:
        'excel', 'word', or None
    """
    if is_excel_file(filename):
        return 'excel'
    elif is_word_file(filename):
        return 'word'
    return None
