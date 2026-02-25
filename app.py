"""
Excel and Word Table Comparison Web Application

A Streamlit web application that allows users to upload two files (Excel or Word),
compare tables inside them, and generate a downloadable Excel report showing
all differences (added, deleted, and modified rows and cells).
"""

import streamlit as st
import pandas as pd
from io import BytesIO
from utils import (
    get_excel_sheets,
    read_excel_file,
    read_word_tables,
    get_word_table_count,
    compare_dataframes,
    generate_excel_report,
    get_column_names,
    get_file_type
)


# =============================================================================
# Page Configuration
# =============================================================================

st.set_page_config(
    page_title="Excel & Word Table Comparator",
    page_icon="📊",
    layout="wide"
)


# =============================================================================
# Helper Functions
# =============================================================================

def validate_files(old_file, new_file) -> tuple[bool, str]:
    """
    Validate that both files are uploaded and are of the same type.
    
    Args:
        old_file: Uploaded old file
        new_file: Uploaded new file
        
    Returns:
        Tuple of (is_valid, error_message)
    """
    # Check if both files are uploaded
    if old_file is None:
        return False, "Please upload the old file"
    if new_file is None:
        return False, "Please upload the new file"
    
    # Get file types
    old_type = get_file_type(old_file.name)
    new_type = get_file_type(new_file.name)
    
    # Check if file types are supported
    if old_type is None:
        return False, f"File '{old_file.name}' is not a supported format. Please upload .xlsx, .xls, or .docx"
    if new_type is None:
        return False, f"File '{new_file.name}' is not a supported format. Please upload .xlsx, .xls, or .docx"
    
    # Check if both files are the same type
    if old_type != new_type:
        return False, "Both files must be of the same type (both Excel or both Word)"
    
    return True, ""


def get_dataframe_info(df: pd.DataFrame) -> dict:
    """
    Get basic information about a DataFrame.
    
    Args:
        df: DataFrame to analyze
        
    Returns:
        Dictionary with row and column counts
    """
    return {
        'rows': len(df),
        'columns': len(df.columns),
        'column_names': list(df.columns)
    }


# =============================================================================
# Main Application
# =============================================================================

def main():
    """Main function to run the Streamlit application."""
    
    # Title
    st.title("📊 Excel & Word Table Comparator")
    st.markdown("---")
    
    # ==========================================================================
    # File Upload Section
    # ==========================================================================
    
    st.subheader("1. Upload Files")
    
    col1, col2 = st.columns(2)
    
    with col1:
        old_file = st.file_uploader(
            "Old File (Reference)",
            type=['xlsx', 'xls', 'docx'],
            help="Upload the original/reference file"
        )
        
    with col2:
        new_file = st.file_uploader(
            "New File (Comparison)",
            type=['xlsx', 'xls', 'docx'],
            help="Upload the new file to compare against"
        )
    
    # ==========================================================================
    # File Validation
    # ==========================================================================
    
    is_valid, error_message = validate_files(old_file, new_file)
    
    if not is_valid:
        st.error(error_message)
        return
    
    if old_file is not None and new_file is not None:
        st.success(f"Files uploaded: {old_file.name} and {new_file.name}")
        
        # Get file types
        file_type = get_file_type(old_file.name)
        
        # ==========================================================================
        # Excel File Handling
        # ==========================================================================
        
        if file_type == 'excel':
            st.markdown("---")
            st.subheader("2. Configure Excel Comparison")
            
            # Get sheet names for both files
            try:
                old_sheets = get_excel_sheets(old_file)
                new_sheets = get_excel_sheets(new_file)
            except Exception as e:
                st.error(f"Error reading Excel files: {str(e)}")
                return
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**Old File Sheet**")
                old_sheet = st.selectbox(
                    "Select sheet from old file",
                    options=old_sheets,
                    key="old_sheet"
                )
                
            with col2:
                st.markdown("**New File Sheet**")
                new_sheet = st.selectbox(
                    "Select sheet from new file",
                    options=new_sheets,
                    key="new_sheet"
                )
            
            # Read the selected sheets
            try:
                old_df = read_excel_file(old_file, old_sheet)
                new_df = read_excel_file(new_file, new_sheet)
            except Exception as e:
                st.error(f"Error reading Excel sheets: {str(e)}")
                return
            
            # Display DataFrame info
            col1, col2 = st.columns(2)
            with col1:
                st.info(f"Old file: {len(old_df)} rows, {len(old_df.columns)} columns")
            with col2:
                st.info(f"New file: {len(new_df)} rows, {len(new_df.columns)} columns")
        
        # ==========================================================================
        # Word File Handling
        # ==========================================================================
        
        elif file_type == 'word':
            st.markdown("---")
            st.subheader("2. Configure Word Table Comparison")
            
            # Get table counts
            try:
                old_table_count = get_word_table_count(old_file)
                new_table_count = get_word_table_count(new_file)
            except Exception as e:
                st.error(f"Error reading Word files: {str(e)}")
                return
            
            if old_table_count == 0:
                st.error("No tables found in the old Word file")
                return
            if new_table_count == 0:
                st.error("No tables found in the new Word file")
                return
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**Old File Table**")
                old_table_idx = st.selectbox(
                    f"Select table from old file",
                    options=range(old_table_count),
                    format_func=lambda x: f"Table {x + 1}",
                    key="old_table"
                )
                
            with col2:
                st.markdown("**New File Table**")
                new_table_idx = st.selectbox(
                    f"Select table from new file",
                    options=range(new_table_count),
                    format_func=lambda x: f"Table {x + 1}",
                    key="new_table"
                )
            
            # Extract tables
            try:
                old_tables = read_word_tables(old_file)
                new_tables = read_word_tables(new_file)
                
                old_df = old_tables[old_table_idx]
                new_df = new_tables[new_table_idx]
            except Exception as e:
                st.error(f"Error extracting Word tables: {str(e)}")
                return
            
            # Display DataFrame info
            col1, col2 = st.columns(2)
            with col1:
                st.info(f"Old file: {len(old_df)} rows, {len(old_df.columns)} columns")
            with col2:
                st.info(f"New file: {len(new_df)} rows, {len(new_df.columns)} columns")
        
        # ==========================================================================
        # Primary Key Selection
        # ==========================================================================
        
        st.markdown("---")
        st.subheader("3. Select Primary Key")
        
        # Get common columns for primary key selection
        old_columns = get_column_names(old_df)
        new_columns = get_column_names(new_df)
        common_columns = [col for col in old_columns if col in new_columns]
        
        if len(common_columns) == 0:
            st.error("No common columns found between the two files")
            return
        
        primary_key = st.selectbox(
            "Select primary key column for comparison",
            options=common_columns,
            help="This column will be used to match rows between the two files"
        )
        
        if primary_key is None:
            st.warning("Please select a primary key column")
        
        # Show sample data
        with st.expander("View Sample Data"):
            col1, col2 = st.columns(2)
            with col1:
                st.markdown("**Old File Sample**")
                st.dataframe(old_df.head(3), use_container_width=True)
            with col2:
                st.markdown("**New File Sample**")
                st.dataframe(new_df.head(3), use_container_width=True)
        
        # ==========================================================================
        # Compare Button
        # ==========================================================================
        
        st.markdown("---")
        
        if st.button("🔍 Compare Files", type="primary", use_container_width=True):
            
            # Validate primary key
            if primary_key not in old_df.columns:
                st.error(f"Primary key '{primary_key}' not found in old file columns")
                return
            if primary_key not in new_df.columns:
                st.error(f"Primary key '{primary_key}' not found in new file columns")
                return
            
            # Perform comparison with spinner
            with st.spinner("Comparing files... Please wait."):
                try:
                    # Perform the comparison
                    comparison_results, summary = compare_dataframes(
                        old_df, 
                        new_df, 
                        primary_key
                    )
                    
                    # Display success message
                    st.success("Comparison completed successfully!")
                    
                    # ==========================================================================
                    # Summary Display
                    # ==========================================================================
                    
                    st.markdown("### 📈 Comparison Summary")
                    
                    summary_col1, summary_col2, summary_col3, summary_col4, summary_col5 = st.columns(5)
                    
                    with summary_col1:
                        st.metric("Old File Rows", summary['total_old_rows'])
                    with summary_col2:
                        st.metric("New File Rows", summary['total_new_rows'])
                    with summary_col3:
                        st.metric("Added Rows", summary['added_rows'], delta_color="normal")
                    with summary_col4:
                        st.metric("Deleted Rows", summary['deleted_rows'], delta_color="inverse")
                    with summary_col5:
                        st.metric("Modified Cells", summary['modified_cells'], delta_color="inverse")
                    
                    # ==========================================================================
                    # Results Preview
                    # ==========================================================================
                    
                    if len(comparison_results) > 0:
                        results_df = pd.DataFrame(comparison_results)
                        
                        with st.expander("View Comparison Results Preview"):
                            st.dataframe(results_df, use_container_width=True)
                        
                        # ==========================================================================
                        # Download Report
                        # ==========================================================================
                        
                        st.markdown("---")
                        st.subheader("4. Download Report")
                        
                        try:
                            excel_report = generate_excel_report(comparison_results, summary)
                            
                            st.download_button(
                                label="📥 Download Excel Report",
                                data=excel_report,
                                file_name="comparison_report.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                type="primary",
                                use_container_width=True
                            )
                            
                        except Exception as e:
                            st.error(f"Error generating report: {str(e)}")
                    else:
                        st.info("No differences found between the files!")
                        
                except ValueError as e:
                    st.error(f"Comparison error: {str(e)}")
                except Exception as e:
                    st.error(f"Unexpected error during comparison: {str(e)}")


# =============================================================================
# Run the Application
# =============================================================================

if __name__ == "__main__":
    main()
