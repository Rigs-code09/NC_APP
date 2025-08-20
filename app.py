import streamlit as st
import pandas as pd
import re
import io
from typing import Dict, List, Optional, Tuple
import openpyxl

# Page configuration
st.set_page_config(
    page_title="Excel Key-Value Pair Ingestion",
    page_icon="📊",
    layout="centered",
    initial_sidebar_state="collapsed"
)

def main():
    """Main application function"""
    st.title("📊 Excel Key-Value Ingestion")
    st.markdown("Upload Excel → Paste data → Process rows")
    
    # Initialize session state
    if 'df' not in st.session_state:
        st.session_state.df = None
    if 'original_df' not in st.session_state:
        st.session_state.original_df = None
    if 'pending_rows' not in st.session_state:
        st.session_state.pending_rows = []
    if 'row_counter' not in st.session_state:
        st.session_state.row_counter = 1
    if 'clear_text_flag' not in st.session_state:
        st.session_state.clear_text_flag = False
    if 'bulk_rows' not in st.session_state:
        st.session_state.bulk_rows = []
    
    # Main interface
    st.header("1. Upload Excel File")
    upload_excel_section()
    
    st.header("2. Enter Key-Value Pairs")
    current_kv_text = keyvalue_input_section()
    
    st.header("3. Extract & Process")
    extraction_section(current_kv_text)
    
    # Show download section if data has been modified
    if (st.session_state.df is not None and 
        st.session_state.original_df is not None and 
        len(st.session_state.df) > len(st.session_state.original_df)):
        download_section()

def upload_excel_section():
    """Handle Excel file upload and validation"""
    uploaded_file = st.file_uploader(
        "Choose an Excel file",
        type=['xlsx', 'xls'],
        help="Upload a .xlsx or .xls file"
    )
    
    if uploaded_file is not None:
        try:
            # First, inspect the Excel file structure
            with st.spinner("Inspecting Excel file..."):
                excel_file = pd.ExcelFile(uploaded_file, engine='openpyxl')
                sheet_names = excel_file.sheet_names
                
                st.subheader("📋 Excel File Inspector")
                
                # Sheet selection
                if len(sheet_names) > 1:
                    st.warning(f"⚠️ Multiple sheets found: {sheet_names}")
                    selected_sheet = st.selectbox(
                        "Select sheet to read:",
                        sheet_names,
                        key="sheet_selector"
                    )
                else:
                    selected_sheet = sheet_names[0]
                    st.success(f"✅ Reading from sheet: '{selected_sheet}'")
                
                # Header row selection
                header_row = st.number_input(
                    "Header row (0-based index):",
                    min_value=0,
                    max_value=20,
                    value=0,
                    help="Row number where column headers are located (0 = first row)"
                )
                
                # Preview first few rows
                preview_df = pd.read_excel(
                    uploaded_file, 
                    sheet_name=selected_sheet,
                    engine='openpyxl',
                    nrows=5,
                    header=None  # Read without headers first
                )
                
                st.subheader("📄 Raw File Preview")
                st.write("**First 5 rows (no headers applied):**")
                st.dataframe(preview_df, use_container_width=True)
                
                # Read with proper settings
                if st.button("✅ Load Data with These Settings", type="primary"):
                    with st.spinner("Loading Excel data..."):
                        df = pd.read_excel(
                            uploaded_file,
                            sheet_name=selected_sheet,
                            header=header_row,
                            engine='openpyxl'
                        )
                        
                        # Clean column names
                        original_columns = df.columns.tolist()
                        df.columns = df.columns.str.strip()
                        
                        # Show if column names were modified
                        cleaned_columns = df.columns.tolist()
                        if original_columns != cleaned_columns:
                            st.info("ℹ️ Column names were cleaned (removed extra spaces)")
                        
                        # Validate columns
                        col_count = len(df.columns)
                        st.success(f"✅ Excel loaded successfully with {col_count} columns")
                        
                        # Store in session state
                        st.session_state.df = df.copy()
                        st.session_state.original_df = df.copy()
                        
                        # Display preview
                        st.subheader("✅ Successfully Loaded Data")
                        st.write(f"**Shape:** {df.shape}")
                        st.dataframe(df.head(), use_container_width=True)
                        
        except Exception as e:
            st.error(f"❌ Error reading Excel file: {str(e)}")
            st.error("Please check your file format and try again.")

def keyvalue_input_section():
    """Handle key-value pairs text input"""
    # Check if we need to clear the text area
    if st.session_state.get('clear_text_flag', False):
        st.session_state.clear_text_flag = False
        text_key = f"kv_text_{st.session_state.row_counter}"
    else:
        text_key = "kv_text"
    
    placeholder_text = """Paste multiple rows separated by blank lines:

WO Number: RITM0319698
NC Number: 617
NC type: Vulnerability NC
NC Asset Type: WKS (Q3- AKSO)
NC Owner/s: DWP Team
Vulnerability Severity: High
Affected applications - chrome, edge_chromium, support_assistant, vlc_media_player

WO Number: RITM0319703
NC Number: 618
NC type: Vulnerability NC
NC Asset Type: WKS (Q3- AKSO)
NC Owner/s: DAG Team
Vulnerability Severity: High
Affected applications - after_effects, bridge, illustrator, indesign, media_encounter, notepad++, photoshop, premiere_pro"""
    
    help_text = "Separate each row with a blank line. Paste all your data at once."
    
    current_text = st.text_area(
        "Paste multiple rows of key-value pairs (separated by blank lines)",
        height=300,
        key=text_key,
        placeholder=placeholder_text,
        help=help_text
    )
    
    return current_text

def normalize_key(key: str) -> str:
    """Normalize a key by lowercasing and removing spaces/underscores"""
    return re.sub(r'[_\s]+', '', key.lower().strip())

def extract_key_value_pairs(text: str) -> Dict[str, str]:
    """Extract key-value pairs from text using multiple regex patterns"""
    patterns = [
        r'(\w+(?:\s+\w+)*)\s*:\s*([^\n]+)',       # key: value (capture full line including commas)
        r'(\w+(?:\s+\w+)*)\s*=\s*([^\n]+)',       # key = value (capture full line including commas)
        r'(\w+(?:\s+\w+)*)\s*-\s*([^\n]+)',       # key - value (capture full line including commas)
        r'(\w+(?:\s+\w+)*)\s+is\s+([^\n]+)',      # key is value (capture full line including commas)
        r'(\w+(?:\s+\w+)*)\s*\|\s*([^\n]+)',      # key | value (capture full line including commas)
    ]
    
    extracted = {}
    
    try:
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            for key, value in matches:
                key = key.strip()
                value = value.strip()
                if key and value:
                    normalized_key = normalize_key(key)
                    if normalized_key not in extracted:
                        extracted[normalized_key] = value
    except Exception as e:
        st.error(f"Error extracting key-value pairs: {str(e)}")
        return {}
    
    return extracted

def extract_multiple_rows(text: str) -> List[Dict[str, str]]:
    """Extract multiple rows of key-value pairs separated by blank lines"""
    if not text.strip():
        return []
    
    # Split by blank lines (double newlines or more)
    row_texts = re.split(r'\n\s*\n', text.strip())
    
    extracted_rows = []
    for i, row_text in enumerate(row_texts):
        row_text = row_text.strip()
        if row_text:  # Skip empty sections
            extracted_pairs = extract_key_value_pairs(row_text)
            if extracted_pairs:  # Only add if we found some data
                extracted_rows.append({
                    'row_number': i + 1,
                    'source_text': row_text,
                    'extracted_pairs': extracted_pairs
                })
    
    return extracted_rows

def map_to_columns(extracted_pairs: Dict[str, str], column_names: List[str]) -> Dict[str, str]:
    """Map extracted key-value pairs to DataFrame columns maintaining exact column order"""
    # Initialize ordered dictionary with all columns in the exact same order as original
    mapped_row = {}
    for col in column_names:
        mapped_row[col] = ""  # Initialize all columns with empty values first
    
    # Create normalized mapping for matching
    normalized_columns = {normalize_key(col): col for col in column_names}
    
    # Map extracted values to correct columns
    for extracted_key, value in extracted_pairs.items():
        matched_column = None
        
        # Try exact match first
        if extracted_key in normalized_columns:
            matched_column = normalized_columns[extracted_key]
        else:
            # Try substring match
            for norm_col, orig_col in normalized_columns.items():
                if extracted_key in norm_col or norm_col in extracted_key:
                    matched_column = orig_col
                    break
        
        # Place value in the correct column
        if matched_column:
            mapped_row[matched_column] = value
    
    return mapped_row

def extraction_section(kv_text):
    """Handle extraction and mapping preview"""
    if st.session_state.df is None:
        st.info("Please upload an Excel file first.")
        return
    
    if not kv_text.strip():
        st.info("Please enter some key-value pairs above.")
        return
    
    col1, col2 = st.columns(2)
    
    with col1:
        if st.button("🔍 Preview All Rows", type="primary"):
            with st.spinner("Extracting multiple rows..."):
                extracted_rows = extract_multiple_rows(kv_text)
                
                if extracted_rows:
                    st.success(f"✅ Found {len(extracted_rows)} rows of data")
                    
                    # Store for potential update
                    st.session_state.bulk_rows = extracted_rows
                    
                    # Show streamlined preview
                    show_bulk_preview(extracted_rows)
                    
                else:
                    st.warning("⚠️ No data rows found. Make sure rows are separated by blank lines.")
    
    with col2:
        if st.button("🚀 Process All Rows", type="secondary"):
            if 'bulk_rows' not in st.session_state:
                st.error("Please preview rows first.")
                return
                
            process_bulk_rows()

def show_bulk_preview(extracted_rows):
    """Show preview of all extracted rows"""
    if not extracted_rows:
        return
    
    original_columns = st.session_state.df.columns.tolist()
    
    # Convert all rows to mapped format
    preview_data = []
    for row_data in extracted_rows:
        mapped_row = map_to_columns(row_data['extracted_pairs'], original_columns)
        preview_data.append(mapped_row)
    
    # Create preview DataFrame
    preview_df = pd.DataFrame(preview_data, columns=original_columns)
    preview_df.insert(0, 'Row #', range(1, len(preview_df) + 1))
    
    st.subheader(f"📋 Preview ({len(extracted_rows)} rows)")
    st.dataframe(preview_df, use_container_width=True)

def process_bulk_rows():
    """Process all bulk rows and add to DataFrame"""
    if 'bulk_rows' not in st.session_state or not st.session_state.bulk_rows:
        st.error("No bulk rows to process")
        return
    
    if st.session_state.df is None:
        st.error("Please upload an Excel file first")
        return
    
    extracted_rows = st.session_state.bulk_rows
    
    with st.spinner(f"Processing {len(extracted_rows)} rows..."):
        original_columns = st.session_state.df.columns.tolist()
        
        # Convert all rows to proper format
        rows_to_add = []
        for row_data in extracted_rows:
            mapped_row = map_to_columns(row_data['extracted_pairs'], original_columns)
            
            # Ensure exact column order
            ordered_row = {}
            for col in original_columns:
                ordered_row[col] = mapped_row.get(col, "")
            rows_to_add.append(ordered_row)
        
        # Create new DataFrame with exact column order
        new_rows_df = pd.DataFrame(rows_to_add, columns=original_columns)
        
        # Append to main DataFrame
        st.session_state.df = pd.concat([st.session_state.df, new_rows_df], ignore_index=True)
        
        # Clear bulk rows
        st.session_state.bulk_rows = []
        
        st.success(f"✅ Added {len(extracted_rows)} rows to Excel!")
        
        # Show updated data preview
        st.subheader("📊 Updated Data")
        st.dataframe(st.session_state.df.tail(10), use_container_width=True)
        
        # Clear text area for next batch
        st.session_state.clear_text_flag = True
        
        st.rerun()

def download_section():
    """Handle Excel file download"""
    if st.session_state.df is None:
        return
    
    st.header("4. Download")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.write(f"Current rows: {len(st.session_state.df)}")
        st.write(f"Original rows: {len(st.session_state.original_df)}")
        st.write(f"Added rows: {len(st.session_state.df) - len(st.session_state.original_df)}")
    
    with col2:
        # Create download button
        excel_buffer = create_excel_download()
        
        st.download_button(
            label="📥 Download Updated Excel",
            data=excel_buffer,
            file_name="updated_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
        
        if st.button("🔄 Reset to Original"):
            st.session_state.df = st.session_state.original_df.copy()
            if 'bulk_rows' in st.session_state:
                st.session_state.bulk_rows = []
            st.rerun()

def create_excel_download() -> bytes:
    """Create Excel file buffer for download"""
    try:
        output = io.BytesIO()
        
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            st.session_state.df.to_excel(
                writer, 
                sheet_name='Updated_Data', 
                index=False
            )
        
        return output.getvalue()
    except Exception as e:
        st.error(f"Error creating Excel file: {str(e)}")
        return b""

if __name__ == "__main__":
    main() 