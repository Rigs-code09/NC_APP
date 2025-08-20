# Excel Key-Value Pair Ingestion App

A Streamlit web application that allows you to upload Excel files and append new rows by extracting key-value pairs from unstructured text.

## Features

- 📁 **Excel File Upload**: Support for .xlsx and .xls files
- ✍️ **Multiple Key-Value Formats**: Supports various text formats (`:`, `=`, `-`, `is`, `|`)
- 🔄 **Smart Column Mapping**: Automatically maps extracted values to Excel columns
- 📊 **Data Preview**: Preview extracted data before adding to Excel
- ⬇️ **File Download**: Download updated Excel files
- 🔄 **Reset Functionality**: Reset to original data anytime

## Installation

### Prerequisites
- Python 3.7 or higher
- pip (Python package installer)

### Setup

1. **Clone or download this project**
   ```bash
   git clone <repository-url>
   cd excel-key-value-app
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**
   ```bash
   streamlit run app.py
   ```

4. **Open your browser**
   - The app will automatically open at `http://localhost:8501`
   - If not, navigate to the URL shown in your terminal

## Usage

### Step 1: Upload Excel File
- Click "Choose an Excel file" and upload a .xlsx or .xls file
- The app expects 13 columns but will work with any number
- Preview your data to ensure it loaded correctly

### Step 2: Enter Key-Value Pairs
Paste text containing key-value pairs in any of these formats:

```
Name: John Doe
Email = john@company.com
Phone - 555-0123
City is New York
Department|Engineering
Salary: 75000
```

### Step 3: Extract & Map
- Click "🔍 Preview Extraction" to see extracted pairs
- Review the column mapping to ensure accuracy
- Click "➕ Extract & Update" to add the new row

### Step 4: Download Updated File
- View the updated data preview
- Click "📥 Download Updated Excel" to get your file
- Use "🔄 Reset to Original" to start over

## Supported Key-Value Formats

| Format | Example |
|--------|---------|
| Colon | `Name: John Doe` |
| Equals | `Email = john@example.com` |
| Dash | `Phone - 555-0123` |
| Is | `City is New York` |
| Pipe | `Department\|Engineering` |

## Column Mapping Logic

The app uses intelligent matching to map extracted keys to Excel columns:

1. **Exact Match**: Direct match after normalization (lowercase, no spaces/underscores)
2. **Substring Match**: Partial matching (e.g., "phone" matches "Phone Number")
3. **Empty Values**: Unmapped columns are left empty

## Testing

A sample Excel file (`sample.xlsx`) is included with 13 columns:
- Name, Email, Phone, City, State
- Department, Position, Salary, Start Date
- Manager, Office, Employee ID, Status

## File Structure

```
excel-key-value-app/
├── app.py              # Main Streamlit application
├── requirements.txt    # Python dependencies
├── create_sample.py   # Script to create sample Excel file
├── sample.xlsx        # Sample Excel file for testing
├── .cursorrules       # Development guidelines
└── README.md          # This file
```

## Error Handling

The app includes comprehensive error handling for:
- Invalid Excel file formats
- File reading errors
- No key-value pairs found
- Column mapping issues
- Excel file creation errors

## Technical Details

- **Frontend**: Streamlit
- **Data Processing**: pandas
- **Excel Engine**: openpyxl
- **Text Processing**: Regular expressions (regex)

## Dependencies

- `streamlit` - Web app framework
- `pandas` - Data manipulation
- `openpyxl` - Excel file handling

## Contributing

1. Follow PEP8 coding standards
2. Add type hints to functions
3. Include docstrings for new functions
4. Test with various Excel formats and text inputs

## License

This project is open source and available under the MIT License.

## Support

For issues or questions:
1. Check the error messages in the app
2. Verify your Excel file format
3. Test with the provided sample file
4. Check that your text follows supported key-value formats 