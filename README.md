# Routing Data Processor - Streamlit App

A production-ready Streamlit application for processing routing data from Excel files with multiple rotation sheets (Rot1-Rot5).

## Features

- 📊 Process all rotation sheets (Rot1, Rot2, Rot3, Rot4, Rot5) automatically
- 🔄 Transform wide-format routing data to normalized format
- 📥 Download individual sheet results or combined results
- 🎨 Formatted Excel output with tables and styling
- ✅ Real-time processing status and error handling
- 📈 Summary statistics and data preview

## Installation

1. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Documentation

- **Quick Start:** See [Usage](#usage) section below
- **Detailed Instructions:** See [SOP_USAGE.md](SOP_USAGE.md) for comprehensive Standard Operating Procedure
- **Troubleshooting:** See the troubleshooting section in SOP_USAGE.md

## Usage

1. Start the Streamlit app:
```bash
streamlit run app.py
```

2. The app will open in your browser (usually at `http://localhost:8501`)

3. In the sidebar:
   - Upload your routing data file (Excel file containing Rot1-Rot5 sheets)
   - Optionally check "Require All Sheets" if you want strict validation

4. Click "🚀 Process All Sheets" to process all available sheets

5. View results in tabs and download:
   - Individual sheet results
   - Combined results (all sheets in one Excel file)
   - Formatted output with Excel tables and styling

## File Requirements

### Routing Data File
- Must contain sheets named: Rot1, Rot2, Rot3, Rot4, Rot5
- Data should start from row 2 (row 1 is header)
- Required columns include: Parts Code, Dept.1-10, Op. Code1-10, M/C1-10, WIP.1-10, etc.

## Output Format

The transformed data includes:
- Part Code
- Alternate
- WIP
- Locator
- Operation Sequence
- Operation Code
- batch_size
- Effective Date
- Resource Sequence
- Resource Code
- Inverse
- Assigned Units

## Notes

- The app processes all available sheets (Rot1-Rot5) automatically
- Missing sheets will show warnings but won't stop processing (unless "Require All Sheets" is checked)
- Results are displayed in separate tabs for each sheet
- Combined download includes all processed sheets in a single Excel file
- WIP and Locator values are derived directly from the routing data file (WIP columns)
- Locator is automatically constructed as `{WIP}.Ground..` when WIP is present

## Additional Resources

For detailed step-by-step instructions, troubleshooting guides, and best practices, please refer to:
- **[SOP_USAGE.md](SOP_USAGE.md)** - Comprehensive Standard Operating Procedure document

