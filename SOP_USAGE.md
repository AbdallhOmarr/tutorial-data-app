# Standard Operating Procedure (SOP)
## Routing Data Processor - Streamlit Application

**Document Version:** 1.0  
**Last Updated:** 2025  
**Purpose:** This document provides step-by-step instructions for using the Routing Data Processor application.

---

## Table of Contents

1. [Prerequisites](#prerequisites)
2. [Application Setup](#application-setup)
3. [Preparing Your Files](#preparing-your-files)
4. [Using the Application](#using-the-application)
5. [Processing Data](#processing-data)
6. [Downloading Results](#downloading-results)
7. [Troubleshooting](#troubleshooting)
8. [Best Practices](#best-practices)

---

## 1. Prerequisites

### Required Software
- Python 3.8 or higher
- Internet connection (for initial setup only)

### Required Files
- **Routing Data File**: Excel file (.xlsx or .xlsm) containing sheets named Rot1, Rot2, Rot3, Rot4, Rot5

### Required Knowledge
- Basic understanding of Excel files
- Familiarity with file upload/download operations

---

## 2. Application Setup

### Step 1: Install Dependencies
1. Open a terminal/command prompt
2. Navigate to the application directory
3. Run the following command:
   ```bash
   pip install -r requirements.txt
   ```
4. Wait for installation to complete (may take 1-2 minutes)

### Step 2: Start the Application
1. In the terminal, run:
   ```bash
   streamlit run app.py
   ```
2. The application will automatically open in your default web browser
3. The URL will typically be: `http://localhost:8501`

### Step 3: Verify Application is Running
- You should see the "📊 Routing Data Processor" title
- The sidebar should be visible on the left
- If the browser doesn't open automatically, copy the URL from the terminal

---

## 3. Preparing Your Files

### 3.1 Routing Data File Preparation

**File Requirements:**
- Format: Excel (.xlsx or .xlsm)
- Must contain sheets named: **Rot1, Rot2, Rot3, Rot4, Rot5**
- Data should start from row 2 (row 1 is the header row)

**Required Columns (for each operation):**
- Parts Code
- Dept.1, Dept.2, ..., Dept.10 (Department names)
- Op. Code1, Op. Code2, ..., Op. Code10 (Operation codes)
- M/C1, M/C2, ..., M/C10 (Machine codes)
- labour_code1, labour_code2, ..., labour_code10 (Labor codes)
- m_units1, m_units2, ..., m_units10 (Machine units)
- l_units1, l_units2, ..., l_units10 (Labor units)
- Unit/HR1, Unit/HR2, ..., Unit/HR10 (Units per hour)
- WIP.1, WIP.2, ..., WIP.10 (Work in Progress)

**Pre-Processing Checklist:**
- [ ] Verify all required sheets (Rot1-Rot5) exist
- [ ] Ensure data starts from row 2 (header in row 1)
- [ ] Check that Parts Code column contains valid data
- [ ] Remove any empty rows at the top of each sheet

---

## 4. Using the Application

### Step 1: Access the Sidebar
- The sidebar is located on the left side of the application
- If not visible, click the ">" arrow at the top left to expand it

### Step 2: Upload Routing Data File
1. In the sidebar, locate the "📁 File Upload" section
2. Click on "Upload Routing Data File"
3. Navigate to your routing data file location
4. Select the file (should be .xlsx or .xlsm format)
5. Click "Open"
6. Wait for the file to upload (you'll see the filename appear)

**Expected Result:**
- File name appears below the upload button
- Success message: "✅ Loaded routing file: [filename]"
- Sheet information displayed in an expandable section

### Step 3: Configure Settings (Optional)
1. Locate the "Settings" section in the sidebar
2. **Require All Sheets**: 
   - Check this if you want the app to error if any sheet (Rot1-Rot5) is missing
   - Leave unchecked to process available sheets with warnings

---

## 5. Processing Data

### Step 1: Review Loaded Information
Before processing, verify:
1. **Routing File Information:**
   - Expand "📊 Sheet Details"
   - Verify all expected sheets are listed
   - Check row counts for each sheet

### Step 2: Initiate Processing
1. Locate the "🚀 Process All Sheets" button (main area, below file information)
2. Click the button
3. Wait for processing to complete (progress spinner will appear)

**Processing Time:**
- Small files (<1000 rows per sheet): 10-30 seconds
- Medium files (1000-5000 rows per sheet): 30-60 seconds
- Large files (>5000 rows per sheet): 1-3 minutes

### Step 3: Review Processing Results
After processing completes, you'll see:

1. **Summary Statistics:**
   - Table showing each sheet's processing status
   - Total rows processed across all sheets
   - Success/failure indicators

2. **Individual Sheet Results:**
   - Tabs for each successfully processed sheet
   - Data preview in each tab
   - Row counts and column information

**Expected Output Columns:**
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

---

## 6. Downloading Results

### Option 1: Download Individual Sheet Results

1. Navigate to the tab for the sheet you want to download (e.g., "Rot1", "Rot2")
2. Scroll down to find the download button
3. Click "📥 Download [Sheet Name] Results (Formatted)"
4. File will be saved as: `[original_filename]_[SheetName]_transformed.xlsx`
5. The file includes:
   - Formatted Excel table
   - Styled headers
   - Proper number formatting
   - Auto-adjusted column widths

### Option 2: Download Combined Results (All Sheets)

1. Scroll to the "📦 Combined Download" section
2. Click "📥 Download All Sheets (Combined)"
3. Wait for file preparation (may take a few seconds)
4. Click "📥 Download Formatted Combined File"
5. File will be saved as: `[original_filename]_all_sheets_transformed.xlsx`
6. The file contains:
   - All processed sheets in one Excel file
   - Each sheet formatted with tables and styling
   - All formatting applied to every sheet

---

## 7. Troubleshooting

### Issue: File Upload Fails

**Symptoms:**
- File doesn't appear after selection
- Error message about file format

**Solutions:**
1. Verify file format is .xlsx or .xlsm
2. Check file is not corrupted (try opening in Excel)
3. Ensure file is not password protected
4. Try saving the file with a different name
5. Check file size (very large files may take time)

### Issue: Missing Sheets Error

**Symptoms:**
- Error: "Missing required sheet(s): [sheet names]"

**Solutions:**
1. Verify sheet names are exactly: Rot1, Rot2, Rot3, Rot4, Rot5 (case-sensitive)
2. Check for extra spaces in sheet names
3. Uncheck "Require All Sheets" to process available sheets
4. Rename sheets in Excel to match required names

### Issue: Processing Fails for Specific Sheet

**Symptoms:**
- One sheet shows "❌ Failed" in results
- Error message in processing results

**Solutions:**
1. Check the error message for specific details
2. Check for missing required columns in the sheet
3. Review data quality (no corrupted entries)
4. Try processing other sheets to isolate the issue

### Issue: Download Button Doesn't Work

**Symptoms:**
- Clicking download button doesn't download file

**Solutions:**
1. Check browser pop-up blocker settings
2. Try a different browser
3. Check browser download settings
4. Verify sufficient disk space
5. Try downloading individual sheets instead of combined

### Issue: Application Won't Start

**Symptoms:**
- Error when running `streamlit run app.py`
- Browser doesn't open

**Solutions:**
1. Verify Python is installed: `python --version`
2. Reinstall dependencies: `pip install -r requirements.txt`
3. Check if port 8501 is already in use
4. Try: `streamlit run app.py --server.port 8502`
5. Verify you're in the correct directory

---

## 8. Best Practices

### File Management
- ✅ Keep original files as backup before processing
- ✅ Use descriptive filenames (e.g., "RoutingData_2025_Q1.xlsx")
- ✅ Organize processed files in a separate folder
- ✅ Archive old processed files regularly

### Data Quality
- ✅ Validate data in Excel before uploading
- ✅ Check for duplicate entries
- ✅ Remove test data before processing production files
- ✅ Review summary statistics before downloading

### Workflow Optimization
- ✅ Process one file at a time for accuracy
- ✅ Review results preview before downloading
- ✅ Download combined file for comprehensive analysis
- ✅ Keep a log of processed files and dates

### Error Prevention
- ✅ Always verify file formats before upload
- ✅ Check sheet names match requirements exactly
- ✅ Review error messages carefully
- ✅ Test with small files before processing large datasets

### Collaboration
- ✅ Use consistent file naming conventions
- ✅ Communicate processing schedules

---

## Quick Reference Checklist

### Before Processing
- [ ] Application is running and accessible
- [ ] Routing data file prepared and validated
- [ ] Settings configured appropriately

### During Processing
- [ ] File uploaded successfully
- [ ] Sheet information verified
- [ ] Processing initiated and completed

### After Processing
- [ ] Results summary reviewed
- [ ] Individual sheet results checked
- [ ] Files downloaded and saved
- [ ] Original files backed up

---

## Support and Contact

For issues or questions:
1. Review this SOP document first
2. Check the troubleshooting section
3. Review error messages carefully
4. Consult the README.md file for additional information

---

## Document Control

**Version History:**
- v1.0 (2025): Initial SOP creation

**Review Schedule:** Quarterly or as needed when application features change

**Next Review Date:** [To be determined]

---

**End of SOP Document**

