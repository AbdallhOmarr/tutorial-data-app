import streamlit as st
import pandas as pd
import numpy as np
from typing import Iterable, Tuple, List
import os
import io
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill

# Page configuration
st.set_page_config(
    page_title="Routing Data Processor",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Constants
REQUIRED_SHEETS = ["Rot1", "Rot2", "Rot3", "Rot4", "Rot5"]


def load_rot_sheets_from_file(uploaded_file, required_sheets=REQUIRED_SHEETS, require_all=False):
    """
    Load rotation sheets from an uploaded Excel file.
    
    Args:
        uploaded_file: Streamlit uploaded file object
        required_sheets: List of sheet names to load
        require_all: If True, raise error if sheets are missing
    
    Returns:
        tuple: (file_name, dict of dataframes)
    
    Raises:
        ValueError: If no sheets could be loaded or required sheets are missing
        RuntimeError: If file cannot be opened or parsed
    """
    if uploaded_file is None:
        raise ValueError("Uploaded file is None")
    
    try:
        # Reset file pointer to beginning
        uploaded_file.seek(0)
        
        with pd.ExcelFile(uploaded_file, engine="openpyxl") as xls:
            if not xls.sheet_names:
                raise ValueError("Excel file contains no sheets")
            
            existing = set(xls.sheet_names)
            required = set(required_sheets)
            missing = list(required - existing)

            # strict vs. lenient sheet validation
            if missing and require_all:
                raise ValueError(
                    f"Missing required sheet(s): {missing}. "
                    f"Available sheets: {sorted(existing)}"
                )
            elif missing:
                st.warning(f"Missing sheet(s): {missing}. Proceeding with available sheets.")

            # read only the sheets that exist
            dfs = {}
            for sheet in required_sheets:
                if sheet in existing:
                    try:
                        # Reset file pointer before reading each sheet
                        uploaded_file.seek(0)
                        df = pd.read_excel(xls, sheet_name=sheet, header=1)
                        
                        # Validate DataFrame
                        if df is None:
                            st.warning(f"Sheet '{sheet}' returned None. Skipping.")
                            continue
                        
                        dfs[sheet] = df
                        if df.empty:
                            st.info(f"Sheet '{sheet}' is empty.")
                    except Exception as e:
                        st.error(f"Failed reading '{sheet}': {e}")
                        # Continue processing other sheets
                else:
                    st.warning(f"Sheet '{sheet}' not found in file.")

            if not dfs:
                raise ValueError("No target sheets were loaded. Nothing to process.")

            return uploaded_file.name, dfs

    except pd.errors.EmptyDataError:
        raise ValueError("Excel file is empty or corrupted")
    except Exception as e:
        if isinstance(e, (ValueError, RuntimeError)):
            raise
        raise RuntimeError(f"Failed to open or parse file: {e}") from e


def transform_operations(
    input_df: pd.DataFrame,
    max_ops: int = 10,
    *,
    op_step: int = 10,
    resource_step: int = 10,
    resource_priority: Tuple[str, ...] = ("machine", "labour"),
    sort_keys: Iterable[str] = ("Part Code", "Operation Sequence", "Resource Sequence"),
    machine_blank_tokens: Tuple[str, ...] = ("-", ""),
) -> pd.DataFrame:
    """
    Convert wide input to normalized output.
    """
    # Validate input DataFrame
    if input_df is None or input_df.empty:
        raise ValueError("Input DataFrame is empty or None")

    def is_blank_machine(val) -> bool:
        try:
            if pd.isna(val):
                return True
            s = str(val).strip()
            return (s in machine_blank_tokens) or (s == "")
        except Exception:
            return True  # Treat errors as blank

    def safe_inverse(units, unit_hr):
        try:
            if pd.notna(units) and pd.notna(unit_hr):
                units_float = float(units)
                unit_hr_float = float(unit_hr)
                if units_float != 0:
                    return unit_hr_float / units_float
        except (ValueError, TypeError, ZeroDivisionError):
            pass
        return None

    rows: List[dict] = []

    try:
        for idx, r in input_df.iterrows():
            try:
                part_code = r.get("Parts Code")
                if part_code is None or pd.isna(part_code):
                    # Skip rows without part code
                    continue

                for i in range(1, max_ops + 1):
                    try:
                        dept_col = f"Dept.{i}"
                        op_col = f"Op. Code{i}"
                        mc_col = f"M/C{i}"
                        lab_col = f"labour_code{i}"
                        m_units_col = f"m_units{i}"
                        l_units_col = f"l_units{i}"
                        unit_hr_col = f"Unit/HR{i}"
                        wip_col = f"WIP.{i}"

                        dept_name = r.get(dept_col)
                        if pd.isna(dept_name):
                            continue  # no operation i
                        
                        # Safely convert to string
                        try:
                            dept_name_str = str(dept_name).strip()
                            if dept_name_str == "":
                                continue  # no operation i
                        except Exception:
                            continue  # Skip if conversion fails

                        # Get WIP from row data
                        wip = r.get(wip_col)
                        final_wip = wip if pd.notna(wip) else None
                        
                        # Construct locator from final_wip
                        if final_wip and pd.notna(final_wip):
                            locator = f"{final_wip}.Ground.."
                        else:
                            locator = None
                        
                        op_seq = i * op_step
                        op_code = r.get(op_col)
                        unit_hr = r.get(unit_hr_col)
                        
                        # Special handling for SWLS operation code
                        if op_code and str(op_code).strip().upper() == "SWLS":
                            # SWLS requires: 1 machine (seq 10) + 3 labor codes (seq 20, 30, 40)
                            try:
                                # Add machine resource with sequence 10
                                machine_code = r.get(mc_col)
                                if machine_code and not is_blank_machine(machine_code):
                                    machine_units = r.get(m_units_col)
                                    rows.append(
                                        {
                                            "Part Code": part_code,
                                            "Alternate": "",
                                            "WIP": final_wip,
                                            "Locator": locator,
                                            "Operation Sequence": op_seq,
                                            "Operation Code": op_code,
                                            "batch_size": "",
                                            "Effective Date": "",
                                            "Resource Sequence": 10,
                                            "Resource Code": machine_code,
                                            "Inverse": safe_inverse(machine_units, unit_hr),
                                            "Assigned Units": machine_units,
                                        }
                                    )
                                
                                # Add 3 labor codes with sequences 20, 30, 40
                                # Try to find labor codes in columns: labour_code{i}, labour_code{i}_2, labour_code{i}_3
                                # or similar patterns
                                labour_codes = []
                                labour_units_list = []
                                
                                # Try standard column first
                                lab_code_1 = r.get(lab_col)
                                if lab_code_1 and pd.notna(lab_code_1) and str(lab_code_1).strip() != "":
                                    labour_codes.append(str(lab_code_1).strip())
                                    labour_units_list.append(r.get(l_units_col))
                                
                                # Try alternative column names for additional labor codes
                                for suffix in ["_2", "_3", "2", "3"]:
                                    alt_lab_col = f"labour_code{i}{suffix}"
                                    alt_lab_code = r.get(alt_lab_col)
                                    if alt_lab_code and pd.notna(alt_lab_code) and str(alt_lab_code).strip() != "":
                                        labour_codes.append(str(alt_lab_code).strip())
                                        # Try to get units for this labor code, fallback to main l_units
                                        alt_units_col = f"l_units{i}{suffix}"
                                        alt_units = r.get(alt_units_col)
                                        labour_units_list.append(alt_units if pd.notna(alt_units) else r.get(l_units_col))
                                
                                # If we have labor codes, add them with sequences 20, 30, 40
                                for lab_idx, lab_code in enumerate(labour_codes[:3]):  # Limit to 3 labor codes
                                    res_seq = 20 + lab_idx * resource_step
                                    lab_units = labour_units_list[lab_idx] if lab_idx < len(labour_units_list) else r.get(l_units_col)
                                    
                                    rows.append(
                                        {
                                            "Part Code": part_code,
                                            "Alternate": "",
                                            "WIP": final_wip,
                                            "Locator": locator,
                                            "Operation Sequence": op_seq,
                                            "Operation Code": op_code,
                                            "batch_size": "",
                                            "Effective Date": "",
                                            "Resource Sequence": res_seq,
                                            "Resource Code": lab_code,
                                            "Inverse": safe_inverse(lab_units, unit_hr),
                                            "Assigned Units": lab_units,
                                        }
                                    )
                            except Exception as e:
                                # If SWLS processing fails, continue to next operation
                                continue
                        else:
                            # Standard processing for non-SWLS operations
                            # Gather resources present
                            try:
                                machine_present = not is_blank_machine(r.get(mc_col))
                                labour_val = r.get(lab_col)
                                labour_present = (
                                    pd.notna(labour_val) and str(labour_val).strip() != ""
                                )
                            except Exception:
                                machine_present = False
                                labour_present = False

                            # Decide resource sequence order dynamically
                            present_map = {
                                "machine": machine_present,
                                "labour": labour_present,
                            }
                            # Build an ordered list of the resources that exist
                            ordered_present = [res for res in resource_priority if present_map.get(res)]
                            
                            # If no resources present, skip this operation
                            if not ordered_present:
                                continue
                            
                            # If only one exists, it gets 10. If two exist, first gets 10, second gets 10+step.
                            for idx, res in enumerate(ordered_present):
                                try:
                                    res_seq = 10 + idx * resource_step
                                    if res == "machine":
                                        res_code = r.get(mc_col)
                                        units = r.get(m_units_col)
                                    else:  # labour
                                        res_code = r.get(lab_col)
                                        units = r.get(l_units_col)

                                    rows.append(
                                        {
                                            "Part Code": part_code,
                                            "Alternate": "",
                                            "WIP": final_wip,
                                            "Locator": locator,
                                            "Operation Sequence": op_seq,
                                            "Operation Code": op_code,
                                            "batch_size": "",
                                            "Effective Date": "",
                                            "Resource Sequence": res_seq,
                                            "Resource Code": res_code,
                                            "Inverse": safe_inverse(units, unit_hr),
                                            "Assigned Units": units,
                                        }
                                    )
                                except Exception as e:
                                    # Log error but continue processing
                                    continue
                    except Exception as e:
                        # Skip this operation if there's an error
                        continue
            except Exception as e:
                # Skip this row if there's an error
                continue

    except Exception as e:
        raise RuntimeError(f"Error during transformation: {e}") from e

    if not rows:
        return pd.DataFrame(columns=[
            "Part Code", "Alternate", "WIP", "Locator", "Operation Sequence",
            "Operation Code", "batch_size", "Effective Date",
            "Resource Sequence", "Resource Code", "Inverse", "Assigned Units"
        ])
    
    try:
        out = pd.DataFrame(rows)
        if not out.empty:
            # Validate sort keys exist before sorting
            valid_sort_keys = [key for key in sort_keys if key in out.columns]
            if valid_sort_keys:
                out = out.sort_values(valid_sort_keys, kind="stable").reset_index(drop=True)
        return out
    except Exception as e:
        raise RuntimeError(f"Error creating output DataFrame: {e}") from e


def format_excel_output(
    file_path: str,
    table_name: str = "data",
    table_style: str = "TableStyleLight8",
    int_col: str = "Part Code",
    float_col: str = "Inverse",
):
    """
    Formats an Excel file created by pandas.
    Formats ALL sheets in the workbook, not just the active one.
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")
    
    try:
        wb = load_workbook(file_path)
    except Exception as e:
        raise RuntimeError(f"Failed to load workbook: {e}") from e
    
    # Format all worksheets in the workbook
    for sheet_name in wb.sheetnames:
        try:
            ws = wb[sheet_name]
            
            # Skip if sheet is empty
            if ws.max_row < 2:
                continue
            
            # Create table reference with proper column letter handling
            max_row = ws.max_row
            max_col = ws.max_column
            
            # Handle columns beyond Z (AA, AB, etc.)
            def get_column_letter(col_num):
                """Convert column number to Excel column letter (1->A, 27->AA, etc.)"""
                result = ""
                while col_num > 0:
                    col_num -= 1
                    result = chr(65 + (col_num % 26)) + result
                    col_num //= 26
                return result
            
            last_col_letter = get_column_letter(max_col)
            table_ref = f"A1:{last_col_letter}{max_row}"
            
            # Remove existing tables if any
            try:
                for table in list(ws.tables.values()):
                    ws.tables.pop(table.name, None)
            except Exception:
                pass  # Ignore errors when removing tables
            
            # Create new table with unique name per sheet
            unique_table_name = f"{table_name}_{sheet_name}"[:255]  # Excel table name limit
            try:
                table = Table(displayName=unique_table_name, ref=table_ref)

                # Apply table style
                style = TableStyleInfo(
                    name=table_style, showRowStripes=True, showColumnStripes=False
                )
                table.tableStyleInfo = style
                ws.add_table(table)
            except Exception as e:
                # If table creation fails, continue with other formatting
                pass

            # Header styling (white font, dark gray fill)
            header_font = Font(color="FFFFFF", bold=True)
            header_fill = PatternFill(
                start_color="404040", end_color="404040", fill_type="solid"
            )

            try:
                for cell in ws[1]:
                    if cell.value is not None:
                        cell.font = header_font
                        cell.fill = header_fill
            except Exception:
                pass  # Continue if header styling fails

            # Detect column letters
            col_map = {}
            try:
                for cell in ws[1]:
                    if cell.value is not None:
                        try:
                            col_map[str(cell.value).strip()] = cell.column_letter
                        except Exception:
                            pass
            except Exception:
                pass  # Continue if column mapping fails

            # Format integer column (no decimals)
            if int_col in col_map:
                try:
                    col_letter = col_map[int_col]
                    for row in ws.iter_rows(
                        min_row=2,
                        min_col=ws[col_letter + "1"].column,
                        max_col=ws[col_letter + "1"].column,
                    ):
                        for cell in row:
                            if cell.value is not None:
                                cell.number_format = "0"
                except Exception:
                    pass  # Continue if integer formatting fails

            # Format float column (2 decimals)
            if float_col in col_map:
                try:
                    col_letter = col_map[float_col]
                    for row in ws.iter_rows(
                        min_row=2,
                        min_col=ws[col_letter + "1"].column,
                        max_col=ws[col_letter + "1"].column,
                    ):
                        for cell in row:
                            if cell.value is not None:
                                cell.number_format = "0.00"
                except Exception:
                    pass  # Continue if float formatting fails

            # Auto-adjust column widths
            try:
                for col in ws.columns:
                    max_length = 0
                    col_letter = col[0].column_letter
                    for cell in col:
                        try:
                            value = str(cell.value) if cell.value is not None else ""
                            if len(value) > max_length:
                                max_length = len(value)
                        except Exception:
                            pass
                    adjusted_width = min(max_length + 2, 50)  # Cap at 50 to avoid extremely wide columns
                    ws.column_dimensions[col_letter].width = adjusted_width
            except Exception:
                pass  # Continue if column width adjustment fails

        except Exception as e:
            # Log error but continue with other sheets
            continue

    try:
        wb.save(file_path)
    except PermissionError:
        raise PermissionError(f"Cannot save file: {file_path} is open in another program or locked")
    except Exception as e:
        raise RuntimeError(f"Failed to save workbook: {e}") from e


def process_all_sheets(dataframes):
    """
    Process all rotation sheets and combine results.
    
    Args:
        dataframes: Dictionary of sheet names to DataFrames
    
    Returns:
        Dictionary mapping sheet names to transformed DataFrames
    """
    results = {}
    for sheet_name, df in dataframes.items():
        try:
            transformed = transform_operations(df)
            results[sheet_name] = transformed
        except Exception as e:
            st.error(f"Error processing {sheet_name}: {e}")
            results[sheet_name] = None
    return results


# Main App
st.title("📊 Routing Data Processor")

# Minimal help section - hidden by default for daily use
with st.expander("❓ Need Help?", expanded=False):
    st.markdown("""
    ### Quick Start Guide
    
    **Step 1: Upload Your Routing Data File** 📁
    - Click "Upload Routing Data File" in the sidebar (left side)
    - Select your Excel file (.xlsx or .xlsm format)
    - File must contain sheets named: Rot1, Rot2, Rot3, Rot4, Rot5
    - Wait for the file to load (you'll see a success message)
    
    **Step 2: Review Loaded Information** 👀
    - Expand "📊 Sheet Details" to see sheet information
    - Verify everything looks correct before processing
    
    **Step 3: Process Your Data** 🚀
    - Click the "🚀 Process All Sheets" button
    - Wait for processing to complete (usually 10-60 seconds)
    - Review the summary statistics
    
    **Step 4: Download Results** 📥
    - **Individual Sheets:** Go to each tab (Rot1, Rot2, etc.) and click download
    - **All Sheets Combined:** Scroll to "📦 Combined Download" section
    
    ---
    
    ### Tips & Troubleshooting
    
    ⚠️ **Common Issues:**
    - **Missing sheets?** Uncheck "Require All Sheets" to process available sheets
    - **Validation errors?** Check that column names match exactly (case-sensitive)
    - **Download not working?** Check browser pop-up blocker settings
    
    💡 **Best Practices:**
    - Always review the preview data before downloading
    - Keep backups of your original files
    
    📚 **Need More Help?** See [SOP_USAGE.md](SOP_USAGE.md) for detailed documentation.
    """)

# Sidebar for file uploads
with st.sidebar:
    st.header("📁 Upload")
    
    # Upload routing data file
    routing_file = st.file_uploader(
        "Routing Data File",
        type=["xlsx", "xlsm"],
        help="Excel file with Rot1-Rot5 sheets"
    )
    
    st.markdown("---")
    require_all_sheets = st.checkbox(
        "Require All Sheets",
        value=False,
        help="Error if any sheet is missing"
    )

# Main content area
if routing_file is None:
    st.info("👆 Upload your routing data file in the sidebar to begin.")
else:
    # Load routing sheets
    try:
        file_name, dataframes = load_rot_sheets_from_file(
            routing_file, 
            require_all=require_all_sheets
        )
        st.success(f"✅ Loaded routing file: {file_name}")
        
        # Display loaded sheets info (collapsed by default)
        with st.expander("📊 Sheet Details", expanded=False):
            for sheet_name, df in dataframes.items():
                st.write(f"**{sheet_name}**: {len(df)} rows, {len(df.columns)} columns")
        
    except Exception as e:
        st.error(f"Failed to load routing file: {e}")
        st.stop()
    
    # Process button - simple and prominent
    if st.button("🚀 Process All Sheets", type="primary", use_container_width=True):
        with st.spinner("Processing all sheets..."):
            # Process all sheets
            results = process_all_sheets(dataframes)
            
            # Store results in session state
            st.session_state['results'] = results
            st.session_state['file_name'] = file_name
    
    # Display results if available
    if 'results' in st.session_state:
        try:
            results = st.session_state['results']
            file_name = st.session_state.get('file_name', 'output')
            
            # Validate results
            if not results or not isinstance(results, dict):
                st.error("Invalid results in session state. Please process again.")
                st.stop()
        
            # Summary statistics
            st.header("📈 Results")
            
            # Create summary DataFrame
            summary_data = []
            total_rows = 0
            for sheet_name, df in results.items():
                try:
                    if df is not None and isinstance(df, pd.DataFrame):
                        row_count = len(df)
                        total_rows += row_count
                        summary_data.append({
                            "Sheet": sheet_name,
                            "Rows Processed": row_count,
                            "Status": "✅ Success"
                        })
                    else:
                        summary_data.append({
                            "Sheet": sheet_name,
                            "Rows Processed": 0,
                            "Status": "❌ Failed"
                        })
                except Exception as e:
                    summary_data.append({
                        "Sheet": sheet_name,
                        "Rows Processed": 0,
                        "Status": f"❌ Error: {str(e)[:50]}"
                    })
            
            try:
                summary_df = pd.DataFrame(summary_data)
                st.dataframe(summary_df, use_container_width=True)
                st.metric("Total Rows", total_rows)
            except Exception as e:
                st.error(f"Failed to display summary: {e}")
        
            # Tabs for each sheet's results
            tab_names = [name for name in results.keys() if results[name] is not None and isinstance(results[name], pd.DataFrame)]
            if tab_names:
                tabs = st.tabs(tab_names)
                
                for idx, (sheet_name, df) in enumerate(results.items()):
                    if df is not None and isinstance(df, pd.DataFrame) and idx < len(tabs):
                        try:
                            with tabs[idx]:
                                st.dataframe(df, use_container_width=True, height=400)
                        
                                # Download button for individual sheet (formatted)
                                try:
                                    output_buffer = io.BytesIO()
                                    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
                                        df.to_excel(writer, sheet_name=sheet_name, index=False)
                                    output_buffer.seek(0)
                                    
                                    # Format the individual sheet
                                    temp_path = f"temp_{sheet_name}.xlsx"
                                    try:
                                        with open(temp_path, "wb") as f:
                                            f.write(output_buffer.getvalue())
                                        
                                        try:
                                            format_excel_output(temp_path)
                                            with open(temp_path, "rb") as f:
                                                formatted_data = f.read()
                                            
                                            st.download_button(
                                                label=f"📥 Download {sheet_name}",
                                                data=formatted_data,
                                                file_name=f"{file_name}_{sheet_name}_transformed.xlsx",
                                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                key=f"download_{sheet_name}"
                                            )
                                        except Exception as e:
                                            # Fallback to unformatted version
                                            output_buffer.seek(0)
                                            st.download_button(
                                                label=f"📥 Download {sheet_name} (Unformatted)",
                                                data=output_buffer,
                                                file_name=f"{file_name}_{sheet_name}_transformed.xlsx",
                                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                key=f"download_{sheet_name}_unformatted"
                                            )
                                            st.warning(f"⚠️ Could not format {sheet_name}: {e}")
                                    finally:
                                        # Clean up temp file
                                        try:
                                            if os.path.exists(temp_path):
                                                os.remove(temp_path)
                                        except Exception:
                                            pass  # Ignore cleanup errors
                                except Exception as e:
                                    st.error(f"Failed to create download file for {sheet_name}: {e}")
                        except Exception as e:
                            st.error(f"Error displaying sheet {sheet_name}: {e}")
        
            # Combined download
            st.markdown("---")
            st.subheader("📦 Download All")
            
            if st.button("📥 Download All Sheets", type="primary", use_container_width=True):
                try:
                    output_buffer = io.BytesIO()
                    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
                        for sheet_name, df in results.items():
                            if df is not None and not df.empty:
                                try:
                                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                                except Exception as e:
                                    st.warning(f"⚠️ Could not add sheet {sheet_name} to download: {e}")
                    output_buffer.seek(0)
                    
                    # Format the Excel file
                    temp_path = "temp_output.xlsx"
                    try:
                        with open(temp_path, "wb") as f:
                            f.write(output_buffer.getvalue())
                        
                        try:
                            format_excel_output(temp_path)
                            with open(temp_path, "rb") as f:
                                formatted_data = f.read()
                            
                            st.download_button(
                                label="📥 Download All Sheets",
                                data=formatted_data,
                                file_name=f"{file_name}_all_sheets_transformed.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_all_formatted"
                            )
                        except Exception as e:
                            # Fallback to unformatted version
                            output_buffer.seek(0)
                            st.download_button(
                                label="📥 Download All Sheets (Unformatted)",
                                data=output_buffer,
                                file_name=f"{file_name}_all_sheets_transformed.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_all"
                            )
                            st.warning(f"⚠️ Could not format Excel file: {e}. Downloading unformatted version.")
                    finally:
                        # Clean up temp file
                        try:
                            if os.path.exists(temp_path):
                                os.remove(temp_path)
                        except Exception:
                            pass  # Ignore cleanup errors
                except Exception as e:
                    st.error(f"Failed to create download file: {e}")
        except Exception as e:
            st.error(f"Error displaying results: {e}")

