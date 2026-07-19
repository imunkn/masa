# /// script
# dependencies = [
#   "streamlit",
#   "pandas",
#   "openpyxl",
# ]
# ///

"""
Accounting Entry Generator - Production-Ready Streamlit Application
Author: Gemini
Date: July 2026
"""

from io import BytesIO
import datetime
from typing import Dict, List, Any
import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Set Page Config
st.set_page_config(
    page_title="Accounting Entry Generator",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------------------------------------------------------
# CONSTANTS & CONFIGURATION
# ---------------------------------------------------------
ACTYP_STATIC = "SD"
AGENTCODE_STATIC = "10"

# ---------------------------------------------------------
# SESSION STATE INITIALIZATION
# ---------------------------------------------------------
def init_session_state() -> None:
    """Safely initializes all required session state variables."""
    if "party_master" not in st.session_state:
        st.session_state.party_master = {}
    
    if "entries" not in st.session_state:
        st.session_state.entries = []
        
    if "serial_counter" not in st.session_state:
        st.session_state.serial_counter = 1

    # Form clearing / text input values state management
    if "pm_name" not in st.session_state:
        st.session_state.pm_name = ""
    if "pm_acc" not in st.session_state:
        st.session_state.pm_acc = ""
        
    # Persistent everyday date selection tracker
    if "entry_date" not in st.session_state:
        st.session_state.entry_date = datetime.date.today()

init_session_state()

# ---------------------------------------------------------
# HELPER FUNCTIONS & BUSINESS LOGIC
# ---------------------------------------------------------
def clean_string(val: str) -> str:
    """Trims whitespace from input strings."""
    return str(val).strip() if val else ""

def generate_excel_in_memory(entries: List[Dict[str, Any]]) -> BytesIO:
    """
    Generates a highly styled Excel sheet from the entries list completely in memory.
    Amount column uses standard raw numeric formatting (no dollar sign).
    """
    output = BytesIO()
    
    df = pd.DataFrame(entries)
    if df.empty:
        columns = ["DATE", "SRNO", "ACTYP", "AGENTCODE", "PARTYCODE", "AMOUNT"]
        df = pd.DataFrame(columns=columns)
    else:
        df = df[["DATE", "SRNO", "ACTYP", "AGENTCODE", "PARTYCODE", "AMOUNT"]]

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Entries", index=False)
        workbook = writer.book
        worksheet = writer.sheets["Entries"]

        # Styling Definitions
        font_header = Font(name="Calibri", size=11, bold=True, color="000000")
        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        align_center = Alignment(horizontal="center", vertical="center")
        align_right = Alignment(horizontal="right", vertical="center")
        
        thin_side = Side(border_style="thin", color="D3D3D3")
        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # Freeze first row
        worksheet.freeze_panes = "A2"

        # Apply styles to headers
        for col_idx in range(1, len(df.columns) + 1):
            cell = worksheet.cell(row=1, column=col_idx)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_all

        # Apply styles and formatting to data rows
        for row_idx in range(2, len(df) + 2):
            for col_idx in range(1, len(df.columns) + 1):
                cell = worksheet.cell(row=row_idx, column=col_idx)
                cell.border = border_all
                
                if col_idx < 6:
                    cell.alignment = align_center
                    if col_idx == 2:
                        cell.number_format = "0"
                else:
                    # Pure numeric decimal presentation format without currency symbol
                    cell.alignment = align_right
                    cell.number_format = "#,##0.00"

        # Auto-adjust column widths
        for col in worksheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_to_check = cell.value
                if val_to_check is not None:
                    cell_len = len(str(val_to_check))
                    if cell_len > max_len:
                        max_len = cell_len
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)

    output.seek(0)
    return output

# Callback targets for handling input field clear logic safely
def handle_add_party():
    """Handles validation, insertions, and explicitly resets state keys to clean input fields."""
    cleaned_name = clean_string(st.session_state.temp_name)
    cleaned_acc = clean_string(st.session_state.temp_acc)
    
    if not cleaned_name or not cleaned_acc:
        st.sidebar.error("Both fields are required.")
    elif cleaned_acc in st.session_state.party_master:
        st.sidebar.error(f"Account Number '{cleaned_acc}' already exists.")
    else:
        st.session_state.party_master[cleaned_acc] = cleaned_name
        # Clear fields by resetting bound session state values
        st.session_state.pm_name = ""
        st.session_state.pm_acc = ""
        st.sidebar.success("Party added successfully!")

def handle_update_party():
    cleaned_name = clean_string(st.session_state.temp_name)
    cleaned_acc = clean_string(st.session_state.temp_acc)
    
    if not cleaned_name or not cleaned_acc:
        st.sidebar.error("Both fields are required.")
    elif cleaned_acc not in st.session_state.party_master:
        st.sidebar.error(f"Account Number '{cleaned_acc}' does not exist.")
    else:
        st.session_state.party_master[cleaned_acc] = cleaned_name
        st.sidebar.success("Party updated successfully!")

def handle_delete_party():
    cleaned_acc = clean_string(st.session_state.temp_acc)
    if not cleaned_acc:
        st.sidebar.error("Account Number required to delete.")
    elif cleaned_acc not in st.session_state.party_master:
        st.sidebar.error(f"Account Number '{cleaned_acc}' not found.")
    else:
        del st.session_state.party_master[cleaned_acc]
        st.session_state.pm_name = ""
        st.session_state.pm_acc = ""
        st.sidebar.success("Party removed successfully!")

def handle_clear_inputs():
    st.session_state.pm_name = ""
    st.session_state.pm_acc = ""

# ---------------------------------------------------------
# SIDEBAR - PARTY MASTER & ABOUT
# ---------------------------------------------------------
with st.sidebar:
    st.header("🏢 Party Master")
    
    # Text Inputs bound to state metrics ensuring persistence and clear controls
    st.text_input("Party Name", key="temp_name", value=st.session_state.pm_name)
    st.text_input("Account Number", key="temp_acc", value=st.session_state.pm_acc)
    
    c1, c2 = st.columns(2)
    c3, c4 = st.columns(2)
    
    with c1:
        st.button("Add Party", on_click=handle_add_party, use_container_width=True)
    with c2:
        st.button("Update Party", on_click=handle_update_party, use_container_width=True)
    with c3:
        st.button("Delete Party", on_click=handle_delete_party, use_container_width=True)
    with c4:
        st.button("Clear Fields", on_click=handle_clear_inputs, use_container_width=True)
            
    st.markdown("---")
    st.subheader("Saved Parties")
    if st.session_state.party_master:
        pm_df = pd.DataFrame([
            {"Party Name": name, "Account Number": acc}
            for acc, name in st.session_state.party_master.items()
        ])
        st.dataframe(pm_df, use_container_width=True, hide_index=True)
    else:
        st.caption("No parties registered yet.")

    st.markdown("---")
    st.subheader("💡 About")
    st.info("Accounting Entry Generator. Fully standalone cloud-ready application operating securely completely in memory.")

# ---------------------------------------------------------
# MAIN APP BODY
# ---------------------------------------------------------
st.title("📑 Accounting Entry Generator")

# Parse Party Options Matrix
party_options = []
party_mapping = {}
for acc, name in st.session_state.party_master.items():
    display_label = f"{name} — {acc}"
    party_options.append(display_label)
    party_mapping[display_label] = acc

form_container = st.container(border=True)
with form_container:
    st.subheader("🆕 Create Accounting Entry")
    
    # Modern Layout grid row block including Everyday Entry Selector
    r0_c1, r0_c2 = st.columns([1, 2])
    with r0_c1:
        # Date picker providing everyday transaction assignment functionality
        current_entry_date = st.date_input("Transaction Date", key="entry_date")
    with r0_c2:
        st.markdown("<p style='padding-top:25px; color:gray;'>Change date freely to construct historical or everyday transaction data entries.</p>", unsafe_allow_html=True)

    st.markdown("---")
    
    r1_c1, r1_c2, r1_c3 = st.columns([1, 1, 1])
    with r1_c1:
        st.text_input("SRNO (Auto)", value=str(st.session_state.serial_counter), disabled=True)
    with r1_c2:
        st.text_input("ACTYP", value=ACTYP_STATIC, disabled=True)
    with r1_c3:
        st.text_input("AGENTCODE", value=AGENTCODE_STATIC, disabled=True)
        
    st.markdown("🔽 **Party Input Selection Style**")
    mode_selection = st.radio(
        label="Select Entry View Layout Mode",
        options=["Simple Search Input Mode", "Simple Dropdown Select Mode"],
        horizontal=True,
        label_visibility="collapsed"
    )
    
    r2_c1, r2_c2 = st.columns([2, 1])
    
    with r2_c1:
        if mode_selection == "Simple Search Input Mode":
            # Simple standard text search selectbox combination matching criteria
            selected_party_label = st.selectbox(
                "PARTYCODE", 
                options=party_options,
                index=0 if party_options else None,
                placeholder="Type or click to search entry...",
                disabled=not party_options,
                key="simple_search_widget"
            )
        else:
            # Simple dropdown selection engine interface option
            selected_party_label = st.selectbox(
                "PARTYCODE", 
                options=party_options,
                index=0 if party_options else None,
                disabled=not party_options,
                label_visibility="visible",
                key="simple_dropdown_widget"
            )
            
        if not party_options:
            st.caption("⚠️ Please configure and add a party in the sidebar master list first.")
            
    with r2_c2:
        amount_input = st.number_input(
            "AMOUNT", 
            min_value=0.0, 
            step=0.01, 
            format="%.2f",
            key="entry_amount_input"
        )
        
    st.markdown(" ")
    if st.button("📥 Save Entry", type="primary"):
        try:
            if not selected_party_label:
                st.error("Validation Error: No valid Party selected.")
            elif amount_input <= 0:
                st.error("Validation Error: Amount must be greater than zero.")
            else:
                extracted_account = party_mapping[selected_party_label]
                
                new_entry = {
                    "DATE": current_entry_date.strftime("%Y-%m-%d"),
                    "SRNO": int(st.session_state.serial_counter),
                    "ACTYP": ACTYP_STATIC,
                    "AGENTCODE": AGENTCODE_STATIC,
                    "PARTYCODE": str(extracted_account),
                    "AMOUNT": round(float(amount_input), 2)
                }
                
                st.session_state.entries.append(new_entry)
                st.session_state.serial_counter += 1
                st.success(f"Entry SRNO {new_entry['SRNO']} for date {new_entry['DATE']} saved successfully!")
                st.rerun()
        except Exception as e:
            st.error(f"Application encountered an issue generating entry records: {str(e)}")

# ---------------------------------------------------------
# SUMMARY METRICS SECTION
# ---------------------------------------------------------
st.markdown("---")
st.subheader("📊 Summary Statistics")
summary_df = pd.DataFrame(st.session_state.entries)

total_entries = len(summary_df)
total_amount = float(summary_df["AMOUNT"].sum()) if not summary_df.empty else 0.0
last_entry_num = int(summary_df["SRNO"].iloc[-1]) if not summary_df.empty else 0

m1, m2, m3 = st.columns(3)
m1.metric("Total Entries", f"{total_entries}")
m2.metric("Total Amount", f"{total_amount:,.2f}")
m3.metric("Last Entry Number", f"{last_entry_num if last_entry_num > 0 else 'N/A'}")

# ---------------------------------------------------------
# ENTRIES DATA TABLE & MANAGEMENT
# ---------------------------------------------------------
st.markdown("---")
st.subheader("📋 Saved Accounting Entries")

if not summary_df.empty:
    display_table_df = summary_df[["DATE", "SRNO", "ACTYP", "AGENTCODE", "PARTYCODE", "AMOUNT"]].copy()
    
    select_config = st.column_config.CheckboxColumn("Select", default=False)
    display_table_df.insert(0, "Select", False)
    
    edited_df = st.data_editor(
        display_table_df,
        key="entries_editor",
        hide_index=True,
        use_container_width=True,
        column_config={"Select": select_config}
    )
    
    action_c1, action_c2, _ = st.columns([1, 1, 4])
    
    with action_c1:
        if st.button("🗑️ Delete Selected", use_container_width=True):
            selected_rows = edited_df[edited_df["Select"] == True]
            if selected_rows.empty:
                st.warning("Please check/select the rows you wish to delete first.")
            else:
                st.session_state.confirm_delete_flag = True
                
        if st.session_state.get("confirm_delete_flag", False):
            st.warning("Are you sure you want to delete selected records?")
            conf_c1, conf_c2 = st.columns(2)
            with conf_c1:
                if st.button("Yes, Confirm Delete", key="yes_del"):
                    selected_srnos = edited_df[edited_df["Select"] == True]["SRNO"].tolist()
                    st.session_state.entries = [e for e in st.session_state.entries if e["SRNO"] not in selected_srnos]
                    st.session_state.confirm_delete_flag = False
                    st.success("Selected records deleted successfully.")
                    st.rerun()
            with conf_c2:
                if st.button("Cancel", key="no_del"):
                    st.session_state.confirm_delete_flag = False
                    st.rerun()

    with action_c2:
        if st.button("💥 Clear All Entries", use_container_width=True):
            st.session_state.confirm_clear_flag = True
            
        if st.session_state.get("confirm_clear_flag", False):
            st.error("CRITICAL: Are you completely sure you want to clear the ledger?")
            conf_c3, conf_c4 = st.columns(2)
            with conf_c3:
                if st.button("Yes, Wipe All Data", key="yes_clear"):
                    st.session_state.entries = []
                    st.session_state.serial_counter = 1
                    st.session_state.confirm_clear_flag = False
                    st.success("Ledger completely cleared.")
                    st.rerun()
            with conf_c4:
                if st.button("Abort", key="no_clear"):
                    st.session_state.confirm_clear_flag = False
                    st.rerun()
else:
    st.info("No accounting entries generated yet. Construct transactions above.")

# ---------------------------------------------------------
# EXCEL GENERATION AND DOWNLOAD EXPORT
# ---------------------------------------------------------
st.markdown("---")
st.subheader("💾 Export Financial Document")

if not summary_df.empty:
    try:
        timestamp_str = datetime.date.today().strftime("%d_%m_%Y")
        excel_filename = f"{timestamp_str}.xlsx"
        
        excel_data = generate_excel_in_memory(st.session_state.entries)
        
        st.download_button(
            label="📊 Download Ledger as Excel",
            data=excel_data,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary"
        )
        st.caption(f"Prepared structured output file ready for deployment standards: `{excel_filename}`")
    except Exception as exc:
        st.error(f"Application runtime error formatting spreadsheet components: {str(exc)}")
else:
    st.button("📊 Download Ledger as Excel", disabled=True)
    st.caption("Export interface requires entry transactions presence inside memory before downloading generation logic triggers.")
