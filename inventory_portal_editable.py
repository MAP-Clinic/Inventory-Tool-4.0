import streamlit as st
import pandas as pd
from datetime import datetime
import io

# --- FIELD DEFINITIONS (GLOBAL) ---
manual_entry_fields = [
    ("Category", "Category", ["Office Supplies", "Medical Supplies", "Tech Supplies"]),
    ("Department", "Department", ["Manassas", "FCPS", "Culmore"]),
    ("Vendor", "Vendor", None),
    ("Item", "Item Name", None),
    ("Location", "Location", ["Cabinet", "Front Desk", "Hall Bathroom", "Lab", "Kitchen Cabinet", "Team Room", "Other"]),
    ("Unit", "Unit (e.g., Box, Bottle)", None),
    ("Qty", "Qty", None),
    ("Par Level", "Par Level", None),
    ("Value", "Value per Unit ($)", None),
    ("Frequency", "Frequency (e.g., Monthly, Weekly)", None),
    ("Date Ordered", "Date Ordered", None),
    ("Total Cost", "Total Cost", None)
]

# --- LOGIN PAGE ---
def login():
    st.title("MAP Inventory Portal Login")
    username = st.text_input("Username")
    password = st.text_input("Password", type="password")
    if st.button("Login"):
        if username == "MAP" and password == "P01!12":
            st.session_state.logged_in = True
        else:
            st.error("Invalid credentials")

# --- INVENTORY FORM ---
def inventory_form():
    st.header("📋 Add Inventory Item")
    file_type = st.selectbox("What type of file are you uploading?", ["Select...", "Inventory Report", "Amazon Report", "Mckesson Report", "P Card"], key="file_type_select")
    st.caption("You can upload .xlsx, .xls, or .csv files.")
    uploaded_report = st.file_uploader("Upload a file to continue (Excel or CSV)", type=["xlsx","xls","csv"], key=f"file_uploader_{file_type}")

    # --- RESET STATE WHEN FILE TYPE OR FILE CHANGES ---
    # This ensures switching types or uploading a new file always works without reload
    if 'last_file_type' not in st.session_state:
        st.session_state.last_file_type = None
    if 'last_uploaded_file' not in st.session_state:
        st.session_state.last_uploaded_file = None
    file_changed = False
    if st.session_state.last_file_type != file_type:
        file_changed = True
    elif uploaded_report is not None and st.session_state.last_uploaded_file != uploaded_report:
        file_changed = True
    if file_changed:
        for k in ["pcard_rows", "pcard_costs", "pcard_idx", "mckesson_rows", "mckesson_costs", "mckesson_idx", "amazon_review_rows", "amazon_review_idx"]:
            if k in st.session_state:
                del st.session_state[k]
        st.session_state.last_file_type = file_type
        st.session_state.last_uploaded_file = uploaded_report

    # Initialize storage
    if "inventory_data" not in st.session_state:
        st.session_state.inventory_data = []
    if "pcard_rows" not in st.session_state:
        st.session_state.pcard_rows, st.session_state.pcard_costs, st.session_state.pcard_idx = [], [], 0
    if "mckesson_rows" not in st.session_state:
        st.session_state.mckesson_rows, st.session_state.mckesson_costs, st.session_state.mckesson_idx = [], [], 0
    if "last_deleted_rows" not in st.session_state:
        st.session_state.last_deleted_rows = None  # List of dicts
    if "last_deleted_indices" not in st.session_state:
        st.session_state.last_deleted_indices = None  # List of indices
    if "edit_row_idx" not in st.session_state:
        st.session_state.edit_row_idx = None

    # ...existing code for file uploads and allocations...
    # (Copy from your current logic, unchanged)
    # --- P CARD PROCESSING ---
    if file_type == "P Card" and uploaded_report is not None and not st.session_state.pcard_rows:
        try:
            filename = uploaded_report.name
            if filename.endswith('.csv'):
                df = pd.read_csv(uploaded_report).dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xlsx'):
                df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xls'):
                try:
                    df = pd.read_excel(uploaded_report, engine='xlrd').dropna(how='all').reset_index(drop=True)
                except Exception as e1:
                    if 'CellStyle' in str(e1) or 'xfid' in str(e1):
                        try:
                            df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
                        except Exception as e2:
                            raise Exception(f"Tried xlrd and openpyxl for .xls, both failed: {e2}")
                    else:
                        raise e1
            else:
                st.error("Unsupported file type. Please upload a .csv, .xls, or .xlsx file.")
                return
            st.session_state.pcard_rows = []
            st.session_state.pcard_costs = []
            st.session_state.pcard_idx = 0
            for _, row in df.iterrows():
                vendor = row.get("Vendor Name", "")
                raw_date = row.get("Transaction Date", None)
                category = row.get("Category", "")
                department = row.get("Department", "")
                raw_cost = row.get("Amount Spent", 0.0)
                try:
                    cost = float(str(raw_cost).replace(",", "").strip())
                except:
                    continue
                st.session_state.pcard_rows.append({"Category": category, "Department": department, "Vendor": vendor, "Item": "", "Date Ordered": pd.to_datetime(raw_date).date() if pd.notna(raw_date) and raw_date else datetime.today().date(), "Total Cost": cost})
                st.session_state.pcard_costs.append(cost)
            st.success("P Card file loaded. Begin allocations below.")
        except Exception as e:
            st.error(f"Failed to read P Card file: {e}. If this is an Excel file, please ensure the extension matches the file format.")

    # --- MCKESSON PROCESSING ---
    if file_type == "Mckesson Report" and uploaded_report is not None and not st.session_state.mckesson_rows:
        try:
            filename = uploaded_report.name
            if filename.endswith('.csv'):
                df = pd.read_csv(uploaded_report).dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xlsx'):
                df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xls'):
                try:
                    df = pd.read_excel(uploaded_report, engine='xlrd').dropna(how='all').reset_index(drop=True)
                except Exception as e1:
                    if 'CellStyle' in str(e1) or 'xfid' in str(e1):
                        try:
                            df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
                        except Exception as e2:
                            raise Exception(f"Tried xlrd and openpyxl for .xls, both failed: {e2}")
                    else:
                        raise e1
            else:
                st.error("Unsupported file type. Please upload a .csv, .xls, or .xlsx file.")
                return
            st.session_state.mckesson_rows = []
            st.session_state.mckesson_costs = []
            st.session_state.mckesson_idx = 0
            for _, row in df.iterrows():
                # Only pre-fill Date Ordered and Total Cost, all else blank
                raw_date = row.get("Date", None)
                if raw_date is None or pd.isna(raw_date):
                    raw_date = row.get("Total date", None)
                cost = float(str(row.get("Total", 0.0)).replace(",", "").strip() or 0)
                st.session_state.mckesson_rows.append({
                    "Category": "",
                    "Department": "",
                    "Vendor": "",
                    "Item": "",
                    "Date Ordered": pd.to_datetime(raw_date).date() if pd.notna(raw_date) and raw_date else datetime.today().date(),
                    "Total Cost": cost
                })
                st.session_state.mckesson_costs.append(cost)
            st.success("Mckesson file loaded. Begin allocations below.")
        except Exception as e:
            st.error(f"Failed to read Mckesson file: {e}. If this is an Excel file, please ensure the extension matches the file format.")

    # --- INVENTORY REPORT ---
    if file_type == "Inventory Report" and uploaded_report is not None:
        try:
            filename = uploaded_report.name
            if filename.endswith('.csv'):
                df = pd.read_csv(uploaded_report).dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xlsx'):
                df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xls'):
                try:
                    df = pd.read_excel(uploaded_report, engine='xlrd').dropna(how='all').reset_index(drop=True)
                except Exception as e1:
                    if 'CellStyle' in str(e1) or 'xfid' in str(e1):
                        try:
                            df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
                        except Exception as e2:
                            raise Exception(f"Tried xlrd and openpyxl for .xls, both failed: {e2}")
                    else:
                        raise e1
            else:
                st.error("Unsupported file type. Please upload a .csv, .xls, or .xlsx file.")
                return
            for _, row in df.iterrows():
                entry = {f: row.get(f,"") for f,_,_ in manual_entry_fields}
                # Ensure numeric
                entry["Total Cost"] = float(str(entry.get("Total Cost",0)).replace(",","").strip() or 0)
                st.session_state.inventory_data.append(entry)
            st.success("Inventory Report loaded and added to inventory table.")
        except Exception as e:
            st.error(f"Failed to read Inventory Report: {e}. If this is an Excel file, please ensure the extension matches the file format.")

    # --- AMAZON REPORT REVIEW ---
    if file_type == "Amazon Report" and uploaded_report is not None and "amazon_review_rows" not in st.session_state:
        try:
            filename = uploaded_report.name
            if filename.endswith('.csv'):
                df = pd.read_csv(uploaded_report).dropna(how='all').reset_index(drop=True)
            elif filename.endswith('.xls'):
                df = pd.read_excel(uploaded_report, engine='xlrd').dropna(how='all').reset_index(drop=True)
            else:
                df = pd.read_excel(uploaded_report, engine='openpyxl').dropna(how='all').reset_index(drop=True)
            st.session_state.amazon_review_rows = []
            for _, row in df.iterrows():
                entry = {
                    "Category": row.get("Category", ""),
                    "Department": row.get("Department", ""),
                    "Vendor": row.get("Brand", ""),
                    "Item": row.get("Title", ""),
                    "Date Ordered": pd.to_datetime(row.get("Order Date", datetime.today())).date() if row.get("Order Date", None) else datetime.today().date(),
                    "Total Cost": float(str(row.get("Item Net Total", 0.0)).replace(",", "").strip() or 0)
                }
                st.session_state.amazon_review_rows.append(entry)
            st.session_state.amazon_review_idx = 0
            st.success("Amazon file loaded. Begin review below.")
        except Exception as e:
            st.error(f"Failed to read Amazon file: {e}. If this is an Excel file, please ensure the extension matches the file format.")

    # --- AMAZON ALLOCATION/REVIEW ---
    if file_type == "Amazon Report" and "amazon_review_rows" in st.session_state and st.session_state.amazon_review_rows and st.session_state.get("amazon_review_idx", 0) < len(st.session_state.amazon_review_rows):
        idx = st.session_state.amazon_review_idx
        entry = st.session_state.amazon_review_rows[idx]
        with st.form(f"amazon_review_form_{idx}", clear_on_submit=True):
            entry["Category"] = st.text_input("Category", value=entry["Category"], key=f"amazon_cat_{idx}")
            entry["Department"] = st.text_input("Department", value=entry["Department"], key=f"amazon_dept_{idx}")
            entry["Vendor"] = st.text_input("Vendor", value=entry["Vendor"], key=f"amazon_vendor_{idx}")
            entry["Item"] = st.text_input("Item", value=entry["Item"], key=f"amazon_item_{idx}")
            entry["Date Ordered"] = st.date_input("Date Ordered", value=entry["Date Ordered"], key=f"amazon_date_{idx}")
            entry["Total Cost"] = st.number_input("Total Cost", min_value=0.0, step=0.01, value=entry["Total Cost"], key=f"amazon_cost_{idx}")
            submitted = st.form_submit_button("Submit Entry")
        if submitted:
            if isinstance(entry["Date Ordered"], (datetime, pd.Timestamp)):
                entry["Date Ordered"] = entry["Date Ordered"].strftime("%Y-%m-%d")
            st.session_state.inventory_data.append(entry.copy())
            st.session_state.amazon_review_idx += 1
            if st.session_state.amazon_review_idx >= len(st.session_state.amazon_review_rows):
                st.session_state.amazon_review_rows = []
                st.session_state.amazon_review_idx = 0
                st.success("All Amazon entries reviewed and added.")
    elif file_type == "Amazon Report" and "amazon_review_rows" in st.session_state and not st.session_state.amazon_review_rows:
        st.success("All Amazon entries reviewed and added.")

    # --- P CARD ALLOCATION ---
    if file_type == "P Card" and st.session_state.pcard_rows and st.session_state.pcard_idx < len(st.session_state.pcard_rows):
        idx = st.session_state.pcard_idx
        entry, cost_left = st.session_state.pcard_rows[idx], st.session_state.pcard_costs[idx]
        st.info(f"P Card Row {idx+1}: Remaining Allocation ${cost_left:,.2f}")
        with st.form(f"pcard_alloc_{idx}"):
            entry["Category"] = st.text_input("Category", value=entry.get("Category", ""), key=f"pcard_alloc_cat_{idx}")
            entry["Department"] = st.text_input("Department", value=entry.get("Department", ""), key=f"pcard_alloc_dept_{idx}")
            entry["Vendor"] = st.text_input("Vendor", value=entry.get("Vendor", ""), key=f"pcard_alloc_vendor_{idx}")
            entry["Item"] = st.text_input("Item", value=entry.get("Item", ""), key=f"pcard_alloc_item_{idx}")
            date_ordered = st.date_input("Date Ordered", value=pd.to_datetime(entry.get("Date Ordered", datetime.today())).date() if entry.get("Date Ordered", None) else datetime.today().date(), key=f"pcard_alloc_date_{idx}")
            alloc = st.number_input("Allocate Cost", min_value=0.0, step=0.01, value=cost_left, key=f"pcard_alloc_cost_{idx}")
            submit = st.form_submit_button("Submit Allocation")
        if submit:
            if abs(alloc - cost_left) < 0.01 or (0 < alloc < cost_left):
                st.session_state.inventory_data.append({**entry, "Date Ordered": date_ordered.strftime("%Y-%m-%d") if isinstance(date_ordered, (datetime, pd.Timestamp)) else str(date_ordered), "Total Cost": alloc if alloc < cost_left else cost_left})
                st.session_state.pcard_costs[idx] -= alloc if alloc < cost_left else cost_left
                if st.session_state.pcard_costs[idx] <= 0.01:
                    st.session_state.pcard_idx += 1
                st.success("Allocation applied.")

    # --- MCKESSON ALLOCATION ---
    if file_type == "Mckesson Report" and st.session_state.mckesson_rows and st.session_state.mckesson_idx < len(st.session_state.mckesson_rows):
        idx = st.session_state.mckesson_idx
        entry, cost_left = st.session_state.mckesson_rows[idx], st.session_state.mckesson_costs[idx]
        st.info(f"Mckesson Row {idx+1}: Remaining Allocation ${cost_left:,.2f}")
        with st.form(f"mckesson_alloc_{idx}"):
            entry["Category"] = st.text_input("Category", value=entry.get("Category", ""), key=f"mckesson_alloc_cat_{idx}")
            entry["Department"] = st.text_input("Department", value=entry.get("Department", ""), key=f"mckesson_alloc_dept_{idx}")
            entry["Vendor"] = st.text_input("Vendor", value=entry.get("Vendor", ""), key=f"mckesson_alloc_vendor_{idx}")
            entry["Item"] = st.text_input("Item", value=entry.get("Item", ""), key=f"mckesson_alloc_item_{idx}")
            date_ordered = st.date_input("Date Ordered", value=pd.to_datetime(entry.get("Date Ordered", datetime.today())).date() if entry.get("Date Ordered", None) else datetime.today().date(), key=f"mckesson_alloc_date_{idx}")
            alloc = st.number_input("Allocate Cost", min_value=0.0, step=0.01, value=cost_left, key=f"mckesson_alloc_cost_{idx}")
            submit = st.form_submit_button("Submit Allocation")
        if submit:
            if abs(alloc - cost_left) < 0.01 or (0 < alloc < cost_left):
                new_row = {
                    "Category": entry["Category"],
                    "Department": entry["Department"],
                    "Vendor": entry["Vendor"],
                    "Item": entry["Item"],
                    "Date Ordered": date_ordered.strftime("%Y-%m-%d") if isinstance(date_ordered, (datetime, pd.Timestamp)) else str(date_ordered),
                    "Total Cost": alloc if alloc < cost_left else cost_left
                }
                st.session_state.inventory_data.append(new_row)
                st.session_state.mckesson_costs[idx] -= alloc if alloc < cost_left else cost_left
                if st.session_state.mckesson_costs[idx] <= 0.01:
                    st.session_state.mckesson_idx += 1
                st.success("Allocation applied.")

    # --- MANUAL ENTRY ---
    with st.form("manual_entry"):
        category = st.text_input("Category", "")
        dept = st.text_input("Department", "")
        vendor = st.text_input("Vendor", "")
        item = st.text_input("Item", "")
        date = st.date_input("Date Ordered", datetime.today())
        total_cost = st.number_input("Total Cost", min_value=0.0, step=0.01)
        submit = st.form_submit_button("Submit")
        if submit:
            st.session_state.inventory_data.append({
                "Category": category,
                "Department": dept,
                "Vendor": vendor,
                "Item": item,
                "Date Ordered": date.strftime("%Y-%m-%d"),
                "Total Cost": total_cost
            })
            st.success("Manual entry added.")

# --- DISPLAY INVENTORY TABLE ---
def display_inventory():
    df=pd.DataFrame(st.session_state.inventory_data)
    st.subheader("📦 Inventory Table")
    st.metric("Total Items",len(df))
    st.metric("Total Cost",f"${df['Total Cost'].sum():,.2f}" if 'Total Cost' in df else "$0.00")
    # Undo delete button (for multiple rows)
    if st.session_state.get('last_deleted_rows') is not None:
        st.warning("Last row(s) deleted. You can undo this action.")
        if st.button("Undo Delete"):
            # Insert all deleted rows back at their original indices
            rows = st.session_state.last_deleted_rows
            indices = st.session_state.last_deleted_indices
            # Sort by index to insert in order
            for idx, row in sorted(zip(indices, rows)):
                st.session_state.inventory_data.insert(idx, row)
            st.session_state.last_deleted_rows = None
            st.session_state.last_deleted_indices = None
    # Table with edit/delete
    if not df.empty:
        col_names = list(df.columns) + ["Edit", "Delete"]
        header_cols = st.columns(len(col_names))
        for i, col in enumerate(col_names):
            header_cols[i].markdown(f"**{col}**")
        # To avoid index shifting on delete, collect delete actions and process after loop
        delete_indices = []
        for idx, row in df.iterrows():
            row_cols = st.columns(len(col_names))
            for i, col in enumerate(df.columns):
                val = row[col]
                val_disp = str(val)
                if isinstance(val, str) and len(val) > 15:
                    val_disp = val[:15] + '...'
                row_cols[i].markdown(f'<span title="{str(val)}">{val_disp}</span>', unsafe_allow_html=True)
            if row_cols[-2].button("✏️", key=f"edit_{idx}", help="Edit this row"):
                st.session_state.edit_row_idx = idx
            if row_cols[-1].button("🗑️", key=f"delete_{idx}", help="Delete this row"):
                # Identify all related allocations for P Card/Mckesson splits
                target = row.to_dict()
                # Use a tuple of identifying fields (Vendor, Date Ordered, Total Cost for original row)
                # For splits, match on Vendor, Date Ordered, and (optionally) Item if present
                def is_related(r):
                    # Use a subset of fields for matching
                    keys = ["Vendor", "Date Ordered"]
                    # If Item exists, include it
                    if "Item" in r and r["Item"]:
                        keys.append("Item")
                    return all(r.get(k, None) == target.get(k, None) for k in keys)
                related_rows = [i for i, r in enumerate(st.session_state.inventory_data) if is_related(r)]
                st.session_state.last_deleted_rows = [st.session_state.inventory_data[i] for i in related_rows]
                st.session_state.last_deleted_indices = related_rows
                # Remove all related rows (in reverse order to avoid index shift)
                for i in sorted(related_rows, reverse=True):
                    st.session_state.inventory_data.pop(i)
                break  # Only process one delete per render
        else:
            pass
    else:
        st.info("No inventory data to display.")
    # Edit form
    if st.session_state.get('edit_row_idx') is not None:
        edit_idx = st.session_state.edit_row_idx
        edit_row = st.session_state.inventory_data[edit_idx]
        with st.form(f"edit_row_form_{edit_idx}", clear_on_submit=True):
            for field, label, options in manual_entry_fields:
                val = edit_row.get(field, "")
                if options:
                    val = st.selectbox(label, options, index=options.index(val) if val in options else 0, key=f"edit_{field}_{edit_idx}")
                elif field == "Date Ordered":
                    val = st.date_input(label, value=pd.to_datetime(val).date() if val else datetime.today().date(), key=f"edit_{field}_{edit_idx}")
                elif field == "Qty" or field == "Par Level":
                    val = st.number_input(label, min_value=0, step=1, value=val if val != '' else 0, key=f"edit_{field}_{edit_idx}")
                elif field == "Value" or field == "Total Cost":
                    val = st.number_input(label, min_value=0.0, step=0.01, value=val if val != '' else 0.0, key=f"edit_{field}_{edit_idx}")
                else:
                    val = st.text_input(label, value=val if val is not None else "", key=f"edit_{field}_{edit_idx}")
                edit_row[field] = val
            submitted = st.form_submit_button("Save Changes")
            if submitted:
                if isinstance(edit_row["Date Ordered"], (datetime, pd.Timestamp)):
                    edit_row["Date Ordered"] = edit_row["Date Ordered"].strftime("%Y-%m-%d")
                elif isinstance(edit_row["Date Ordered"], str):
                    edit_row["Date Ordered"] = pd.to_datetime(edit_row["Date Ordered"]).strftime("%Y-%m-%d")
                    edit_row["Date Ordered"] = str(edit_row["Date Ordered"])
                st.session_state.inventory_data[edit_idx] = edit_row
                del st.session_state.edit_row_idx
                st.success("Entry updated.")

    # Excel Download
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine='xlsxwriter') as writer:
        df.to_excel(writer,index=False)
    output.seek(0)
    st.download_button("📥 Download Inventory Excel",data=output,file_name="inventory.xlsx")

# --- QUEST METRICS TAB ---
def metrics_tab():
    st.header("📊 Upload Metrics Excel (De-identified)")
    metrics_file = st.file_uploader("Upload Excel for Metrics", type=["xlsx"])
    if metrics_file:
        df = pd.read_excel(metrics_file)
        st.write("Data Preview", df.head())
        required_columns = ['Price', 'Client #', 'Ref. Phy.', 'Description of Service']
        missing = [col for col in required_columns if col not in df.columns]
        if missing:
            st.error(f"❌ Missing required column(s): {missing}")
        else:
            total_cost = df['Price'].sum()
            cost_per_location = df.groupby('Client #')['Price'].sum().reset_index()
            ordering_per_provider_labtype = df.groupby(['Ref. Phy.', 'Description of Service']).size().reset_index(name='Order_Count')
            cost_per_provider = df.groupby('Ref. Phy.')['Price'].sum().reset_index()
            lab_type_count = df['Description of Service'].value_counts().reset_index()
            lab_type_count.columns = ['Description of Service', 'count']

            st.write("💰 Total Cost", total_cost)
            st.write("🏥 Cost per Client", cost_per_location)
            st.write("📦 Orders per Provider and Lab Type", ordering_per_provider_labtype)
            st.write("🧾 Total Cost per Provider", cost_per_provider)
            st.write("🧪 Lab Type Count", lab_type_count)

            # Download button for metrics summary as Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                pd.DataFrame([{'Total Cost': total_cost}]).to_excel(writer, sheet_name='Total Cost', index=False)
                cost_per_location.to_excel(writer, sheet_name='Cost per Client', index=False)
                ordering_per_provider_labtype.to_excel(writer, sheet_name='Orders per Provider', index=False)
                cost_per_provider.to_excel(writer, sheet_name='Cost per Provider', index=False)
                lab_type_count.to_excel(writer, sheet_name='Lab Type Count', index=False)
            output.seek(0)
            st.download_button(
                label="📥 Download Quest Metrics Report (Excel)",
                data=output,
                file_name="quest_metrics_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

# --- MAIN ---
def main():
    if "logged_in" not in st.session_state: st.session_state.logged_in=False
    if not st.session_state.logged_in:
        login()
    else:
        st.sidebar.title("MAP Inventory Portal")
        tab=st.sidebar.radio("Navigate",["Add Inventory","Quest_Metrics"])
        if tab=="Add Inventory":
            inventory_form()
            display_inventory()
        elif tab=="Quest_Metrics":
            metrics_tab()

if __name__=="__main__":
    main()
