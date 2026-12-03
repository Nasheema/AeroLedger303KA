from datetime import date, datetime
import io
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import pandas as pd
import streamlit as st

# --- CUSTOM EMERALD & GOLD SMALL AIRCRAFT SVG ICON ---
AIRCRAFT_SVG = """
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="60" height="60">
  <rect width="100" height="100" rx="22" fill="#065F46"/>
  <path d="M50 18 L56 42 L84 54 L84 61 L56 55 L56 73 L66 80 L66 85 L50 81 L34 85 L34 80 L44 73 L44 55 L16 61 L16 54 L44 42 Z" fill="#FFFFFF"/>
  <circle cx="50" cy="34" r="3.5" fill="#F59E0B"/>
</svg>
"""

st.set_page_config(
    page_title="AeroLedger303KA",
    page_icon="✈️",
    layout="wide",
)

# --- SIMPLE PRIVATE ACCESS LOCK ---
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# Set your real APP_PASSWORD inside Streamlit Cloud Secrets (never inside GitHub)
APP_PASSWORD = st.secrets.get("APP_PASSWORD", "5555")

if not st.session_state.authenticated:
    col_l, col_c, col_r = st.columns([1, 2, 1])
    with col_c:
        st.markdown(
            f"<div style='text-align:center;'>{AIRCRAFT_SVG}</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<h2 style='text-align:center; color:#065F46;'>AeroLedger303KA</h2>",
            unsafe_allow_html=True,
        )
        st.info("Private Executive Financial Suite — Authorized Entry Only")
        pwd = st.text_input("Enter Private Access PIN / Password", type="password")
        if st.button("Unlock Ledger", use_container_width=True):
            if pwd == str(APP_PASSWORD):
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Incorrect PIN. Please try again.")
    st.stop()


# --- GOOGLE SHEETS CLOUD SYNC ---
@st.cache_resource
def init_gsheets():
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = ServiceAccountCredentials.from_json_keyfile_dict(creds_dict, scope)
    return gspread.authorize(creds)


try:
    gc = init_gsheets()
    sh = gc.open("AeroLedger303KA")
    CLOUD_ACTIVE = True
except Exception:
    CLOUD_ACTIVE = False


def load_sheet(tab_name, cols):
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            records = ws.get_all_records()
            if records:
                df = pd.DataFrame(records)
                for c in cols:
                    if c not in df.columns:
                        df[c] = ""
                return df[cols]
        except Exception:
            pass
    return pd.DataFrame(columns=cols)


def sync_sheet(tab_name, df):
    if not df.empty:
        if "Date" in df.columns:
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.strftime(
                "%Y-%m-%d"
            )
            sort_cols = ["Date", "Time"] if "Time" in df.columns else ["Date"]
            df = df.sort_values(by=sort_cols, ascending=True).reset_index(drop=True)
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            ws.clear()
            ws.update([df.columns.tolist()] + df.astype(str).values.tolist())
        except Exception as e:
            st.error(f"Cloud sync warning ({tab_name}): {e}")
    return df


# --- USD AMOUNT INPUT HELPER ---
def usd_amount_widget(key_prefix):
    st.markdown("##### 💵 Amount (USD)")
    usd_val = st.number_input(
        "Amount in USD ($)",
        min_value=0.0,
        step=10.0,
        format="%.2f",
        key=f"{key_prefix}_usd_amt",
    )
    return usd_val


# --- 2-COLOR ALTERNATING MONTH STYLING ---
def style_alternating_months(df):
    if df.empty or "Date" not in df.columns:
        return df.style

    def row_color(row):
        try:
            month_num = pd.to_datetime(row["Date"]).month
            bg = "#ECFDF5" if month_num % 2 == 1 else "#FFFFFF"
            return [f"background-color: {bg}; color: #064E3B;" for _ in row]
        except Exception:
            return ["" for _ in row]

    return df.style.apply(row_color, axis=1)


# --- FILE ATTACHMENT HELPER ---
def attachment_widget(key_prefix):
    st.markdown("##### 📎 Attachments (Receipt Photo & Up to 2 Excel/CSV Lists)")
    col_p, col_e1, col_e2 = st.columns(3)
    photo_file = col_p.file_uploader(
        "Attach Slip / Receipt Photo",
        type=["png", "jpg", "jpeg"],
        key=f"{key_prefix}_photo",
    )
    excel_1 = col_e1.file_uploader(
        "Attach Excel/CSV #1 (e.g., Spare Parts)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl1",
    )
    excel_2 = col_e2.file_uploader(
        "Attach Excel/CSV #2 (Optional)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl2",
    )

    attached_names = []
    if photo_file:
        st.session_state.attachments_store[photo_file.name] = photo_file.getvalue()
        attached_names.append(f"📷 {photo_file.name}")
    if excel_1:
        st.session_state.attachments_store[excel_1.name] = excel_1.getvalue()
        attached_names.append(f"📊 {excel_1.name}")
    if excel_2:
        st.session_state.attachments_store[excel_2.name] = excel_2.getvalue()
        attached_names.append(f"📊 {excel_2.name}")

    return ", ".join(attached_names) if attached_names else "None"


# --- INITIALIZE DATA TABLES (USD ONLY) ---
if "attachments_store" not in st.session_state:
    st.session_state.attachments_store = {}

INCOME_COLS = [
    "Date",
    "Time",
    "Aircraft",
    "Source",
    "Client",
    "USD ($)",
    "Attachments",
]
EXPENSE_COLS = [
    "Date",
    "Time",
    "Category",
    "Subsection / Details",
    "Aircraft / Property",
    "Agent / Branch / Vendor",
    "USD ($)",
    "Attachments",
]
INSURANCE_COLS = [
    "Aircraft",
    "Insurer",
    "Start Date",
    "End Date",
    "USD ($)",
    "Attachments",
]
PETTY_COLS = [
    "Date",
    "Time",
    "Description",
    "Inflow (USD)",
    "Outflow (USD)",
    "Balance (USD)",
]

if "income_df" not in st.session_state:
    st.session_state.income_df = load_sheet("Income", INCOME_COLS)
if "expense_df" not in st.session_state:
    st.session_state.expense_df = load_sheet("Expenses", EXPENSE_COLS)
if "insurance_df" not in st.session_state:
    st.session_state.insurance_df = load_sheet("Insurance", INSURANCE_COLS)
if "petty_df" not in st.session_state:
    st.session_state.petty_df = load_sheet("PettyCash", PETTY_COLS)

# --- HEADER ---
h_col1, h_col2 = st.columns([1, 10])
with h_col1:
    st.markdown(AIRCRAFT_SVG, unsafe_allow_html=True)
with h_col2:
    st.title("AeroLedger303KA")
    status_badge = (
        "🟢 Cloud Google Sheets Sync Active"
        if CLOUD_ACTIVE
        else "🟡 Local Session Mode (Connect Google Sheets Secrets for Cloud Sync)"
    )
    st.caption(f"Aviation Ledger (USD) | {status_badge}")

# --- NAVIGATION ---
menu = st.sidebar.radio(
    "Navigation",
    [
        "📊 Executive Dashboard",
        "💰 Income & Revenue Entry",
        "🧾 Operating Expenses Entry",
        "✏️ Edit / Delete Entries",
        "🛡️ Aircraft Insurance & Alerts",
        "💵 Petty Cash Tracker",
        "📂 View & Download Attachments",
    ],
)

# --- CALCULATE TOTALS ---
inc_usd = (
    pd.to_numeric(st.session_state.income_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.income_df.empty
    else 0.0
)
exp_usd = (
    pd.to_numeric(st.session_state.expense_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.expense_df.empty
    else 0.0
)
ins_usd = (
    pd.to_numeric(
        st.session_state.insurance_df["USD ($)"], errors="coerce"
    ).sum()
    if not st.session_state.insurance_df.empty
    else 0.0
)
total_out_usd = exp_usd + ins_usd
net_usd = inc_usd - total_out_usd

# ==============================================================================
# 1. EXECUTIVE DASHBOARD
# ==============================================================================
if menu == "📊 Executive Dashboard":
    st.header("📊 Executive Dashboard Summary (USD)")

    if not st.session_state.insurance_df.empty:
        today = date.today()
        for _, row in st.session_state.insurance_df.iterrows():
            try:
                end_d = pd.to_datetime(row["End Date"]).date()
                days_left = (end_d - today).days
                if days_left <= 30:
                    st.warning(
                        f"⚠️ **INSURANCE RENEWAL ALERT:** {row['Aircraft']}"
                        f" ({row['Insurer']}) expires in **{days_left} days**"
                        f" ({row['End Date']})!"
                    )
            except Exception:
                pass

    k1, k2, k3 = st.columns(3)
    k1.metric("Total Income (USD)", f"${inc_usd:,.2f}")
    k2.metric("Total Expenses (USD)", f"${total_out_usd:,.2f}")
    k3.metric("Net Profit (USD)", f"${net_usd:,.2f}")

    st.markdown("---")
    if not st.session_state.expense_df.empty:
        st.subheader("📈 Expenses by Category (USD)")
        temp_exp = st.session_state.expense_df.copy()
        temp_exp["USD ($)"] = pd.to_numeric(temp_exp["USD ($)"], errors="coerce")
        cat_summary = (
            temp_exp.groupby("Category")["USD ($)"].sum().reset_index()
        )
        col_t, col_g = st.columns([1, 1])
        with col_t:
            st.dataframe(cat_summary, use_container_width=True)
        with col_g:
            st.bar_chart(cat_summary.set_index("Category"))

    st.markdown("---")
    st.subheader("📤 Generate Weekly / Monthly Backup Report")
    rep_col1, rep_col2 = st.columns(2)
    today_date = date.today()
    start_filter = rep_col1.date_input(
        "Report From Date", value=today_date.replace(day=1)
    )
    end_filter = rep_col2.date_input(
        "Report To Date", value=today_date
    )

    inc_export = st.session_state.income_df.copy()
    exp_export = st.session_state.expense_df.copy()
    if not inc_export.empty:
        inc_export = inc_export[
            (inc_export["Date"] >= str(start_filter))
            & (inc_export["Date"] <= str(end_filter))
        ]
    if not exp_export.empty:
        exp_export = exp_export[
            (exp_export["Date"] >= str(start_filter))
            & (exp_export["Date"] <= str(end_filter))
        ]

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        inc_export.to_excel(writer, sheet_name="Income", index=False)
        exp_export.to_excel(writer, sheet_name="Expenses", index=False)
        st.session_state.insurance_df.to_excel(
            writer, sheet_name="Insurance", index=False
        )
        st.session_state.petty_df.to_excel(
            writer, sheet_name="Petty_Cash", index=False
        )

    st.download_button(
        label="📥 Download Complete Excel Backup (.xlsx)",
        data=excel_buffer.getvalue(),
        file_name=f"AeroLedger303KA_Report_{start_filter}_to_{end_filter}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.subheader("Chronological Income Ledger (2-Color Month Coding)")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

    st.subheader("Chronological Expenses Ledger (2-Color Month Coding)")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

# ==============================================================================
# 2. INCOME & REVENUE ENTRY
# ==============================================================================
elif menu == "💰 Income & Revenue Entry":
    st.header("💰 Add Income / Charter Revenue (USD)")
    c1, c2, c3, c4 = st.columns(4)
    now_dt = datetime.now()
    entry_date = c1.date_input("Transaction Date", value=now_dt.date())
    entry_time = c2.time_input(
        "Transaction Time", value=now_dt.time().replace(microsecond=0)
    )
    aircraft = c3.text_input("Aircraft Registration (e.g., 5H-XXX)")
    source = c4.selectbox(
        "Revenue Source",
        [
            "Charter Flight",
            "Wet Lease",
            "Dry Lease",
            "Hangar / Office Rental",
            "Cargo / Medical Evac",
            "Other Revenue",
        ],
    )
    client = st.text_input("Client / Charter Broker Name")

    u_val = usd_amount_widget("inc")
    att_str = attachment_widget("inc")

    if st.button("💾 Save Income Entry", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                str(entry_date),
                entry_time.strftime("%H:%M"),
                aircraft,
                source,
                client,
                round(u_val, 2),
                att_str,
            ]],
            columns=INCOME_COLS,
        )
        st.session_state.income_df = pd.concat(
            [st.session_state.income_df, new_row], ignore_index=True
        )
        st.session_state.income_df = sync_sheet(
            "Income", st.session_state.income_df
        )
        st.success("Income saved in USD and sorted chronologically!")

    st.subheader("Recorded Income (Alternating Month Colors)")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

# ==============================================================================
# 3. OPERATING EXPENSES ENTRY
# ==============================================================================
elif menu == "🧾 Operating Expenses Entry":
    st.header("🧾 Add Operating Expense (USD)")

    c1, c2, c3 = st.columns(3)
    now_dt = datetime.now()
    exp_date = c1.date_input("Expense Date", value=now_dt.date())
    exp_time = c2.time_input(
        "Expense Time", value=now_dt.time().replace(microsecond=0)
    )
    category = c3.selectbox(
        "Expense Category",
        [
            "Puma Energy Fuel Credit Card",
            "Aircraft Fuel",
            "Maintenance & Spare Parts",
            "Crew Salaries & Night Stop Allowances",
            "Hotel for Staff",
            "Landing, Parking & Passenger Departure Tax",
            "Navigation & Safety Fees",
            "Office & Hangar Rent",
            "Other Operational Expense",
        ],
    )

    # Dynamic Subsections & Agent/Branch fields per Category
    if category == "Puma Energy Fuel Credit Card":
        p1, p2, p3 = st.columns(3)
        card_txn_type = p1.selectbox(
            "Puma Card Transaction Type",
            ["Fuel Uplift / Dispense", "Card Top-Up / Settlement", "Card Fee"],
        )
        liters = p2.number_input("Fuel Liters (if uplift)", min_value=0.0, step=10.0)
        agent_branch = p3.text_input("Agent / Branch Name (e.g., Puma JNIA / HQ)")
        sub_detail = f"{card_txn_type} ({liters} L)"
    elif category == "Aircraft Fuel":
        sub_choice = st.selectbox(
            "Fuel Type & Top-Up",
            ["Jet A-1 Uplift", "Avgas Uplift", "Fuel Card Top-Up"],
        )
        liters = st.number_input("Fuel Quantity (Liters)", min_value=0.0, step=10.0)
        agent_branch = st.text_input("Agent / Branch / Supplier")
        sub_detail = f"{sub_choice} ({liters} L)"
    elif category == "Maintenance & Spare Parts":
        sub_detail = st.selectbox(
            "Maintenance Subsection",
            [
                "Line Maintenance",
                "Route Maintenance",
                "Intermediate Check (A/B)",
                "Heavy Maintenance (C-Check)",
                "Complete Overhaul (D-Check)",
                "Spare Parts Purchase (Attach Excel List Below)",
                "Unscheduled Repair",
            ],
        )
        agent_branch = st.text_input("MRO / Agent / Branch")
    elif category == "Crew Salaries & Night Stop Allowances":
        sub_detail = st.selectbox(
            "Crew Subsection",
            [
                "Pilot Base Salary",
                "Cabin Crew Salary",
                "Night Stop Allowance",
                "Flight Per Diem / Duty Allowance",
                "Engineer / Ground Staff Salary",
            ],
        )
        agent_branch = st.text_input("Base / Branch / Crew Name")
    elif category == "Hotel for Staff":
        nights = st.number_input("Number of Room Nights", min_value=1, step=1)
        staff_names = st.text_input("Staff / Crew Names & Location")
        agent_branch = st.text_input("Hotel / Agent / Branch")
        sub_detail = f"Hotel for Staff ({nights} nights) - {staff_names}"
    elif category == "Landing, Parking & Passenger Departure Tax":
        sub_detail = st.selectbox(
            "Airport & Passenger Fee Subsection",
            [
                "Landing Fee",
                "Aircraft Parking Fee",
                "Departure Tax for Passengers",
                "Ground Handling / Ramp Fee",
            ],
        )
        agent_branch = st.text_input("Airport / Handling Agent / Branch")
    elif category == "Navigation & Safety Fees":
        sub_detail = st.selectbox(
            "Navigation & Safety Subsection",
            [
                "En-Route Navigation Fee",
                "Terminal / Approach Charge",
                "Safety Fees (NCAA / TCAA / CAA)",
                "Overflight Permit Fee",
            ],
        )
        agent_branch = st.text_input("Authority / Agent / Branch")
    elif category == "Office & Hangar Rent":
        sub_detail = st.selectbox(
            "Rent Subsection",
            [
                "Head Office Monthly Rent",
                "Airport Hangar / Apron Rent",
                "Office Utilities & Internet",
            ],
        )
        agent_branch = st.text_input("Property / Landlord / Branch")
    else:
        sub_detail = st.text_input("Specify Expense Details")
        agent_branch = st.text_input("Agent / Branch / Vendor")

    ac_or_prop = st.text_input(
        "Aircraft Registration or Office / Card Reference (e.g., 5H-XXX / Puma Card #)"
    )

    u_val = usd_amount_widget("exp")
    att_str = attachment_widget("exp")

    if st.button("💾 Save Expense Entry", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                str(exp_date),
                exp_time.strftime("%H:%M"),
                category,
                sub_detail,
                ac_or_prop,
                agent_branch,
                round(u_val, 2),
                att_str,
            ]],
            columns=EXPENSE_COLS,
        )
        st.session_state.expense_df = pd.concat(
            [st.session_state.expense_df, new_row], ignore_index=True
        )
        st.session_state.expense_df = sync_sheet(
            "Expenses", st.session_state.expense_df
        )
        st.success("Expense saved in USD and sorted chronologically!")

    st.subheader("Recorded Expenses (Alternating Month Colors)")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

# ==============================================================================
# 4. EDIT OR DELETE ANY ENTRY
# ==============================================================================
elif menu == "✏️ Edit / Delete Entries":
    st.header("✏️ Edit or Delete Existing Transactions")
    st.info(
        "Select a ledger below to modify any field or delete a row. Changes"
        " automatically re-sort chronologically and sync to Google Sheets."
    )

    target_ledger = st.selectbox(
        "Choose Ledger to Edit",
        ["Expenses Ledger", "Income Ledger", "Insurance Policies"],
    )

    if target_ledger == "Expenses Ledger":
        df_edit = st.session_state.expense_df.copy()
        tab_key = "Expenses"
        state_key = "expense_df"
    elif target_ledger == "Income Ledger":
        df_edit = st.session_state.income_df.copy()
        tab_key = "Income"
        state_key = "income_df"
    else:
        df_edit = st.session_state.insurance_df.copy()
        tab_key = "Insurance"
        state_key = "insurance_df"

    if df_edit.empty:
        st.warning("No entries recorded in this ledger yet.")
    else:
        st.dataframe(style_alternating_months(df_edit), use_container_width=True)
        row_idx = st.number_input(
            "Select Row Number to Edit or Delete (0 is first row)",
            min_value=0,
            max_value=len(df_edit) - 1,
            step=1,
        )

        st.subheader(f"Editing Row #{row_idx}")
        updated_values = {}
        for col_name in df_edit.columns.tolist():
            current_val = str(df_edit.loc[row_idx, col_name])
            if col_name in ["Date", "Start Date", "End Date"]:
                try:
                    d_obj = pd.to_datetime(current_val).date()
                except Exception:
                    d_obj = date.today()
                updated_values[col_name] = str(
                    st.date_input(f"Edit {col_name}", value=d_obj, key=f"ed_{col_name}")
                )
            elif col_name == "USD ($)":
                try:
                    f_val = float(current_val)
                except Exception:
                    f_val = 0.0
                updated_values[col_name] = st.number_input(
                    f"Edit {col_name}", value=f_val, format="%.2f", key=f"ed_{col_name}"
                )
            else:
                updated_values[col_name] = st.text_input(
                    f"Edit {col_name}", value=current_val, key=f"ed_{col_name}"
                )

        b1, b2 = st.columns(2)
        if b1.button("✅ Save Edited Changes", use_container_width=True):
            for k, v in updated_values.items():
                df_edit.loc[row_idx, k] = v
            st.session_state[state_key] = sync_sheet(tab_key, df_edit)
            st.success("Row updated and re-sorted chronologically!")
            st.rerun()

        if b2.button("🗑️ Delete This Entry Permanently", use_container_width=True):
            df_edit = df_edit.drop(index=row_idx).reset_index(drop=True)
            st.session_state[state_key] = sync_sheet(tab_key, df_edit)
            st.warning("Entry deleted.")
            st.rerun()

# ==============================================================================
# 5. AIRCRAFT INSURANCE & RENEWAL ALERTS
# ==============================================================================
elif menu == "🛡️ Aircraft Insurance & Alerts":
    st.header("🛡️ Aircraft Insurance Policies & Renewal Alerts (USD)")
    c1, c2 = st.columns(2)
    ac = c1.text_input("Aircraft Registration")
    insurer = c2.text_input("Insurance Company")
    c3, c4 = st.columns(2)
    s_date = c3.date_input("Policy Start Date")
    e_date = c4.date_input("Policy End Date (Renewal Due)")

    u_val = usd_amount_widget("ins")
    att_str = attachment_widget("ins")

    if st.button("💾 Save Insurance Policy", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                ac,
                insurer,
                str(s_date),
                str(e_date),
                round(u_val, 2),
                att_str,
            ]],
            columns=INSURANCE_COLS,
        )
        st.session_state.insurance_df = pd.concat(
            [st.session_state.insurance_df, new_row], ignore_index=True
        )
        st.session_state.insurance_df = sync_sheet(
            "Insurance", st.session_state.insurance_df
        )
        st.success("Insurance policy saved in USD!")

    st.dataframe(st.session_state.insurance_df, use_container_width=True)

# ==============================================================================
# 6. PETTY CASH TRACKER
# ==============================================================================
elif menu == "💵 Petty Cash Tracker":
    st.header("💵 Petty Cash Flow (USD)")
    c1, c2, c3 = st.columns(3)
    now_dt = datetime.now()
    p_date = c1.date_input("Date")
    p_time = c2.time_input(
        "Time", value=now_dt.time().replace(microsecond=0)
    )
    p_desc = c3.text_input("Description")
    c4, c5 = st.columns(2)
    inflow = c4.number_input("Cash Inflow (USD)", min_value=0.0, step=10.0)
    outflow = c5.number_input("Cash Outflow (USD)", min_value=0.0, step=10.0)

    if st.button("💾 Add Petty Cash Entry"):
        prev_bal = (
            float(st.session_state.petty_df["Balance (USD)"].iloc[-1])
            if not st.session_state.petty_df.empty
            else 0.0
        )
        new_bal = prev_bal + inflow - outflow
        new_row = pd.DataFrame(
            [[str(p_date), p_time.strftime("%H:%M"), p_desc, inflow, outflow, new_bal]],
            columns=PETTY_COLS,
        )
        st.session_state.petty_df = pd.concat(
            [st.session_state.petty_df, new_row], ignore_index=True
        )
        st.session_state.petty_df = sync_sheet(
            "PettyCash", st.session_state.petty_df
        )
        st.success("Petty cash updated!")

    st.dataframe(
        style_alternating_months(st.session_state.petty_df),
        use_container_width=True,
    )

# ==============================================================================
# 7. VIEW & DOWNLOAD ATTACHMENTS
# ==============================================================================
elif menu == "📂 View & Download Attachments":
    st.header("📂 Uploaded Receipts & Spare Parts Excel Sheets")
    if not st.session_state.attachments_store:
        st.info(
            "No files attached in this session yet. Attach photos or Excel sheets"
            " when adding Income or Expense entries."
        )
    else:
        for fname, fbytes in st.session_state.attachments_store.items():
            col_a, col_b = st.columns([3, 1])
            col_a.write(f"**{fname}**")
            col_b.download_button(
                label="Download File",
                data=fbytes,
                file_name=fname,
                key=f"dl_{fname}",
            )
            if fname.lower().endswith((".png", ".jpg", ".jpeg")):
                st.image(fbytes, width=300)
import datetime
import io
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import pandas as pd
import streamlit as st

# --- CUSTOM EMERALD & GOLD SMALL AIRCRAFT SVG ICON ---
AIRCRAFT_SVG = """
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" width="60" height="60">
  <rect width="100" height="100" rx="22" fill="#065F46"/>
  <path d="M50 18 L56 42 L84 54 L84 61 L56 55 L56 73 L66 80 L66 85 L50 81 L34 85 L34 80 L44 73 L44 55 L16 61 L16 54 L44 42 Z" fill="#FFFFFF"/>
  <circle cx="50" cy="34" r="3.5" fill="#F59E0B"/>
</svg>
"""

st.set_page_config(
    page_title="AeroLedger303KA",
    page_icon="✈️",
    layout="wide",
)

# --- SIMPLE PRIVATE ACCESS LOCK ---
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# Set your real APP_PASSWORD inside Streamlit Cloud Secrets (never inside GitHub)
APP_PASSWORD = st.secrets.get("APP_PASSWORD", "5555")

if not st.session_state.authenticated:
    col_l, col_c, col_r = st.columns([1, 2, 1])
    with col_c:
        st.markdown(
            f"<div style='text-align:center;'>{AIRCRAFT_SVG}</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<h2 style='text-align:center; color:#065F46;'>AeroLedger303KA</h2>",
            unsafe_allow_html=True,
        )
        st.info("Private Executive Financial Suite — Authorized Entry Only")
        pwd = st.text_input("Enter Private Access PIN / Password", type="password")
        if st.button("Unlock Ledger", use_container_width=True):
            if pwd == str(APP_PASSWORD):
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Incorrect PIN. Please try again.")
    st.stop()


# --- GOOGLE SHEETS CLOUD SYNC ---
@st.cache_resource
def init_gsheets():
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = ServiceAccountCredentials.from_json_keyfile_dict(creds_dict, scope)
    return gspread.authorize(creds)


try:
    gc = init_gsheets()
    sh = gc.open("AeroLedger303KA")
    CLOUD_ACTIVE = True
except Exception:
    CLOUD_ACTIVE = False


def load_sheet(tab_name, cols):
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            records = ws.get_all_records()
            if records:
                df = pd.DataFrame(records)
                for c in cols:
                    if c not in df.columns:
                        df[c] = ""
                return df[cols]
        except Exception:
            pass
    return pd.DataFrame(columns=cols)


def sync_sheet(tab_name, df):
    if not df.empty:
        if "Date" in df.columns:
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.strftime(
                "%Y-%m-%d"
            )
            sort_cols = ["Date", "Time"] if "Time" in df.columns else ["Date"]
            df = df.sort_values(by=sort_cols, ascending=True).reset_index(drop=True)
    if CLOUD_ACTIVE:
        try:
            ws = sh.worksheet(tab_name)
            ws.clear()
            ws.update([df.columns.tolist()] + df.astype(str).values.tolist())
        except Exception as e:
            st.error(f"Cloud sync warning ({tab_name}): {e}")
    return df


# --- USD AMOUNT INPUT HELPER ---
def usd_amount_widget(key_prefix):
    st.markdown("##### 💵 Amount (USD)")
    usd_val = st.number_input(
        "Amount in USD ($)",
        min_value=0.0,
        step=10.0,
        format="%.2f",
        key=f"{key_prefix}_usd_amt",
    )
    return usd_val


# --- 2-COLOR ALTERNATING MONTH STYLING ---
def style_alternating_months(df):
    if df.empty or "Date" not in df.columns:
        return df.style

    def row_color(row):
        try:
            month_num = pd.to_datetime(row["Date"]).month
            bg = "#ECFDF5" if month_num % 2 == 1 else "#FFFFFF"
            return [f"background-color: {bg}; color: #064E3B;" for _ in row]
        except Exception:
            return ["" for _ in row]

    return df.style.apply(row_color, axis=1)


# --- FILE ATTACHMENT HELPER ---
def attachment_widget(key_prefix):
    st.markdown("##### 📎 Attachments (Receipt Photo & Up to 2 Excel/CSV Lists)")
    col_p, col_e1, col_e2 = st.columns(3)
    photo_file = col_p.file_uploader(
        "Attach Slip / Receipt Photo",
        type=["png", "jpg", "jpeg"],
        key=f"{key_prefix}_photo",
    )
    excel_1 = col_e1.file_uploader(
        "Attach Excel/CSV #1 (e.g., Spare Parts)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl1",
    )
    excel_2 = col_e2.file_uploader(
        "Attach Excel/CSV #2 (Optional)",
        type=["xlsx", "xls", "csv"],
        key=f"{key_prefix}_xl2",
    )

    attached_names = []
    if photo_file:
        st.session_state.attachments_store[photo_file.name] = photo_file.getvalue()
        attached_names.append(f"📷 {photo_file.name}")
    if excel_1:
        st.session_state.attachments_store[excel_1.name] = excel_1.getvalue()
        attached_names.append(f"📊 {excel_1.name}")
    if excel_2:
        st.session_state.attachments_store[excel_2.name] = excel_2.getvalue()
        attached_names.append(f"📊 {excel_2.name}")

    return ", ".join(attached_names) if attached_names else "None"


# --- INITIALIZE DATA TABLES (USD ONLY) ---
if "attachments_store" not in st.session_state:
    st.session_state.attachments_store = {}

INCOME_COLS = [
    "Date",
    "Time",
    "Aircraft",
    "Source",
    "Client",
    "USD ($)",
    "Attachments",
]
EXPENSE_COLS = [
    "Date",
    "Time",
    "Category",
    "Subsection / Details",
    "Aircraft / Property",
    "Agent / Branch / Vendor",
    "USD ($)",
    "Attachments",
]
INSURANCE_COLS = [
    "Aircraft",
    "Insurer",
    "Start Date",
    "End Date",
    "USD ($)",
    "Attachments",
]
PETTY_COLS = [
    "Date",
    "Time",
    "Description",
    "Inflow (USD)",
    "Outflow (USD)",
    "Balance (USD)",
]

if "income_df" not in st.session_state:
    st.session_state.income_df = load_sheet("Income", INCOME_COLS)
if "expense_df" not in st.session_state:
    st.session_state.expense_df = load_sheet("Expenses", EXPENSE_COLS)
if "insurance_df" not in st.session_state:
    st.session_state.insurance_df = load_sheet("Insurance", INSURANCE_COLS)
if "petty_df" not in st.session_state:
    st.session_state.petty_df = load_sheet("PettyCash", PETTY_COLS)

# --- HEADER ---
h_col1, h_col2 = st.columns([1, 10])
with h_col1:
    st.markdown(AIRCRAFT_SVG, unsafe_allow_html=True)
with h_col2:
    st.title("AeroLedger303KA")
    status_badge = (
        "🟢 Cloud Google Sheets Sync Active"
        if CLOUD_ACTIVE
        else "🟡 Local Session Mode (Connect Google Sheets Secrets for Cloud Sync)"
    )
    st.caption(f"Aviation Ledger (USD) | {status_badge}")

# --- NAVIGATION ---
menu = st.sidebar.radio(
    "Navigation",
    [
        "📊 Executive Dashboard & Partner Report",
        "💰 Income & Revenue Entry",
        "🧾 Operating Expenses Entry",
        "✏️ Edit / Delete Entries",
        "🛡️ Aircraft Insurance & Alerts",
        "💵 Petty Cash Tracker",
        "📂 View & Download Attachments",
    ],
)

# --- CALCULATE TOTALS ---
inc_usd = (
    pd.to_numeric(st.session_state.income_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.income_df.empty
    else 0.0
)
exp_usd = (
    pd.to_numeric(st.session_state.expense_df["USD ($)"], errors="coerce").sum()
    if not st.session_state.expense_df.empty
    else 0.0
)
ins_usd = (
    pd.to_numeric(
        st.session_state.insurance_df["USD ($)"], errors="coerce"
    ).sum()
    if not st.session_state.insurance_df.empty
    else 0.0
)
total_out_usd = exp_usd + ins_usd
net_usd = inc_usd - total_out_usd

# ==============================================================================
# 1. EXECUTIVE DASHBOARD & PARTNER REPORT
# ==============================================================================
if menu == "📊 Executive Dashboard & Partner Report":
    st.header("📊 Executive Dashboard & 5-Partner Summary (USD)")

    if not st.session_state.insurance_df.empty:
        today = datetime.today().date()
        for _, row in st.session_state.insurance_df.iterrows():
            try:
                end_d = pd.to_datetime(row["End Date"]).date()
                days_left = (end_d - today).days
                if days_left <= 30:
                    st.warning(
                        f"⚠️ **INSURANCE RENEWAL ALERT:** {row['Aircraft']}"
                        f" ({row['Insurer']}) expires in **{days_left} days**"
                        f" ({row['End Date']})!"
                    )
            except Exception:
                pass

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Income (USD)", f"${inc_usd:,.2f}")
    k2.metric("Total Expenses (USD)", f"${total_out_usd:,.2f}")
    k3.metric("Net Profit (USD)", f"${net_usd:,.2f}")
    k4.metric("1/5 Partner Share (USD)", f"${(net_usd / 5):,.2f}")

    st.markdown("---")
    if not st.session_state.expense_df.empty:
        st.subheader("📈 Expenses by Category (USD)")
        temp_exp = st.session_state.expense_df.copy()
        temp_exp["USD ($)"] = pd.to_numeric(temp_exp["USD ($)"], errors="coerce")
        cat_summary = (
            temp_exp.groupby("Category")["USD ($)"].sum().reset_index()
        )
        col_t, col_g = st.columns([1, 1])
        with col_t:
            st.dataframe(cat_summary, use_container_width=True)
        with col_g:
            st.bar_chart(cat_summary.set_index("Category"))

    st.markdown("---")
    st.subheader("📤 Generate Weekly / Monthly Partner Backup Report")
    rep_col1, rep_col2 = st.columns(2)
    today_date = datetime.today().date()
    start_filter = rep_col1.date_input(
        "Report From Date", value=today_date.replace(day=1)
    )
    end_filter = rep_col2.date_input(
        "Report To Date", value=today_date
    )

    inc_export = st.session_state.income_df.copy()
    exp_export = st.session_state.expense_df.copy()
    if not inc_export.empty:
        inc_export = inc_export[
            (inc_export["Date"] >= str(start_filter))
            & (inc_export["Date"] <= str(end_filter))
        ]
    if not exp_export.empty:
        exp_export = exp_export[
            (exp_export["Date"] >= str(start_filter))
            & (exp_export["Date"] <= str(end_filter))
        ]

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        inc_export.to_excel(writer, sheet_name="Income", index=False)
        exp_export.to_excel(writer, sheet_name="Expenses", index=False)
        st.session_state.insurance_df.to_excel(
            writer, sheet_name="Insurance", index=False
        )
        st.session_state.petty_df.to_excel(
            writer, sheet_name="Petty_Cash", index=False
        )

    st.download_button(
        label="📥 Download Complete Partner Excel Backup (.xlsx)",
        data=excel_buffer.getvalue(),
        file_name=f"AeroLedger303KA_Report_{start_filter}_to_{end_filter}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.subheader("Chronological Income Ledger (2-Color Month Coding)")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

    st.subheader("Chronological Expenses Ledger (2-Color Month Coding)")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

# ==============================================================================
# 2. INCOME & REVENUE ENTRY
# ==============================================================================
elif menu == "💰 Income & Revenue Entry":
    st.header("💰 Add Income / Charter Revenue (USD)")
    c1, c2, c3, c4 = st.columns(4)
    now_dt = datetime.now()
    entry_date = c1.date_input("Transaction Date", value=now_dt.date())
    entry_time = c2.time_input(
        "Transaction Time", value=now_dt.time().replace(microsecond=0)
    )
    aircraft = c3.text_input("Aircraft Registration (e.g., 5H-XXX)")
    source = c4.selectbox(
        "Revenue Source",
        [
            "Charter Flight",
            "Wet Lease",
            "Dry Lease",
            "Hangar / Office Rental",
            "Cargo / Medical Evac",
            "Other Revenue",
        ],
    )
    client = st.text_input("Client / Charter Broker Name")

    u_val = usd_amount_widget("inc")
    att_str = attachment_widget("inc")

    if st.button("💾 Save Income Entry", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                str(entry_date),
                entry_time.strftime("%H:%M"),
                aircraft,
                source,
                client,
                round(u_val, 2),
                att_str,
            ]],
            columns=INCOME_COLS,
        )
        st.session_state.income_df = pd.concat(
            [st.session_state.income_df, new_row], ignore_index=True
        )
        st.session_state.income_df = sync_sheet(
            "Income", st.session_state.income_df
        )
        st.success("Income saved in USD and sorted chronologically!")

    st.subheader("Recorded Income (Alternating Month Colors)")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

# ==============================================================================
# 3. OPERATING EXPENSES ENTRY
# ==============================================================================
elif menu == "🧾 Operating Expenses Entry":
    st.header("🧾 Add Operating Expense (USD)")

    c1, c2, c3 = st.columns(3)
    now_dt = datetime.now()
    exp_date = c1.date_input("Expense Date", value=now_dt.date())
    exp_time = c2.time_input(
        "Expense Time", value=now_dt.time().replace(microsecond=0)
    )
    category = c3.selectbox(
        "Expense Category",
        [
            "Puma Energy Fuel Credit Card",
            "Aircraft Fuel",
            "Maintenance & Spare Parts",
            "Crew Salaries & Night Stop Allowances",
            "Hotel for Staff",
            "Landing, Parking & Passenger Departure Tax",
            "Navigation & Safety Fees",
            "Office & Hangar Rent",
            "Other Operational Expense",
        ],
    )

    # Dynamic Subsections & Agent/Branch fields per Category
    if category == "Puma Energy Fuel Credit Card":
        p1, p2, p3 = st.columns(3)
        card_txn_type = p1.selectbox(
            "Puma Card Transaction Type",
            ["Fuel Uplift / Dispense", "Card Top-Up / Settlement", "Card Fee"],
        )
        liters = p2.number_input("Fuel Liters (if uplift)", min_value=0.0, step=10.0)
        agent_branch = p3.text_input("Agent / Branch Name (e.g., Puma JNIA / HQ)")
        sub_detail = f"{card_txn_type} ({liters} L)"
    elif category == "Aircraft Fuel":
        sub_choice = st.selectbox(
            "Fuel Type & Top-Up",
            ["Jet A-1 Uplift", "Avgas Uplift", "Fuel Card Top-Up"],
        )
        liters = st.number_input("Fuel Quantity (Liters)", min_value=0.0, step=10.0)
        agent_branch = st.text_input("Agent / Branch / Supplier")
        sub_detail = f"{sub_choice} ({liters} L)"
    elif category == "Maintenance & Spare Parts":
        sub_detail = st.selectbox(
            "Maintenance Subsection",
            [
                "Line Maintenance",
                "Route Maintenance",
                "Intermediate Check (A/B)",
                "Heavy Maintenance (C-Check)",
                "Complete Overhaul (D-Check)",
                "Spare Parts Purchase (Attach Excel List Below)",
                "Unscheduled Repair",
            ],
        )
        agent_branch = st.text_input("MRO / Agent / Branch")
    elif category == "Crew Salaries & Night Stop Allowances":
        sub_detail = st.selectbox(
            "Crew Subsection",
            [
                "Pilot Base Salary",
                "Cabin Crew Salary",
                "Night Stop Allowance",
                "Flight Per Diem / Duty Allowance",
                "Engineer / Ground Staff Salary",
            ],
        )
        agent_branch = st.text_input("Base / Branch / Crew Name")
    elif category == "Hotel for Staff":
        nights = st.number_input("Number of Room Nights", min_value=1, step=1)
        staff_names = st.text_input("Staff / Crew Names & Location")
        agent_branch = st.text_input("Hotel / Agent / Branch")
        sub_detail = f"Hotel for Staff ({nights} nights) - {staff_names}"
    elif category == "Landing, Parking & Passenger Departure Tax":
        sub_detail = st.selectbox(
            "Airport & Passenger Fee Subsection",
            [
                "Landing Fee",
                "Aircraft Parking Fee",
                "Departure Tax for Passengers",
                "Ground Handling / Ramp Fee",
            ],
        )
        agent_branch = st.text_input("Airport / Handling Agent / Branch")
    elif category == "Navigation & Safety Fees":
        sub_detail = st.selectbox(
            "Navigation & Safety Subsection",
            [
                "En-Route Navigation Fee",
                "Terminal / Approach Charge",
                "Safety Fees (NCAA / TCAA / CAA)",
                "Overflight Permit Fee",
            ],
        )
        agent_branch = st.text_input("Authority / Agent / Branch")
    elif category == "Office & Hangar Rent":
        sub_detail = st.selectbox(
            "Rent Subsection",
            [
                "Head Office Monthly Rent",
                "Airport Hangar / Apron Rent",
                "Office Utilities & Internet",
            ],
        )
        agent_branch = st.text_input("Property / Landlord / Branch")
    else:
        sub_detail = st.text_input("Specify Expense Details")
        agent_branch = st.text_input("Agent / Branch / Vendor")

    ac_or_prop = st.text_input(
        "Aircraft Registration or Office / Card Reference (e.g., 5H-XXX / Puma Card #)"
    )

    u_val = usd_amount_widget("exp")
    att_str = attachment_widget("exp")

    if st.button("💾 Save Expense Entry", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                str(exp_date),
                exp_time.strftime("%H:%M"),
                category,
                sub_detail,
                ac_or_prop,
                agent_branch,
                round(u_val, 2),
                att_str,
            ]],
            columns=EXPENSE_COLS,
        )
        st.session_state.expense_df = pd.concat(
            [st.session_state.expense_df, new_row], ignore_index=True
        )
        st.session_state.expense_df = sync_sheet(
            "Expenses", st.session_state.expense_df
        )
        st.success("Expense saved in USD and sorted chronologically!")

    st.subheader("Recorded Expenses (Alternating Month Colors)")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

# ==============================================================================
# 4. EDIT OR DELETE ANY ENTRY
# ==============================================================================
elif menu == "✏️ Edit / Delete Entries":
    st.header("✏️ Edit or Delete Existing Transactions")
    st.info(
        "Select a ledger below to modify any field or delete a row. Changes"
        " automatically re-sort chronologically and sync to Google Sheets."
    )

    target_ledger = st.selectbox(
        "Choose Ledger to Edit",
        ["Expenses Ledger", "Income Ledger", "Insurance Policies"],
    )

    if target_ledger == "Expenses Ledger":
        df_edit = st.session_state.expense_df.copy()
        tab_key = "Expenses"
        state_key = "expense_df"
    elif target_ledger == "Income Ledger":
        df_edit = st.session_state.income_df.copy()
        tab_key = "Income"
        state_key = "income_df"
    else:
        df_edit = st.session_state.insurance_df.copy()
        tab_key = "Insurance"
        state_key = "insurance_df"

    if df_edit.empty:
        st.warning("No entries recorded in this ledger yet.")
    else:
        st.dataframe(style_alternating_months(df_edit), use_container_width=True)
        row_idx = st.number_input(
            "Select Row Number to Edit or Delete (0 is first row)",
            min_value=0,
            max_value=len(df_edit) - 1,
            step=1,
        )

        st.subheader(f"Editing Row #{row_idx}")
        updated_values = {}
        for col_name in df_edit.columns.tolist():
            current_val = str(df_edit.loc[row_idx, col_name])
            if col_name in ["Date", "Start Date", "End Date"]:
                try:
                    d_obj = pd.to_datetime(current_val).date()
                except Exception:
                    d_obj = datetime.today().date()
                updated_values[col_name] = str(
                    st.date_input(f"Edit {col_name}", value=d_obj, key=f"ed_{col_name}")
                )
            elif col_name == "USD ($)":
                try:
                    f_val = float(current_val)
                except Exception:
                    f_val = 0.0
                updated_values[col_name] = st.number_input(
                    f"Edit {col_name}", value=f_val, format="%.2f", key=f"ed_{col_name}"
                )
            else:
                updated_values[col_name] = st.text_input(
                    f"Edit {col_name}", value=current_val, key=f"ed_{col_name}"
                )

        b1, b2 = st.columns(2)
        if b1.button("✅ Save Edited Changes", use_container_width=True):
            for k, v in updated_values.items():
                df_edit.loc[row_idx, k] = v
            st.session_state[state_key] = sync_sheet(tab_key, df_edit)
            st.success("Row updated and re-sorted chronologically!")
            st.rerun()

        if b2.button("🗑️ Delete This Entry Permanently", use_container_width=True):
            df_edit = df_edit.drop(index=row_idx).reset_index(drop=True)
            st.session_state[state_key] = sync_sheet(tab_key, df_edit)
            st.warning("Entry deleted.")
            st.rerun()

# ==============================================================================
# 5. AIRCRAFT INSURANCE & RENEWAL ALERTS
# ==============================================================================
elif menu == "🛡️ Aircraft Insurance & Alerts":
    st.header("🛡️ Aircraft Insurance Policies & Renewal Alerts (USD)")
    c1, c2 = st.columns(2)
    ac = c1.text_input("Aircraft Registration")
    insurer = c2.text_input("Insurance Company")
    c3, c4 = st.columns(2)
    s_date = c3.date_input("Policy Start Date")
    e_date = c4.date_input("Policy End Date (Renewal Due)")

    u_val = usd_amount_widget("ins")
    att_str = attachment_widget("ins")

    if st.button("💾 Save Insurance Policy", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                ac,
                insurer,
                str(s_date),
                str(e_date),
                round(u_val, 2),
                att_str,
            ]],
            columns=INSURANCE_COLS,
        )
        st.session_state.insurance_df = pd.concat(
            [st.session_state.insurance_df, new_row], ignore_index=True
        )
        st.session_state.insurance_df = sync_sheet(
            "Insurance", st.session_state.insurance_df
        )
        st.success("Insurance policy saved in USD!")

    st.dataframe(st.session_state.insurance_df, use_container_width=True)

# ==============================================================================
# 6. PETTY CASH TRACKER
# ==============================================================================
elif menu == "💵 Petty Cash Tracker":
    st.header("💵 Petty Cash Flow (USD)")
    c1, c2, c3 = st.columns(3)
    now_dt = datetime.now()
    p_date = c1.date_input("Date")
    p_time = c2.time_input(
        "Time", value=now_dt.time().replace(microsecond=0)
    )
    p_desc = c3.text_input("Description")
    c4, c5 = st.columns(2)
    inflow = c4.number_input("Cash Inflow (USD)", min_value=0.0, step=10.0)
    outflow = c5.number_input("Cash Outflow (USD)", min_value=0.0, step=10.0)

    if st.button("💾 Add Petty Cash Entry"):
        prev_bal = (
            float(st.session_state.petty_df["Balance (USD)"].iloc[-1])
            if not st.session_state.petty_df.empty
            else 0.0
        )
        new_bal = prev_bal + inflow - outflow
        new_row = pd.DataFrame(
            [[str(p_date), p_time.strftime("%H:%M"), p_desc, inflow, outflow, new_bal]],
            columns=PETTY_COLS,
        )
        st.session_state.petty_df = pd.concat(
            [st.session_state.petty_df, new_row], ignore_index=True
        )
        st.session_state.petty_df = sync_sheet(
            "PettyCash", st.session_state.petty_df
        )
        st.success("Petty cash updated!")

    st.dataframe(
        style_alternating_months(st.session_state.petty_df),
        use_container_width=True,
    )

# ==============================================================================
# 7. VIEW & DOWNLOAD ATTACHMENTS
# ==============================================================================
elif menu == "📂 View & Download Attachments":
    st.header("📂 Uploaded Receipts & Spare Parts Excel Sheets")
    if not st.session_state.attachments_store:
        st.info(
            "No files attached in this session yet. Attach photos or Excel sheets"
            " when adding Income or Expense entries."
        )
    else:
        for fname, fbytes in st.session_state.attachments_store.items():
            col_a, col_b = st.columns([3, 1])
            col_a.write(f"**{fname}**")
            col_b.download_button(
                label="Download File",
                data=fbytes,
                file_name=fname,
                key=f"dl_{fname}",
            )
            if fname.lower().endswith((".png", ".jpg", ".jpeg")):
                st.image(fbytes, width=300)

        
    
