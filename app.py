from datetime import date, datetime, timedelta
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


def format_usd(amount: float) -> str:
    return f"-${abs(amount):,.2f}" if amount < 0 else f"${amount:,.2f}"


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
                return df[cols].reset_index(drop=True)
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
    return df.reset_index(drop=True)


# --- USD AMOUNT INPUT HELPER ---
def usd_amount_widget(key_prefix, label="Amount in USD ($)"):
    usd_val = st.number_input(
        label,
        min_value=0.0,
        step=50.0,
        format="%.2f",
        key=f"{key_prefix}_usd_amt",
    )
    return round(float(usd_val), 2)


# --- ALTERNATING MONTH ROW SHADING ---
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
    "Route",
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
    st.caption(f"Aviation Ledger (USD Only) | {status_badge}")

# --- NAVIGATION & SIDEBAR QUICK TOTALS ---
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

st.sidebar.markdown("---")
st.sidebar.caption("Quick Totals (USD)")
st.sidebar.metric("Total Income", format_usd(inc_usd))
st.sidebar.metric("Total Expenses", format_usd(total_out_usd))
st.sidebar.metric("Net Profit", format_usd(net_usd))

# ==============================================================================
# 1. EXECUTIVE DASHBOARD
# ==============================================================================
if menu == "📊 Executive Dashboard":
    st.header("📊 Executive Dashboard")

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

    st.markdown("---")
    st.subheader("📤 Generate Weekly, Monthly & Yearly Backup Report")
    today_date = date.today()
    report_period = st.selectbox(
        "Report Period",
        ["Custom Range", "Weekly", "Monthly", "Yearly"],
    )

    if report_period == "Weekly":
        default_from = today_date - timedelta(days=6)
        default_to = today_date
    elif report_period == "Monthly":
        default_from = today_date.replace(day=1)
        default_to = today_date
    elif report_period == "Yearly":
        default_from = today_date.replace(month=1, day=1)
        default_to = today_date
    else:
        default_from = today_date.replace(day=1)
        default_to = today_date

    rep_col1, rep_col2 = st.columns(2)
    start_filter = rep_col1.date_input(
        "Report From Date",
        value=default_from,
        key=f"rep_from_{report_period}",
    )
    end_filter = rep_col2.date_input(
        "Report To Date",
        value=default_to,
        key=f"rep_to_{report_period}",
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
        file_name=f"AeroLedger303KA_{report_period}_Report_{start_filter}_to_{end_filter}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.subheader("Income Ledger")
    st.dataframe(
        style_alternating_months(st.session_state.income_df),
        use_container_width=True,
    )

    st.subheader("Expenses Ledger")
    st.dataframe(
        style_alternating_months(st.session_state.expense_df),
        use_container_width=True,
    )

    st.markdown("---")
    st.subheader("📊 Income vs. Expenses Overview & Bottom Summary (USD)")
    overview_df = pd.DataFrame(
        {
            "Type": ["Income", "Expenses"],
            "USD ($)": [inc_usd, total_out_usd],
        }
    ).set_index("Type")
    st.bar_chart(overview_df)

    st.subheader("✈️ Expenses by Category Breakdown (USD)")
    tracked_categories = [
        "Puma Energy Fuel Credit Card",
        "Aircraft Fuel",
        "Maintenance & Spare Parts",
        "Crew Salaries & Night Stop Allowance",
        "Hotel for Staff",
        "Landing Fee",
        "Parking Fee",
        "Departure Tax for Passengers",
        "Airspace Entry Permit Fee",
        "Ground Handling / Ramp Fee",
        "Navigation Fee",
        "Security Fee",
        "Office Rent",
        "Hangar Rent",
        "Other Operational Expense",
    ]
    exp_cat_totals = {cat: 0.0 for cat in tracked_categories}
    if not st.session_state.expense_df.empty:
        exp_tmp = st.session_state.expense_df.copy()
        exp_tmp["USD_num"] = pd.to_numeric(exp_tmp["USD ($)"], errors="coerce").fillna(
            0.0
        )
        grouped_exp = exp_tmp.groupby("Category")["USD_num"].sum()
        for cat, amt in grouped_exp.items():
            # Map legacy/alias names cleanly without combining fees
            if cat == "Crew Salaries & Night Stop Allowances":
                mapped_cat = "Crew Salaries & Night Stop Allowance"
            elif cat == "Navigation & Safety Fees":
                mapped_cat = "Navigation Fee"
            elif cat == "Office & Hangar Rent":
                mapped_cat = "Office Rent"
            else:
                mapped_cat = cat
            exp_cat_totals[mapped_cat] = exp_cat_totals.get(mapped_cat, 0.0) + float(amt)

    if ins_usd > 0:
        exp_cat_totals["Aircraft Insurance"] = float(ins_usd)

    breakdown_df = pd.DataFrame(
        [
            {"Category": cat, "USD ($)": round(amt, 2)}
            for cat, amt in exp_cat_totals.items()
        ]
    ).set_index("Category")
    st.bar_chart(breakdown_df)

    key_fee_cols = st.columns(4)
    key_fee_cols[0].metric(
        "Landing Fee", format_usd(exp_cat_totals["Landing Fee"])
    )
    key_fee_cols[1].metric(
        "Parking Fee", format_usd(exp_cat_totals["Parking Fee"])
    )
    key_fee_cols[2].metric(
        "Departure Tax",
        format_usd(exp_cat_totals["Departure Tax for Passengers"]),
    )
    key_fee_cols[3].metric(
        "Airspace Entry Permit",
        format_usd(exp_cat_totals["Airspace Entry Permit Fee"]),
    )

    breakdown_table = pd.DataFrame(
        [
            {"Category": cat, "Total (USD)": format_usd(amt)}
            for cat, amt in exp_cat_totals.items()
        ]
    )
    st.dataframe(breakdown_table, use_container_width=True, hide_index=True)

    petty_bal = (
        float(
            pd.to_numeric(
                st.session_state.petty_df["Balance (USD)"], errors="coerce"
            ).iloc[-1]
        )
        if not st.session_state.petty_df.empty
        else 0.0
    )

    summary_table = pd.DataFrame(
        [
            {
                "Income Entries": len(st.session_state.income_df),
                "Total Income (USD)": format_usd(inc_usd),
                "Expense Entries": len(st.session_state.expense_df),
                "Total Expenses & Insurance (USD)": format_usd(total_out_usd),
                "Petty Cash Balance (USD)": format_usd(petty_bal),
                "Net Profit (USD)": format_usd(net_usd),
            }
        ]
    )
    st.dataframe(summary_table, use_container_width=True, hide_index=True)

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
    r_col1, r_col2 = st.columns(2)
    route = r_col1.text_input("Route (e.g., DAR - JRO - DAR)")
    client = r_col2.text_input("Client / Charter Broker Name")

    u_val = usd_amount_widget("inc", label="Amount in USD ($)")
    att_str = attachment_widget("inc")

    if st.button("💾 Save Income Entry", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                str(entry_date),
                entry_time.strftime("%H:%M"),
                aircraft,
                source,
                route.strip(),
                client.strip(),
                u_val,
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
        st.success(f"Income saved: {format_usd(u_val)}!")

    st.subheader("Recorded Income")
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
            "Crew Salaries & Night Stop Allowance",
            "Hotel for Staff",
            "Landing Fee",
            "Parking Fee",
            "Departure Tax for Passengers",
            "Airspace Entry Permit Fee",
            "Ground Handling / Ramp Fee",
            "Navigation Fee",
            "Security Fee",
            "Office Rent",
            "Hangar Rent",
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
        f1, f2, f3 = st.columns(3)
        sub_choice = f1.selectbox(
            "Fuel Type & Top-Up",
            ["Jet A-1 Uplift", "Avgas Uplift", "Fuel Card Top-Up"],
        )
        liters = f2.number_input("Fuel Quantity (Liters)", min_value=0.0, step=10.0)
        fuel_route = f3.text_input("Route (e.g., DAR - JRO - DAR)")
        agent_branch = st.text_input("Agent / Branch / Supplier")
        route_str = f" | Route: {fuel_route.strip()}" if fuel_route.strip() else ""
        sub_detail = f"{sub_choice} ({liters} L){route_str}"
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
    elif category == "Crew Salaries & Night Stop Allowance":
        crew_sub = st.selectbox(
            "Crew Subsection",
            [
                "Pilot Base Salary",
                "Cabin Crew Salary",
                "Night Stop Allowance",
                "Flight Per Diem / Duty Allowance",
                "Engineer / Ground Staff Salary",
            ],
        )
        if crew_sub == "Night Stop Allowance":
            ns1, ns2 = st.columns(2)
            hotel_place = ns1.text_input("Hotel / Place")
            crew_name = ns2.text_input("Crew Name")
            ns3, ns4 = st.columns(2)
            crew_location = ns3.text_input("Location")
            room_nights = ns4.number_input(
                "Number of Room Nights", min_value=1, step=1, key="ns_room_nights"
            )
            agent_branch = st.text_input("Hotel / Base / Branch", value=hotel_place)
            sub_detail = (
                f"Night Stop Allowance ({room_nights} nights) - {crew_name} | "
                f"Hotel: {hotel_place} | Location: {crew_location}"
            )
        else:
            sub_detail = crew_sub
            agent_branch = st.text_input("Base / Branch / Crew Name")
    elif category == "Hotel for Staff":
        nights = st.number_input("Number of Room Nights", min_value=1, step=1)
        staff_names = st.text_input("Staff / Crew Names & Location")
        agent_branch = st.text_input("Hotel / Agent / Branch")
        sub_detail = f"Hotel for Staff ({nights} nights) - {staff_names}"
    elif category == "Landing Fee":
        l1, l2 = st.columns(2)
        airport_code = l1.text_input("Airport / ICAO Code (e.g., HTDA / HTKJ)")
        agent_branch = l2.text_input("Airport / Handling Agent / Branch")
        sub_detail = (
            f"Landing Fee — {airport_code.strip()}"
            if airport_code.strip()
            else "Landing Fee"
        )
    elif category == "Parking Fee":
        pk1, pk2, pk3 = st.columns(3)
        airport_code = pk1.text_input("Airport / ICAO Code (e.g., HTDA / HTKJ)")
        parking_hours = pk2.number_input("Parking Hours", min_value=0.0, step=1.0)
        agent_branch = pk3.text_input("Airport / Handling Agent / Branch")
        airport_str = f" — {airport_code.strip()}" if airport_code.strip() else ""
        sub_detail = f"Parking Fee{airport_str} ({parking_hours} hrs)"
    elif category == "Departure Tax for Passengers":
        dt1, dt2, dt3 = st.columns(3)
        pax_count = dt1.number_input("Number of Passengers", min_value=0, step=1)
        airport_code = dt2.text_input("Departure Airport / ICAO Code")
        agent_branch = dt3.text_input("Authority / Handling Agent / Branch")
        airport_str = f" — {airport_code.strip()}" if airport_code.strip() else ""
        sub_detail = f"Departure Tax for Passengers{airport_str} ({pax_count} pax)"
    elif category == "Airspace Entry Permit Fee":
        ae1, ae2, ae3 = st.columns(3)
        fir_country = ae1.text_input("FIR / Country / Region")
        permit_ref = ae2.text_input("Permit Reference #")
        agent_branch = ae3.text_input("Authority / Permit Agent / Branch")
        parts = [p.strip() for p in [fir_country, permit_ref] if p.strip()]
        sub_detail = (
            f"Airspace Entry Permit Fee — {' | '.join(parts)}"
            if parts
            else "Airspace Entry Permit Fee"
        )
    elif category == "Ground Handling / Ramp Fee":
        gh1, gh2 = st.columns(2)
        airport_code = gh1.text_input("Airport / ICAO Code")
        agent_branch = gh2.text_input("Ground Handling Agent / Branch")
        sub_detail = (
            f"Ground Handling / Ramp Fee — {airport_code.strip()}"
            if airport_code.strip()
            else "Ground Handling / Ramp Fee"
        )
    elif category == "Navigation Fee":
        nv1, nv2 = st.columns(2)
        nav_type = nv1.selectbox(
            "Navigation Fee Type",
            ["En-Route Navigation Fee", "Terminal / Approach Charge"],
        )
        agent_branch = nv2.text_input("Authority / Agent / Branch")
        sub_detail = nav_type
    elif category == "Security Fee":
        sf1, sf2 = st.columns(2)
        sec_authority = sf1.text_input("Authority / Airport (e.g., TCAA / JNIA)")
        agent_branch = sf2.text_input("Security Agent / Branch")
        sub_detail = (
            f"Security Fee — {sec_authority.strip()}"
            if sec_authority.strip()
            else "Security Fee"
        )
    elif category == "Office Rent":
        or1, or2 = st.columns(2)
        office_detail = or1.selectbox(
            "Office Rent Subsection",
            ["Head Office Monthly Rent", "Office Utilities & Internet"],
        )
        agent_branch = or2.text_input("Property / Landlord / Branch")
        sub_detail = office_detail
    elif category == "Hangar Rent":
        hr1, hr2 = st.columns(2)
        hangar_loc = hr1.text_input("Hangar / Apron Location")
        agent_branch = hr2.text_input("Property / Landlord / Branch")
        sub_detail = (
            f"Hangar Rent — {hangar_loc.strip()}"
            if hangar_loc.strip()
            else "Hangar Rent"
        )
    else:
        sub_detail = st.text_input("Specify Expense Details")
        agent_branch = st.text_input("Agent / Branch / Vendor")

    ac_or_prop = st.text_input(
        "Aircraft Registration or Office / Card Reference (e.g., 5H-XXX / Puma Card #)"
    )

    u_val = usd_amount_widget("exp", label="Expense Amount in USD ($)")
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
                u_val,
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
        st.success(f"Expense saved: {format_usd(u_val)}!")

    st.subheader("Recorded Expenses")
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
        "Filter by keyword or date range to quickly find any entry—even with "
        "10,000+ rows. Click directly inside any cell to edit it, or check the "
        "**Delete** box to remove a row, then click **Save All Changes**."
    )

    target_ledger = st.selectbox(
        "Choose Ledger to Edit",
        ["Expenses Ledger", "Income Ledger", "Insurance Policies"],
        key="edit_target_ledger",
    )

    if target_ledger == "Expenses Ledger":
        df_master = st.session_state.expense_df.reset_index(drop=True).copy()
        tab_key = "Expenses"
        state_key = "expense_df"
    elif target_ledger == "Income Ledger":
        df_master = st.session_state.income_df.reset_index(drop=True).copy()
        tab_key = "Income"
        state_key = "income_df"
    else:
        df_master = st.session_state.insurance_df.reset_index(drop=True).copy()
        tab_key = "Insurance"
        state_key = "insurance_df"

    if df_master.empty:
        st.warning("No entries recorded in this ledger yet.")
    else:
        date_col = "Date" if "Date" in df_master.columns else "Start Date"

        # --- SMART SEARCH & DATE RANGE FILTER ---
        fc1, fc2, fc3 = st.columns([2, 1, 1])
        search_query = fc1.text_input(
            "🔍 Search (Aircraft, Route, Client, Vendor, Amount, Details...)",
            placeholder="Type to filter instantly...",
            key=f"edit_search_{tab_key}",
        )

        parsed_dates = pd.to_datetime(df_master[date_col], errors="coerce").dropna()
        if not parsed_dates.empty:
            min_d = parsed_dates.min().date()
            max_d = parsed_dates.max().date()
            default_start = max(min_d, max_d - timedelta(days=30))
        else:
            min_d = date.today() - timedelta(days=30)
            max_d = date.today()
            default_start = min_d

        filter_from = fc2.date_input(
            "From Date",
            value=default_start,
            key=f"edit_from_{tab_key}",
        )
        filter_to = fc3.date_input(
            "To Date",
            value=max_d,
            key=f"edit_to_{tab_key}",
        )

        show_all = st.checkbox(
            "Ignore date filter (search across ALL dates)",
            value=bool(search_query.strip()),
            key=f"edit_show_all_{tab_key}",
        )

        df_filtered = df_master.copy()
        df_filtered["_RowID"] = df_filtered.index

        if not show_all:
            df_filtered = df_filtered[
                (df_filtered[date_col].astype(str) >= str(filter_from))
                & (df_filtered[date_col].astype(str) <= str(filter_to))
            ]

        if search_query.strip():
            q = search_query.strip().lower()
            mask = df_filtered.drop(columns=["_RowID"]).apply(
                lambda row: row.astype(str).str.lower().str.contains(q, na=False).any(),
                axis=1,
            )
            df_filtered = df_filtered[mask]

        st.caption(
            f"Showing **{len(df_filtered):,}** of **{len(df_master):,}** total entries."
        )

        if df_filtered.empty:
            st.warning(
                "No matching entries found. Try clearing the search or expanding the date range."
            )
        else:
            editor_df = df_filtered.copy()
            editor_df.insert(0, "Delete", False)

            col_config = {
                "Delete": st.column_config.CheckboxColumn(
                    "Delete?",
                    help="Check to permanently delete this row when saving",
                    default=False,
                ),
                "_RowID": st.column_config.NumberColumn(
                    "ID",
                    disabled=True,
                ),
            }
            if "USD ($)" in editor_df.columns:
                editor_df["USD ($)"] = pd.to_numeric(
                    editor_df["USD ($)"], errors="coerce"
                ).fillna(0.0)
                col_config["USD ($)"] = st.column_config.NumberColumn(
                    "USD ($)",
                    format="$%.2f",
                )

            edited_df = st.data_editor(
                editor_df,
                column_config=col_config,
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                key=f"data_editor_{tab_key}_{filter_from}_{filter_to}_{search_query}_{show_all}",
            )

            col_save, col_info = st.columns([1.5, 2.5])
            rows_to_delete = edited_df[edited_df["Delete"] == True]["_RowID"].tolist()

            if col_save.button(
                "💾 Save All Changes & Sync to Google Sheets",
                use_container_width=True,
                type="primary",
            ):
                rows_to_keep = edited_df[edited_df["Delete"] == False]
                data_cols = list(df_master.columns)

                for _, r in rows_to_keep.iterrows():
                    orig_idx = int(r["_RowID"])
                    for c in data_cols:
                        df_master.loc[orig_idx, c] = r[c]

                if rows_to_delete:
                    df_master = df_master.drop(index=rows_to_delete).reset_index(drop=True)

                st.session_state[state_key] = sync_sheet(tab_key, df_master)
                if rows_to_delete:
                    st.success(
                        f"Saved changes and deleted {len(rows_to_delete)} row(s). "
                        "Ledger synced to Google Sheets!"
                    )
                else:
                    st.success("All inline edits saved and synced to Google Sheets!")
                st.rerun()

            if rows_to_delete:
                col_info.warning(
                    f"⚠️ **{len(rows_to_delete)} row(s)** marked for deletion. "
                    "Click **Save All Changes** to confirm."
                )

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

    u_val = usd_amount_widget("ins", label="Policy Premium in USD ($)")
    att_str = attachment_widget("ins")

    if st.button("💾 Save Insurance Policy", use_container_width=True):
        new_row = pd.DataFrame(
            [[
                ac.strip(),
                insurer.strip(),
                str(s_date),
                str(e_date),
                u_val,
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
        st.success(f"Insurance policy saved: {format_usd(u_val)}!")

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
    inflow = round(
        float(
            c4.number_input(
                "Cash Inflow (USD)", min_value=0.0, step=50.0, format="%.2f"
            )
        ),
        2,
    )
    outflow = round(
        float(
            c5.number_input(
                "Cash Outflow (USD)", min_value=0.0, step=50.0, format="%.2f"
            )
        ),
        2,
    )

    if st.button("💾 Add Petty Cash Entry"):
        prev_bal = (
            float(
                pd.to_numeric(
                    st.session_state.petty_df["Balance (USD)"], errors="coerce"
                ).iloc[-1]
            )
            if not st.session_state.petty_df.empty
            else 0.0
        )
        new_bal = round(prev_bal + inflow - outflow, 2)
        new_row = pd.DataFrame(
            [[
                str(p_date),
                p_time.strftime("%H:%M"),
                p_desc.strip(),
                inflow,
                outflow,
                new_bal,
            ]],
            columns=PETTY_COLS,
        )
        st.session_state.petty_df = pd.concat(
            [st.session_state.petty_df, new_row], ignore_index=True
        )
        st.session_state.petty_df = sync_sheet(
            "PettyCash", st.session_state.petty_df
        )
        st.success("Petty cash updated in USD!")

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