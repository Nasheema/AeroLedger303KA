SIMPLE PRIVATE ACCESS LOCK ---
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