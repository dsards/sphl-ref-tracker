from datetime import datetime
import hmac
import os
import pandas as pd
import streamlit as st
import sphl_ref_stats

st.set_page_config(page_title="SPHL Referee Stats 2026–27", layout="wide")


def check_optional_password() -> bool:
    """Enforce a password prompt if APP_PASSWORD is set in Streamlit Secrets."""
    try:
        expected = st.secrets.get("APP_PASSWORD")
    except Exception:
        expected = None

    if not expected:
        return True

    if st.session_state.get("authenticated"):
        return True

    st.title("SPHL Referee Stats Login")
    with st.form("login_form"):
        entered = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Sign In")

    if submitted:
        if hmac.compare_digest(entered, str(expected)):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect password.")

    return False


if not check_optional_password():
    st.stop()

st.title("2026–27 SPHL Referee Penalty Tracker")
st.caption("Auto-scans completed SPHL gamesheets and exports the 5-tab formatted Excel workbook.")

xlsx_path = sphl_ref_stats.OUTPUT_XLSX

col1, col2 = st.columns([1, 2])
with col1:
    if st.button("Refresh SPHL Data", type="primary", use_container_width=True):
        with st.spinner("Scanning completed 2026–27 gamesheets (takes ~30–60 seconds)..."):
            sphl_ref_stats.main()
        st.success("Gamesheet scan complete.")

if not os.path.exists(xlsx_path):
    st.info("No workbook generated yet. Click **Refresh SPHL Data** above to run a live scan.")
    st.stop()

updated_ts = datetime.fromtimestamp(os.path.getmtime(xlsx_path)).strftime("%b %d, %Y %I:%M %p")
with col2:
    with open(xlsx_path, "rb") as f:
        st.download_button(
            label=f"Download Excel Workbook (updated {updated_ts})",
            data=f.read(),
            file_name=xlsx_path,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

sheet_names = [
   "Referee Summary",
    "Team Totals",
    "Player Totals",
    "Player Penalties",
    "Infraction Breakdown",
    "Team Splits",
    "Home vs Away Splits",
    "Penalty Log",
]
tabs = st.tabs(sheet_names)

for tab, sheet in zip(tabs, sheet_names):
    with tab:
        df = pd.read_excel(xlsx_path, sheet_name=sheet, engine="openpyxl")
        if sheet == "Referee Summary" and not df.empty:
            st.bar_chart(df.set_index("Referee")["Penalties / Game"])
        st.dataframe(df, use_container_width=True, hide_index=True)
