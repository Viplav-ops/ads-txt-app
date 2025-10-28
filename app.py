import streamlit as st
import pandas as pd
import requests
import gspread
import io
import traceback
import streamlit.components.v1 as components
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="Ads.txt Validator", layout="wide")

# ------------------- Helper functions -------------------
def normalize_ads_line(val: str) -> str:
    """Normalize ads.txt line for comparison"""
    if not isinstance(val, str):
        return ""
    core = val.split("#", 1)[0].strip().lower()
    if not core:
        return ""
    core = " ".join(core.split())
    core = ",".join([seg.strip() for seg in core.split(",")])
    return core

def fetch_ads_txt(domain: str) -> list[str]:
    """Fetch live ads.txt lines from a domain"""
    url = f"https://{domain}/ads.txt"
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    try:
        r = requests.get(url, headers=headers, timeout=7)
        if r.status_code != 200:
            return []
        raw = r.text.splitlines()
        lines = [normalize_ads_line(x) for x in raw]
        return [x for x in lines if x]
    except Exception:
        return []

# ------------------- Google Sheet Connect -------------------
try:
    creds_dict = st.secrets["gcp_service_account"]
    sheet_id = st.secrets["sheets"]["sheet_id"]
    gc = gspread.service_account_from_dict(creds_dict)
    sh = gc.open_by_key(sheet_id)
except Exception as e:
    st.error(f"Could not load Google Sheet: {e}")
    st.text(traceback.format_exc())
    st.stop()

# ------------------- Load workbook -------------------
def load_df(ws: gspread.Worksheet) -> pd.DataFrame:
    try:
        return pd.DataFrame(ws.get_all_records())
    except Exception:
        vals = ws.get_all_values()
        if not vals:
            return pd.DataFrame()
        return pd.DataFrame(vals[1:], columns=[f"Col{i+1}" for i in range(len(vals[0]))])

@st.cache_data(ttl=600)
def parse_workbook(_sh):
    partners = {}
    skipped = []
    sheets = _sh.worksheets()
    if not sheets:
        return set(), {}, [], {}, []

    master_ws = sheets[0]
    master_df = load_df(master_ws)
    col_count = master_df.shape[1]
    colA = master_df.iloc[:, 0] if col_count > 0 else pd.Series(dtype=str)
    colD = master_df.iloc[:, 3] if col_count > 3 else pd.Series(dtype=str)
    colG = master_df.iloc[:, 6] if col_count > 6 else pd.Series(dtype=str)

    domains = set(str(x).strip() for x in colA.dropna() if str(x).strip())
    domain_to_am = {str(a).strip(): str(b).strip() for a, b in zip(colA, colD) if str(a).strip()}
    master_lines = [normalize_ads_line(str(x)) for x in colG.dropna() if normalize_ads_line(str(x))]

    for ws in sheets[1:]:
        try:
            df = load_df(ws)
            if df.empty:
                continue
            colGdp = df.iloc[:, 6] if df.shape[1] > 6 else pd.Series(dtype=str)
            colE = df.iloc[:, 4] if df.shape[1] > 4 else pd.Series(dtype=str)
            integration = str(colE.dropna().iloc[0]).strip().lower() if not colE.dropna().empty else ""
            lines = [normalize_ads_line(str(x)) for x in colGdp.dropna() if normalize_ads_line(str(x))]
            partners[ws.title] = {"lines": lines, "integration": integration}
        except Exception:
            skipped.append(ws.title)
    return domains, domain_to_am, master_lines, partners, skipped

def reload_data():
    """Force-refresh cache after adding data"""
    st.cache_data.clear()
    return parse_workbook(_sh=sh)

try:
    DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = parse_workbook(_sh=sh)
except Exception as e:
    st.error(f"Error reading data from Google Sheet: {e}")
    st.text(traceback.format_exc())
    st.stop()

ALL_ACCOUNT_MANAGERS = sorted({v for v in DOMAIN_TO_AM.values() if v})

# ------------------- Sidebar -------------------
st.sidebar.header("➕ Add / Update Data")

with st.sidebar.expander("Add New Domain"):
    new_domain = st.text_input("Domain Name").strip()
    sel_am = st.selectbox("Account Manager", [""] + ALL_ACCOUNT_MANAGERS)
    new_am = st.text_input("Or Add New Account Manager").strip()
    if st.button("Save Domain"):
        if not new_domain:
            st.error("Please enter a domain name.")
        else:
            am_final = new_am or sel_am
            if not am_final:
                st.error("Please choose or enter an Account Manager.")
            else:
                sh.sheet1.append_row([new_domain, "", "", am_final, "", "", ""], value_input_option="USER_ENTERED")
                st.success(f"✅ Domain '{new_domain}' assigned to '{am_final}'")
                DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = reload_data()

with st.sidebar.expander("Add New Demand Partner"):
    dp_name = st.text_input("Demand Partner Name").strip()
    integration_type = st.selectbox("Integration Type", ["Prebid", "VAST"])
    dp_lines = st.text_area("Ads.txt Lines (one per line)").strip()
    if st.button("Save Demand Partner"):
        if dp_name:
            ws = sh.add_worksheet(title=dp_name, rows=1000, cols=10)
            cleaned_lines = [x.strip() for x in dp_lines.splitlines() if x.strip()]
            for l in cleaned_lines:
                ws.append_row(["", "", "", "", integration_type, "", l], value_input_option="USER_ENTERED")

            master_ws = sh.sheet1
            for l in cleaned_lines:
                master_ws.append_row(["", "", "", "", "", "", l], value_input_option="USER_ENTERED")

            st.success(
                f"✅ Demand Partner '{dp_name}' added.\n"
                f"✔️ Integration: {integration_type}\n"
                f"✔️ Lines saved in '{dp_name}' (Col G)\n"
                f"✔️ Also added to Master Lines (Sheet 1 → Col G)"
            )
            DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = reload_data()
        else:
            st.error("Please enter a name.")

st.sidebar.markdown("---")
st.sidebar.caption("Developed by **Viplav Ganguli**")

# ------------------- Main UI -------------------
st.title("Ads.txt Validator")

c1, c2, c3, c4 = st.columns(4)
with c1:
    AM_SELECTED = st.selectbox("Account Manager", [""] + ALL_ACCOUNT_MANAGERS)
with c2:
    DOMAINS_SELECTED = st.multiselect("Domains", sorted(DOMAINS))
with c3:
    DP_SELECTED = st.multiselect("Demand Partners", sorted(PARTNERS.keys()))
with c4:
    integration_filter = st.selectbox("Integration Type", ["All", "Prebid", "VAST"])

def filtered_domains():
    if DOMAINS_SELECTED:
        return [d for d in DOMAINS_SELECTED if d in DOMAINS]
    if AM_SELECTED:
        return [d for d, am in DOMAIN_TO_AM.items() if am == AM_SELECTED]
    return sorted(DOMAINS)

# ------------------- Validation -------------------
if st.button("Validate"):
    doms = filtered_domains()
    if not doms:
        st.warning("No matching domains found.")
    else:
        with st.spinner("🔍 Checking ads.txt... please wait"):
            results = []
            combined_present = {}
            combined_missing = {}

            for dom in doms:
                live_lines = set(fetch_ads_txt(dom))
                am = DOMAIN_TO_AM.get(dom, "")

                # --- Improved partner/integration logic ---
                filtered_partners = []

                # Case 1: User selected some partners
                if DP_SELECTED:
                    for dp in DP_SELECTED:
                        dp_data = PARTNERS.get(dp, {})
                        integ = dp_data.get("integration", "").lower()
                        if integration_filter != "All" and integration_filter and integ != integration_filter.lower():
                            continue
                        filtered_partners.append((dp, dp_data, integ))

                # Case 2: No partners selected but integration filter applied
                elif integration_filter in ["Prebid", "VAST"]:
                    for dp, dp_data in PARTNERS.items():
                        integ = dp_data.get("integration", "").lower()
                        if integ == integration_filter.lower():
                            filtered_partners.append((dp, dp_data, integ))

                # --- Validation logic ---
                if filtered_partners:
                    for dp, dp_data, integ in filtered_partners:
                        ref = set(dp_data.get("lines", []))
                        present = sorted(list(ref & live_lines))
                        missing = sorted(list(ref - live_lines))
                        results.append({
                            "Domain": dom,
                            "Account Manager": am,
                            "Demand Partner": dp,
                            "Integration": integ.capitalize() if integ else "N/A",
                            "Present Count": len(present),
                            "Missing Count": len(missing),
                        })
                        combined_present.setdefault(dom, set()).update(present)
                        combined_missing.setdefault(dom, set()).update(missing)
                else:
                    # Default: MASTER lines only
                    ref = set(MASTER_LINES)
                    present = sorted(list(ref & live_lines))
                    missing = sorted(list(ref - live_lines))
                    results.append({
                        "Domain": dom,
                        "Account Manager": am,
                        "Demand Partner": "MASTER",
                        "Integration": "All",
                        "Present Count": len(present),
                        "Missing Count": len(missing),
                    })
                    combined_present[dom] = set(present)
                    combined_missing[dom] = set(missing)

        # ------------------- Results Display -------------------
        if not results:
            st.info("No results to display.")
        else:
            df = pd.DataFrame(results)
            st.subheader("📊 Validation Summary")
            st.dataframe(df, use_container_width=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as w:
                df.to_excel(w, index=False, sheet_name="Summary")
            st.download_button(
                "⬇️ Download Summary (Excel)",
                data=buf.getvalue(),
                file_name="ads_txt_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.markdown("---")
            st.subheader("Detailed Results (combined across selected partners)")

            st.markdown("""
            <style>
            .copy-area {
                width: 100%;
                height: 250px;
                background-color: white;
                color: black;
                border: 1px solid #ccc;
                border-radius: 8px;
                padding: 6px;
                font-family: monospace;
            }
            .copy-btn {
                background-color: #ff4b4b;
                color: white;
                border: none;
                border-radius: 6px;
                padding: 6px 12px;
                margin-top: 6px;
                cursor: pointer;
                font-weight: bold;
            }
            .copy-btn:hover { background-color: #e60000; }
            .label-title {
                font-weight: bold;
                margin-bottom: 4px;
                display: block;
                color: black;
            }
            </style>
            """, unsafe_allow_html=True)

            for i, dom in enumerate(doms):
                am = DOMAIN_TO_AM.get(dom, "")
                present_combined = "\n".join(sorted(combined_present.get(dom, []))) or "None"
                missing_combined = "\n".join(sorted(combined_missing.get(dom, []))) or "None"

                st.markdown(
                    f"**Domain:** {dom} — **AM:** {am} — **Partners:** "
                    f"{', '.join(DP_SELECTED) if DP_SELECTED else integration_filter if integration_filter != 'All' else 'MASTER'}"
                )

                cA, cB = st.columns(2)
                with cA:
                    components.html(
                        f"""
                        <label class="label-title">Present Lines</label>
                        <textarea id="present_{i}" class="copy-area">{present_combined}</textarea>
                        <button class="copy-btn" onclick="navigator.clipboard.writeText(document.getElementById('present_{i}').value)">Copy</button>
                        """,
                        height=300,
                    )
                with cB:
                    components.html(
                        f"""
                        <label class="label-title">Missing Lines</label>
                        <textarea id="missing_{i}" class="copy-area">{missing_combined}</textarea>
                        <button class="copy-btn" onclick="navigator.clipboard.writeText(document.getElementById('missing_{i}').value)">Copy</button>
                        """,
                        height=300,
                    )

                st.markdown("---")

if SKIPPED:
    st.warning(f"⚠️ Skipped sheets: {', '.join(SKIPPED)}")