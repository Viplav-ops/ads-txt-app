import streamlit as st
import pandas as pd
import requests
import gspread
import io
import time
import traceback
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="Ads.txt Validator", layout="wide")

# ---------- Helpers ----------
def normalize_ads_line(val: str) -> str:
    if not isinstance(val, str):
        return ""
    core = val.split("#", 1)[0].strip().lower()
    if not core:
        return ""
    core = " ".join(core.split())
    core = ",".join([seg.strip() for seg in core.split(",")])
    return core


def fetch_ads_txt(domain: str) -> list[str]:
    url = f"https://{domain}/ads.txt"
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    try:
        r = requests.get(url, headers=headers, timeout=8)
        if r.status_code != 200:
            return []
        return [normalize_ads_line(x) for x in r.text.splitlines() if normalize_ads_line(x)]
    except Exception:
        return []


def load_ws_df(ws: gspread.Worksheet) -> pd.DataFrame:
    try:
        return pd.DataFrame(ws.get_all_records())
    except Exception:
        vals = ws.get_all_values()
        if not vals:
            return pd.DataFrame()
        return pd.DataFrame(vals[1:], columns=[f"Col{i+1}" for i in range(len(vals[0]))])


# ---------- Google Sheet Connect ----------
try:
    creds_dict = st.secrets["gcp_service_account"]
    sheet_id = st.secrets["sheets"]["sheet_id"]
    gc = gspread.service_account_from_dict(creds_dict)
    sh = gc.open_by_key(sheet_id)
except Exception:
    st.error("Could not load Google Sheet.")
    st.text(traceback.format_exc())
    st.stop()


# ---------- Parse workbook ----------
@st.cache_data(ttl=600)
def parse_workbook(_sh):
    partners, skipped = {}, []
    sheets = _sh.worksheets()
    if not sheets:
        return set(), {}, [], {}, []

    master_ws = sheets[0]
    master_df = load_ws_df(master_ws)
    c = master_df.shape[1]
    colA = master_df.iloc[:, 0] if c > 0 else pd.Series(dtype=str)
    colD = master_df.iloc[:, 3] if c > 3 else pd.Series(dtype=str)
    colG = master_df.iloc[:, 6] if c > 6 else pd.Series(dtype=str)

    domains = set(str(x).strip() for x in colA.dropna() if str(x).strip())
    domain_to_am = {str(a).strip(): str(b).strip() for a, b in zip(colA, colD) if str(a).strip()}
    master_lines = [normalize_ads_line(str(x)) for x in colG.dropna() if normalize_ads_line(str(x))]

    EXCLUDE_NAMES = {"account manager list", "summary"}
    for ws in sheets[1:]:
        time.sleep(1)
        try:
            title_l = ws.title.strip().lower()
            if title_l in EXCLUDE_NAMES:
                continue
            integ_val = ""
            try:
                integ_val = (ws.acell("E2").value or "").strip().lower()
            except Exception:
                pass
            lines_vals = ws.get("G2:G")
            lines = [normalize_ads_line(v[0]) for v in lines_vals if v and normalize_ads_line(v[0])]
            partners[ws.title] = {"lines": lines, "integration": integ_val}
        except Exception:
            skipped.append(ws.title)

    return domains, domain_to_am, master_lines, partners, skipped


def reload_data():
    st.cache_data.clear()
    return parse_workbook(_sh=sh)


try:
    DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = parse_workbook(_sh=sh)
except Exception:
    st.error("Error reading data from Google Sheet.")
    st.text(traceback.format_exc())
    st.stop()


ALL_ACCOUNT_MANAGERS = sorted({v for v in DOMAIN_TO_AM.values() if v})

# ---------- Sidebar ----------
st.sidebar.header("➕ Add / Update Data")

with st.sidebar.expander("Add New Domain"):
    new_domain = st.text_input("Domain Name").strip()
    sel_am = st.selectbox("Account Manager", [""] + ALL_ACCOUNT_MANAGERS, key="am_for_domain")
    new_am = st.text_input("Or Add New Account Manager").strip()
    if st.button("Save Domain", key="save_domain"):
        if not new_domain:
            st.error("Please enter a domain name.")
        else:
            am_final = new_am or sel_am
            if not am_final:
                st.error("Please choose or enter an Account Manager.")
            else:
                master_ws = sh.sheet1
                cells = master_ws.col_values(1)
                next_row = len(cells) + 1
                master_ws.update_acell(f"A{next_row}", new_domain)
                master_ws.update_acell(f"D{next_row}", am_final)
                st.success(f"✅ Domain '{new_domain}' assigned to '{am_final}'")
                DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = reload_data()

with st.sidebar.expander("Add New Demand Partner"):
    dp_name = st.text_input("Demand Partner Name").strip()
    integration_type = st.selectbox("Integration Type", ["Prebid", "VAST"], key="dp_integration")
    dp_lines = st.text_area("Ads.txt Lines (one per line)").strip()
    if st.button("Save Demand Partner", key="save_partner"):
        if not dp_name:
            st.error("Please enter a Demand Partner name.")
        else:
            ws = sh.add_worksheet(title=dp_name, rows=2000, cols=10)
            ws.update("E2", integration_type)
            cleaned_lines = [x.strip() for x in dp_lines.splitlines() if x.strip()]
            if cleaned_lines:
                ws.update(f"G2:G{1+len(cleaned_lines)}", [[l] for l in cleaned_lines])
            master_ws = sh.sheet1
            for line in cleaned_lines:
                master_ws.append_row(["", "", "", "", "", "", line], value_input_option="USER_ENTERED")
            st.success(f"✅ Partner '{dp_name}' created ({integration_type}) with {len(cleaned_lines)} lines.")
            DOMAINS, DOMAIN_TO_AM, MASTER_LINES, PARTNERS, SKIPPED = reload_data()

st.sidebar.markdown("---")
st.sidebar.caption("Developed by **Viplav Ganguli**")

# ---------- Main UI ----------
st.title("Ads.txt Validator")

c1, c2, c3, c4 = st.columns(4)
with c1:
    AM_SELECTED = st.selectbox("Account Manager", [""] + ALL_ACCOUNT_MANAGERS)
with c2:
    pasted_domains = st.text_area("Paste domains (comma or newline separated)").strip()
    if pasted_domains:
        pasted_list = []
        for part in pasted_domains.replace(",", "\n").split("\n"):
            d = part.strip()
            if d:
                pasted_list.append(d.lower())
        valid = [d for d in sorted(DOMAINS) if d.lower() in pasted_list]
        st.session_state["DOMAINS_SELECTED"] = valid
    else:
        st.session_state["DOMAINS_SELECTED"] = []

    DOMAINS_SELECTED = st.multiselect(
        "Domains",
        sorted(DOMAINS),
        default=st.session_state.get("DOMAINS_SELECTED", []),
    )
with c3:
    DP_OPTIONS = sorted([p for p in PARTNERS.keys() if p.lower() not in ("account manager list", "summary")])
    DP_SELECTED = st.multiselect("Demand Partners", ["All"] + DP_OPTIONS)
    if "All" in DP_SELECTED:
        DP_SELECTED = DP_OPTIONS
with c4:
    integration_filter = st.selectbox("Integration Type", ["All", "Prebid", "VAST"])


def filtered_domains():
    if "DOMAINS_SELECTED" in st.session_state and st.session_state["DOMAINS_SELECTED"]:
        return st.session_state["DOMAINS_SELECTED"]
    if DOMAINS_SELECTED:
        return DOMAINS_SELECTED
    if AM_SELECTED:
        return [d for d, am in DOMAIN_TO_AM.items() if am == AM_SELECTED]
    return sorted(DOMAINS)


# ---------- Validation ----------
if st.button("Validate", type="primary"):
    doms = filtered_domains()
    if not doms:
        st.warning("No matching domains found.")
    else:
        with st.spinner("🔍 Checking ads.txt..."):
            summary_rows = []
            all_present_lines = []
            all_missing_lines = []

            for dom in doms:
                live_lines = set(fetch_ads_txt(dom))
                am = DOMAIN_TO_AM.get(dom, "")
                filtered_partners = []

                # Filter demand partners
                if DP_SELECTED:
                    for dp in DP_SELECTED:
                        dp_data = PARTNERS.get(dp, {})
                        integ = (dp_data.get("integration") or "").lower()
                        if integration_filter != "All" and integ != integration_filter.lower():
                            continue
                        filtered_partners.append((dp, dp_data, integ))
                elif integration_filter in ["Prebid", "VAST"]:
                    for dp, dp_data in PARTNERS.items():
                        integ = (dp_data.get("integration") or "").lower()
                        if integ == integration_filter.lower():
                            filtered_partners.append((dp, dp_data, integ))
                else:
                    filtered_partners = [(dp, dp_data, dp_data.get("integration", "")) for dp, dp_data in PARTNERS.items()]

                # Compute lines
                for dp, dp_data, integ in filtered_partners:
                    ref = set(dp_data.get("lines", []))
                    present = sorted(ref & live_lines)
                    missing = sorted(ref - live_lines)
                    first_line = dp_data["lines"][0] if dp_data.get("lines") else None
                    first_line_present = first_line in live_lines if first_line else False

                    summary_rows.append({
                        "Domain": dom,
                        "Account Manager": am,
                        "Demand Partner": dp,
                        "Integration": integ.capitalize() if integ else "N/A",
                        "Present Count": len(present),
                        "Missing Count": len(missing),
                        "First Line": "✅" if first_line_present else "❌"
                    })

                    all_present_lines.extend(present)
                    all_missing_lines.extend(missing)

        # --- Summary Table ---
        if summary_rows:
            st.subheader("📊 Validation Summary")
            df_sum = pd.DataFrame(summary_rows)
            st.dataframe(df_sum, use_container_width=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as w:
                df_sum.to_excel(w, index=False, sheet_name="Summary")
            st.download_button(
                "⬇️ Download Summary (Excel)",
                data=buf.getvalue(),
                file_name="ads_txt_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        # --- Combined Present & Missing Lines ---
        st.markdown("---")
        st.subheader("🧾 Combined Present & Missing Lines")

        col1, col2 = st.columns(2)
        with col1:
            st.markdown("**Present Lines**")
            present_text = "\n".join(sorted(set(all_present_lines))) if all_present_lines else "None"
            st.text_area("", present_text, height=200, key="combined_present")
            st.download_button(
                "⬇️ Download Present Lines",
                data=present_text.encode("utf-8"),
                file_name="present_lines.txt",
                mime="text/plain",
            )

        with col2:
            st.markdown("**Missing Lines**")
            missing_text = "\n".join(sorted(set(all_missing_lines))) if all_missing_lines else "None"
            st.text_area("", missing_text, height=200, key="combined_missing")
            st.download_button(
                "⬇️ Download Missing Lines",
                data=missing_text.encode("utf-8"),
                file_name="missing_lines.txt",
                mime="text/plain",
            )

if SKIPPED:
    st.warning(f"⚠️ Skipped sheets: {', '.join(SKIPPED)}")
