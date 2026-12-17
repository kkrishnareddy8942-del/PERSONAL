import base64
import io
import re
from datetime import datetime, timedelta
import requests
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Krishna's Daily Loan & Collection Desk", layout="wide")

st.markdown("""
<style>
    .stApp {
        background: linear-gradient(135deg, #0b1120 0%, #111827 100%);
        color: #f8fafc;
    }
    div[data-testid="stMetric"] {
        background: rgba(255, 255, 255, 0.05);
        border: 1px solid rgba(255, 255, 255, 0.12);
        border-radius: 14px;
        padding: 14px 18px;
    }
</style>
""", unsafe_allow_html=True)

def check_password():
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
    if st.session_state.authenticated:
        return True

    st.title("🔒 Krishna's Loan Desk — Login")
    pwd = st.text_input("Enter Access Password", type="password")
    if st.button("Unlock Dashboard"):
        if pwd == st.secrets.get("APP_PASSWORD", ""):
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("తప్పు పాస్‌వర్డ్! మళ్ళీ ప్రయత్నించు.")
    return False

if not check_password():
    st.stop()

ACCOUNTS = {}
if "KADAPA_1_URL" in st.secrets and st.secrets["KADAPA_1_URL"]:
    ACCOUNTS["Kadapa 1"] = st.secrets["KADAPA_1_URL"]
if "KADAPA_2_URL" in st.secrets and st.secrets["KADAPA_2_URL"]:
    ACCOUNTS["Kadapa 2"] = st.secrets["KADAPA_2_URL"]

for idx in range(3, 10):
    key = f"KADAPA_{idx}_URL"
    if key in st.secrets and st.secrets[key]:
        ACCOUNTS[f"Kadapa {idx}"] = st.secrets[key]

with st.sidebar:
    st.header("🏦 Select Account")
    if not ACCOUNTS:
        st.error("secrets.toml లో అకౌంట్ లింక్స్ కనిపించలేదు.")
        st.stop()

    selected_acc_name = st.selectbox(
        "అకౌంట్ ఎంచుకో / సెర్చ్ చేయి",
        options=list(ACCOUNTS.keys()),
        index=0
    )

    if st.button("🔄 Refresh Live Data", use_container_width=True):
        st.cache_data.clear()

    st.divider()
    uploaded_file = st.file_uploader("లేదా Local .xlsx ఫైల్ (Backup)", type=["xlsx"])

    if st.button("🚪 Lock / Logout", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

st.title(f"📊 {selected_acc_name} — Daily Loan & Collection Desk")
st.caption("100% Read-Only • OneDrive Excel షీట్‌కు ఎలాంటి మార్పులు జరగవు")

def build_onedrive_candidate_urls(url: str):
    url = url.strip()
    candidates = []

    # 1. Microsoft Graph / OneDrive Personal Base64 Sharing API
    b64 = base64.urlsafe_b64encode(url.encode("utf-8")).decode("utf-8").rstrip("=")
    encoded_share_id = f"u!{b64}"
    candidates.append(f"https://api.onedrive.com/v1.0/shares/{encoded_share_id}/root/content")

    # 2. Direct download query on original link
    sep = "&" if "?" in url else "?"
    candidates.append(f"{url}{sep}download=1")

    # 3. Follow redirect and try OneDrive download / embed->download swap
    try:
        r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15, allow_redirects=True)
        final_url = r.url
        if "embed" in final_url:
            candidates.append(final_url.replace("embed", "download"))
        sep2 = "&" if "?" in final_url else "?"
        candidates.append(f"{final_url}{sep2}download=1")
    except Exception:
        pass

    return candidates


def find_sheet(xl, target_name):
    target = target_name.strip().upper()
    for name in xl.sheet_names:
        if name.strip().upper() == target:
            return name
    return None

@st.cache_data(ttl=60)
def fetch_and_load_url(url: str):
    headers = {"User-Agent": "Mozilla/5.0"}
    last_err = "ఫైల్ డౌన్‌లోడ్ అవ్వలేదు."
    for candidate in build_onedrive_candidate_urls(url):
        try:
            resp = requests.get(candidate, headers=headers, timeout=20, allow_redirects=True)
            # Check for valid .xlsx zip signature (PK\x03\x04)
            if resp.status_code == 200 and resp.content[:2] == b"PK":
                xl = pd.ExcelFile(io.BytesIO(resp.content), engine="openpyxl")
                coll_sheet = find_sheet(xl, "COLLECTION")
                data_sheet = find_sheet(xl, "DATA")
                if coll_sheet is None:
                    return None, None, f"ఈ ఫైల్‌లో 'COLLECTION' షీట్ లేదు. ఉన్న షీట్ పేర్లు: {xl.sheet_names}"
                coll_df = pd.read_excel(xl, sheet_name=coll_sheet, header=None)
                data_df = pd.read_excel(xl, sheet_name=data_sheet, header=None) if data_sheet else None
                return coll_df, data_df, None
            else:
                last_err = f"OneDrive నుండి Excel బదులు వెబ్ పేజీ వచ్చింది (Status {resp.status_code}). షేర్ సెట్టింగ్ 'Anyone with the link can view' ఉందో చెక్ చేయి."
        except Exception as e:
            last_err = str(e)
    return None, None, last_err

@st.cache_data(ttl=60)
def load_uploaded_bytes(file_bytes: bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    coll_sheet = find_sheet(xl, "COLLECTION")
    data_sheet = find_sheet(xl, "DATA")
    if coll_sheet is None:
        st.error(f"ఈ ఫైల్‌లో 'COLLECTION' షీట్ లేదు. ఉన్న షీట్ పేర్లు: {xl.sheet_names}")
        st.stop()
    coll_df = pd.read_excel(xl, sheet_name=coll_sheet, header=None)
    data_df = pd.read_excel(xl, sheet_name=data_sheet, header=None) if data_sheet else None
    return coll_df, data_df


def parse_entry(val):
    if pd.isna(val):
        return 0.0, 0.0, 0.0, False
    s = str(val).strip().upper().replace(",", "")
    if not s or s == "NAN":
        return 0.0, 0.0, 0.0, False

    collected = 0.0
    cleared_amt = 0.0
    given_s = 0.0
    is_cleared = False

    parts = [p.strip() for p in s.split("+") if p.strip()]
    for part in parts:
        nums = re.findall(r"\d+(?:\.\d+)?", part)
        amt = float(nums[0]) if nums else 0.0
        if part.startswith("S"):
            given_s += amt
        elif part.startswith("C"):
            collected += amt
            cleared_amt += amt
            is_cleared = True
        else:
            collected += amt

    return collected, cleared_amt, given_s, is_cleared

coll_df, data_df = None, None
if uploaded_file is not None:
    coll_df, data_df = load_uploaded_bytes(uploaded_file.read())
else:
    coll_df, data_df, err_msg = fetch_and_load_url(ACCOUNTS[selected_acc_name])
    if coll_df is None:
        st.error(f"{selected_acc_name} Load Error: {err_msg}")
        st.stop()

date_cols = []
for col_idx in range(3, coll_df.shape[1]):
    raw_dt = coll_df.iloc[1, col_idx]
    parsed_dt = pd.to_datetime(raw_dt, errors="coerce", dayfirst=True)
    if pd.notna(parsed_dt):
        date_cols.append((col_idx, parsed_dt.date()))

if not date_cols:
    st.error("COLLECTION షీట్ Row 2 (D2 నుండి) లో సరైన తేదీలు కనిపించలేదు.")
    st.stop()

date_cols.sort(key=lambda x: x[1])
available_dates = list(reversed([d[1] for d in date_cols]))

today_dt = datetime.now().date()
default_idx = 0
for i, d in enumerate(available_dates):
    if d <= today_dt:
        default_idx = i
        break

top_c1, top_c2 = st.columns([1.5, 2.5])
selected_date = top_c1.selectbox(
    "📅 రిపోర్ట్ చూడాల్సిన తేదీ ఎంచుకో (Cleared & Given కోసం)",
    options=available_dates,
    index=default_idx,
    format_func=lambda d: d.strftime("%d-%m-%Y")
)
area_filter = top_c2.text_input("📍 Area Code ఫిల్టర్ (ఖాళీగా వదిలేస్తే అన్నీ వస్తాయి)", placeholder="ఉదా: KDP")

sel_date_str = selected_date.strftime("%d-%m-%Y")
sel_col_idx = next(idx for idx, dt in date_cols if dt == selected_date)

data_lookup = {}
if data_df is not None:
    for r in range(data_df.shape[0]):
        area = str(data_df.iloc[r, 0]).strip() if pd.notna(data_df.iloc[r, 0]) else ""
        sno = str(data_df.iloc[r, 1]).strip() if pd.notna(data_df.iloc[r, 1]) else ""
        if sno.endswith(".0"):
            sno = sno[:-2]
        if area and sno and area.lower() != "nan":
            loan_val = pd.to_numeric(data_df.iloc[r, 4], errors="coerce")
            paid_val = pd.to_numeric(data_df.iloc[r, 5], errors="coerce")
            bal_val = pd.to_numeric(data_df.iloc[r, 6], errors="coerce")
            days_val = pd.to_numeric(data_df.iloc[r, 8], errors="coerce")

            loan_amt = 0.0 if pd.isna(loan_val) else float(loan_val)
            paid_amt = 0.0 if pd.isna(paid_val) else float(paid_val)
            bal_amt = max(0.0, loan_amt - paid_amt) if pd.isna(bal_val) else float(bal_val)
            days_int = 0 if pd.isna(days_val) else int(days_val)
            prog = str(data_df.iloc[r, 7]).strip() if pd.notna(data_df.iloc[r, 7]) else ""

            data_lookup[(area, sno)] = {
                "Balance": bal_amt,
                "Progress": prog,
                "Days": days_int
            }

max_row = min(429, coll_df.shape[0])
cleared_today = []
given_today = []
stopped_7d = []

recent_7_cols = [idx for idx, dt in date_cols if (selected_date - timedelta(days=7)) < dt <= selected_date]

day_total_coll = 0.0
day_total_given = 0.0

for r in range(2, max_row):
    area = str(coll_df.iloc[r, 0]).strip() if pd.notna(coll_df.iloc[r, 0]) else ""
    sno = str(coll_df.iloc[r, 1]).strip() if pd.notna(coll_df.iloc[r, 1]) else ""
    if sno.endswith(".0"):
        sno = sno[:-2]

    if not area or not sno or area.lower() == "nan" or sno.lower() == "nan" or "TOTAL" in area.upper():
        continue
    if area_filter.strip() and area_filter.strip().upper() not in area.upper():
        continue

    prev_val = pd.to_numeric(coll_df.iloc[r, 2], errors="coerce")
    prev_bal = 0.0 if pd.isna(prev_val) else float(prev_val)

    cell_val = coll_df.iloc[r, sel_col_idx]
    coll_amt, clr_amt, giv_amt, is_clr = parse_entry(cell_val)

    day_total_coll += coll_amt
    day_total_given += giv_amt

    info = data_lookup.get((area, sno), {})
    rem_bal = info.get("Balance", None)
    days_elapsed = info.get("Days", None)
    prog_status = info.get("Progress", "")

    if is_clr:
        cleared_today.append({
            "Area": area,
            "S.No": sno,
            "Cleared (₹)": clr_amt,
            "Entry": str(cell_val).strip(),
            "Days": days_elapsed if days_elapsed is not None else "-"
        })

    if giv_amt > 0:
        given_today.append({
            "Area": area,
            "S.No": sno,
            "Given (₹)": giv_amt,
            "Entry": str(cell_val).strip()
        })

    has_recent_pay = False
    last_paid_dt = None
    total_coll_all_days = prev_bal
    total_given_all_days = 0.0

    for c_idx, dt in date_cols:
        if dt <= selected_date:
            c_v, _, g_v, _ = parse_entry(coll_df.iloc[r, c_idx])
            total_coll_all_days += c_v
            total_given_all_days += g_v
            if c_v > 0:
                last_paid_dt = dt
                if c_idx in recent_7_cols:
                    has_recent_pay = True

    est_balance = rem_bal if rem_bal is not None else max(0.0, total_given_all_days - total_coll_all_days)
    is_closed = (prog_status.upper() == "PAID") or (est_balance <= 0 and total_given_all_days > 0)

    if not is_closed and est_balance > 0 and not has_recent_pay:
        stopped_7d.append({
            "Area": area,
            "S.No": sno,
            "Pending Balance (₹)": est_balance,
            "Last Paid Date": last_paid_dt.strftime("%d-%m-%Y") if last_paid_dt else "No Payment Yet",
            "Days Elapsed": days_elapsed if days_elapsed is not None else "-"
        })

m1, m2, m3, m4 = st.columns(4)
m1.metric(f"Collection ({sel_date_str})", f"₹{day_total_coll:,.0f}")
m2.metric(f"Cleared Accounts ({sel_date_str})", f"{len(cleared_today)}")
m3.metric(f"Payments Given ({sel_date_str})", f"₹{day_total_given:,.0f} ({len(given_today)})")
m4.metric("Past 7 Days Stopped", f"{len(stopped_7d)}")

st.divider()

compact_col_cfg = {
    "S.No": st.column_config.TextColumn("S.No", width="small"),
    "Area": st.column_config.TextColumn("Area", width="small"),
}

col_left, col_right = st.columns(2)

with col_left:
    st.subheader(f"✅ 1. ఈరోజు క్లియర్ చేసినవారు ({sel_date_str})")
    if cleared_today:
        st.dataframe(pd.DataFrame(cleared_today), use_container_width=True, hide_index=True, column_config=compact_col_cfg)
    else:
        st.info("ఈ తేదీన 'C' క్లియరెన్స్ ఎంట్రీలు లేవు.")

with col_right:
    st.subheader(f"💸 2. ఈరోజు కొత్త పేమెంట్ ఇచ్చినవారు ({sel_date_str})")
    if given_today:
        st.dataframe(pd.DataFrame(given_today), use_container_width=True, hide_index=True, column_config=compact_col_cfg)
    else:
        st.info("ఈ తేదీన 'S' పేమెంట్ ఇచ్చిన ఎంట్రీలు లేవు.")

st.divider()

st.subheader("🚨 3. గత 7 రోజులుగా పేమెంట్ ఆగిపోయినవారు (Past 1 Week Stopped Payments)")
if stopped_7d:
    st.dataframe(pd.DataFrame(stopped_7d), use_container_width=True, hide_index=True, column_config=compact_col_cfg)
else:
    st.success("గత 7 రోజుల్లో యాక్టివ్ కస్టమర్లు అందరూ రెగ్యులర్‌గా కడుతున్నారు!")
