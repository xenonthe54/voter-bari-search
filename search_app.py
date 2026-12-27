import os
import re
import openpyxl
import pandas as pd
import streamlit as st

# ==========================================
# ১. পেজ কনফিগারেশন ও মডার্ন স্টাইল
# ==========================================
st.set_page_config(
    page_title="বাড়ি ভিত্তিক ভোটার সার্চ | সন্দ্বীপ পৌরসভা",
    page_icon="🏠",
    layout="wide"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;500;600;700&display=swap');
    html, body, [class*="css"] { font-family: 'Hind Siliguri', sans-serif; }
    .hero-box {
        background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 60%, #2563EB 100%);
        padding: 1.8rem 2rem;
        border-radius: 16px;
        color: #FFFFFF !important;
        margin-bottom: 1.5rem;
    }
    .hero-box h1 { margin: 0 0 0.3rem 0; font-size: 2rem; color: #FFFFFF !important; }
    .hero-box p { margin: 0; color: #DBEAFE !important; font-size: 1rem; }
    .voter-card {
        background: #FFFFFF;
        color: #0F172A !important;
        border: 1px solid #CBD5E1;
        border-left: 4px solid #2563EB;
        border-radius: 10px;
        padding: 0.9rem 1.1rem;
        margin-bottom: 0.7rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08);
    }
    .voter-card b {
        color: #0F172A !important;
    }
    .voter-card.highlight {
        background: #EFF6FF;
        color: #0F172A !important;
        border-left: 5px solid #1D4ED8;
    }
    .stat-pill {
        background: #F1F5F9;
        color: #0F172A !important;
        border-radius: 10px;
        padding: 0.7rem 1rem;
        text-align: center;
        border: 1px solid #CBD5E1;
        margin-bottom: 0.5rem;
    }
    .stat-pill b, .stat-pill h3 {
        color: #0F172A !important;
        margin: 0.2rem 0;
    }
</style>
""", unsafe_allow_html=True)
# ==========================================
# ২. বাংলা <-> ইংরেজি সংখ্যা কনভার্টার
# ==========================================
BN_TO_EN = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")

def normalize_serial(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = s.translate(BN_TO_EN)
    s = re.sub(r"[^0-9]", "", s)
    return s.lstrip("0") or ("0" if s == "0" else "")

# ==========================================
# ৩. এক্সেল ফাইল পার্সার (Raw + Print-Ready Book উভয়ই)
# ==========================================
def parse_voter_list_sheet(ws):
    """Print-Ready Book এর 'Voter List' শিট থেকে ভোটার ও বাড়ির তথ্য বের করা"""
    records = []
    current_house = ""
    current_gender = ""
    for row in ws.iter_rows(values_only=True):
        for cell_val in row:
            if not cell_val or not isinstance(cell_val, str):
                continue
            txt = cell_val.strip()
            if "বাড়ি:" in txt and "|" in txt:
                current_house = txt.split("বাড়ি:", 1)[1].split("|")[0].strip()
            elif "পুরুষ ভোটার তালিকা" in txt:
                current_gender = "পুরুষ"
            elif "মহিলা ভোটার তালিকা" in txt:
                current_gender = "মহিলা"
            elif "নাম:" in txt and ("ভোটার নং:" in txt or "ভাটার নং:" in txt):
                lines = [l.strip() for l in txt.split("\n") if l.strip()]
                rec = {
                    "সঠিক বাড়ির নাম": current_house,
                    "লিঙ্গ": current_gender,
                    "সিরিয়াল": "", "নাম": "", "ভোটার নং": "",
                    "পিতা": "", "স্বামী": "", "মাতা": "",
                    "পেশা ও জন্মতারিখ": "", "পূর্ণ ঠিকানা": ""
                }
                for l in lines:
                    if "নাম:" in l and not rec["নাম"]:
                        parts = l.split("নাম:", 1)
                        rec["সিরিয়াল"] = parts[0].replace(".", "").strip()
                        rec["নাম"] = parts[1].strip()
                    elif "ভোটার নং:" in l or "ভাটার নং:" in l:
                        rec["ভোটার নং"] = l.split("নং:", 1)[1].strip()
                    elif "পিতা:" in l:
                        rec["পিতা"] = l.split("পিতা:", 1)[1].strip()
                    elif "স্বামী:" in l:
                        rec["স্বামী"] = l.split("স্বামী:", 1)[1].strip()
                    elif "মাতা:" in l:
                        rec["মাতা"] = l.split("মাতা:", 1)[1].strip()
                    elif "পেশা:" in l or "তারিখ:" in l:
                        rec["পেশা ও জন্মতারিখ"] = l
                    elif "ঠিকানা:" in l:
                        rec["পূর্ণ ঠিকানা"] = l.split("ঠিকানা:", 1)[1].strip()
                records.append(rec)
    return pd.DataFrame(records)

@st.cache_data(show_spinner=False)
def load_ward_data(ward_num, uploaded_file=None):
    if uploaded_file is not None:
        source = uploaded_file
    else:
        path = os.path.join("data", f"ward_{ward_num}.xlsx")
        if not os.path.exists(path):
            path = os.path.join("data", f"ward_{ward_num}.xlsx.xlsx")
        if not os.path.exists(path):
            return None
        source = path

    xl = pd.ExcelFile(source)
    if "Voter List" in xl.sheet_names:
        wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
        df = parse_voter_list_sheet(wb["Voter List"])
        wb.close()
    else:
        df = pd.read_excel(source)

    if "সিরিয়াল" in df.columns:
        df["_norm_serial"] = df["সিরিয়াল"].apply(normalize_serial)
    else:
        df["_norm_serial"] = ""
    return df

# ==========================================
# ৪. হেডার ও ইনপুট সেকশন
# ==========================================
st.markdown("""
<div class="hero-box">
    <div style="font-size: 0.9rem; background: rgba(255,255,255,0.18); display: inline-block; padding: 3px 12px; border-radius: 20px; margin-bottom: 8px;">
        সন্দ্বীপ পৌরসভা • সন্দ্বীপ উপজেলা, চট্টগ্রাম
    </div>
    <h1>🏠 বাড়ি ভিত্তিক ভোটার সার্চ</h1>
    <p>ওয়ার্ড, লিঙ্গ ও যেকোনো একজন ভোটারের সিরিয়াল নম্বর দিয়ে ওই বাড়ির সকল পুরুষ ও মহিলা ভোটারদের তালিকা দেখুন।</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 📂 ডেটা ফাইল (ঐচ্ছিক)")
    st.caption("GitHub-এ `data/ward_1.xlsx` ... `ward_9.xlsx` রাখলে অটোমেটিক লোড হবে। না থাকলে এখান থেকে আপলোড করেও সার্চ করতে পারবেন।")
    uploaded_excel = st.file_uploader("যেকোনো ওয়ার্ডের Excel ফাইল আপলোড করুন", type=["xlsx"])

c1, c2, c3 = st.columns(3)
with c1:
    ward_num = st.selectbox("১. ওয়ার্ড নির্বাচন করুন", options=list(range(1, 10)), format_func=lambda x: f"{x} নং ওয়ার্ড")
with c2:
    gender = st.selectbox("২. লিঙ্গ নির্বাচন করুন", options=["পুরুষ", "মহিলা"])
with c3:
    serial_input = st.text_input("৩. ভোটারের সিরিয়াল নম্বর (নামের আগে থাকা)", placeholder="যেমন: 21 বা ০২১")

search_btn = st.button("🔍 ওই বাড়ির সবাইকে খুঁজুন", use_container_width=True, type="primary")

# ==========================================
# ৫. সার্চ ও রেজাল্ট প্রদর্শন
# ==========================================
if search_btn or serial_input:
    df = load_ward_data(ward_num, uploaded_excel)
    if df is None:
        st.warning(f"⚠️ `data/ward_{ward_num}.xlsx` ফাইলটি পাওয়া যায়নি। GitHub-এর `data/` ফোল্ডারে ফাইলটি রাখুন অথবা বাম পাশের সাইডবার থেকে Excel ফাইলটি আপলোড করুন।")
    elif not serial_input.strip():
        st.info("অনুগ্রহ করে একজন ভোটারের সিরিয়াল নম্বর লিখুন।")
    else:
        target_serial = normalize_serial(serial_input)
        match = df[(df["_norm_serial"] == target_serial) & (df["লিঙ্গ"].astype(str).str.strip() == gender)]

        if match.empty:
            st.error(f"❌ {ward_num} নং ওয়ার্ডে **{gender}** তালিকায় সিরিয়াল নম্বর **{serial_input}** খুঁজে পাওয়া যায়নি।")
        else:
            person = match.iloc[0]
            house_col = "সঠিক বাড়ির নাম" if "সঠিক বাড়ির নাম" in df.columns else "বাড়ির নাম"
            bari_name = person[house_col]
            same_bari_df = df[df[house_col] == bari_name]

            males = same_bari_df[same_bari_df["লিঙ্গ"].astype(str).str.strip() == "পুরুষ"]
            females = same_bari_df[same_bari_df["লিঙ্গ"].astype(str).str.strip() == "মহিলা"]

            st.divider()
            st.subheader(f"🏡 বাড়ি: {bari_name}")

            s1, s2, s3 = st.columns(3)
            s1.markdown(f'<div class="stat-pill"><b>মোট ভোটার</b><br><h3>{len(same_bari_df)} জন</h3></div>', unsafe_allow_html=True)
            s2.markdown(f'<div class="stat-pill"><b>পুরুষ</b><br><h3>{len(males)} জন</h3></div>', unsafe_allow_html=True)
            s3.markdown(f'<div class="stat-pill"><b>মহিলা</b><br><h3>{len(females)} জন</h3></div>', unsafe_allow_html=True)

            st.markdown("#### 🎯 আপনি যাঁকে খুঁজেছেন")
            f_or_h = f"পিতা: {person['পিতা']}" if pd.notna(person.get("পিতা")) and str(person.get("পিতা")).strip() != "" else f"স্বামী: {person.get('স্বামী', '')}"
            st.markdown(f"""
            <div class="voter-card highlight">
                <b>{person.get('সিরিয়াল', '')}. {person.get('নাম', '')}</b> ({person.get('লিঙ্গ', '')})<br>
                ভোটার নং: {person.get('ভোটার নং', '')} | {f_or_h} | মাতা: {person.get('মাতা', '')}<br>
                {person.get('পেশা ও জন্মতারিখ', '')} | ঠিকানা: {person.get('পূর্ণ ঠিকানা', '')}
            </div>
            """, unsafe_allow_html=True)

                        tab_m, tab_f = st.tabs([f"👨 পুরুষ ভোটার ({len(males)})", f"👩 মহিলা ভোটার ({len(females)})"])

            def show_group(group_df):
                for _, row in group_df.iterrows():
                    fh = f"পিতা: {row['পিতা']}" if pd.notna(row.get("পিতা")) and str(row.get("পিতা")).strip() != "" else f"স্বামী: {row.get('স্বামী', '')}"
                    st.markdown(f"""
                    <div class="voter-card">
                        <b>{row.get('সিরিয়াল', '')}. {row.get('নাম', '')}</b><br>
                        ভোটার নং: {row.get('ভোটার নং', '')} | {fh} | মাতা: {row.get('মাতা', '')}<br>
                        {row.get('পেশা ও জন্মতারিখ', '')} | ঠিকানা: {row.get('পূর্ণ ঠিকানা', '')}
                    </div>
                    """, unsafe_allow_html=True)

            with tab_m:
                if len(males) > 0:
                    show_group(males)
                else:
                    st.info("এই বাড়িতে কোনো পুরুষ ভোটার পাওয়া যায়নি।")

            with tab_f:
                if len(females) > 0:
                    show_group(females)
                else:
                    st.info("এই বাড়িতে কোনো মহিলা ভোটার পাওয়া যায়নি।")
