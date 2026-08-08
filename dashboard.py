import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import datetime
import os
import json
import base64

# ========== تنظیمات صفحه ==========
st.set_page_config(
    page_title="داشبورد عملکرد فروشگاه‌های پاما",
    page_icon="🏪",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ========== لود کردن رمزهای عبور ==========
PASSWORD_FILE = "passwords.json"

def load_passwords():
    if os.path.exists(PASSWORD_FILE):
        with open(PASSWORD_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

def save_passwords(passwords):
    with open(PASSWORD_FILE, 'w', encoding='utf-8') as f:
        json.dump(passwords, f, ensure_ascii=False, indent=2)

# ========== لیست فروشگاه‌ها با کدهای واقعی ==========
STORES = {
   10001: {"name": "پاما تهران فاطمي"},
    10002: {"name": "پاما تهران اميرآباد"},
    10003: {"name": "پاما تهران تهرانپارس"},
    10004: {"name": "پاما تهران باملند"},
    10005: {"name": "پاما تهران پيروزي"},
    10006: {"name": "پاما تهران سيدخندان"},
    10007: {"name": "پاما تهران نازي آباد"},
    10009: {"name": "پاما تهران نارمک"},
    10010: {"name": "پاما تهران مگامال"},
    10012: {"name": "پاما البرز کرج اکومال"},
    10013: {"name": "پاما يزد تيمسار فلاحي"},
    10014: {"name": "پاما لرستان بروجرد ديپلمات سنتر"},
    10016: {"name": "پاما تهران هروي سنتر"},
    10018: {"name": "پاما مازندران بابلسر"},
    10023: {"name": "پاما کرمان سيرجان زيگورات سنتر"},
    10024: {"name": "پاما مازندران ساري فرهنگ"},
    10025: {"name": "پاما آذربایجان غربی اروميه شيخ تپه"},
    10027: {"name": "پاما گيلان لاهيجان خزر"},
    10032: {"name": "پاما تهران تيراژه 2"},
    10033: {"name": "پاما تهران بام نيايش"},
    10035: {"name": "پاما گيلان رشت توحيد"},
    10036: {"name": "پاما کرمانشاه مجتمع ليليوم"},
    10040: {"name": "پاما آذربایجان غربی اروميه سيتاديوم"},
    10045: {"name": "پاما اصفهان کاشان مال"},
    10047: {"name": "پاما قزوين بوعلي"},
    10048: {"name": "پاما لرستان خرم آباد مطهري"},
    10049: {"name": "پاما مازندران رامسر خلعتبري"},
    10050: {"name": "پاما خوزستان اهواز پارک سنتر"},
    10051: {"name": "پاما خراسان رضوي مشهد دانشگاه"},
    10052: {"name": "پاما مازندران آمل قائم"},
    10053: {"name": "پاما اردبيل دانش"},
    10054: {"name": "پاما گيلان بندرانزلي هپي مارت"},
    10055: {"name": "پاما گيلان تالش امام خميني"},
    10056: {"name": "پاما خراسان رضوي مشهد جهان نما"},
    10082: {"name": "پاما اينترنتي"},
    10084: {"name": "پاما آذربايجان شرقي تبريز آبرسان"},
    10085: {"name": "پاما کرمان کرمان مال"},
    10086: {"name": "پاما فارس شيراز پين پلازا"},
}

# بارگذاری رمزهای عبور
passwords = load_passwords()
for store_id in STORES.keys():
    if str(store_id) not in passwords:
        passwords[str(store_id)] = "12345"
save_passwords(passwords)

ADMIN_USER = "admin"
ADMIN_PASS = "admin123"
EXCEL_FILE = "فروش 1.xlsx"

# ========== CSS سفارشی با پس‌زمینه بلک ==========
def load_css():
    st.markdown("""
    <style>
        /* کل صفحه */
        .stApp {
            background-color: #778899 !important;
        }
        .main {
            background-color: #778899 !important;
        }
        .block-container {
            background-color: #d1d3da !important;
            padding: 2rem !important;
        }
        /* سایدبار */
        .css-1d391kg {
            background-color: #0a0a0a !important;
        }
        .sidebar-content {
            background-color: #0a0a0a !important;
        }
        /* همه متن‌ها */
        h1, h2, h3, h4, h5, h6, p, span, label, div, .stMarkdown {
            color: #6d8484 !important;
            font-b nazanin: 400 !important;
        }
        h1 {
            font-weight: 700 !important;
            font-size: 2.5rem !important;
        }
        h2 {
            font-b nazanin: 600 !important;
        }
        /* کارت‌های متریک */
        .stMetric {
            background-color: #d1dada !important;
            border: 1px solid #d1dada !important;
            border-radius: 12px !important;
            padding: 15px !important;
        }
        .stMetric label {
            color: #d1dada !important;
            font-b titr: 500 !important;
        }
        .stMetric .stMetricValue {
            color:  !important;
            font-weight: 700 !important;
            font-size: 28px !important;
        }
        /* دکمه‌ها */
        .stButton button {
            background-color: #015581 !important;
            color: #6d8484 !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            border: none !important;
            padding: 0.5rem 1rem !important;
        }
        .stButton button:hover {
            background-color: #015581 !important;
            transform: scale(1.02);
        }
        /* جدول */
        .dataframe {
            background-color: #6d8484 !important;
            border-radius: 12px !important;
            border: 1px solid #6d8484 !important;
        }
        .dataframe th {
            background-color: #6d8484 !important;
            color: #6d8484 !important;
            font-b titr: 600 !important;
        }
        .dataframe td {
            color: #6d8484 !important;
        }
        /* ورودی‌ها */
        .stTextInput input, .stSelectbox select, .stTextArea textarea {
            background-color: #1a1a1a !important;
            color: #6d8484 !important;
            border: 1px solid #6d8484 !important;
            border-radius: 8px !important;
        }
        .stTextInput input:focus, .stSelectbox select:focus {
            border-color: #f1c40f !important;
        }
        /* رادیو */
        .stRadio label {
            color: #6d8484 !important;
        }
        /* اسکرول بار */
        ::-webkit-scrollbar {
            width: 8px;
        }
        ::-webkit-scrollbar-track {
            background: #6d8484;
        }
        ::-webkit-scrollbar-thumb {
            background: #f1c40f;
            border-radius: 10px;
        }
        /* هشدارها */
        .stAlert {
            background-color: #1a1a1a !important;
            border-left: 4px solid #f1c40f !important;
        }
        .stAlert p {
            color: #ffffff !important;
        }
        /* اکسپندر */
        .streamlit-expanderHeader {
            background-color: #1a1a1a !important;
            color: #6d8484 !important;
            border-radius: 10px !important;
        }
        .streamlit-expanderContent {
            background-color: #0d0d0d !important;
        }
    </style>
    """, unsafe_allow_html=True)

def get_base64_image(image_path):
    if os.path.exists(image_path):
        with open(image_path, "rb") as f:
            return base64.b64encode(f.read()).decode()
    return None

# ========== تابع خواندن داده ==========
@st.cache_data(ttl=3600)
def load_and_process_data(file_path=EXCEL_FILE):
    if not os.path.exists(file_path):
        return None
    df_sales = pd.read_excel(file_path, sheet_name=0)
    df_target = pd.read_excel(file_path, sheet_name=1)
    df_sales['فروش کلی'] = (
        df_sales['فروش خالص'] + 
        df_sales['مالیات'] - 
        (df_sales['بن فروش'] / 2) + 
        (df_sales['بن هدیه'] / 2)
    )
    store_summary = df_sales.groupby(['کد فروشگاه', 'نام فروشگاه'], as_index=False)['فروش کلی'].sum()
    merged = store_summary.merge(df_target, on='نام فروشگاه', how='left')
    merged['درصد دستیابی'] = (merged['فروش کلی'] / merged['تارگت']) * 100
    merged['درصد دستیابی'] = merged['درصد دستیابی'].round(1)
    def get_status(p):
        if p >= 100: return "🟢 عالی"
        elif p >= 80: return "🟡 خوب"
        elif p >= 60: return "🟠 قابل قبول"
        else: return "🔴 نیاز به توجه"
    merged['وضعیت'] = merged['درصد دستیابی'].apply(get_status)
    return merged

# ========== صفحه ورود ==========
def login():
    load_css()
    st.title("🏪 داشبورد عملکرد فروشگاه‌های پاما")
    logo_base64 = get_base64_image("logo.png")
    if logo_base64:
        st.markdown(f"""
        <div style="text-align: center; margin-bottom: 20px;">
            <img src="data:image/png;base64,{logo_base64}" style="height: 80px;">
        </div>
        """, unsafe_allow_html=True)
    if not os.path.exists(EXCEL_FILE):
        st.error(f"⚠️ فایل {EXCEL_FILE} یافت نشد!")
        return
    last_update = datetime.fromtimestamp(os.path.getmtime(EXCEL_FILE))
    st.caption(f"📅 آخرین به‌روزرسانی: {last_update.strftime('%Y/%m/%d %H:%M')}")
    col1, col2, col3 = st.columns([1,2,1])
    with col2:
        role = st.radio("نوع کاربری:", ["🛒 شعبه", "👑 ادمین"], horizontal=True)
        if role == "👑 ادمین":
            username = st.text_input("👤 نام کاربری ادمین:")
            password = st.text_input("🔑 رمز عبور:", type="password")
            if st.button("🔓 ورود به پنل ادمین", use_container_width=True):
                if username == ADMIN_USER and password == ADMIN_PASS:
                    st.session_state['logged_in'] = True
                    st.session_state['role'] = 'admin'
                    st.rerun()
                else:
                    st.error("❌ نام کاربری یا رمز عبور اشتباه است!")
        else:
            store_id = st.selectbox("🏢 انتخاب فروشگاه:", list(STORES.keys()), format_func=lambda x: STORES[x]["name"])
            password = st.text_input("🔑 رمز عبور:", type="password", placeholder="رمز پیش‌فرض: 12345")
            col1, col2 = st.columns(2)
            with col1:
                if st.button("🔓 ورود به شعبه", use_container_width=True):
                    stored_pass = passwords.get(str(store_id), "12345")
                    if password == stored_pass:
                        st.session_state['logged_in'] = True
                        st.session_state['role'] = 'store'
                        st.session_state['store_id'] = store_id
                        st.rerun()
                    else:
                        st.error("❌ رمز عبور اشتباه است!")
            with col2:
                if st.button("🔑 تغییر رمز", use_container_width=True):
                    st.session_state['change_password'] = True
                    st.session_state['change_store_id'] = store_id
                    st.rerun()

def change_password_page():
    load_css()
    st.title("🔑 تغییر رمز عبور")
    store_id = st.session_state['change_store_id']
    store_name = STORES[store_id]["name"]
    st.write(f"در حال تغییر رمز برای: **{store_name}**")
    new_pass = st.text_input("رمز عبور جدید:", type="password")
    confirm_pass = st.text_input("تکرار رمز عبور:", type="password")
    col1, col2 = st.columns(2)
    with col1:
        if st.button("✅ تایید", use_container_width=True):
            if new_pass and new_pass == confirm_pass:
                passwords[str(store_id)] = new_pass
                save_passwords(passwords)
                st.success("✅ رمز عبور با موفقیت تغییر کرد!")
                st.session_state['change_password'] = False
                st.rerun()
            else:
                st.error("❌ رمزها مطابقت ندارند یا خالی هستند!")
    with col2:
        if st.button("🔙 بازگشت", use_container_width=True):
            st.session_state['change_password'] = False
            st.rerun()

def show_dashboard(df, store_id=None, is_admin=False):
    load_css()
    if is_admin:
        st.title("👑 پنل مدیریت - عملکرد کلی همه فروشگاه‌ها")
        display_df = df.copy()
        with st.expander("📤 آپلود فایل جدید (تغییر ماه)"):
            uploaded_file = st.file_uploader("فایل اکسل جدید را انتخاب کنید", type=['xlsx'])
            if uploaded_file:
                with open(EXCEL_FILE, "wb") as f:
                    f.write(uploaded_file.getbuffer())
                st.success("✅ فایل با موفقیت آپلود شد!")
                st.cache_data.clear()
                st.rerun()
    else:
        store_name = STORES[store_id]["name"]
        st.title(f"🏪 {store_name}")
        display_df = df[df['کد فروشگاه'] == store_id]
        if display_df.empty:
            st.warning(f"⚠️ داده‌ای برای {store_name} یافت نشد.")
            return
    col1, col2 = st.columns([3,1])
    with col2:
        if st.button("🚪 خروج", use_container_width=True):
            st.session_state['logged_in'] = False
            st.rerun()
    total_sales = display_df['فروش کلی'].sum()
    total_target = display_df['تارگت'].sum()
    avg_percent = display_df['درصد دستیابی'].mean()
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("💰 کل فروش", f"{total_sales:,.0f} ریال")
    col2.metric("🎯 کل تارگت", f"{total_target:,.0f} ریال")
    col3.metric("📊 میانگین درصد دستیابی", f"{avg_percent:.1f}%")
    col4.metric("🏢 تعداد فروشگاه‌ها", len(display_df))
    if avg_percent < 60:
        st.error(f"🔴 هشدار! میانگین دستیابی فقط {avg_percent:.1f}% است!")
    elif avg_percent < 80:
        st.warning(f"⚠️ میانگین دستیابی {avg_percent:.1f}% است.")
    else:
        st.success(f"✅ عملکرد کلی خوب است! میانگین {avg_percent:.1f}%")
    st.subheader("📋 جدول عملکرد")
    show_df = display_df[['نام فروشگاه', 'فروش کلی', 'تارگت', 'درصد دستیابی', 'وضعیت']].copy()
    show_df['فروش کلی'] = show_df['فروش کلی'].apply(lambda x: f"{x:,.0f}")
    show_df['تارگت'] = show_df['تارگت'].apply(lambda x: f"{x:,.0f}")
    show_df['درصد دستیابی'] = show_df['درصد دستیابی'].apply(lambda x: f"{x:.1f}%")
    st.dataframe(show_df, use_container_width=True, hide_index=True)
    st.subheader("📊 مقایسه درصد دستیابی")
    fig = px.bar(display_df, x='نام فروشگاه', y='درصد دستیابی', color='وضعیت',
                 title="درصد دستیابی فروشگاه‌ها",
                 labels={'درصد دستیابی': 'درصد دستیابی (%)', 'نام فروشگاه': 'فروشگاه'},
                 text='درصد دستیابی',
                 color_discrete_map={'🟢 عالی':'#2ecc71','🟡 خوب':'#f1c40f','🟠 قابل قبول':'#e67e22','🔴 نیاز به توجه':'#e74c3c'})
    fig.update_traces(texttemplate='%{text:.1f}%', textposition='outside')
    fig.add_hline(y=100, line_dash="dash", line_color="red", annotation_text="🎯 تارگت")
    fig.update_layout(xaxis_tickangle=-45, font=dict(family="Vazirmatn"), paper_bgcolor='#000000', plot_bgcolor='#0d0d0d', font_color='#ffffff')
    st.plotly_chart(fig, use_container_width=True)
    st.subheader("📈 مقایسه فروش و تارگت")
    fig2 = px.bar(display_df, x='نام فروشگاه', y=['فروش کلی', 'تارگت'], barmode='group',
                  title="فروش واقعی در مقابل تارگت",
                  labels={'value': 'ریال', 'variable': 'شاخص', 'نام فروشگاه': 'فروشگاه'},
                  text_auto=True,
                  color_discrete_map={'فروش کلی':'#3498db','تارگت':'#e74c3c'})
    fig2.update_traces(texttemplate='%{value:,.0f}', textposition='outside')
    fig2.update_layout(xaxis_tickangle=-45, font=dict(family="Vazirmatn"), paper_bgcolor='#000000', plot_bgcolor='#0d0d0d', font_color='#ffffff')
    st.plotly_chart(fig2, use_container_width=True)

# ========== اجرای اصلی ==========
if 'change_password' in st.session_state and st.session_state['change_password']:
    change_password_page()
elif 'logged_in' not in st.session_state:
    st.session_state['logged_in'] = False

if st.session_state.get('logged_in', False):
    df = load_and_process_data()
    if df is None:
        st.error("⚠️ خطا در خواندن فایل اکسل!")
    elif st.session_state['role'] == 'admin':
        show_dashboard(df, is_admin=True)
    else:
        show_dashboard(df, store_id=st.session_state['store_id'], is_admin=False)
else:
    if not st.session_state.get('change_password', False):
        login()