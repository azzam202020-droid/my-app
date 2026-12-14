import streamlit as st
import pandas as pd
import pdfplumber
import openpyxl
import re
import io
import os
from datetime import datetime

st.set_page_config(page_title="منصة إيلاف قنوان - ترحيل Trial Balance", page_icon="🏨", layout="wide")

# ==========================================
# 1. نظام تسجيل الدخول (Authentication)
# ==========================================
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    col_l, col_m, col_r = st.columns([1, 1.5, 1])
    with col_m:
        st.markdown("<br><br>", unsafe_allow_html=True)
        st.title("🔐 تسجيل الدخول للمنصة")
        st.markdown("**فندق إيلاف قنوان - مكة المكرمة**")
        with st.form("login_form"):
            username = st.text_input("اسم المستخدم (Username)")
            password = st.text_input("الرقم السري (Password)", type="password")
            submit = st.form_submit_button("دخول للمنصة", type="primary", use_container_width=True)
            
            if submit:
                if username.strip() == "Ahmedhassan" and password == "An123456":
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("❌ اسم المستخدم أو الرقم السري غير صحيح.")
    st.stop()

# ==========================================
# 2. تهيئة الذاكرة والقائمة الجانبية
# ==========================================
if "processed_days" not in st.session_state:
    st.session_state.processed_days = {}
if "cleared_days" not in st.session_state:
    st.session_state.cleared_days = set()
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

with st.sidebar:
    st.success("مرحباً، **Ahmedhassan** 👋")
    if st.button("تسجيل الخروج", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()
        
    st.divider()
    st.info("📌 **طريقة العمل اليومي:**\n1. ارفع ملف `Trial Balance.pdf` اليومي.\n2. اضغط زر الترجمة والترحيل.\n3. حمّل ملف الإكسل المحدّث.")
    
    st.divider()
    st.subheader("🧹 تفريغ أيام من الإكسل الأساسي")
    st.caption("يمسح جميع بيانات اليوم بالكامل (بما في ذلك B.TFR والبطاقات وورقة VAT) مع الحفاظ على المعادلات:")
    excel_days_to_clear = st.multiselect(
        "اختر أرقام الأيام لتفريغها بالكامل:",
        options=list(range(1, 32)),
        default=[]
    )
    if st.button("🧹 تفريغ الأيام المختارة بالكامل", use_container_width=True):
        for d in excel_days_to_clear:
            st.session_state.processed_days.pop(d, None)
            st.session_state.cleared_days.add(d)
        st.rerun()

st.title("🏨 منصة ترحيل Trial Balance إلى Income Journal")
st.markdown("ارفع ملف **Trial Balance (PDF)** اليومي، ليتم استخراج الأكواد وترجمتها وترحيلها تلقائياً إلى اليوم المطابق في ملف الإكسل.")

MASTER_XLSX = "master_income.xlsx"

def parse_trial_balance(pdf_file):
    text = ""
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text += "\n" + t

    date_match = re.search(r"Date:\s*(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})", text)
    if not date_match:
        date_match = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})", text)
    day_num = int(date_match.group(1)) if date_match else None
    full_date_str = date_match.group(0) if date_match else "غير محدد"

    def get_code_val(code):
        pattern = rf"(?:^|\n)[^\n]*\b{code}\b[^\n]*?(-?\s*[\d,]+\.\d{{2}})\s*(?:\n|$)"
        m = re.search(pattern, text)
        if m:
            return float(m.group(1).replace(" ", "").replace(",", ""))
        return 0.0

    def get_label_val(label):
        pattern = rf"{re.escape(label)}[^\n]*?(-?\s*[\d,]+\.\d{{2}})"
        m = re.search(pattern, text)
        if m:
            return float(m.group(1).replace(" ", "").replace(",", ""))
        return 0.0

    transet_rev = round(get_code_val("1001") + get_code_val("1011") + get_code_val("1012") + get_code_val("1014"), 2)
    bfast_rev = round(get_code_val("2002") + get_code_val("2011"), 2)
    lunch_rev = round(get_code_val("2004"), 2)
    dinner_rev = round(get_code_val("2006"), 2)
    r_service = round(get_code_val("2202") + get_code_val("2204"), 2)
    beverage = round(get_code_val("2016") + get_code_val("2151") + get_code_val("2203"), 2)
    zamzam = round(get_code_val("2150"), 2)
    others_fb = round(get_code_val("6007"), 2)
    laundry = round(get_code_val("5000"), 2)
    non_revenue = round(get_label_val("Non Revenue Total"), 2)
    paid_out = round(get_code_val("8001"), 2)
    deposits = round(get_label_val("Deposit Ledger Activity"), 2)

    cash = round(abs(get_code_val("9000")) + abs(get_code_val("9002")), 2)
    span = round(abs(get_code_val("9122")), 2)
    visa = round(abs(get_code_val("9123")), 2)
    master = round(abs(get_code_val("9124")), 2)

    return {
        "اليوم": day_num,
        "التاريخ_في_الملف": full_date_str,
        "اسم_الملف": pdf_file.name,
        "Transet Revenue": transet_rev,
        "B.Fast": bfast_rev,
        "Lunch": lunch_rev,
        "Dinner": dinner_rev,
        "R.Service": r_service,
        "Beverage": beverage,
        "Zamzam": zamzam,
        "Others (Shop Rent)": others_fb,
        "LAUNDRY": laundry,
        "Non-Revenue": non_revenue,
        "Paid Out (Refund)": paid_out,
        "DEPOSITS": deposits,
        "CASH": cash,
        "SPAN": span,
        "VISA": visa,
        "MASTER": master,
    }

# دالة لتفريغ صف اليوم بالكامل دون المساس بالمعادلات وأرقام الأيام
def clear_day_completely(wb, day_num):
    # 1. تفريغ السطر في ورقة Income Journal (أعمدة الإدخال 2..18 و 21..33 و 38..44)
    if "Income Journal" in wb.sheetnames:
        ws = wb["Income Journal"]
        input_cols = list(range(2, 19)) + list(range(21, 34)) + list(range(38, 45))
        for row_idx in range(6, 37):
            cell_val = ws.cell(row=row_idx, column=1).value
            if cell_val is not None and int(float(cell_val)) == day_num:
                for col_idx in input_cols:
                    cell = ws.cell(row=row_idx, column=col_idx)
                    # عدم مسح الخلايا التي تحتوي على معادلات
                    if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                        cell.value = None
                break

    # 2. تفريغ السطر في ورقة Income Journal Vat (إن وجدت)
    for sname in wb.sheetnames:
        if "vat" in sname.lower():
            ws_vat = wb[sname]
            for row_idx in range(5, 37):
                cell_val = ws_vat.cell(row=row_idx, column=1).value
                if cell_val is not None:
                    try:
                        if int(float(cell_val)) == day_num:
                            for col_idx in range(2, 27):
                                cell = ws_vat.cell(row=row_idx, column=col_idx)
                                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                                    cell.value = None
                            break
                    except ValueError:
                        pass

if not os.path.exists(MASTER_XLSX):
    st.error("⚠️ ملف الإكسل الأساسي (`master_income.xlsx`) غير موجود في المستودع. يرجى رفعه إلى GitHub أولاً.")
    st.stop()

# ==========================================
# 3. قسم رفع الملفات
# ==========================================
uploaded_pdfs = st.file_uploader(
    "📤 ارفع ملف أو أكثر من تقارير Trial Balance (PDF):",
    type=["pdf"],
    accept_multiple_files=True,
    key=f"uploader_{st.session_state.uploader_key}"
)

if uploaded_pdfs:
    if st.button("🔄 ترجمة البيانات وترحيلها إلى الإكسل", type="primary"):
        for pdf in uploaded_pdfs:
            data = parse_trial_balance(pdf)
            if data["اليوم"]:
                st.session_state.processed_days[data["اليوم"]] = data
                st.session_state.cleared_days.discard(data["اليوم"])
            else:
                st.error(f"لم يتم التعرف على التاريخ داخل الملف: {pdf.name}")
        st.success("✅ تمت قراءة الملفات وترحيل الأرقام بنجاح!")
        st.rerun()

# ==========================================
# 4. عرض الجدول + أزرار الحذف المباشرة + التصدير
# ==========================================
if st.session_state.processed_days or st.session_state.cleared_days:
    if st.session_state.processed_days:
        st.subheader("📋 جدول البيانات المترجمة من ملفات PDF:")
        summary_df = pd.DataFrame(list(st.session_state.processed_days.values())).sort_values(by="اليوم")
        st.dataframe(summary_df, use_container_width=True)

        st.markdown("#### ⚙️ التحكم بالسجل المرفوع:")
        ctrl_col1, ctrl_col2, ctrl_col3 = st.columns([1.5, 1, 1.5])
        
        with ctrl_col1:
            day_to_delete = st.selectbox(
                "اختر يوماً لحذفه:",
                options=sorted(list(st.session_state.processed_days.keys())),
                format_func=lambda x: f"يوم {x} ({st.session_state.processed_days[x]['اسم_الملف']})",
                label_visibility="collapsed"
            )
        with ctrl_col2:
            if st.button("🗑️ حذف يوم محدد", use_container_width=True):
                st.session_state.processed_days.pop(day_to_delete, None)
                st.session_state.cleared_days.add(day_to_delete)
                st.session_state.uploader_key += 1
                st.rerun()
        with ctrl_col3:
            if st.button("🔄 مسح جميع الأيام المرفوعة وإعادة البدء", use_container_width=True):
                for d in list(st.session_state.processed_days.keys()):
                    st.session_state.cleared_days.add(d)
                st.session_state.processed_days = {}
                st.session_state.uploader_key += 1
                st.rerun()

    if st.session_state.cleared_days:
        st.info(f"🧹 الأيام المحددة للتفريغ الكامل في ملف الإكسل عند التحميل: **{sorted(list(st.session_state.cleared_days))}**")

    st.divider()

    wb = openpyxl.load_workbook(MASTER_XLSX)
    ws = wb["Income Journal"]

    col_mapping = {
        "Transet Revenue": 2,     # B
        "B.Fast": 4,              # D
        "Lunch": 5,               # E
        "Dinner": 6,              # F
        "R.Service": 7,           # G
        "Beverage": 8,            # H
        "Zamzam": 9,              # I
        "Others (Shop Rent)": 11, # K
        "LAUNDRY": 13,            # M
        "Non-Revenue": 16,        # P
        "Paid Out (Refund)": 17,  # Q
        "DEPOSITS": 18,           # R
        "CASH": 21,               # U
        "SPAN": 25,               # Y
        "VISA": 26,               # Z
        "MASTER": 27,             # AA
    }

    # 1. تفريغ الأيام المحذوفة بالكامل في جميع الأوراق
    for day_num in st.session_state.cleared_days:
        clear_day_completely(wb, day_num)

    # 2. تفريغ السطر أولاً ثم كتابة البيانات الجديدة للأيام المرفوعة (لضمان عدم بقاء أي أرقام قديمة مثل B.TFR)
    for day_num, data in st.session_state.processed_days.items():
        clear_day_completely(wb, day_num)
        for row_idx in range(6, 37):
            cell_val = ws.cell(row=row_idx, column=1).value
            if cell_val is not None and int(float(cell_val)) == day_num:
                for field, col_idx in col_mapping.items():
                    ws.cell(row=row_idx, column=col_idx).value = data[field]
                break

    output = io.BytesIO()
    wb.save(output)

    st.download_button(
        label="📥 تحميل ملف INCOME_JV المحدّث بالكامل (.xlsx)",
        data=output.getvalue(),
        file_name=f"INCOME_JV_Dec-2026_Updated_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
else:
    st.info("✅ ملف الإكسل الأساسي (`master_income.xlsx`) محمّل وجاهز. ارفع ملف `Trial Balance.pdf` بالأعلى للبدء.")
