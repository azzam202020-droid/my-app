import streamlit as st
import pandas as pd
import numpy as np

st.set_page_config(page_title="تطبيقي الأول", page_icon="🚀")

st.title("🚀 أهلاً بك في تطبيقي الأول على Streamlit!")
st.write("تم نشر هذا التطبيق بنجاح عبر ربط GitHub مع Streamlit Cloud.")

name = st.text_input("ما اسمك؟", "عزام")
if st.button("ترحيب"):
    st.success(f"مرحباً بك يا {name}! التطبيق يعمل بنجاح 🎉")

st.subheader("مثال على رسم بياني تفاعلي")
rows = st.slider("اختر عدد نقاط البيانات:", min_value=5, max_value=50, value=20)
chart_data = pd.DataFrame(
    np.random.randn(rows, 2),
    columns=["المبيعات", "الأرباح"]
)
st.line_chart(chart_data)
