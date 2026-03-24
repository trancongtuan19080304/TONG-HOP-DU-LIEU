"""Web app Streamlit: tổng hợp nhiều file Excel thành một bảng."""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
import streamlit as st

from excel_merge import merge_excel_files

st.set_page_config(page_title="Tổng hợp Excel", page_icon="📊", layout="centered")

st.title("Tổng hợp file Excel")
st.caption("Upload các file `.xlsx` có cùng tên cột; ứng dụng nối tất cả dòng theo thứ tự file.")

uploaded = st.file_uploader(
    "Chọn file Excel (có thể chọn nhiều file)",
    type=["xlsx"],
    accept_multiple_files=True,
)

if uploaded:
    try:
        with st.spinner("Đang đọc và gộp dữ liệu..."):
            result = merge_excel_files(uploaded)
        st.success(f"Đã gộp **{len(uploaded)}** file → **{len(result)}** dòng, **{len(result.columns)}** cột.")
        st.dataframe(result, use_container_width=True)

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            result.to_excel(writer, index=False)
        buf.seek(0)
        name = f"tong_hop_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        st.download_button(
            label="Tải file Excel đã tổng hợp",
            data=buf.getvalue(),
            file_name=name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Lỗi khi xử lý: {e}")
else:
    st.info("Chọn ít nhất một file `.xlsx` để bắt đầu.")
