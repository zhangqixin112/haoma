import streamlit as st
import pandas as pd
import io

# 读取 Excel 文件并构建索引
@st.cache_data(show_spinner=True)
def build_index_from_bytes(data: bytes):
    index = {}
    xls = pd.ExcelFile(io.BytesIO(data))
    for sh in xls.sheet_names:
        try:
            df = pd.read_excel(io.BytesIO(data), sheet_name=sh, dtype=str, header=0)
        except Exception:
            df = pd.read_excel(io.BytesIO(data), sheet_name=sh, dtype=str, header=None)
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        for col in df.columns:
            for v in df[col].dropna().astype(str).str.strip():
                if not v:
                    continue
                index.setdefault(v, []).append(sh)
    return index, xls.sheet_names

# Web 页面
st.set_page_config(page_title="号码归属工作表查询", layout="centered")

st.title("📒 号码归属工作表查询")
st.caption("上传包含多个工作表的Excel文件，然后输入手机号即可查询它来自哪个工作表。")

uploaded = st.file_uploader("上传Excel文件（.xlsx/.xls）", type=["xlsx", "xls"])

if uploaded is not None:
    data = uploaded.read()
    index, sheet_names = build_index_from_bytes(data)
    st.success(f"已读取到 {len(sheet_names)} 个工作表：{', '.join(sheet_names)}")
    number = st.text_input("输入手机号", value="", placeholder="例如：13891025254")
    if st.button("查询"):
        number = number.strip()
        if not number:
            st.warning("请输入要查询的号码")
        else:
            sheets = index.get(number)
            if sheets:
                st.info(f"号码 **{number}** 出现在以下工作表：")
                for s in dict.fromkeys(sheets):  # 去重保持顺序
                    st.write(f"- {s}")
            else:
                st.error(f"未找到号码：{number}")
else:
    st.info("请先上传Excel文件。")
