import streamlit as st
import pandas as pd
import io
import re

st.set_page_config(page_title="Excel Name Splitter", layout="wide")
st.title("Excel Name Splitter")

st.markdown("""
Upload your Excel or CSV file below.  
The app will:
- Split names using `/` or ` / `
- Repeat **S.No** for all expanded rows
- Keep missing cells blank
""")

uploaded_file = st.file_uploader("Upload Excel/CSV File", type=["xlsx", "xls", "csv"])

def split_cell(value):
    if pd.isna(value):
        return []
    text = str(value).strip()
    parts = re.split(r"\s*/\s*", text)
    return [p.strip() for p in parts if p.strip()]

def expand_row(row, name_cols):
    split_data = {col: split_cell(row[col]) for col in name_cols}
    max_len = max(len(v) for v in split_data.values())
    result = []
    for i in range(max_len):
        new_row = {"S.No": row["S.No"]}
        for col, lst in split_data.items():
            new_row[col] = lst[i] if i < len(lst) else ""
        result.append(new_row)
    return result

if uploaded_file is not None:
    try:
        if uploaded_file.name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
    except Exception as e:
        st.error(f"Error reading file: {e}")
        st.stop()

    df.columns = df.columns.str.strip()

    sno_col = None
    for col in df.columns:
        if col.lower().replace(".", "") in ["sno", "sno"]:
            sno_col = col
            break

    if sno_col is None:
        st.error("❌ No 'S.No' column found.")
        st.stop()

    df["S.No"] = df[sno_col]

    name_cols = [c for c in df.columns if c.lower().startswith("name")]
    if not name_cols:
        st.error("❌ No columns starting with 'name' found.")
        st.stop()

    expanded = []
    for _, row in df.iterrows():
        expanded.extend(expand_row(row, name_cols))

    df_expanded = pd.DataFrame(expanded)
    st.success("✅ File processed successfully!")
    st.dataframe(df_expanded, use_container_width=True)

    towrite = io.BytesIO()
    df_expanded.to_excel(towrite, index=False, engine="openpyxl")
    towrite.seek(0)
    st.download_button(
        label="📥 Download Expanded Excel",
        data=towrite,
        file_name="expanded_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
