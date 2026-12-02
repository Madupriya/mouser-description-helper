from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Mouser Part Description & Stock Helper", layout="centered")
st.title("Mouser Part Description & Stock Helper")
st.caption("Upload an Excel sheet, capture descriptions & stock availability, and download the result.")

uploaded_file = st.file_uploader("Upload Input Excel (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    df = pd.read_excel(uploaded_file)

    default_col = "Part Number" if "Part Number" in df.columns else df.columns[0]
    part_col = st.selectbox("Select Part Number Column", options=list(df.columns), index=list(df.columns).index(default_col))

    parts = df[part_col].dropna().astype(str).str.strip().tolist()
    parts = [p for p in parts if p]

    if not parts:
        st.warning("Selected column has no valid part numbers.")
        st.stop()

    file_key = f"{uploaded_file.name}_{part_col}_{len(parts)}"
    if st.session_state.get("file_key") != file_key:
        st.session_state["file_key"] = file_key
        st.session_state["idx"] = 0
        st.session_state["records"] = {
            p: {
                "Searched Part #": p,
                "Description": "",
                "Stock Status": "IN STOCK",
                "Status": "PENDING",
            }
            for p in parts
        }

    idx = st.session_state["idx"]
    idx = max(0, min(idx, len(parts) - 1))
    st.session_state["idx"] = idx

    current_part = parts[idx]
    rec = st.session_state["records"][current_part]

    st.progress((idx + 1) / len(parts), text=f"Item {idx + 1} of {len(parts)}")
    st.subheader(f"Part #: `{current_part}`")

    # Quick copy box for easy selection in browser
    st.code(current_part, language="text")

    desc_val = st.text_area(
        "Product Description",
        value=rec["Description"],
        height=110,
        key=f"desc_{idx}_{current_part}",
    )

    stock_options = ["IN STOCK", "OUT OF STOCK", "NOT AVAILABLE"]
    current_stock = rec["Stock Status"] if rec["Stock Status"] in stock_options else "IN STOCK"
    stock_val = st.radio(
        "Stock Status",
        options=stock_options,
        index=stock_options.index(current_stock),
        horizontal=True,
        key=f"stock_{idx}_{current_part}",
    )

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        if st.button("⬅ Prev", use_container_width=True, disabled=(idx == 0)):
            rec["Description"] = desc_val.strip()
            rec["Stock Status"] = stock_val
            rec["Status"] = "VERIFIED" if desc_val.strip() else "PENDING"
            st.session_state["idx"] = idx - 1
            st.rerun()

    with col2:
        if st.button("Not Found", use_container_width=True):
            rec["Stock Status"] = "NOT AVAILABLE"
            rec["Status"] = "NOT FOUND"
            if idx + 1 < len(parts):
                st.session_state["idx"] = idx + 1
            st.rerun()

    with col3:
        if st.button("Save", use_container_width=True):
            rec["Description"] = desc_val.strip()
            rec["Stock Status"] = stock_val
            rec["Status"] = "VERIFIED" if desc_val.strip() else "PENDING"
            st.success("Saved in session!")

    with col4:
        if st.button("Save & Next ➡", type="primary", use_container_width=True):
            rec["Description"] = desc_val.strip()
            rec["Stock Status"] = stock_val
            rec["Status"] = "VERIFIED" if desc_val.strip() else "PENDING"
            if idx + 1 < len(parts):
                st.session_state["idx"] = idx + 1
            st.rerun()

    st.divider()

    # Build output table & Excel download buffer
    out_df = pd.DataFrame([st.session_state["records"][p] for p in parts])
    st.markdown("### Current Progress Table")
    st.dataframe(out_df, use_container_width=True)

    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="Mouser_Results")
    excel_buffer.seek(0)

    st.download_button(
        label="⬇ Download Excel (.xlsx)",
        data=excel_buffer,
        file_name="mouser_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )