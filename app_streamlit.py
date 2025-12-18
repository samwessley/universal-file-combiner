import tempfile
from pathlib import Path

import streamlit as st

from gl_combiner import CombineOptions, collect_xlsx_files, combine_to_bytes, safe_extract_zip


st.set_page_config(page_title="Universal GL Combiner", layout="centered")

st.title("Universal General Ledger File Combiner")
st.write("Upload a **.zip** containing your General Ledger `.xlsx` files, then download one combined `.xlsx`.")

zip_file = st.file_uploader("Upload ZIP of General Ledger files", type=["zip"])

with st.expander("Options", expanded=True):
    mode = st.selectbox("Combine mode", ["raw-stack", "table-union"], index=0)
    sheet_name = st.text_input("Sheet name (optional). Leave blank to use the first sheet.", value="")
    keep_formulas = st.checkbox("Keep formulas (not recommended when stacking)", value=False)
    include_source_sheets = st.checkbox("Include each source workbook as its own sheet (audit)", value=False)
    header_scan_rows = st.number_input("Header scan rows (table-union)", min_value=1, max_value=500, value=50, step=1)
    header_row = st.number_input("Header row override (table-union, 1-based). 0 = auto-detect", min_value=0, max_value=5000, value=0, step=1)

output_name = st.text_input("Output filename", value="combined_general_ledger.xlsx")

if zip_file is not None:
    if st.button("Combine"):
        with st.spinner("Extracting ZIP and combining files..."):
            with tempfile.TemporaryDirectory() as tmp:
                tmp_path = Path(tmp)
                safe_extract_zip(zip_file.getvalue(), tmp_path)
                try:
                    input_files = collect_xlsx_files(tmp_path, recursive=True)
                    if not input_files:
                        st.error("No valid .xlsx files found inside the ZIP.")
                        st.stop()

                    options = CombineOptions(
                        mode=mode,
                        sheet_name=sheet_name.strip() or None,
                        keep_formulas=keep_formulas,
                        include_source_sheets=include_source_sheets,
                        header_scan_rows=int(header_scan_rows),
                        header_row=int(header_row) if int(header_row) > 0 else None,
                    )

                    out_bytes = combine_to_bytes(input_files, options=options)
                except Exception as e:
                    st.error(str(e))
                    st.stop()

                st.success(f"Combined {len(input_files)} file(s).")
                st.write("Input order (earliest first):")
                st.write([p.name for p in input_files])

                st.download_button(
                    label="Download combined Excel",
                    data=out_bytes,
                    file_name=output_name.strip() or "combined_general_ledger.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


