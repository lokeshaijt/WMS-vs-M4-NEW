"""Streamlit app: upload the day's files and download the WMS VS M4 NEW workbook."""
import datetime
import os
import sys
import tempfile
import traceback

import pandas as pd
import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # make the bundled package importable on Streamlit Cloud
from wms_vs_m4_new.builder import build, read_adjustment  # noqa: E402
from wms_vs_m4_new.validate import check  # noqa: E402

st.set_page_config(page_title="WMS VS M4 NEW", page_icon="📦", layout="centered")
st.title("📦 WMS VS M4 NEW Generator")
st.caption("M4 system stock (FG + FG2 − Sheet2) vs WMS physical stock (till yesterday + today's dispatch), with PZ and pdn entry qty")

gen_date = st.date_input("Generation date (WMS pallets received on/after this date are not counted)",
                         value=datetime.date.today(), format="DD-MM-YYYY")

st.subheader("1. Template")
template = st.file_uploader("Previous WMS_VS_M4_NEW .xlsx (formats and Sheet1 julian-code table are taken from it)",
                            type=["xlsx"], key="template")

st.subheader("2. Today's files")
m4 = st.file_uploader("M4 Stock Report (lot-wise) – or Stock Report Summary", type=["xlsx"], key="m4")
wms = st.file_uploader("WMS Stock Report (item_code, item_name, bin_no, total_cfc, pallet_no …)", type=["xlsx"], key="wms")
dispatch = st.file_uploader("Warehouse Dispatch Based on Date Report (today's dispatch – optional)", type=["xlsx"], key="dispatch")

st.subheader("3. Sheet2 adjustment (subtracted from M4 stock) – optional")
adj_file = st.file_uploader("Workbook with a Sheet2 (Item Id | Item_Name | Qty) or a .csv – or type the rows below",
                            type=["xlsx", "csv", "tsv", "txt"], key="adj")
if "adj_rows" not in st.session_state:
    st.session_state.adj_rows = pd.DataFrame({"Item Id": pd.Series(dtype="Int64"), "Item_Name": pd.Series(dtype="str"),
                                              "Qty": pd.Series(dtype="float")})
adj_table = st.data_editor(st.session_state.adj_rows, num_rows="dynamic", key="adj_editor")


def save(upload, folder):
    if upload is None:
        return None
    path = os.path.join(folder, os.path.basename(upload.name))
    with open(path, "wb") as f:
        f.write(upload.getbuffer())
    return path


required = {"Template": template, "M4 Stock Report": m4, "WMS Stock Report": wms}
missing = [k for k, v in required.items() if v is None]
if missing:
    st.info("Waiting for: " + ", ".join(missing))

if st.button("Generate report", type="primary", disabled=bool(missing)):
    with st.spinner("Generating…"):
        with tempfile.TemporaryDirectory() as tmp:
            paths = {k: save(v, tmp) for k, v in
                     {'template': template, 'm4': m4, 'wms': wms, 'dispatch': dispatch, 'adj': adj_file}.items()}
            problems = []
            for key, upload in (('template', template), ('m4', m4), ('wms', wms), ('dispatch', dispatch)):
                if paths[key]:
                    msg = check(key, paths[key])
                    if msg:
                        problems.append(f"**{upload.name}** {msg}")
            if problems:
                st.error("Please check the uploads:\n\n" + "\n\n".join("- " + p for p in problems))
                st.stop()
            try:
                adjustment = read_adjustment(paths['adj']) if paths['adj'] else {}
                for _, r in adj_table.dropna(subset=["Item Id", "Qty"]).iterrows():
                    adjustment[int(r["Item Id"])] = [str(r["Item_Name"] or "").strip() if pd.notna(r["Item_Name"]) else "",
                                                     float(r["Qty"])]
                name = f"WMS_VS_M4_NEW_{gen_date:%d-%m-%Y}.xlsx"
                out = os.path.join(tmp, name)
                summary = build(paths['template'], paths['m4'], paths['wms'], out, gen_date,
                                paths['dispatch'], adjustment)
                with open(out, "rb") as f:
                    data = f.read()
            except Exception as e:   # show the problem instead of a blank page
                st.error(f"Could not generate the report: {e}")
                with st.expander("Details"):
                    st.code(traceback.format_exc())
                st.stop()
    st.success("Report ready")
    st.download_button("⬇️ Download " + name, data, file_name=name,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    st.table(pd.DataFrame({"Value": summary}).astype(str))
    if not dispatch:
        st.warning("No dispatch report uploaded – pallets dispatched today are not added to WMS stock.")
    st.caption("Formulas are calculated when the file is opened in Excel.")
