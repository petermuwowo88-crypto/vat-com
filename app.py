import pandas as pd
import streamlit as st

from main import extract_invoice_data, to_csv, to_excel

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------
st.set_page_config(page_title="VAT Companion", page_icon="🧾", layout="centered")

st.title("🧾 VAT Companion")
st.caption("Automate. File. Relax. | Developed by: Blessings Choongo | cblessings3000@outlook.com")

st.divider()

# ---------------------------------------------------------------------------
# Sidebar controls
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Settings")
    schedule_type = st.radio(
        "Schedule Type",
        options=["purchases", "sales"],
        format_func=lambda x: x.capitalize(),
    )
    st.caption("Switch schedule type before uploading files.")

    if st.button("🗑️ Clear All Invoices", use_container_width=True):
        st.session_state.invoice_data = []
        st.session_state.seen_keys = set()
        st.rerun()

# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------
if "invoice_data" not in st.session_state:
    st.session_state.invoice_data = []
if "seen_keys" not in st.session_state:
    st.session_state.seen_keys = set()

# ---------------------------------------------------------------------------
# File uploader
# ---------------------------------------------------------------------------
uploaded_files = st.file_uploader(
    "Upload Invoices (PDF or Image)",
    type=["pdf", "jpg", "jpeg", "png"],
    accept_multiple_files=True,
    help="Digital-text PDFs are read directly with pdfplumber. Images are OCR-processed with pytesseract.",
)

if uploaded_files:
    for file in uploaded_files:
        with st.spinner(f"Processing {file.name}…"):
            try:
                data = extract_invoice_data(file, schedule_type)
                inv_key = f"{data.get('Invoice Number', '')}|{data.get('Invoice Date', '')}"

                if inv_key in st.session_state.seen_keys:
                    st.warning(f"⚠️ Duplicate skipped: **{file.name}**")
                else:
                    st.session_state.invoice_data.append(data)
                    st.session_state.seen_keys.add(inv_key)
                    st.success(f"✅ Extracted: **{file.name}**")

            except ValueError as exc:
                st.error(f"❌ {file.name} — {exc}")
            except Exception as exc:
                st.error(f"❌ Unexpected error processing {file.name}: {exc}")

# ---------------------------------------------------------------------------
# Results table
# ---------------------------------------------------------------------------
if st.session_state.invoice_data:
    st.divider()
    st.subheader("Extracted Invoices")

    df = pd.DataFrame(st.session_state.invoice_data)
    st.dataframe(df, use_container_width=True)

    # VAT summary
    vat_col = "Tax Charged"
    if vat_col in df.columns:
        total_vat = (
            df[vat_col]
            .str.replace(",", "", regex=False)
            .apply(pd.to_numeric, errors="coerce")
            .sum()
        )
        label = "VAT Payable" if schedule_type == "sales" else "VAT Claimable"
        st.metric(label=label, value=f"ZMW {total_vat:,.2f}")

    st.divider()
    st.subheader("Download")

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="⬇️ Download Excel",
            data=to_excel(st.session_state.invoice_data),
            file_name="vat_schedule.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            label="⬇️ Download CSV",
            data=to_csv(st.session_state.invoice_data),
            file_name="vat_schedule.csv",
            mime="text/csv",
            use_container_width=True,
        )
else:
    st.info("Upload one or more invoice files above to get started.")
