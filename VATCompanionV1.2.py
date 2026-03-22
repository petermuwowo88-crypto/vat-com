# ── Imports ──────────────────────────────────────────────────────────────────
import re
import io

import cv2
import numpy as np
import pdfplumber
import requests
import urllib3
import pandas as pd
from PIL import Image
from bs4 import BeautifulSoup
import streamlit as st

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ── QR Code Detection ─────────────────────────────────────────────────────────

def _qr_from_pil(pil_img: Image.Image):
    """Decode a QR code from a PIL Image. Returns URL string or None."""
    img_np = np.array(pil_img.convert("RGB"))
    img_cv = cv2.cvtColor(img_np, cv2.COLOR_RGB2BGR)
    data, _, _ = cv2.QRCodeDetector().detectAndDecode(img_cv)
    return data if data else None


def extract_qr(file, ext: str):
    """
    Scan a PDF or image upload for a QR code and return the decoded URL.
    - PDFs  → each page is rendered at 300 dpi via pdfplumber (no Poppler needed)
    - Images → PIL open directly
    """
    if ext == "pdf":
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages:
                pil_img = page.to_image(resolution=300).original
                url = _qr_from_pil(pil_img)
                if url:
                    return url
    else:
        file.seek(0)
        pil_img = Image.open(file)
        return _qr_from_pil(pil_img)
    return None


# ── ZRA Portal Scraper ────────────────────────────────────────────────────────

def scrape_website_text(url: str):
    """Fetch and return plain text from a ZRA portal URL."""
    try:
        r = requests.get(url, verify=False, timeout=10)
        if r.status_code == 200:
            return BeautifulSoup(r.text, "html.parser").get_text().strip()
    except Exception:
        return None


# ── Field Extraction ──────────────────────────────────────────────────────────

def extract_fields(text: str, is_sales: bool) -> dict:
    """Parse ZRA portal text into structured invoice fields."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    full  = "\n".join(lines)

    data = {
        ("TPIN of Purchaser"    if is_sales else "TPIN of Supplier"): "",
        ("Name of Purchaser"    if is_sales else "Name of Supplier"): "",
        "Invoice Number":                    "",
        "Invoice Date":                      "",
        "Description of Goods and Services": "",
        "Amount Before Tax":                 "",
        "Tax Charged":                       "",
    }

    for i, line in enumerate(lines):
        if is_sales and "CLIENT TPIN" in line:
            m = re.search(r"\d{10}", line)
            if m:
                data["TPIN of Purchaser"] = m.group(0)

        elif is_sales and "CLIENT NAME" in line:
            data["Name of Purchaser"] = line.split(":", 1)[1].strip() if ":" in line else ""
            for j in range(i + 1, len(lines)):
                nxt = lines[j].strip()
                if nxt and not any(x in nxt.upper() for x in ["ITEM", "SDC", "INVOICE", "DATE", "MRC"]):
                    data["Description of Goods and Services"] = nxt
                    break

        elif not is_sales and i == 0:
            data["Name of Supplier"] = line

        elif not is_sales and re.match(r"TPIN\s*:\s*\d{10}", line):
            data["TPIN of Supplier"] = re.search(r"\d{10}", line).group(0)

    # Invoice date
    date_m = re.search(r"\b\d{2}/\d{2}/\d{4}\b", full)
    if date_m:
        data["Invoice Date"] = date_m.group(0)

    # Invoice number
    inv_m = re.search(r"\bINV\d+/\d+\b", full)
    if inv_m:
        data["Invoice Number"] = inv_m.group(0)
    else:
        fb = re.search(r"Invoice Number\s*:\s*(\S+)", full)
        if fb:
            data["Invoice Number"] = fb.group(1)

    # Amounts
    for i, line in enumerate(lines):
        if "Taxable Amount-A" in line:
            m = re.search(r"Taxable Amount-A\s*([\d,]+\.\d+)", line)
            if m:
                data["Amount Before Tax"] = m.group(1)
            elif i + 1 < len(lines):
                m = re.search(r"[\d,]+\.\d+", lines[i + 1])
                if m:
                    data["Amount Before Tax"] = m.group(0)

        if "Total tax-A" in line:
            m = re.search(r"Total tax-A\s*([\d,]+\.\d+)", line)
            if m:
                data["Tax Charged"] = m.group(1)
            elif i + 1 < len(lines):
                m = re.search(r"[\d,]+\.\d+", lines[i + 1])
                if m:
                    data["Tax Charged"] = m.group(0)

    return data


# ── Output Helpers ────────────────────────────────────────────────────────────

def to_excel_bytes(data_list: list) -> bytes:
    df  = pd.DataFrame(data_list)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="VAT Schedule")
    return buf.getvalue()


def to_csv_string(data_list: list) -> str:
    return pd.DataFrame(data_list).to_csv(index=False)


# ── Streamlit UI ──────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="VAT Companion",
    page_icon="🧾",
    layout="centered",
)

# Minimal dark-feel styling
st.markdown(
    """
    <style>
        .vat-title    { color:#4fc3f7; font-size:2.4rem; font-weight:700; text-align:center; }
        .vat-subtitle { color:#aaaaaa; text-align:center; margin-top:-10px; margin-bottom:4px; }
        .vat-wm       { color:#5e5e5e; font-size:0.78rem; text-align:center; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<p class="vat-title">🧾 VAT COMPANION</p>',            unsafe_allow_html=True)
st.markdown('<p class="vat-subtitle">Your Smart Invoice Assistant</p>', unsafe_allow_html=True)
st.markdown(
    '<p class="vat-wm">Automate. File. Relax. &nbsp;|&nbsp; '
    'Developed by: Blessings Choongo &nbsp;|&nbsp; cblessings3000@outlook.com</p>',
    unsafe_allow_html=True,
)

st.divider()

# ── Session State ─────────────────────────────────────────────────────────────
if "invoice_data" not in st.session_state:
    st.session_state.invoice_data = []
if "seen_keys" not in st.session_state:
    st.session_state.seen_keys = set()
if "total_vat" not in st.session_state:
    st.session_state.total_vat = 0.0

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ Settings")

    schedule_type = st.radio(
        "Schedule Type",
        options=["purchases", "sales"],
        format_func=lambda x: ("🛒  Purchases Schedule" if x == "purchases" else "💰  Sales Schedule"),
    )

    st.divider()

    if st.button("🗑️ Clear All & Start Over", use_container_width=True):
        st.session_state.invoice_data = []
        st.session_state.seen_keys    = set()
        st.session_state.total_vat    = 0.0
        st.rerun()

    st.divider()
    st.caption(
        "Upload ZRA-compliant PDFs or invoice images.\n"
        "QR codes are scanned automatically and verified against the ZRA portal."
    )

is_sales = (schedule_type == "sales")

# ── File Upload ───────────────────────────────────────────────────────────────
uploaded_files = st.file_uploader(
    f"📁 Upload {schedule_type.capitalize()} Invoices",
    type=["pdf", "jpg", "jpeg", "png"],
    accept_multiple_files=True,
    help="Supports ZRA e-invoices as PDFs or images (JPG / PNG). QR codes are detected automatically.",
)

if uploaded_files:
    for file in uploaded_files:
        ext      = file.name.rsplit(".", 1)[-1].lower()
        file_key = file.name  # used to skip re-processing in the same session

        if file_key in st.session_state.seen_keys:
            continue

        with st.spinner(f"⏳ Processing **{file.name}** …"):
            try:
                # ── Step 1: QR detection ──────────────────────────────────
                qr_url = extract_qr(file, ext)

                if not qr_url:
                    st.warning(f"⚠️ **{file.name}** — No QR code detected. File skipped.")
                    st.session_state.seen_keys.add(file_key)
                    continue

                # ── Step 2: Scrape ZRA portal ─────────────────────────────
                text = scrape_website_text(qr_url)

                if not text:
                    st.error(
                        f"❌ **{file.name}** — Could not reach ZRA portal.\n"
                        f"QR URL: `{qr_url}`"
                    )
                    st.session_state.seen_keys.add(file_key)
                    continue

                # ── Step 3: Parse fields ──────────────────────────────────
                data        = extract_fields(text, is_sales)
                invoice_key = f"{data['Invoice Number']}|{data['Invoice Date']}"

                if invoice_key in st.session_state.seen_keys:
                    st.warning(f"⚠️ Duplicate invoice skipped: **{file.name}**")
                    st.session_state.seen_keys.add(file_key)
                    continue

                # ── Step 4: Accumulate ────────────────────────────────────
                st.session_state.invoice_data.append(data)
                st.session_state.seen_keys.add(invoice_key)
                st.session_state.seen_keys.add(file_key)

                vat_str = data.get("Tax Charged", "").replace(",", "")
                try:
                    st.session_state.total_vat += float(vat_str)
                except (ValueError, TypeError):
                    pass

                st.success(
                    f"✅ **{file.name}** — Invoice **{data.get('Invoice Number', 'N/A')}** "
                    f"({data.get('Invoice Date', '')}) extracted."
                )

            except Exception as exc:
                st.error(f"❌ **{file.name}** — Unexpected error: {exc}")
                st.session_state.seen_keys.add(file_key)

# ── Results Table ─────────────────────────────────────────────────────────────
if st.session_state.invoice_data:
    st.divider()
    st.subheader("📋 Extracted Invoices")

    df = pd.DataFrame(st.session_state.invoice_data)
    st.dataframe(df, use_container_width=True)

    # VAT total
    vat_label = "💰 VAT Payable" if is_sales else "💳 VAT Claimable"
    st.metric(label=vat_label, value=f"ZMW {st.session_state.total_vat:,.2f}")

    st.divider()
    st.subheader("⬇️ Download Schedule")

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="📥 Download Excel (.xlsx)",
            data=to_excel_bytes(st.session_state.invoice_data),
            file_name=f"vat_{schedule_type}_schedule.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            label="📄 Download CSV",
            data=to_csv_string(st.session_state.invoice_data),
            file_name=f"vat_{schedule_type}_schedule.csv",
            mime="text/csv",
            use_container_width=True,
        )
else:
    st.info("👆 Upload invoice files above to get started.")
