import re
import io
from typing import Optional

import pdfplumber
import pytesseract
import requests
import urllib3
from PIL import Image
import pandas as pd
from bs4 import BeautifulSoup

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------

def _extract_text_from_pdf(file) -> str:
    """Extract embedded text from a digital PDF using pdfplumber."""
    parts = []
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                parts.append(text)
    return "\n".join(parts)


def _extract_text_from_image(file) -> str:
    """Run pytesseract OCR on a JPG/PNG image."""
    image = Image.open(file)
    return pytesseract.image_to_string(image)


# ---------------------------------------------------------------------------
# Optional: follow a ZRA portal URL found in the extracted text
# ---------------------------------------------------------------------------

def _scrape_url(url: str) -> Optional[str]:
    """Return plain text from a URL, or None on failure."""
    try:
        r = requests.get(url, verify=False, timeout=10)
        if r.status_code == 200:
            return BeautifulSoup(r.text, "html.parser").get_text().strip()
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Field extraction
# ---------------------------------------------------------------------------

def _extract_fields(text: str, schedule_type: str = "purchases") -> dict:
    """Parse raw invoice/portal text into a structured dict."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    full = "\n".join(lines)
    is_sales = schedule_type == "sales"

    data = {
        ("TPIN of Purchaser" if is_sales else "TPIN of Supplier"): "",
        ("Name of Purchaser" if is_sales else "Name of Supplier"): "",
        "Invoice Number": "",
        "Invoice Date": "",
        "Description of Goods and Services": "",
        "Amount Before Tax": "",
        "Tax Charged": "",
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
                if nxt and not any(
                    x in nxt.upper() for x in ["ITEM", "SDC", "INVOICE", "DATE", "MRC"]
                ):
                    data["Description of Goods and Services"] = nxt
                    break

        elif not is_sales and i == 0:
            data["Name of Supplier"] = line

        elif not is_sales and re.match(r"TPIN\s*:\s*\d{10}", line):
            data["TPIN of Supplier"] = re.search(r"\d{10}", line).group(0)

    # Date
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


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def extract_invoice_data(file, schedule_type: str = "purchases") -> dict:
    """
    Extract invoice fields from a PDF or image file object.

    Parameters
    ----------
    file : file-like object
        Uploaded file from st.file_uploader (must have a .name attribute).
    schedule_type : str
        "purchases" or "sales"

    Returns
    -------
    dict with keys: TPIN of Supplier/Purchaser, Name of Supplier/Purchaser,
    Invoice Number, Invoice Date, Description of Goods and Services,
    Amount Before Tax, Tax Charged.

    Raises
    ------
    ValueError if the file type is unsupported or no text can be extracted.
    """
    name = getattr(file, "name", "")
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""

    if ext == "pdf":
        text = _extract_text_from_pdf(file)
    elif ext in ("jpg", "jpeg", "png"):
        text = _extract_text_from_image(file)
    else:
        raise ValueError(f"Unsupported file type: '{ext}'. Upload a PDF, JPG, or PNG.")

    if not text.strip():
        raise ValueError("No text could be extracted from the file.")

    # If a ZRA portal URL is embedded in the text, scrape it for richer data.
    url_m = re.search(r"https?://\S+", text)
    if url_m:
        scraped = _scrape_url(url_m.group(0))
        if scraped:
            text = scraped

    return _extract_fields(text, schedule_type)


# ---------------------------------------------------------------------------
# Output helpers
# ---------------------------------------------------------------------------

def to_excel(data_list: list) -> bytes:
    """Serialise a list of invoice dicts to an in-memory Excel (.xlsx) file."""
    df = pd.DataFrame(data_list)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="VAT Schedule")
    return buf.getvalue()


def to_csv(data_list: list) -> str:
    """Serialise a list of invoice dicts to a CSV string."""
    return pd.DataFrame(data_list).to_csv(index=False)
