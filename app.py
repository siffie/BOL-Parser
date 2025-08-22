# streamlit_app.py
import streamlit as st
import pandas as pd
import pdfplumber
import pytesseract
from pdf2image import convert_from_bytes
import re
import os
import io
import unicodedata
from datetime import datetime
from openpyxl import load_workbook

# =========================
# Config
# =========================
MASTER_FILE = "bol_master.xlsx"
st.set_page_config(page_title="B/L Tracker – High-Accuracy Parser", layout="wide")

# =========================
# Utilities: Normalization
# =========================
def normalize_text(s: str) -> str:
    if not s:
        return ""
    # NFKC normalization (fix OCR artifacts), collapse spaces, unify dashes
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("‐", "-").replace("–", "-").replace("—", "-").replace("•", "-")
    # Common OCR swaps: I<->1, O<->0 only in pure digit contexts we avoid broad swaps
    # trim whitespace noise
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\r", "\n", s)
    # unify newlines (keep them for block extraction)
    lines = [ln.strip() for ln in s.split("\n")]
    s = "\n".join([ln for ln in lines if ln])
    return s

def collapse_spaces(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()

# =========================
# PDF Text Extraction with OCR fallback
# =========================
def extract_text_from_pdf_bytes(file_bytes: bytes) -> str:
    text = ""
    try:
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                t = page.extract_text() or ""
                if t:
                    text += t + "\n"
    except Exception:
        pass

    if not text.strip():
        # OCR fallback
        images = convert_from_bytes(file_bytes)
        ocr_texts = []
        for img in images:
            ocr_texts.append(pytesseract.image_to_string(img))
        text = "\n".join(ocr_texts)

    return normalize_text(text)

# =========================
# Helpers: Matching
# =========================
def first_match(patterns, text, flags=re.IGNORECASE):
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            # return last capturing group if any; else full
            if m.lastindex:
                return m.group(m.lastindex).strip()
            return m.group(0).strip()
    return ""

def find_all(pattern, text, flags=re.IGNORECASE):
    return re.findall(pattern, text, flags)

def extract_block_after_labels(text, labels, lines_after=3, max_chars=200):
    """
    Find a label (e.g., 'Shipper'), return the next few lines joined.
    """
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        for label in labels:
            if re.search(label, ln, re.IGNORECASE):
                block = []
                for j in range(1, lines_after+1):
                    if i + j < len(lines):
                        block.append(lines[i + j])
                candidate = collapse_spaces(" ".join(block))[:max_chars]
                # stop if the block starts with next known header to avoid spillover
                return candidate
    return ""

# =========================
# Domain-specific normalizers
# =========================
MONTHS = "(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)"

DATE_PATTERNS = [
    r"\b(\d{1,2}[-/\.]\d{1,2}[-/\.]\d{2,4})\b",                  # 12-08-2025 / 12/8/25
    rf"\b(\d{{1,2}}[ \-]{MONTHS}[ \-]\d{{2,4}})\b",              # 12 AUG 2025
    r"\b(\d{4}[-/\.]\d{1,2}[-/\.]\d{1,2})\b",                    # 2025-08-12
]

def normalize_date(s: str) -> str:
    """
    Try parse into ISO YYYY-MM-DD if possible, else return original.
    """
    s_u = s.upper()
    for fmt in ["%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y",
                "%d-%m-%y", "%d/%m/%y", "%d.%m.%y",
                "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d",
                "%d %b %Y", "%d-%b-%Y", "%d %b %y", "%d-%b-%y"]:
        try:
            dt = datetime.strptime(s_u, fmt)
            return dt.strftime("%Y-%m-%d")
        except Exception:
            pass
    return s.strip()

# ISO 6346: 4 letters + 7 digits, but OCR may add spaces
# Accept variants like "MSCU 123456 7" then normalize by removing spaces between block
CONTAINER_VARIANT_PATTERN = r"\b([A-Z]{4}\s*\d{3}\s*\d{3}\s*\d)\b"

SEAL_PATTERNS = [
    r"(?:Seal(?: No\.?| Number)?[:\s]*)([A-Z0-9\-\/]+)",
    r"(?:Seal)[:\s]*#?\s*([A-Z0-9\-\/]+)",
]

BL_PATTERNS = [
    r"(?:Bill of Lading(?: No\.?| Number)?|B\/L(?: No\.?)?)\s*[:\-#]?\s*([A-Z0-9\-\/\.]+)",
    r"(?:Ocean Bill of Lading(?: No\.?| Number)?)\s*[:\-#]?\s*([A-Z0-9\-\/\.]+)",
]

BOOKING_PATTERNS = [
    r"(?:Booking(?: No\.?| Number)?)\s*[:\-#]?\s*([A-Z0-9\-\/\.]+)",
    r"(?:Carrier Booking(?: No\.?| Number)?)\s*[:\-#]?\s*([A-Z0-9\-\/\.]+)",
]

VESSEL_PATTERNS = [
    r"(?:Vessel(?: Name)?|Carrier Vessel)\s*[:\-]?\s*([A-Z0-9 \-\/\.]+)",
]
VOYAGE_PATTERNS = [
    r"(?:Voyage(?: No\.?)?)\s*[:\-]?\s*([A-Z0-9\-\/\.]+)",
]

POL_LABELS = [r"Port of Loading", r"Place of Receipt", r"Port of Shipment"]
POD_LABELS = [r"Port of Discharge", r"Place of Delivery", r"Final Destination"]

SHIPPER_LABELS = [r"Shipper(?:\/Exporter)?", r"Shipper"]
CONSIGNEE_LABELS = [r"Consignee", r"Consignee(?:\/Buyer)?"]
NOTIFY_LABELS = [r"Notify(?: Party)?"]

DESCRIPTION_LABELS = [r"Description of Goods", r"Nature of Goods", r"Goods Description"]

PKG_PATTERNS = [
    r"(?:Packages|Pkg|Pkgs)[:\s]*([0-9,\. ]+)",
    r"(\d{1,4}[,\.]?\d{0,3})\s*(?:CTNS|CARTONS|PKGS|PKG|BOXES|BAGS|DRUMS)\b",
]
WEIGHT_PATTERNS = [
    r"(?:Gross Weight|Weight)[:\s]*([0-9,\. ]+ ?(?:KG|KGS|LB|LBS|TON|TONS))",
]
MEAS_PATTERNS = [
    r"(?:Measurement|Measure|Volume)[:\s]*([0-9,\. ]+ ?(?:CBM|CFT|M3))",
]

def normalize_container(raw: str) -> str:
    """
    Remove spaces from OCR'd container like 'MSCU 123456 7' -> 'MSCU1234567'
    """
    return re.sub(r"\s+", "", raw)

# =========================
# Parser (multi-regex + keyword blocks)
# =========================
def parse_bl(text: str) -> dict:
    data = {}

    # B/L Number & Booking
    data["BL Number"] = first_match(BL_PATTERNS, text)
    data["Booking Number"] = first_match(BOOKING_PATTERNS, text)

    # Parties (use block extraction for better accuracy)
    data["Shipper"] = extract_block_after_labels(text, SHIPPER_LABELS, lines_after=4, max_chars=300)
    data["Consignee"] = extract_block_after_labels(text, CONSIGNEE_LABELS, lines_after=4, max_chars=300)
    data["Notify Party"] = extract_block_after_labels(text, NOTIFY_LABELS, lines_after=3, max_chars=250)

    # Vessel/Voyage
    data["Vessel"] = collapse_spaces(first_match(VESSEL_PATTERNS, text))
    data["Voyage"] = first_match(VOYAGE_PATTERNS, text)

    # Ports (block-based – grab concise blocks)
    data["Place of Receipt / POL"] = extract_block_after_labels(text, POL_LABELS, lines_after=2, max_chars=120)
    data["Place of Delivery / POD"] = extract_block_after_labels(text, POD_LABELS, lines_after=2, max_chars=120)

    # Containers (collect all)
    raw_conts = find_all(CONTAINER_VARIANT_PATTERN, text)
    containers_norm = []
    for c in raw_conts:
        c0 = normalize_container(c)
        # validate ISO 6346 after normalization
        if re.match(r"^[A-Z]{4}\d{7}$", c0):
            containers_norm.append(c0)
    data["Containers"] = ", ".join(sorted(set(containers_norm)))

    # Seals (best-effort)
    seal_hits = []
    for pat in SEAL_PATTERNS:
        seal_hits.extend(find_all(pat, text))
    if seal_hits:
        # clean seals like 'SEAL NO: ABC123'
        seal_hits = [collapse_spaces(s) for s in seal_hits if len(s) <= 30]
        data["Seals"] = ", ".join(sorted(set(seal_hits)))
    else:
        data["Seals"] = ""

    # Description of Goods (short block)
    data["Description of Goods"] = extract_block_after_labels(text, DESCRIPTION_LABELS, lines_after=6, max_chars=500)

    # Dates: collect all, try to map ETD/ETA heuristically
    all_dates = []
    for pat in DATE_PATTERNS:
        all_dates.extend(find_all(pat, text, flags=re.IGNORECASE))
    all_dates = [normalize_date(d) for d in all_dates]
    # Heuristic: try labeled ETD/ETA first
    etd = first_match([r"ETD[:\s\-]*" + DATE_PATTERNS[0],
                       r"ETD[:\s\-]*" + DATE_PATTERNS[1],
                       r"ETD[:\s\-]*" + DATE_PATTERNS[2]], text)
    eta = first_match([r"ETA[:\s\-]*" + DATE_PATTERNS[0],
                       r"ETA[:\s\-]*" + DATE_PATTERNS[1],
                       r"ETA[:\s\-]*" + DATE_PATTERNS[2]], text)

    # Clean ETD/ETA if matched via combined regex
    def strip_label(d): 
        return re.sub(r"^(ETD|ETA)[:\s\-]*", "", d, flags=re.IGNORECASE).strip()

    data["ETD"] = normalize_date(strip_label(etd)) if etd else (all_dates[0] if all_dates else "")
    data["ETA"] = normalize_date(strip_label(eta)) if eta else (all_dates[1] if len(all_dates) > 1 else "")

    # Packages / Weight / Measurement (best-effort)
    data["Packages"] = first_match(PKG_PATTERNS, text)
    data["Gross Weight"] = first_match(WEIGHT_PATTERNS, text)
    data["Measurement"] = first_match(MEAS_PATTERNS, text)

    # Final cleanup
    for k, v in list(data.items()):
        if isinstance(v, str):
            data[k] = v.strip()
    return data

# =========================
# Master file I/O with duplicate check on (BL, PO)
# =========================
def load_master() -> pd.DataFrame:
    if os.path.exists(MASTER_FILE):
        try:
            return pd.read_excel(MASTER_FILE)
        except Exception:
            return pd.DataFrame()
    else:
        return pd.DataFrame(columns=[
            "PO Number","BL Number","Booking Number","Shipper","Consignee","Notify Party",
            "Vessel","Voyage","Place of Receipt / POL","Place of Delivery / POD",
            "Containers","Seals","Description of Goods","ETD","ETA",
            "Packages","Gross Weight","Measurement"
        ])

def save_to_master(entry: dict) -> (bool, str):
    df = load_master()
    # Prepare columns in case first save
    if df.empty:
        df = pd.DataFrame(columns=[
            "PO Number","BL Number","Booking Number","Shipper","Consignee","Notify Party",
            "Vessel","Voyage","Place of Receipt / POL","Place of Delivery / POD",
            "Containers","Seals","Description of Goods","ETD","ETA",
            "Packages","Gross Weight","Measurement"
        ])

    bl = entry.get("BL Number","").strip()
    po = entry.get("PO Number","").strip()
    if not bl:
        return False, "Missing B/L Number. Please add it before saving."
    if not po:
        return False, "Missing PO Number. Please enter it."

    dup = df[(df["BL Number"] == bl) & (df["PO Number"] == po)]
    if not dup.empty:
        return False, f"Duplicate found for B/L '{bl}' with PO '{po}'."

    df = pd.concat([df, pd.DataFrame([entry])], ignore_index=True)
    df.to_excel(MASTER_FILE, index=False)
    return True, "Saved."

# =========================
# UI
# =========================
st.title("📑 Bill of Lading Parser – High Accuracy (FIATA/ICC Focus)")
st.caption("Upload a B/L PDF → multi-regex parser → review → save to Excel master (with duplicate guard)")

uploaded = st.file_uploader("Upload Bill of Lading (PDF)", type=["pdf"])

if uploaded:
    file_bytes = uploaded.read()
    st.info("Extracting text (PDF → OCR fallback if needed)...")
    text = extract_text_from_pdf_bytes(file_bytes)

    with st.expander("🔎 Raw extracted text (debug)"):
        st.text(text[:15000] if text else "(no text)")

    st.info("Parsing with multi-regex + keyword block extraction...")
    parsed = parse_bl(text)

    # Editable review as a form-like experience
    st.subheader("🧾 Review & Edit Parsed Fields")
    col_left, col_right = st.columns(2)

    with col_left:
        po_number = st.text_input("PO Number (required)", "")
        bl_number = st.text_input("B/L Number", parsed.get("BL Number",""))
        booking = st.text_input("Booking Number", parsed.get("Booking Number",""))
        vessel = st.text_input("Vessel", parsed.get("Vessel",""))
        voyage = st.text_input("Voyage", parsed.get("Voyage",""))
        pol = st.text_input("Place of Receipt / POL", parsed.get("Place of Receipt / POL",""))
        pod = st.text_input("Place of Delivery / POD", parsed.get("Place of Delivery / POD",""))
        etd = st.text_input("ETD (YYYY-MM-DD preferred)", parsed.get("ETD",""))
        eta = st.text_input("ETA (YYYY-MM-DD preferred)", parsed.get("ETA",""))

    with col_right:
        containers = st.text_area("Containers (comma-separated)", parsed.get("Containers",""), height=80)
        seals = st.text_input("Seals (comma-separated)", parsed.get("Seals",""))
        packages = st.text_input("Packages", parsed.get("Packages",""))
        weight = st.text_input("Gross Weight", parsed.get("Gross Weight",""))
        meas = st.text_input("Measurement", parsed.get("Measurement",""))
        shipper = st.text_area("Shipper (block)", parsed.get("Shipper",""), height=100)
        consignee = st.text_area("Consignee (block)", parsed.get("Consignee",""), height=100)
        notify = st.text_area("Notify Party (block)", parsed.get("Notify Party",""), height=80)
        desc = st.text_area("Description of Goods (block)", parsed.get("Description of Goods",""), height=100)

    entry = {
        "PO Number": po_number.strip(),
        "BL Number": bl_number.strip(),
        "Booking Number": booking.strip(),
        "Shipper": shipper.strip(),
        "Consignee": consignee.strip(),
        "Notify Party": notify.strip(),
        "Vessel": vessel.strip(),
        "Voyage": voyage.strip(),
        "Place of Receipt / POL": pol.strip(),
        "Place of Delivery / POD": pod.strip(),
        "Containers": collapse_spaces(containers),
        "Seals": collapse_spaces(seals),
        "Description of Goods": desc.strip(),
        "ETD": etd.strip(),
        "ETA": eta.strip(),
        "Packages": packages.strip(),
        "Gross Weight": weight.strip(),
        "Measurement": meas.strip(),
    }

    c1, c2, c3 = st.columns([1,1,2])
    with c1:
        if st.button("✅ Save to Master"):
            ok, msg = save_to_master(entry)
            if ok:
                st.success("Saved to master Excel.")
            else:
                st.error(msg)
    with c2:
        if st.button("🧼 Normalize Dates (try)"):
            entry["ETD"] = normalize_date(entry["ETD"]) if entry["ETD"] else ""
            entry["ETA"] = normalize_date(entry["ETA"]) if entry["ETA"] else ""
            st.session_state["_tmp_entry"] = entry
            st.success("Dates normalized. You can adjust and save.")

    st.divider()

# Master file area
st.subheader("📂 Master Data")
df = load_master()
st.dataframe(df, use_container_width=True)

# Download master
if not df.empty:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="BOL Master")
    st.download_button("⬇️ Download Master Excel", data=out.getvalue(),
                       file_name=MASTER_FILE, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
