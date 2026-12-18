import streamlit as st
import easyocr
import pandas as pd
import re
import os
import io
import zipfile
import datetime
import numpy as np
import pypdfium2 as pdfium
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st._config.set_option("server.maxUploadSize", 2000)
st.set_page_config(page_title="Registry Tracker", layout="wide")

# --- PASSWORD GATE (read from Space secret, NOT hardcoded) ---
# Set APP_PASSWORD under Settings -> Variables and secrets on the Space.
st.sidebar.title("🔒 Security Access")
password_input = st.sidebar.text_input("Enter Team Access Password:", type="password")
APP_PASSWORD = os.environ.get("APP_PASSWORD", "")

if not APP_PASSWORD:
    st.error("APP_PASSWORD secret is not set on this Space. Add it under Settings → Variables and secrets.")
    st.stop()

if password_input != APP_PASSWORD:
    st.title("🎯 Precision Self-Exclusion Folder Extractor")
    st.warning("🔒 This system is restricted. Enter the correct authorization password in the sidebar to unlock the pipeline.")
    st.stop()

st.title("🎯 Precision Self-Exclusion Folder Extractor")
st.success("🔓 Access Granted.")
st.write("Drop a single `.zip` of the compliance folder. Handles both Self-Exclusion and Revocation circulars.")


@st.cache_resource
def load_ocr_reader():
    return easyocr.Reader(['en'], gpu=False)


try:
    reader = load_ocr_reader()
except Exception as e:
    st.error(f"OCR Engine Initialization Error: {e}")


# ----------------------------------------------------------------------
# Validation
# ----------------------------------------------------------------------
def luhn_valid(idn: str) -> bool:
    if len(idn) != 13 or not idn.isdigit():
        return False
    total = 0
    for i, ch in enumerate(reversed(idn)):
        d = int(ch)
        if i % 2 == 1:
            d *= 2
            if d > 9:
                d -= 9
        total += d
    return total % 10 == 0


def dob_from_id(idn: str):
    if len(idn) != 13 or not idn.isdigit():
        return None
    yy, mm, dd = int(idn[:2]), int(idn[2:4]), int(idn[4:6])
    if not (1 <= mm <= 12):
        return None
    today = datetime.date.today()
    for century in (2000, 1900):
        try:
            cand = datetime.date(century + yy, mm, dd)
        except ValueError:
            continue
        if cand <= today:
            return cand
    return None


def id_flag(idn: str) -> str:
    if not idn:
        return "NO ID FOUND"
    if len(idn) != 13:
        return f"NOT 13 DIGITS ({len(idn)})"
    if not luhn_valid(idn):
        return "CHECKSUM FAIL — likely misread"
    if dob_from_id(idn) is None:
        return "INVALID DATE OF BIRTH"
    return ""


# ----------------------------------------------------------------------
# Page-1 line parsing (name + ID come from clean printed text)
# ----------------------------------------------------------------------
# [-–—!.\s]* before ID absorbs OCR noise like "Ross-!ID" or "Ross -.ID".
# [:.\s]* after ID absorbs "ID:" (revocations) and "ID No." (self-exclusions).
BANNING_LINE = re.compile(
    r"SELF\s*[-–—]?\s*BANN?ING\s+ORDER\s*[-–—:]*\s*"
    r"(?:MR|MRS|MS|DR|REV)?\.?\s*"
    r"(.*?)\s*[-–—!.]*\s*ID\s*(?:NO|NUMBER)?\.?\s*[:.]?\s*([\d\s]{13,20})",
    re.IGNORECASE,
)
REVOCATION_LINE = re.compile(
    r"REVOCATION\s+OF\s+SELF\s+BANN?ING\s*[-–—:.]*\s*"
    r"(?:MR|MRS|MS|DR|REV)?\.?\s*"
    r"(.*?)\s*[-–—!.]*\s*ID\s*(?:NO|NUMBER)?\.?\s*[:.]?\s*([\d\s]{13,20})",
    re.IGNORECASE,
)

# Second-name detection sources (printed text only — handwriting is NOT reliably
# readable by OCR, so we do not attempt the handwritten page-3 field).
#
# ID card / book forename line, e.g. under "Names:" / "Voorname" / "Forenames".
IDCARD_NAMES = re.compile(
    r"(?:NAMES|VOORNAME|FORENAMES?|FIRST\s*NAMES?)\s*[:\-]?\s*"
    r"([A-Z][A-Z]{2,}(?:\s+[A-Z]{2,}){0,3})",
    re.IGNORECASE,
)
# Words we never count as a person's given name (form/ID boilerplate).
_NAME_STOPWORDS = set(
    "SURNAME VAN SEX GENDER COUNTRY BIRTH NATIONALITY DATE CITIZEN REPUBLIC "
    "AFRICA SOUTH IDENTITY NUMBER CARD NATIONAL STATUS RSA MALE FEMALE SIGNATURE "
    "DO YOU HAVE ANY OTHER NAMES NAME OR ALIAS ALIASES APPLICANT HEREBY APPLY THE "
    "BOARD GAUTENG GAMBLING TO BE EXCLUDED FROM AREAS LICENSEES FULL PLACED LIST "
    "EXCLUDED PERSONS MAINTAINED WILL ".split()
)


def _ocr_page(pdf, idx, scale=3.0):
    page = pdf[idx]
    img = np.array(page.render(scale=scale).to_pil().convert("L"))
    return reader.readtext(img, detail=0)


def extract_record(file_bytes, file_name):
    base = os.path.splitext(file_name)[0].strip()
    fallback = re.sub(r"[^A-Za-z\s]", "", base).strip().upper() or "UNKNOWN APPLICANT"

    full_name = fallback
    first_name = fallback.split()[0] if fallback else ""
    surname = fallback.split()[-1] if fallback else ""
    idn = ""
    doc_type = "UNKNOWN"
    second_name = "Failed to read"   # Yes / No / Failed to read

    try:
        pdf = pdfium.PdfDocument(file_bytes)

        # --- Page 1 (and page 2 as safety net): the printed circular line ---
        p1_text = []
        for idx in range(min(2, len(pdf))):
            p1_text.extend(_ocr_page(pdf, idx))
        joined = re.sub(r"\s+", " ", " ".join(p1_text).upper())

        # --- Determine type from FILENAME first (most reliable signal) ---
        # Files prefixed REV_ / REV__ (any case) are revocations; all others
        # are self-exclusions. Text detection is used only as a fallback.
        fname_upper = file_name.upper()
        filename_says_revocation = bool(re.match(r"^\s*REV[\s_\-]", fname_upper))

        if filename_says_revocation:
            doc_type = "REVOCATION"
            m = REVOCATION_LINE.search(joined) or BANNING_LINE.search(joined)
        else:
            doc_type = "SELF_EXCLUSION"
            m = BANNING_LINE.search(joined) or REVOCATION_LINE.search(joined)

        # Fallback: if the filename gave no clear steer and the line itself
        # explicitly says REVOCATION, trust the text.
        if not filename_says_revocation and REVOCATION_LINE.search(joined) \
                and not BANNING_LINE.search(joined):
            doc_type = "REVOCATION"
            m = REVOCATION_LINE.search(joined)

        if m:
            # Keep only letters/spaces, collapse whitespace, drop 1-char noise tokens.
            raw_name = re.sub(r"[^A-Z\s]", " ", m.group(1).upper())
            raw_name = " ".join(t for t in raw_name.split() if len(t) > 1)
            if len(raw_name) > 2:
                full_name = raw_name
                parts = raw_name.split()
                first_name = parts[0]
                surname = parts[-1]
            digits = re.sub(r"\D", "", m.group(2))
            if len(digits) >= 13:
                idn = digits[:13]

        # --- Second-name detection ---
        # Rule (per user): if a name appears to be present beyond the first
        # name and surname, mark "Yes" — EVEN IF the handwriting can't be read
        # correctly — so a third party can verify. We are detecting the
        # PRESENCE of extra name content, not decoding it.
        #
        # Outcomes:
        #   "Yes"            - evidence of a name beyond first + surname
        #   "No"             - the full-names line reads as exactly two words
        #                      (first + surname only)
        #   "Failed to read" - no full-names line / ID name field found at all
        #
        # Signals (any one triggers "Yes"):
        #   (1) page-1 printed line carries 3+ name tokens (e.g. RENWAN NATHAN
        #       HOFFMAN);
        #   (2) a labelled ID forename field shows a name beyond first+surname;
        #   (3) the handwritten "(FULL NAMES)" line on the form contains MORE
        #       word-blobs than first+surname would account for. Blob COUNT is
        #       used, not the letters, because OCR can't read the cursive but it
        #       can usually tell how many separate chunks were written.
        first_u = first_name.upper()
        surname_u = surname.upper()

        if len(full_name.split()) >= 3:
            second_name = "Yes"
        else:
            found_yes = False
            saw_names_line = False

            for idx in range(len(pdf)):
                page_txt = " ".join(_ocr_page(pdf, idx)).upper()

                # (2) Labelled ID forename field, e.g. "Names: MAGRETH PHYLIES"
                for fm in IDCARD_NAMES.finditer(page_txt):
                    toks = [t for t in fm.group(1).split()
                            if t.isalpha() and len(t) >= 3
                            and t not in _NAME_STOPWORDS
                            and t != surname_u]
                    extra = [t for t in toks if t != first_u]
                    if len(toks) >= 2 and extra:
                        found_yes = True
                    if toks:
                        saw_names_line = True
                if found_yes:
                    break

                # (3) Handwritten "(FULL NAMES)" line on the form. Count the
                # word-blobs written BEFORE the printed "(FULL NAMES)" label.
                # first + surname = 2 blobs; 3+ suggests a middle name present.
                for line in page_txt.split("\n"):
                    if "FULL NAME" not in line:
                        continue
                    saw_names_line = True
                    before = line.split("FULL NAME")[0]
                    before = re.sub(r"^\s*I[\s,]+", "", before)   # drop "I,"
                    before = re.sub(r"[^A-Z\s]", " ", before)
                    blobs = [b for b in before.split()
                             if b not in _NAME_STOPWORDS and len(b) >= 1]
                    if len(blobs) >= 3:
                        found_yes = True
                        break
                    if len(blobs) == 2:
                        second_name = "No"   # reads as first + surname only
                if found_yes:
                    break

            if found_yes:
                second_name = "Yes"
            elif not saw_names_line:
                second_name = "Failed to read"
            # else: keep "No" (a names line was read as exactly two words)

    except Exception:
        pass

    flag = id_flag(idn)

    return {
        "Name & Surname": full_name,
        "Name": first_name,
        "Surname": surname,
        "Identity Number": idn,
        "Second Name": second_name,
        "Document Type": doc_type,
        "_flag": flag,
    }


# ----------------------------------------------------------------------
# Excel output
# ----------------------------------------------------------------------
def create_excel_download(dataframe):
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Registry Database"

    font_title = Font(name="Calibri", size=15, bold=True, color="1F497D")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=11, color="000000")
    fill_header = PatternFill("solid", fgColor="1F497D")
    fill_zebra = PatternFill("solid", fgColor="F2F5F8")
    fill_flag = PatternFill("solid", fgColor="FFC7CE")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "Gauteng Gambling Board — Automated Registry Extraction"
    ws["A1"].font = font_title

    headers = ["Name & Surname", "Name", "Surname", "Identity Number", "Second Name"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    display_cols = ["Name & Surname", "Name", "Surname", "Identity Number", "Second Name"]
    for r, (_, row) in enumerate(dataframe.iterrows(), start=4):
        flagged = bool(str(row["_flag"]).strip())
        for c, key in enumerate(display_cols, start=1):
            cell = ws.cell(row=r, column=c, value=row[key])
            cell.font = font_data
            cell.border = border
            if c == 1:
                cell.alignment = Alignment(horizontal="left")
            else:
                cell.alignment = Alignment(horizontal="center")
            if c == 4:
                cell.number_format = "@"  # preserve leading zeros in ID
            if flagged:
                cell.fill = fill_flag
            elif r % 2 == 0:
                cell.fill = fill_zebra

    ws.row_dimensions[1].height = 25
    ws.row_dimensions[3].height = 24
    for col in ws.columns:
        width = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(width + 4, 18)

    wb.save(output)
    return output.getvalue()


# ----------------------------------------------------------------------
# UI
# ----------------------------------------------------------------------
uploaded_zip = st.file_uploader("Drop your zipped compliance folder (.zip):", type=["zip"])

if uploaded_zip and st.button("🚀 Unpack & Run Extraction Pipeline"):
    records = []
    try:
        with zipfile.ZipFile(uploaded_zip) as z:
            pdfs = [f for f in z.namelist()
                    if f.lower().endswith(".pdf") and not f.startswith("__MACOSX/")]
            if not pdfs:
                st.warning("No PDF files found inside the zip.")
            else:
                bar = st.progress(0)
                status = st.empty()
                for i, info in enumerate(pdfs):
                    name = os.path.basename(info)
                    status.text(f"⏳ [{i+1}/{len(pdfs)}] {name}")
                    with z.open(info) as f:
                        records.append(extract_record(f.read(), name))
                    bar.progress((i + 1) / len(pdfs))
                status.text("🎉 Done.")
    except Exception as e:
        st.error(f"Error reading zip: {e}")

    if records:
        df = pd.DataFrame(records)
        n_flagged = (df["_flag"].str.strip() != "").sum()
        n_second = (df["Second Name"] == "Yes").sum()
        n_rev = (df["Document Type"] == "REVOCATION").sum()

        st.subheader("📋 Processed Registry Data")
        st.dataframe(
            df[["Name & Surname", "Name", "Surname", "Identity Number", "Second Name"]],
            use_container_width=True,
        )
        if n_flagged:
            st.warning(f"⚠️ {n_flagged} row(s) flagged — highlighted red in the Excel. Includes any failed-checksum IDs and all revocations. Check these against the source before submitting.")
        if n_rev:
            st.info(f"ℹ️ {n_rev} revocation(s) detected — these need a manual compliance decision; the tool only extracts the details, it does not approve upliftment.")
        st.caption(f"Second name detected for {n_second} of {len(df)} applicant(s). Blank means none found or handwriting unreadable — not a confirmed 'no'.")

        st.download_button(
            "📥 Download Excel",
            data=create_excel_download(df),
            file_name="Verified_Registry.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
