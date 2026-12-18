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
# Playbet colours as the app theme (dark background, Playbet red)
for _key, _value in {
    "theme.base": "dark",
    "theme.primaryColor": "#e53535",
    "theme.backgroundColor": "#080d1a",
    "theme.secondaryBackgroundColor": "#151d30",
    "theme.textColor": "#ffffff",
}.items():
    st._config.set_option(_key, _value)
st.set_page_config(page_title="Playbet | Self-Exclusion Extractor", layout="wide")

# ----------------------------------------------------------------------
# Playbet look (matches the playbet.net website colours and font)
# ----------------------------------------------------------------------
_PBX_CSS = """
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap">
<style>
:root {
--pbx-bg: #080d1a; --pbx-surface: #0f1525; --pbx-surface2: #151d30;
--pbx-border: rgba(255,255,255,0.08); --pbx-red: #e53535; --pbx-muted: rgba(255,255,255,0.55);
}
html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
background: var(--pbx-bg) !important; color: #fff !important;
}
.stApp, .stApp p, .stApp label, .stApp input, .stApp button, .stApp h1, .stApp h2, .stApp h3 {
font-family: 'Poppins', -apple-system, BlinkMacSystemFont, sans-serif !important;
}
[data-testid="stSidebar"], [data-testid="collapsedControl"] { display: none !important; }
.block-container { max-width: 1100px; padding-top: 2.5rem; }
.pbx-head { margin-bottom: 26px; }
.pbx-brand { font-size: 13px; font-weight: 800; letter-spacing: 0.28em; color: var(--pbx-red); }
.pbx-eyebrow { display: flex; align-items: center; gap: 12px; margin-top: 18px;
font-size: 12px; font-weight: 700; letter-spacing: 0.22em; color: var(--pbx-red); }
.pbx-eyebrow::before { content: ''; width: 34px; height: 2px; background: var(--pbx-red); }
.pbx-title { font-size: 34px; font-weight: 800; line-height: 1.15; color: var(--pbx-red); margin: 6px 0 8px; }
.pbx-title span { color: #fff; }
.pbx-sub { font-size: 14px; color: var(--pbx-muted); }
.pbx-card { background: var(--pbx-surface2); border: 1px solid var(--pbx-border);
border-radius: 12px; padding: 22px 24px; margin-bottom: 18px; }
.stApp .pbx-card h3 { padding:0 !important; font-size: 16px; font-weight: 700; color: #fff; margin: 0 0 4px; }
.stApp .pbx-card p { font-size: 13px; color: var(--pbx-muted); margin: 0; }
.pbx-stats { display: flex; gap: 12px; flex-wrap: wrap; margin: 6px 0 18px; }
.pbx-stat { flex: 1 1 160px; background: var(--pbx-surface2); border: 1px solid var(--pbx-border);
border-radius: 10px; padding: 14px 16px; }
.pbx-stat b { display: block; font-size: 26px; font-weight: 800; color: #fff; line-height: 1.1; }
.pbx-stat span { font-size: 11px; font-weight: 600; letter-spacing: 0.08em; text-transform: uppercase; color: var(--pbx-muted); }
.pbx-stat.is-red b { color: var(--pbx-red); }
[data-testid="stWidgetLabel"] p { color: #fff !important; }
.stTextInput [data-baseweb="input"], .stTextInput [data-baseweb="input"] div, .stTextInput button { background: var(--pbx-surface) !important; color: #fff !important; }
.stTextInput input { background: var(--pbx-surface) !important; color: #fff !important;
border: 1px solid var(--pbx-border) !important; border-radius: 8px !important; }
[data-testid="stFileUploaderDropzone"], [data-testid="stFileUploader"] section {
background: var(--pbx-surface) !important; border: 1.5px dashed rgba(229,53,53,0.55) !important; border-radius: 10px !important;
}
[data-testid="stFileUploaderDropzoneInstructions"] * { color: var(--pbx-muted) !important; }
.stButton > button, .stDownloadButton > button, .stFormSubmitButton > button {
background: var(--pbx-red) !important; color: #fff !important; border: 1px solid var(--pbx-red) !important;
border-radius: 8px !important; font-weight: 700 !important; letter-spacing: 0.04em; padding: 0.55rem 1.4rem !important;
}
.stButton > button:hover, .stDownloadButton > button:hover, .stFormSubmitButton > button:hover {
background: #c62a2a !important; border-color: #c62a2a !important;
}
.stButton > button p, .stDownloadButton > button p, .stFormSubmitButton > button p { color: #fff !important; }
[data-testid="stProgress"] > div > div > div > div { background-color: var(--pbx-red) !important; }
[data-testid="stDataFrame"] { border: 1px solid var(--pbx-border); border-radius: 10px; overflow: hidden; }
[data-testid="stForm"] { background: var(--pbx-surface2); border: 1px solid var(--pbx-border) !important; border-radius: 12px; padding: 24px; }
</style>
"""
# Blank lines are removed so Streamlit treats this as raw HTML, not text.
st.markdown(_PBX_CSS, unsafe_allow_html=True)


def _html(markup):
    st.markdown("".join(line.strip() for line in markup.splitlines()), unsafe_allow_html=True)


def page_header(subtitle):
    _html(
        f"""
        <div class="pbx-head">
          <div class="pbx-brand">PLAYBET</div>
          <div class="pbx-eyebrow">COMPLIANCE TOOL</div>
          <div class="pbx-title"><span>Self-Exclusion</span> Extractor</div>
          <div class="pbx-sub">{subtitle}</div>
        </div>
        """
    )


# --- PASSWORD GATE (read from the APP_PASSWORD secret, NOT hardcoded) ---
APP_PASSWORD = os.environ.get("APP_PASSWORD", "")

if not APP_PASSWORD:
    page_header("Gauteng Gambling Board self-exclusion and revocation circulars")
    st.error("The APP_PASSWORD secret is not set. Add it to the app's secrets / environment variables.")
    st.stop()

if not st.session_state.get("pbx_unlocked"):
    page_header("Gauteng Gambling Board self-exclusion and revocation circulars")
    left, centre, right = st.columns([1, 1.4, 1])
    with centre:
        with st.form("pbx_login"):
            st.markdown(
                "<div class='pbx-card' style='background:none;border:none;padding:0;margin-bottom:10px'>"
                "<h3>🔒 Restricted access</h3>"
                "<p>Enter the team access password to continue.</p></div>",
                unsafe_allow_html=True,
            )
            password_input = st.text_input("Team access password", type="password")
            submitted = st.form_submit_button("Unlock", use_container_width=True)
        if submitted:
            if password_input == APP_PASSWORD:
                st.session_state["pbx_unlocked"] = True
                st.rerun()
            else:
                st.error("Incorrect password. Please try again.")
    st.stop()

page_header("Upload one .zip of the compliance folder. Handles both self-exclusion and revocation circulars.")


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

        # Each page is OCR'd at most once per file; later steps reuse the
        # stored text instead of reading the same page again (same results,
        # less time).
        ocr_cache = {}

        def ocr(idx):
            if idx not in ocr_cache:
                ocr_cache[idx] = _ocr_page(pdf, idx)
            return ocr_cache[idx]

        # --- Page 1 (and page 2 as safety net): the printed circular line ---
        p1_text = []
        for idx in range(min(2, len(pdf))):
            p1_text.extend(ocr(idx))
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
                page_txt = " ".join(ocr(idx)).upper()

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
st.markdown(
    "<div class='pbx-card'><h3>1. Upload the compliance folder</h3>"
    "<p>Zip the folder of PDF circulars and drop the single .zip file below.</p></div>",
    unsafe_allow_html=True,
)
uploaded_zip = st.file_uploader("Compliance folder (.zip)", type=["zip"])

if uploaded_zip and st.button("Run extraction"):
    records = []
    try:
        with zipfile.ZipFile(uploaded_zip) as z:
            pdfs = [f for f in z.namelist()
                    if f.lower().endswith(".pdf") and not f.startswith("__MACOSX/")]
            if not pdfs:
                st.warning("No PDF files were found inside the zip.")
            else:
                bar = st.progress(0)
                status = st.empty()
                for i, info in enumerate(pdfs):
                    name = os.path.basename(info)
                    status.text(f"Reading {i+1} of {len(pdfs)}: {name}")
                    with z.open(info) as f:
                        records.append(extract_record(f.read(), name))
                    bar.progress((i + 1) / len(pdfs))
                status.text(f"Done: {len(pdfs)} file(s) read.")
    except Exception as e:
        st.error(f"The zip could not be read: {e}")

    if records:
        df = pd.DataFrame(records)
        n_flagged = (df["_flag"].str.strip() != "").sum()
        n_second = (df["Second Name"] == "Yes").sum()
        n_rev = (df["Document Type"] == "REVOCATION").sum()

        st.markdown(
            "<div class='pbx-card' style='margin-top:18px'><h3>2. Check the results</h3>"
            "<p>Review the extracted details below, then download the Excel file.</p></div>",
            unsafe_allow_html=True,
        )
        _html(
            f"""
            <div class="pbx-stats">
              <div class="pbx-stat"><b>{len(df)}</b><span>Applicants</span></div>
              <div class="pbx-stat{' is-red' if n_flagged else ''}"><b>{n_flagged}</b><span>Flagged IDs</span></div>
              <div class="pbx-stat"><b>{n_rev}</b><span>Revocations</span></div>
              <div class="pbx-stat"><b>{n_second}</b><span>Second name found</span></div>
            </div>
            """
        )
        st.dataframe(
            df[["Name & Surname", "Name", "Surname", "Identity Number", "Second Name"]],
            use_container_width=True,
        )
        if n_flagged:
            st.warning(f"{n_flagged} row(s) flagged and highlighted red in the Excel file: the ID number is missing, not 13 digits, fails the checksum or has an invalid date of birth. Check these against the source PDFs before submitting.")
        if n_rev:
            st.info(f"{n_rev} revocation(s) found. These need a manual compliance decision: the tool only extracts the details, it does not approve upliftment.")
        st.caption(f"Second name found for {n_second} of {len(df)} applicant(s). \"Failed to read\" means no name line could be read (for example unreadable handwriting); it is not a confirmed \"No\".")

        st.download_button(
            "Download Excel",
            data=create_excel_download(df),
            file_name="Verified_Registry.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
