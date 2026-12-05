"""
IPO / CA Excel to fixed-width text converter
Run:
    python -m pip install streamlit openpyxl pandas
    python -m streamlit run ipo_to_iaf_app.py
"""

import io
import re
from datetime import date, datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

# ----------------------------- Format definitions -----------------------------
ZERO3 = "000"
IPO_HEADERS = {
    "boid": "boid", "qty": "qty", "lockin": "lockin",
    "reason": "reason", "lockintype": "type", "expirydate": "date",
}
CA_HEADERS = {
    **IPO_HEADERS,
    "isin": "isin",
}
DISPLAY = {
    "boid": "BOID", "isin": "ISIN", "qty": "Qty", "lockin": "Lockin",
    "reason": "Reason", "type": "Lockintype", "date": "Expiry Date",
}
DATE_FORMATS = ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d%m%Y")


class SheetFormatError(Exception):
    pass


def is_blank(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def to_int(value, field):
    if isinstance(value, bool):
        raise ValueError(f"{field}: boolean is not a valid number")
    if isinstance(value, (int, float)):
        if value != int(value):
            raise ValueError(f"{field}: '{value}' must be a whole number")
        number = int(value)
    else:
        raw = str(value).strip().replace(",", "")
        if not re.fullmatch(r"\d+(\.0+)?", raw):
            raise ValueError(f"{field}: '{value}' is not a valid whole number")
        number = int(float(raw)) if "." in raw else int(raw)
    if number < 0:
        raise ValueError(f"{field}: negative values are not allowed")
    return number


def numeric_field(number, width, field):
    value = str(number)
    if len(value) > width:
        raise ValueError(f"{field}: {number} exceeds the {width}-digit field")
    return value.zfill(width)


def digits_field(value, field, width):
    if is_blank(value):
        raise ValueError(f"{field} is blank")
    raw = str(value).strip()
    # Excel may expose an integer cell as a float.
    if isinstance(value, float) and value.is_integer():
        raw = str(int(value))
    if not raw.isdigit():
        raise ValueError(f"{field} must contain digits only")
    if len(raw) != width:
        raise ValueError(f"{field} must be exactly {width} digits (found {len(raw)})")
    return raw


def fmt_isin(value):
    if is_blank(value):
        raise ValueError("ISIN is blank")
    raw = str(value).strip().upper()
    if len(raw) != 12 or not raw.isalnum():
        raise ValueError(f"ISIN must be exactly 12 letters/numbers (found {len(raw)})")
    return raw


def fmt_reason(value):
    number = to_int(value, "Reason")
    if number > 99:
        raise ValueError("Reason must be a 1- or 2-digit code (e.g. 06, 08, 99)")
    return f"{number:02d}"


def fmt_type(value):
    raw = str(value).strip()
    if not raw.isascii():
        raise ValueError("Lockintype contains non-English characters")
    if len(raw) > 50:
        raise ValueError(f"Lockintype is {len(raw)} characters; maximum is 50")
    return raw.ljust(50)


def fmt_date(value):
    if isinstance(value, (datetime, date)):
        return value.strftime("%d%m%Y")
    if isinstance(value, (int, float)):
        raw = str(int(value)).zfill(8)
    else:
        raw = str(value).strip()
        if raw.isdigit():
            raw = raw.zfill(8)
        else:
            for pattern in DATE_FORMATS:
                try:
                    return datetime.strptime(raw, pattern).strftime("%d%m%Y")
                except ValueError:
                    continue
            raise ValueError(f"Expiry Date '{value}' is not a recognised date")
    try:
        datetime.strptime(raw, "%d%m%Y")
    except ValueError:
        raise ValueError(f"Expiry Date '{value}' is not a valid ddmmyyyy date")
    return raw


def read_records(source, sheet, mode):
    workbook = load_workbook(source, data_only=True)
    worksheet = workbook[sheet]
    header_map = CA_HEADERS if mode == "CA" else IPO_HEADERS

    columns = {}
    for cell in worksheet[1]:
        if cell.value is not None:
            normalized = re.sub(r"[\s_]+", "", str(cell.value)).lower()
            key = header_map.get(normalized)
            if key:
                columns[key] = cell.column - 1

    missing = [key for key in header_map.values() if key not in columns]
    if missing:
        labels = ", ".join(DISPLAY[key] for key in missing)
        expected = "BOID, ISIN, Qty, Lockin, Reason, Lockintype, Expiry Date" if mode == "CA" else \
                   "BOID, Qty, Lockin, Reason, Lockintype, Expiry Date"
        raise SheetFormatError(f"Missing column(s): {labels}. Expected headers: {expected}")

    for row_number, row in enumerate(
        worksheet.iter_rows(min_row=2, values_only=True), start=2
    ):
        record = {key: (row[index] if index < len(row) else None)
                  for key, index in columns.items()}
        if all(is_blank(value) for value in record.values()):
            continue
        yield row_number, record


def build_record(record, mode):
    boid = digits_field(record["boid"], "BOID", 16)
    qty_number = to_int(record["qty"], "Qty")
    qty = numeric_field(qty_number, 11, "Qty")

    lock_number = 0 if is_blank(record["lockin"]) else to_int(record["lockin"], "Lockin")
    if lock_number > qty_number:
        raise ValueError(f"Lockin ({lock_number}) is greater than Qty ({qty_number})")

    if mode == "CA":
        isin = fmt_isin(record["isin"])
        prefix = boid + "01" + isin + qty + ZERO3
    else:
        prefix = boid + qty + ZERO3

    if lock_number == 0:
        # CA specification: Reason is "00" when there is no lock-in.
        # IPO specification: Reason, Lockintype and Expiry Date are all blank.
        no_lock_reason = "00" if mode == "CA" else "  "
        lock_part = ("0" * 11) + ZERO3 + no_lock_reason + (" " * 50) + (" " * 8)
    else:
        missing = [DISPLAY[key] for key in ("reason", "type", "date")
                   if is_blank(record[key])]
        if missing:
            raise ValueError("Lockin has a value but these fields are blank: " + ", ".join(missing))
        lock_part = (
            numeric_field(lock_number, 11, "Lockin")
            + ZERO3
            + fmt_reason(record["reason"])
            + fmt_type(record["type"])
            + fmt_date(record["date"])
        )

    # CA records must end with C. IPO records must not include a trailing C.
    line = prefix + lock_part + ("C" if mode == "CA" else "")
    expected_length = 119 if mode == "CA" else 104
    if len(line) != expected_length:
        raise ValueError(f"Internal format error: expected {expected_length} characters, got {len(line)}")
    return line


def convert_workbook(data, sheet, mode):
    lines, errors, warnings = [], [], []
    try:
        records = read_records(io.BytesIO(data), sheet, mode)
        for row_number, record in records:
            try:
                if not is_blank(record["boid"]) and not isinstance(record["boid"], str):
                    warnings.append((row_number, "BOID is stored as a number in Excel. "
                                                   "Use Text format to preserve all 16 digits."))
                lines.append(build_record(record, mode))
            except ValueError as exc:
                errors.append((row_number, str(exc)))
    except SheetFormatError:
        raise
    return lines, errors, warnings


def preview_dataframe(data, sheet):
    worksheet = load_workbook(io.BytesIO(data), data_only=True)[sheet]
    values = [[("" if value is None else str(value)) for value in row]
              for row in worksheet.iter_rows(values_only=True)]
    values = [row for row in values if any(cell.strip() for cell in row)]
    if not values:
        return pd.DataFrame()
    headers, counts = [], {}
    for index, header in enumerate(values[0]):
        name = header or f"Column {index + 1}"
        counts[name] = counts.get(name, 0) + 1
        headers.append(name if counts[name] == 1 else f"{name} ({counts[name]})")
    body = [row + [""] * (len(headers) - len(row)) for row in values[1:]]
    return pd.DataFrame(body, columns=headers)


# ----------------------------------- UI ----------------------------------------
st.set_page_config(
    page_title="IPO & CA File Converter",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .stApp { background: #f5f7fb; }
    .block-container { padding-top: 2rem; padding-bottom: 3rem; max-width: 1450px; }
    .hero {
        padding: 1.55rem 1.8rem; border-radius: 18px;
        background: linear-gradient(120deg, #102a43 0%, #176b87 100%);
        color: white; margin-bottom: 1.2rem;
    }
    .hero h1 { color: white; margin: 0 0 .35rem 0; font-size: 2rem; }
    .hero p { color: #e2edf4; margin: 0; font-size: 1rem; }
    .section-card {
        background: white; border: 1px solid #e7edf3; border-radius: 14px;
        padding: 1rem 1.2rem; margin-bottom: 1rem;
    }
    div[data-testid="stMetric"] {
        background: white; border: 1px solid #e7edf3;
        padding: 14px 16px; border-radius: 12px;
    }
    .small-note { color: #526579; font-size: .9rem; }
    div.stButton > button, div.stDownloadButton > button {
        border-radius: 9px; min-height: 2.7rem; font-weight: 600;
    }
</style>
<div class="hero">
  <h1>📄 IPO & CA File Converter</h1>
  <p>Convert Excel allocation data into validated fixed-width text files.</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("⚙️ Conversion settings")
    mode = st.radio("Select file format", ["CA", "IPO"], horizontal=True)
    st.caption("CA includes the fixed 01 field and 12-character ISIN. IPO uses the original layout.")
    st.divider()
    st.markdown("**Output rules**")
    st.write("• Numeric fields are zero-padded")
    st.write("• Text fields are space-padded")
    st.write("• Every record ends with `C`")
    st.write("• Output uses Windows CRLF line breaks")
    st.divider()

st.markdown("### 1. Upload your Excel file")
uploaded = st.file_uploader("Choose an Excel workbook (.xlsx or .xlsm)", type=["xlsx", "xlsm"])

if uploaded is None:
    st.info("Upload an Excel workbook to begin. The first row must contain the required column headers.")
    with st.expander("Required Excel columns"):
        if mode == "CA":
            st.code("BOID | ISIN | Qty | Lockin | Reason | Lockintype | Expiry Date")
        else:
            st.code("BOID | Qty | Lockin | Reason | Lockintype | Expiry Date")
    st.stop()

data = uploaded.getvalue()
try:
    workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheet_names = workbook.sheetnames
except Exception:
    st.error("Could not open this workbook. Please upload a valid .xlsx or .xlsm file.")
    st.stop()

top1, top2 = st.columns([1, 2])
with top1:
    selected_sheet = st.selectbox("Select worksheet", sheet_names)
with top2:
    base_name = uploaded.name.rsplit(".", 1)[0]
    default_name = f"{base_name}_{mode.lower()}.txt"
    output_name = st.text_input("Output file name", value=default_name)

st.markdown("### 2. Review source data")
try:
    preview = preview_dataframe(data, selected_sheet)
    st.dataframe(preview, use_container_width=True, hide_index=True)
except Exception as exc:
    st.error(f"Unable to preview this worksheet: {exc}")
    st.stop()

st.markdown("### 3. Validate and convert")
try:
    lines, errors, warnings = convert_workbook(data, selected_sheet, mode)
except SheetFormatError as exc:
    st.error(str(exc))
    st.stop()

if warnings:
    with st.expander(f"⚠️ Warnings ({len(warnings)})", expanded=True):
        st.dataframe(pd.DataFrame(warnings, columns=["Excel row", "Warning"]),
                     use_container_width=True, hide_index=True)

if errors:
    st.error(f"Conversion stopped: {len(errors)} issue(s) found. No output file has been generated.")
    st.dataframe(pd.DataFrame(errors, columns=["Excel row", "Validation issue"]),
                 use_container_width=True, hide_index=True)
    st.info("Correct the listed rows in Excel, save the workbook, and upload it again.")
    st.stop()

if not lines:
    st.warning("No data rows were found in the selected worksheet.")
    st.stop()

with_lock = sum(line[-(1 + 8 + 50 + 2 + 3 + 11):-(1 + 8 + 50 + 2 + 3 + 11) + 11] != "0" * 11
                for line in lines)
without_lock = len(lines) - with_lock
record_length = 119 if mode == "CA" else 104

m1, m2, m3, m4 = st.columns(4)
m1.metric("Records converted", f"{len(lines):,}")
m2.metric("With lock-in", f"{with_lock:,}")
m3.metric("Without lock-in", f"{without_lock:,}")
m4.metric("Characters per record", str(record_length))

st.success(f"{mode} validation successful. Your output file is ready.")

# CRLF between records and exactly one final Enter after the last record.
# A single CRLF terminates the last record; a second one would add an empty line.
output_text = "\r\n".join(lines) + "\r\n"
output_bytes = output_text.encode("ascii")

st.markdown("### 4. Download output")
download_col, info_col = st.columns([1, 2])
with download_col:
    st.download_button(
        "⬇️ Download converted TXT",
        data=output_bytes,
        file_name=output_name.strip() or default_name,
        mime="text/plain",
        type="primary",
        use_container_width=True,
    )
with info_col:
    st.markdown(
        f'<div class="section-card"><b>Output format:</b> {mode}<br>'
        f'<b>Record length:</b> {record_length} characters<br>'
        f'<b>Final character:</b> C<br>'
        f'<b>Ending:</b> One final Enter (CRLF)</div>',
        unsafe_allow_html=True,
    )

with st.expander("View fixed-width output preview"):
    st.caption(f"Each record contains {record_length} characters. Scroll horizontally to inspect.")
    st.code("\n".join(lines), language=None)
