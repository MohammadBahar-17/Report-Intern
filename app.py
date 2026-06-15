from __future__ import annotations

import io
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

import streamlit as st
from openpyxl import load_workbook


st.set_page_config(page_title="Intern Report", page_icon="📊", layout="wide")


def is_true(value: object) -> bool:
    return value is True or value == "Y"


def is_method(value: object, expected: str) -> bool:
    return isinstance(value, str) and value.strip().lower() == expected.strip().lower()


def is_effectively_empty(value: object) -> bool:
    return value is None or value == ""


def google_sheets_export_url(sheet_url: str) -> str:
    parsed_url = urlparse(sheet_url.strip())
    if "docs.google.com" not in parsed_url.netloc:
        return sheet_url

    path_parts = [part for part in parsed_url.path.split("/") if part]
    if "spreadsheets" not in path_parts or "d" not in path_parts:
        return sheet_url

    try:
        sheet_id = path_parts[path_parts.index("d") + 1]
    except (ValueError, IndexError):
        return sheet_url

    gid = parse_qs(parsed_url.query).get("gid", ["0"])[0]
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx&gid={gid}"


def load_workbook_from_url(sheet_url: str) -> bytes:
    export_url = google_sheets_export_url(sheet_url)
    request = Request(export_url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(request) as response:
        return response.read()


def build_report(workbook_bytes: bytes) -> dict[str, int]:
    workbook = load_workbook(io.BytesIO(workbook_bytes), data_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    all_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    non_empty_rows = [row for row in all_rows if any(not is_effectively_empty(value) for value in row)]

    if not non_empty_rows:
        raise ValueError("The uploaded workbook does not contain any data.")

    header = non_empty_rows[0]
    data_rows = non_empty_rows[1:]
    column_index = {name: header.index(name) for name in header if name is not None}

    return {
        "emails sent": sum(1 for row in data_rows if is_true(row[column_index["Person Email"]]))
        + sum(1 for row in data_rows if is_true(row[column_index["Simera Support"]])),
        "email response": sum(1 for row in data_rows if is_method(row[column_index["Respond Method"]], "Personal Email")),
        "Videos": sum(1 for row in data_rows if row[column_index["video"]] == "Y"),
        "linkedin profiles": sum(1 for row in data_rows if row[column_index["LinkedIn"]] not in (None, "")),
        "whatsapp massages": sum(1 for row in data_rows if is_true(row[column_index["WhatsApp"]])),
        "Whatsapp response": sum(1 for row in data_rows if is_method(row[column_index["Respond Method"]], "WhatsApped")),
        "total candidates profile": len(data_rows),
    }


st.markdown(
    """
    <style>
    .block-container { padding-top: 2rem; padding-bottom: 2rem; }
    .title { font-size: 2.2rem; font-weight: 800; margin-bottom: 0.25rem; }
    .subtitle { color: #5b6472; font-size: 1rem; margin-bottom: 1.5rem; }
    .metric-card {
        background: linear-gradient(180deg, #ffffff 0%, #f7f9fc 100%);
        border: 1px solid #e6eaf0;
        border-radius: 18px;
        padding: 1.1rem 1.2rem;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
    }
    .metric-label { color: #5b6472; font-size: 0.95rem; margin-bottom: 0.35rem; }
    .metric-value { font-size: 2rem; font-weight: 800; color: #0f172a; line-height: 1; }
    .hint { color: #6b7280; font-size: 0.92rem; margin-top: 0.6rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="title">Intern Excel Report</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Upload an Excel file and get the report instantly.</div>', unsafe_allow_html=True)

input_mode = st.radio("Choose input method", ["Upload file", "Use link"], horizontal=True)

workbook_bytes: bytes | None = None

if input_mode == "Upload file":
    uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx", "xlsm"])
    if uploaded_file is not None:
        workbook_bytes = uploaded_file.getvalue()
else:
    with st.form("sheet_link_form"):
        sheet_url = st.text_input(
            "Paste an Excel or Google Sheets link",
            placeholder="https://docs.google.com/spreadsheets/d/.../edit?gid=0#gid=0",
        )
        submitted = st.form_submit_button("Load link")

    if submitted and sheet_url.strip():
        try:
            workbook_bytes = load_workbook_from_url(sheet_url)
        except Exception as exc:
            st.error(f"Could not load the link: {exc}")

if workbook_bytes is None:
    st.info("Upload the Excel file or paste a shareable link to see the report.")
else:
    try:
        report = build_report(workbook_bytes)
    except Exception as exc:
        st.error(str(exc))
    else:
        columns = st.columns(2)
        order = [
            "emails sent",
            "email response",
            "Videos",
            "linkedin profiles",
            "whatsapp massages",
            "Whatsapp response",
            "total candidates profile",
        ]

        for index, key in enumerate(order):
            with columns[index % 2]:
                st.markdown(
                    f'''<div class="metric-card"><div class="metric-label">{key}</div><div class="metric-value">{report[key]}</div></div>''',
                    unsafe_allow_html=True,
                )

        st.markdown('<div class="hint">The report uses <b>Person Email</b> + <b>Simera Support</b> for emails sent, and <b>Respond Method</b> for responses.</div>', unsafe_allow_html=True)