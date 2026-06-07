import streamlit as st
import pandas as pd
import re
from pathlib import Path
from io import BytesIO
from email import policy
from email.parser import BytesParser
from bs4 import BeautifulSoup

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# =====================================================
# KONFIGURASI HALAMAN
# =====================================================

st.set_page_config(
    page_title="Yahoo Finance Financial Statement Scraper",
    page_icon="📊",
    layout="wide"
)





st.markdown(
    """
    ### Developed by Prana Ugiana Gio

    **Website:** [pranaugi.com](https://pranaugi.com/)

    **YouTube:** [STATKOMAT](https://www.youtube.com/@STATKOMAT)

    **Online Store:** [lynk.id/statkomat](https://lynk.id/statkomat)

    **Training Data for This Application:**  
    [Download training data from Google Drive](https://drive.google.com/drive/folders/1vAxCgErxO2gouXTZKXn-fGCeXRodn3aK?usp=sharing)


    ---
    """
)




st.title("📊 Yahoo Finance Financial Statement Scraper")
st.caption(
    "Upload file Balance Sheet, Cash Flow, dan Income Statement dari Yahoo Finance, "
    "lalu gabungkan menjadi 1 file Excel."
)


# =====================================================
# DAFTAR VARIABEL
# =====================================================

BALANCE_SHEET_VARIABLES = [
    "Total Assets",
    "Total Liabilities Net Minority Interest",
    "Total Equity Gross Minority Interest",
    "Total Capitalization",
    "Common Stock Equity",
    "Capital Lease Obligations",
    "Net Tangible Assets",
    "Working Capital",
    "Invested Capital",
    "Tangible Book Value",
    "Total Debt",
    "Share Issued",
    "Ordinary Shares Number"
]

CASH_FLOW_VARIABLES = [
    "Cash Flows from Used in Operating Activities Direct",
    "Investing Cash Flow",
    "Financing Cash Flow",
    "End Cash Position",
    "Capital Expenditure",
    "Issuance of Capital Stock",
    "Issuance of Debt",
    "Repayment of Debt",
    "Free Cash Flow"
]

INCOME_STATEMENT_VARIABLES = [
    "Total Revenue",
    "Cost of Revenue",
    "Gross Profit",
    "Operating Expense",
    "Operating Income",
    "Net Non Operating Interest Income Expense",
    "Pretax Income",
    "Tax Provision",
    "Net Income Common Stockholders",
    "Diluted NI Available to Com Stockholders",
    "Basic EPS",
    "Diluted EPS",
    "Basic Average Shares",
    "Diluted Average Shares",
    "Rent Expense Supplemental",
    "Total Expenses",
    "Net Income from Continuing & Discontinued Operation",
    "Normalized Income",
    "Interest Income",
    "Interest Expense",
    "Net Interest Income",
    "EBIT",
    "EBITDA",
    "Reconciled Cost of Revenue",
    "Reconciled Depreciation",
    "Net Income from Continuing Operation Net Minority Interest",
    "Total Unusual Items Excluding Goodwill",
    "Total Unusual Items",
    "Normalized EBITDA",
    "Tax Rate for Calcs",
    "Tax Effect of Unusual Items"
]


# =====================================================
# FUNGSI BANTUAN
# =====================================================

def clean_company_name(filename):
    """
    Mengubah:
    PT Kalbe Farma Tbk. (KLBF.JK) Balance Sheet - Yahoo Finance.mhtml

    menjadi:
    PT Kalbe Farma Tbk. (KLBF.JK)
    """

    name = Path(filename).stem

    name = re.sub(
        r"\s*(Balance Sheet|Cash Flow|Income Statement)\s*-\s*Yahoo Finance.*$",
        "",
        name,
        flags=re.IGNORECASE
    )

    return name.strip()


def extract_ticker(text):
    match = re.search(r"\(([A-Z0-9]+\.JK)\)", str(text))
    if match:
        return match.group(1)
    return ""


def extract_html_from_uploaded_file(uploaded_file):
    """
    Membaca file MHTML / MHT / HTML yang diupload Streamlit.
    """

    file_name = uploaded_file.name
    file_bytes = uploaded_file.getvalue()
    suffix = Path(file_name).suffix.lower()

    if suffix in [".mhtml", ".mht"]:
        msg = BytesParser(policy=policy.default).parsebytes(file_bytes)

        html_parts = []

        if msg.is_multipart():
            for part in msg.walk():
                if part.get_content_type() == "text/html":
                    try:
                        content = part.get_content()
                    except Exception:
                        payload = part.get_payload(decode=True)
                        charset = part.get_content_charset() or "utf-8"
                        content = payload.decode(charset, errors="ignore")

                    if isinstance(content, bytes):
                        content = content.decode("utf-8", errors="ignore")

                    html_parts.append(content)
        else:
            content = msg.get_content()

            if isinstance(content, bytes):
                content = content.decode("utf-8", errors="ignore")

            html_parts.append(content)

        if not html_parts:
            raise ValueError(f"HTML tidak ditemukan dalam file: {file_name}")

        return max(html_parts, key=len)

    else:
        try:
            return file_bytes.decode("utf-8")
        except Exception:
            return file_bytes.decode("latin-1", errors="ignore")


def clean_value(value):
    """
    Membersihkan angka dari Yahoo Finance.

    Contoh:
    32,627,776,000 -> 32627776000
    (123,456) -> -123456
    -- -> kosong
    """

    if value is None:
        return pd.NA

    value = str(value).strip().replace("\xa0", "")

    if value in ["", "-", "--", "N/A", "nan", "None"]:
        return pd.NA

    negative = False

    if value.startswith("(") and value.endswith(")"):
        negative = True
        value = value[1:-1]

    value = value.replace(",", "")
    value = value.replace("%", "")
    value = value.strip()

    try:
        number = float(value)

        if negative:
            number = -number

        if number.is_integer():
            return int(number)

        return number

    except Exception:
        return value


def parse_yahoo_financial_statement(uploaded_file):
    """
    Parse file Yahoo Finance Financial Statement.
    Output:
    {
        "Total Assets": {2025: 123, 2024: 456},
        ...
    }
    """

    html = extract_html_from_uploaded_file(uploaded_file)
    soup = BeautifulSoup(html, "html.parser")

    header_row = soup.select_one("div.tableHeader div.row")

    if header_row is None:
        raise ValueError(
            f"Header tabel tidak ditemukan pada file: {uploaded_file.name}"
        )

    header_columns = header_row.find_all("div", recursive=False)

    date_headers = [
        col.get_text(" ", strip=True)
        for col in header_columns[1:]
    ]

    col_index_to_year = {}

    for idx, header in enumerate(date_headers):
        match = re.search(r"(20\d{2})", header)

        if match:
            year = int(match.group(1))
            col_index_to_year[idx] = year

    result = {}

    for row_title in soup.select("div.rowTitle"):
        variable_name = row_title.get("title") or row_title.get_text(" ", strip=True)
        variable_name = variable_name.strip()

        row_div = row_title.find_parent(
            lambda tag: tag.name == "div"
            and tag.get("class")
            and "row" in tag.get("class")
        )

        if row_div is None:
            continue

        row_columns = row_div.find_all("div", recursive=False)

        if len(row_columns) <= 1:
            continue

        value_columns = row_columns[1:]

        if variable_name not in result:
            result[variable_name] = {}

        for idx, col in enumerate(value_columns):
            if idx not in col_index_to_year:
                continue

            year = col_index_to_year[idx]
            value_text = col.get_text(" ", strip=True)
            result[variable_name][year] = clean_value(value_text)

    return result


def build_final_dataframe(
    company_name,
    target_years,
    balance_data,
    cash_flow_data,
    income_data
):
    final_rows = []

    for year in target_years:
        row = {
            "Company": company_name,
            "Year": year
        }

        for variable in BALANCE_SHEET_VARIABLES:
            row[variable] = balance_data.get(variable, {}).get(year, pd.NA)

        for variable in CASH_FLOW_VARIABLES:
            row[variable] = cash_flow_data.get(variable, {}).get(year, pd.NA)

        for variable in INCOME_STATEMENT_VARIABLES:
            row[variable] = income_data.get(variable, {}).get(year, pd.NA)

        final_rows.append(row)

    columns = (
        ["Company", "Year"]
        + BALANCE_SHEET_VARIABLES
        + CASH_FLOW_VARIABLES
        + INCOME_STATEMENT_VARIABLES
    )

    return pd.DataFrame(final_rows, columns=columns)


def make_missing_variable_table(balance_data, cash_flow_data, income_data):
    rows = []

    for variable in BALANCE_SHEET_VARIABLES:
        rows.append({
            "Statement": "Balance Sheet",
            "Variable": variable,
            "Found": "Yes" if variable in balance_data else "No"
        })

    for variable in CASH_FLOW_VARIABLES:
        rows.append({
            "Statement": "Cash Flow",
            "Variable": variable,
            "Found": "Yes" if variable in cash_flow_data else "No"
        })

    for variable in INCOME_STATEMENT_VARIABLES:
        rows.append({
            "Statement": "Income Statement",
            "Variable": variable,
            "Found": "Yes" if variable in income_data else "No"
        })

    return pd.DataFrame(rows)


def dataframe_to_excel_bytes(df):
    """
    Menyimpan dataframe ke Excel dalam bentuk bytes.
    Hanya 1 sheet: Financial Data.
    """

    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Financial Data", index=False)

        workbook = writer.book
        worksheet = writer.sheets["Financial Data"]

        header_fill = PatternFill(
            start_color="D9EAF7",
            end_color="D9EAF7",
            fill_type="solid"
        )

        thin_border = Border(
            left=Side(style="thin", color="DDDDDD"),
            right=Side(style="thin", color="DDDDDD"),
            top=Side(style="thin", color="DDDDDD"),
            bottom=Side(style="thin", color="DDDDDD")
        )

        worksheet.freeze_panes = "C2"

        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )
            cell.border = thin_border

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin_border

        worksheet.column_dimensions["A"].width = 45
        worksheet.column_dimensions["B"].width = 10

        for col_idx in range(3, worksheet.max_column + 1):
            col_letter = get_column_letter(col_idx)
            worksheet.column_dimensions[col_letter].width = 24

        for row in worksheet.iter_rows(
            min_row=2,
            min_col=3,
            max_col=worksheet.max_column
        ):
            for cell in row:
                cell.number_format = '#,##0.00'

    output.seek(0)
    return output.getvalue()


# =====================================================
# SIDEBAR
# =====================================================

st.sidebar.header("1. Upload File Yahoo Finance")

balance_file = st.sidebar.file_uploader(
    "Upload Balance Sheet",
    type=["mhtml", "mht", "html", "htm"],
    key="balance_file"
)

cash_flow_file = st.sidebar.file_uploader(
    "Upload Cash Flow",
    type=["mhtml", "mht", "html", "htm"],
    key="cash_flow_file"
)

income_file = st.sidebar.file_uploader(
    "Upload Income Statement",
    type=["mhtml", "mht", "html", "htm"],
    key="income_file"
)

st.sidebar.header("2. Pengaturan Output")

years_text = st.sidebar.text_input(
    "Tahun yang diambil",
    value="2022, 2023, 2024, 2025"
)

process_button = st.sidebar.button("🚀 Proses Data", type="primary")


# =====================================================
# MAIN APP
# =====================================================

if not process_button:
    st.info("Silakan upload 3 file Yahoo Finance, lalu klik tombol **Proses Data**.")
    st.stop()

if balance_file is None or cash_flow_file is None or income_file is None:
    st.error("Mohon upload ketiga file: Balance Sheet, Cash Flow, dan Income Statement.")
    st.stop()

try:
    target_years = [
        int(year.strip())
        for year in years_text.split(",")
        if year.strip()
    ]

    if not target_years:
        raise ValueError("Daftar tahun kosong.")

except Exception:
    st.error("Format tahun salah. Contoh yang benar: 2022, 2023, 2024, 2025")
    st.stop()


try:
    with st.spinner("Membaca file Balance Sheet..."):
        balance_data = parse_yahoo_financial_statement(balance_file)

    with st.spinner("Membaca file Cash Flow..."):
        cash_flow_data = parse_yahoo_financial_statement(cash_flow_file)

    with st.spinner("Membaca file Income Statement..."):
        income_data = parse_yahoo_financial_statement(income_file)

except Exception as e:
    st.error(f"Gagal membaca file: {e}")
    st.stop()


default_company_name = clean_company_name(balance_file.name)

company_name = st.text_input(
    "Nama Perusahaan",
    value=default_company_name
)

df_final = build_final_dataframe(
    company_name=company_name,
    target_years=target_years,
    balance_data=balance_data,
    cash_flow_data=cash_flow_data,
    income_data=income_data
)

df_missing = make_missing_variable_table(
    balance_data=balance_data,
    cash_flow_data=cash_flow_data,
    income_data=income_data
)


# =====================================================
# PREVIEW
# =====================================================

st.subheader("Preview Data Gabungan")
st.dataframe(df_final, use_container_width=True)

st.subheader("Cek Variabel yang Ditemukan")
st.dataframe(df_missing, use_container_width=True)

total_missing = (df_missing["Found"] == "No").sum()

if total_missing > 0:
    st.warning(
        f"Ada {total_missing} variabel yang tidak ditemukan di file Yahoo Finance. "
        "Cek tabel di atas untuk melihat variabel mana yang kosong."
    )
else:
    st.success("Semua variabel target ditemukan.")


# =====================================================
# DOWNLOAD EXCEL
# =====================================================

excel_bytes = dataframe_to_excel_bytes(df_final)

ticker = extract_ticker(company_name)

if ticker:
    output_filename = f"{ticker}_financial_statement_merged.xlsx"
else:
    output_filename = "financial_statement_merged.xlsx"

st.download_button(
    label="⬇️ Download Excel",
    data=excel_bytes,
    file_name=output_filename,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)