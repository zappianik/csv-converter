import re
import io

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

SHEET_NAME = "propertiestowing_new"
COLUMNS = ["X", "Y", "Z", "Name", "description", "gx_media_links"]
COLUMN_WIDTHS = {
    "A": 15.0,
    "D": 44.6640625,
    "E": 71.6640625,
    "F": 15.0,
}


def convert_csv(uploaded_file):
    """Parse the POINT-based CSV format used by the original converter."""
    content = uploaded_file.getvalue().decode("utf-8-sig")

    # Find each POINT record and capture longitude and latitude.
    point_pattern = (
        r'(?m)^"?POINT\s*\(\s*'
        r'([-+]?\d+(?:\.\d+)?)\s+'
        r'([-+]?\d+(?:\.\d+)?)\s*\)"?,'
    )
    matches = list(re.finditer(point_pattern, content))

    if not matches:
        raise ValueError(
            "No POINT records were found. This converter expects the same "
            "POINT-based CSV structure as your original convert_csv.py."
        )

    locations = []

    for i, match in enumerate(matches):
        longitude = float(match.group(1))
        latitude = float(match.group(2))

        start = match.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(content)
        record = content[start:end].strip()

        # Remove any trailing LINESTRING records.
        record = re.split(r'(?m)^"?LINESTRING\s*\(', record)[0].strip()

        # Separate the property name from its description.
        if "," in record:
            name, description = record.split(",", 1)
        else:
            name, description = record, ""

        locations.append({
            "X": longitude,
            "Y": latitude,
            "Z": 0,
            "Name": name.strip().strip('"'),
            "description": description.strip().strip('"'),
            "gx_media_links": "",
        })

    return pd.DataFrame(locations, columns=COLUMNS)


def create_excel(df):
    """Create an Excel workbook matching the supplied template's layout."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    # The supplied template uses plain Arial 10 formatting.
    for col_num, header in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(name="Arial", size=10, bold=False)

    for row_num, values in enumerate(df.itertuples(index=False, name=None), start=2):
        for col_num, value in enumerate(values, start=1):
            cell = ws.cell(row=row_num, column=col_num, value=value)
            cell.font = Font(name="Arial", size=10)

    # Match the column widths in the provided Excel workbook.
    for column, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[column].width = width

    # Keep the remaining columns at Excel's standard width, as in the template.
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


st.set_page_config(page_title="CSV to Excel Converter", page_icon="📄", layout="centered")

st.title("CSV to Excel Converter")
st.write(
    "Upload a POINT-based CSV file to convert it into an Excel workbook "
    "using the GREGG'S PROPERTIES column layout."
)

uploaded_file = st.file_uploader("Choose a CSV file", type=["csv"])

if uploaded_file is not None:
    st.write(f"**Selected file:** {uploaded_file.name}")

    if st.button("Convert to Excel", type="primary"):
        try:
            df = convert_csv(uploaded_file)
            excel_file = create_excel(df)

            st.success(f"Successfully converted {len(df):,} properties.")
            st.subheader("Preview")
            st.dataframe(df.head(20), use_container_width=True)

            output_name = f"{uploaded_file.name.rsplit('.', 1)[0]}_converted.xlsx"
            st.download_button(
                label="Download Excel file",
                data=excel_file,
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except (UnicodeDecodeError, ValueError, Exception) as error:
            st.error(f"Conversion failed: {error}")
