import io
import re

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font


# Excel layout based on the supplied workbook.
SHEET_NAME = "GREGG'S PROPERTIES"
COLUMNS = ["X", "Y", "Z", "Name", "description", "gx_media_links"]

COLUMN_WIDTHS = {
    "A": 15.0,
    "D": 44.6640625,
    "E": 71.6640625,
    "F": 15.0,
}


def convert_csv(uploaded_file):
    """
    Convert every POINT record in the uploaded CSV.

    X = longitude
    Y = latitude
    Z = 0

    The property name and remaining address/description text are retained.
    No application-defined row limit is applied.
    """
    content = uploaded_file.getvalue().decode("utf-8-sig")

    point_pattern = (
        r'(?m)^"?POINT\s*\(\s*'
        r'([-+]?\d+(?:\.\d+)?)\s+'
        r'([-+]?\d+(?:\.\d+)?)\s*\)"?,'
    )

    matches = list(re.finditer(point_pattern, content))

    if not matches:
        raise ValueError(
            "No POINT records were found. The uploaded CSV must contain "
            "POINT records in the format handled by this converter."
        )

    locations = []

    # Process every detected POINT record, from the first through the last.
    for index, match in enumerate(matches):
        longitude = float(match.group(1))
        latitude = float(match.group(2))

        record_start = match.end()
        record_end = (
            matches[index + 1].start()
            if index + 1 < len(matches)
            else len(content)
        )

        record = content[record_start:record_end].strip()

        # Remove a trailing LINESTRING section, if present.
        record = re.split(
            r'(?m)^"?LINESTRING\s*\(',
            record,
            maxsplit=1
        )[0].strip()

        # Split the property name from the address/description at the
        # first comma only, preserving any additional commas in the text.
        if "," in record:
            name, description = record.split(",", 1)
        else:
            name = record
            description = ""

        locations.append({
            "X": longitude,
            "Y": latitude,
            "Z": 0,
            "Name": name.strip().strip('"'),
            "description": description.strip().strip('"'),
            "gx_media_links": "",
        })

    return pd.DataFrame(locations, columns=COLUMNS)


def create_excel(dataframe):
    """Create an Excel workbook in the supplied template's column layout."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = SHEET_NAME

    # Write the six headers.
    for column_number, header in enumerate(COLUMNS, start=1):
        cell = worksheet.cell(row=1, column=column_number, value=header)
        cell.font = Font(name="Arial", size=10, bold=False)

    # Write every converted record. There is no fixed row count.
    for row_number, values in enumerate(
        dataframe.itertuples(index=False, name=None),
        start=2
    ):
        for column_number, value in enumerate(values, start=1):
            cell = worksheet.cell(
                row=row_number,
                column=column_number,
                value=value
            )
            cell.font = Font(name="Arial", size=10)

    # Apply the column widths from the supplied Excel template.
    for column_letter, width in COLUMN_WIDTHS.items():
        worksheet.column_dimensions[column_letter].width = width

    # Return the completed workbook as downloadable bytes.
    excel_buffer = io.BytesIO()
    workbook.save(excel_buffer)
    excel_buffer.seek(0)

    return excel_buffer.getvalue()


# ---------------- Streamlit website ----------------

st.set_page_config(
    page_title="CSV to Excel Converter",
    page_icon="📄",
    layout="centered"
)

st.title("CSV to Excel Converter")

uploaded_file = st.file_uploader(
    "Upload your CSV file",
    type=["csv"]
)

if uploaded_file is not None:
    st.write(f"**Selected file:** {uploaded_file.name}")

    if st.button("Convert to Excel", type="primary"):
        try:
            converted_data = convert_csv(uploaded_file)
            excel_bytes = create_excel(converted_data)

            # The count is calculated from the uploaded file.
            # It does not determine or restrict the number of exported rows.
            st.success(
                f"Conversion complete: {len(converted_data):,} "
                "property records processed."
            )

            output_filename = (
                f"{uploaded_file.name.rsplit('.', 1)[0]}_converted.xlsx"
            )

            st.download_button(
                label="Download Excel file",
                data=excel_bytes,
                file_name=output_filename,
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                )
            )

        except (UnicodeDecodeError, ValueError) as error:
            st.error(f"Conversion failed: {error}")
        except Exception as error:
            st.error(f"An unexpected error occurred: {error}")
