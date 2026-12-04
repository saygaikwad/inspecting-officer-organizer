
import streamlit as st
import pandas as pd
import re
import io
import os

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


# =========================================================
# PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Inspecting Officer Organizer | SSC",
    page_icon="📋",
    layout="wide"
)


# =========================================================
# REMUNERATION RATES
# =========================================================

REMUNERATION = {
    ("retired", "A"): {"full": 2000, "single": 1200},
    ("retired", "B"): {"full": 1500, "single": 900},
    ("working", "A"): {"full": 1200, "single": 1000},
    ("working", "B"): {"full": 900, "single": 750},
}


# =========================================================
# DISTANCE ALLOWANCE
# =========================================================

def get_distance_allowance(distance):

    if distance <= 20:
        return 300

    elif distance <= 50:
        return 500

    else:
        return 750


# =========================================================
# CLEAN EXCEL COLUMN HEADINGS
# =========================================================

def clean_column_name(col):

    col = str(col)

    col = col.replace("\xa0", " ")
    col = col.replace("\ufeff", "")
    col = col.replace("\u200b", "")
    col = col.replace("\n", " ")
    col = col.replace("\r", " ")

    col = re.sub(r"\s+", " ", col)

    return col.strip().lower()


# =========================================================
# NORMALIZE STATUS
# =========================================================

def normalize_status(value):

    value = str(value).strip().lower()

    if "retir" in value:
        return "retired"

    if "work" in value or "serv" in value:
        return "working"

    return value


# =========================================================
# NORMALIZE GROUP
# =========================================================

def normalize_group(value):

    value = str(value).strip().upper()

    if "A" in value:
        return "A"

    if "B" in value:
        return "B"

    return value


# =========================================================
# CALCULATE OFFICER PAYMENT
# =========================================================

def calculate_payment(
    status,
    group,
    full_days,
    single_days,
    distance
):

    status = normalize_status(status)
    group = normalize_group(group)

    rate_key = (status, group)

    if rate_key not in REMUNERATION:
        raise ValueError(
            f"Invalid status/group combination: {status}, {group}"
        )

    rates = REMUNERATION[rate_key]

    full_amount = rates["full"] * full_days
    single_amount = rates["single"] * single_days

    total_duty_days = full_days + single_days

    distance_rate = get_distance_allowance(distance)

    distance_amount = distance_rate * total_duty_days

    total_amount = (
        full_amount
        + single_amount
        + distance_amount
    )

    return {
        "Full Shift Rate": rates["full"],
        "Single Shift Rate": rates["single"],
        "Full Shift Amount": full_amount,
        "Single Shift Amount": single_amount,
        "Total Duty Days": total_duty_days,
        "Distance Allowance Per Day": distance_rate,
        "Distance Allowance Amount": distance_amount,
        "Total Amount": total_amount
    }


# =========================================================
# CREATE FORMATTED EXCEL
# =========================================================

def create_bordered_excel(summary, exam_name):

    output = io.BytesIO()

    wb = Workbook()
    ws = wb.active
    ws.title = "Duty Summary"

    total_columns = len(summary.columns)

    # -----------------------------------------------------
    # TITLE
    # -----------------------------------------------------

    ws.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=total_columns
    )

    title_cell = ws.cell(row=1, column=1)
    title_cell.value = exam_name.upper()

    title_cell.font = Font(
        name="Arial",
        size=14,
        bold=True,
        color="FFFFFF"
    )

    title_cell.fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    title_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    ws.row_dimensions[1].height = 30

    # -----------------------------------------------------
    # SUBTITLE
    # -----------------------------------------------------

    ws.merge_cells(
        start_row=2,
        start_column=1,
        end_row=2,
        end_column=total_columns
    )

    subtitle = ws.cell(row=2, column=1)
    subtitle.value = "INSPECTING OFFICER DUTY AND REMUNERATION SUMMARY"

    subtitle.font = Font(
        name="Arial",
        size=11,
        bold=True
    )

    subtitle.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    ws.row_dimensions[2].height = 24

    # -----------------------------------------------------
    # TABLE HEADERS
    # -----------------------------------------------------

    header_row = 4

    for col_num, column_name in enumerate(
        summary.columns,
        start=1
    ):

        cell = ws.cell(
            row=header_row,
            column=col_num
        )

        cell.value = column_name

        cell.font = Font(
            bold=True,
            color="FFFFFF",
            size=10
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="4472C4"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    ws.row_dimensions[header_row].height = 35

    # -----------------------------------------------------
    # TABLE DATA
    # -----------------------------------------------------

    for row_num, row_data in enumerate(
        summary.itertuples(index=False, name=None),
        start=header_row + 1
    ):

        for col_num, value in enumerate(
            row_data,
            start=1
        ):

            cell = ws.cell(
                row=row_num,
                column=col_num
            )

            if pd.isna(value):
                value = ""

            cell.value = value

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

            cell.font = Font(
                name="Arial",
                size=10
            )

    # -----------------------------------------------------
    # BORDERS
    # -----------------------------------------------------

    thin_border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000")
    )

    for row in ws.iter_rows(
        min_row=header_row,
        max_row=header_row + len(summary),
        min_col=1,
        max_col=total_columns
    ):

        for cell in row:
            cell.border = thin_border

    # -----------------------------------------------------
    # COLUMN WIDTHS
    # -----------------------------------------------------

    for col_num, column_name in enumerate(
        summary.columns,
        start=1
    ):

        max_length = len(str(column_name))

        for row_num in range(
            header_row + 1,
            header_row + len(summary) + 1
        ):

            value = ws.cell(
                row=row_num,
                column=col_num
            ).value

            if value is not None:
                max_length = max(
                    max_length,
                    len(str(value))
                )

        ws.column_dimensions[
            get_column_letter(col_num)
        ].width = min(max(max_length + 3, 14), 35)

    # -----------------------------------------------------
    # FREEZE PANES AND FILTER
    # -----------------------------------------------------

    ws.freeze_panes = "A5"

    if len(summary) > 0:
        ws.auto_filter.ref = (
            f"A4:{get_column_letter(total_columns)}"
            f"{header_row + len(summary)}"
        )

    wb.save(output)

    output.seek(0)

    return output


# =========================================================
# SESSION STATE
# =========================================================

if "assignments" not in st.session_state:
    st.session_state.assignments = []


# =========================================================
# SIDEBAR - CONTROL PANEL
# =========================================================

st.sidebar.title("⚙️ Control Panel")

custom_exam_name = st.sidebar.text_input(
    "Custom Examination Name",
    placeholder="Enter examination name"
)

uploaded_file = st.sidebar.file_uploader(
    "Upload Inspecting Officers Master Excel",
    type=["xlsx", "xls"]
)


# =========================================================
# MAIN PAGE
# =========================================================

st.title("📋 Inspecting Officer Organizer | SSC")

st.caption(
    "Manage inspecting officer assignments and generate "
    "duty remuneration summaries."
)


# =========================================================
# CHECK FILE UPLOAD
# =========================================================

if uploaded_file is None:

    st.info(
        "Please upload the Inspecting Officers Master Excel "
        "from the Control Panel to continue."
    )

    st.stop()


# =========================================================
# READ MASTER EXCEL
# =========================================================

try:

    df = pd.read_excel(uploaded_file)

except Exception as e:

    st.error(f"Unable to read Excel file: {e}")
    st.stop()


# =========================================================
# CLEAN MASTER EXCEL HEADINGS
# =========================================================

df.columns = [
    clean_column_name(col)
    for col in df.columns
]


# =========================================================
# MASTER EXCEL COLUMN MAPPING
# =========================================================

NAME_COL = "name of inspecting officer"
GROUP_COL = "group 'a' & 'b'"
STATUS_COL = "status"
BANK_COL = "name of bank & branch"
ACC_COL = "account no"
IFSC_COL = "ifsc code"
CITY_COL = "city"

OUTPUT_NAME_COL = "Name of Center Coordinator"


# =========================================================
# CHECK REQUIRED COLUMNS
# =========================================================

required_cols = [
    NAME_COL,
    GROUP_COL,
    STATUS_COL,
    BANK_COL,
    ACC_COL,
    IFSC_COL,
    CITY_COL
]

missing = [
    col for col in required_cols
    if col not in df.columns
]

if missing:

    st.error(f"Missing Columns: {missing}")

    st.write(
        "Available columns detected in your uploaded Excel:"
    )

    st.write(df.columns.tolist())

    st.stop()


# =========================================================
# CLEAN MASTER DATA
# =========================================================

for col in required_cols:

    df[col] = df[col].fillna("").astype(str).str.strip()


df = df[
    df[NAME_COL].ne("")
].copy()


if df.empty:

    st.error("No Inspecting Officer records found in the Excel.")
    st.stop()


# =========================================================
# CITY SELECTION
# =========================================================

st.divider()

st.subheader("1. Select City and Inspecting Officers")

cities = sorted(
    df[CITY_COL].dropna().unique().tolist()
)

selected_city = st.selectbox(
    "Select City",
    options=cities
)


# =========================================================
# OFFICER SELECTION
# =========================================================

city_df = df[
    df[CITY_COL] == selected_city
].copy()

officer_options = sorted(
    city_df[NAME_COL].unique().tolist()
)

selected_officers = st.multiselect(
    "Select Inspecting Officer(s)",
    options=officer_options
)


# =========================================================
# ASSIGNMENT DETAILS
# =========================================================

st.subheader("2. Enter Duty Details")

col1, col2, col3 = st.columns(3)

with col1:

    distance = st.number_input(
        "Distance from Headquarters (KM)",
        min_value=0.0,
        value=0.0,
        step=1.0
    )

with col2:

    full_days = st.number_input(
        "Full Shift Days",
        min_value=0,
        value=0,
        step=1
    )

with col3:

    single_days = st.number_input(
        "Single Shift Days",
        min_value=0,
        value=0,
        step=1
    )


# =========================================================
# ADD ASSIGNMENTS
# =========================================================

if st.button(
    "➕ Add Selected Officers",
    type="primary",
    use_container_width=True
):

    if not selected_officers:

        st.warning("Please select at least one officer.")

    elif full_days == 0 and single_days == 0:

        st.warning("Please enter at least one duty day.")

    else:

        added_count = 0

        for officer_name in selected_officers:

            officer_row = city_df[
                city_df[NAME_COL] == officer_name
            ].iloc[0]

            status = normalize_status(
                officer_row[STATUS_COL]
            )

            group = normalize_group(
                officer_row[GROUP_COL]
            )

            try:

                payment = calculate_payment(
                    status,
                    group,
                    int(full_days),
                    int(single_days),
                    float(distance)
                )

            except ValueError as e:

                st.error(
                    f"{officer_name}: {e}"
                )

                continue

            assignment = {
                "City": selected_city,
                OUTPUT_NAME_COL: officer_name,
                "Group": group,
                "Status": status.title(),
                "Name of Bank & Branch": officer_row[BANK_COL],
                "Account No": officer_row[ACC_COL],
                "IFSC CODE": officer_row[IFSC_COL],
                "Distance from HQ (KM)": distance,
                "Full Shift Days": int(full_days),
                "Single Shift Days": int(single_days),
                **payment
            }

            # Update existing officer assignment
            existing_index = None

            for index, existing in enumerate(
                st.session_state.assignments
            ):

                if (
                    existing["City"] == selected_city
                    and existing[OUTPUT_NAME_COL] == officer_name
                ):

                    existing_index = index
                    break

            if existing_index is not None:

                st.session_state.assignments[
                    existing_index
                ] = assignment

            else:

                st.session_state.assignments.append(
                    assignment
                )

            added_count += 1

        if added_count > 0:

            st.success(
                f"{added_count} officer assignment(s) added/updated successfully!"
            )


# =========================================================
# DISPLAY ASSIGNMENTS
# =========================================================

st.divider()

st.subheader("3. Assigned Inspecting Officers")

if st.session_state.assignments:

    assignment_df = pd.DataFrame(
        st.session_state.assignments
    )

    st.dataframe(
        assignment_df,
        use_container_width=True,
        hide_index=True
    )

    # -----------------------------------------------------
    # REMOVE ASSIGNMENT
    # -----------------------------------------------------

    st.subheader("Manage Assignments")

    remove_options = [
        f"{item['City']} | {item[OUTPUT_NAME_COL]}"
        for item in st.session_state.assignments
    ]

    selected_remove = st.selectbox(
        "Select assignment to remove",
        options=["Select an assignment"] + remove_options
    )

    if st.button("🗑️ Remove Selected Assignment"):

        if selected_remove != "Select an assignment":

            remove_index = remove_options.index(
                selected_remove
            )

            removed = st.session_state.assignments.pop(
                remove_index
            )

            st.success(
                f"{removed[OUTPUT_NAME_COL]} removed successfully."
            )

            st.rerun()

    if st.button("Clear All Assignments"):

        st.session_state.assignments = []

        st.success("All assignments cleared.")

        st.rerun()


else:

    st.info("No officers have been assigned yet.")


# =========================================================
# FINAL SUMMARY AND EXCEL DOWNLOAD
# =========================================================

if st.session_state.assignments:

    st.divider()

    st.subheader("4. Final Duty Summary")

    final_df = pd.DataFrame(
        st.session_state.assignments
    )

    # -----------------------------------------------------
    # FINAL COLUMN ORDER
    # CITY BEFORE COORDINATOR NAME
    # -----------------------------------------------------

    final_columns = [
        "City",
        OUTPUT_NAME_COL,
        "Group",
        "Status",
        "Name of Bank & Branch",
        "Account No",
        "IFSC CODE",
        "Distance from HQ (KM)",
        "Full Shift Days",
        "Single Shift Days",
        "Full Shift Rate",
        "Single Shift Rate",
        "Full Shift Amount",
        "Single Shift Amount",
        "Total Duty Days",
        "Distance Allowance Per Day",
        "Distance Allowance Amount",
        "Total Amount"
    ]

    final_df = final_df[final_columns].copy()

    final_df.insert(
        0,
        "Sl. No.",
        range(1, len(final_df) + 1)
    )

    st.dataframe(
        final_df,
        use_container_width=True,
        hide_index=True
    )

    # -----------------------------------------------------
    # TOTAL PAYMENT
    # -----------------------------------------------------

    total_payment = final_df["Total Amount"].sum()

    total_officers = len(final_df)

    col1, col2 = st.columns(2)

    with col1:

        st.metric(
            "Total Assigned Officers",
            total_officers
        )

    with col2:

        st.metric(
            "Total Remuneration",
            f"₹ {total_payment:,.2f}"
        )

    # -----------------------------------------------------
    # GENERATE EXCEL
    # -----------------------------------------------------

    final_exam_name = (
        custom_exam_name.strip()
        if custom_exam_name.strip()
        else "INSPECTING OFFICER DUTY SUMMARY"
    )

    excel_file = create_bordered_excel(
        final_df,
        final_exam_name
    )

    safe_filename = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        final_exam_name
    ).strip("_")

    if not safe_filename:
        safe_filename = "Inspecting_Officer_Duty_Summary"

    st.download_button(
        label="📥 Download Final Excel Summary",
        data=excel_file,
        file_name=f"{safe_filename}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True
    )


# =========================================================
# FOOTER
# =========================================================

st.divider()

st.caption(
    "Inspecting Officer Organizer | SSC"
)
