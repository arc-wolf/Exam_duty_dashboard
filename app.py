import io
import re
from datetime import datetime
from urllib.parse import urlparse, parse_qs

import pandas as pd
import requests
import streamlit as st
import plotly.express as px


# ============================================================
# CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Exam Duty Dashboard",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ============================================================
# CONSTANTS
# ============================================================

DATE_SESSION_RE = re.compile(
    r"^\s*(\d{1,2}[-/]\d{1,2}[-/]\d{4})\s*[- ]?\s*(FN|AN)\s*$",
    re.IGNORECASE,
)

ASSIGNMENT_VALUES = {
    "ü",
    "u",
    "✓",
    "✔",
    "yes",
    "y",
    "squad",
    "assigned",
    "duty",
    "x",
}

NAME_COLUMNS = {
    "name",
    "faculty",
    "faculty name",
    "staff",
    "staff name",
    "employee",
    "employee name",
}

IGNORE_VALUES = {
    "",
    "-",
    "--",
    "nan",
    "none",
    "null",
}


# ============================================================
# UTILITY FUNCTIONS
# ============================================================

def clean_value(value):
    """Convert an Excel cell to a clean string."""
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    text = str(value).strip()

    # Remove accidental Excel float representation
    if text.endswith(".0"):
        try:
            float(text)
            text = text[:-2]
        except Exception:
            pass

    return text


def normalize_text(value):
    return re.sub(r"\s+", " ", clean_value(value)).strip().lower()


def normalize_date_session(value):
    """
    Convert values such as:
        11-08-2026 FN
        11/08/2026 FN
        11-08-2026  FN
    into:
        11-08-2026 FN
    """

    text = clean_value(value)

    if not text:
        return None

    match = DATE_SESSION_RE.match(text)

    if not match:
        return None

    date_part = match.group(1)
    session = match.group(2).upper()

    date_part = date_part.replace("/", "-")

    try:
        dt = datetime.strptime(date_part, "%d-%m-%Y")
        return f"{dt.strftime('%d-%m-%Y')} {session}"
    except ValueError:
        return None


def looks_like_assignment(value):
    """
    Determine whether an Excel cell represents a duty assignment.
    """

    text = normalize_text(value)

    if not text or text in IGNORE_VALUES:
        return False

    # Direct assignment markers
    if text in ASSIGNMENT_VALUES:
        return True

    # Common Excel check marks
    if any(symbol in text for symbol in ["ü", "✓", "✔"]):
        return True

    # Squad assignment
    if "squad" in text:
        return True

    # Assignment-like values
    if text in {
        "assigned",
        "duty",
        "invigilator",
        "invigilation",
    }:
        return True

    return False


def assignment_type(value):
    text = normalize_text(value)

    if not text:
        return ""

    if "squad" in text:
        return "Squad"

    if any(symbol in text for symbol in ["ü", "✓", "✔"]):
        return "Duty"

    if text in {"u", "yes", "y", "x", "assigned", "duty"}:
        return "Duty"

    return text


def looks_like_name(value):
    """
    Try to determine whether a cell contains a faculty name.
    """

    text = clean_value(value)

    if not text:
        return False

    lower = text.lower()

    if lower in NAME_COLUMNS:
        return False

    if normalize_date_session(text):
        return False

    if lower in {
        "sl no",
        "sl.no",
        "serial no",
        "serial number",
        "date and session",
        "date",
        "session",
        "asc",
    }:
        return False

    # Pure numbers are not names
    if re.fullmatch(r"\d+", text):
        return False

    # Requirement/count values
    if re.fullmatch(r"\d+(\s*\(.*\))?", text):
        return False

    # Too long to reasonably be a faculty name
    if len(text) > 100:
        return False

    # At least one alphabetic character
    if not re.search(r"[A-Za-z]", text):
        return False

    return True


def combine_name(prefix, name):
    prefix = clean_value(prefix)
    name = clean_value(name)

    if not name:
        return ""

    if prefix and prefix.lower() not in name.lower():
        return f"{prefix} {name}"

    return name


# ============================================================
# SHAREPOINT DOWNLOAD
# ============================================================

def download_sharepoint_file(url):
    """
    Download an Excel workbook from SharePoint.

    The original SharePoint Doc.aspx URL is retained as the first
    attempt. If SharePoint returns an HTML page, several download
    variants are attempted.
    """

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (X11; Linux x86_64) "
            "AppleWebKit/537.36 "
            "(KHTML, like Gecko) "
            "Chrome/140 Safari/537.36"
        )
    }

    urls = []

    # Original URL
    urls.append(url)

    # ?download=1
    separator = "&" if "?" in url else "?"
    urls.append(url + separator + "download=1")

    # Try converting Doc.aspx -> download.aspx
    if "/_layouts/15/Doc.aspx" in url:
        download_url = url.replace(
            "/_layouts/15/Doc.aspx",
            "/_layouts/15/download.aspx"
        )

        urls.append(download_url)

        parsed = urlparse(url)
        qs = parse_qs(parsed.query)

        if "sourcedoc" in qs:
            sourcedoc = qs["sourcedoc"][0]

            direct_url = (
                f"{parsed.scheme}://{parsed.netloc}"
                f"/_layouts/15/download.aspx"
                f"?SourceUrl={sourcedoc}"
            )

            urls.append(direct_url)

    errors = []

    for candidate in urls:

        try:
            response = requests.get(
                candidate,
                headers=headers,
                timeout=45,
                allow_redirects=True,
            )

            if response.status_code != 200:
                errors.append(
                    f"HTTP {response.status_code}: {candidate}"
                )
                continue

            content_type = response.headers.get(
                "content-type",
                ""
            ).lower()

            content = response.content

            # XLSX files are ZIP containers and start with PK
            is_xlsx = content[:2] == b"PK"

            if is_xlsx:
                return content

            # Some SharePoint responses have a misleading content-type
            if (
                "spreadsheet" in content_type
                or "excel" in content_type
            ):
                return content

            errors.append(
                f"Received non-Excel response from {candidate}"
            )

        except Exception as exc:
            errors.append(
                f"{candidate}: {exc}"
            )

    raise RuntimeError(
        "Could not download the Excel workbook from SharePoint.\n\n"
        + "\n".join(errors)
        + "\n\n"
        "If the SharePoint file requires authentication, "
        "download the .xlsx file manually and upload it using "
        "the Upload Excel option."
    )


# ============================================================
# EXCEL LOADING
# ============================================================

def load_excel_bytes(file_bytes):
    """
    Load all sheets from the Excel workbook.
    """

    return pd.read_excel(
        io.BytesIO(file_bytes),
        sheet_name=None,
        header=None,
        engine="openpyxl",
    )


# ============================================================
# HEADER DETECTION
# ============================================================

def find_horizontal_header(df):
    """
    Find a row containing multiple date/session headers.

    Example:

    Name | 11-08-2026 FN | 11-08-2026 AN | ...
    """

    best_row = None
    best_count = 0

    diagnostics = []

    for row_idx in range(len(df)):

        headers = []

        for col_idx in range(df.shape[1]):
            value = clean_value(df.iat[row_idx, col_idx])
            normalized = normalize_date_session(value)

            if normalized:
                headers.append(
                    (col_idx, normalized)
                )

        if headers:
            diagnostics.append(
                f"Row {row_idx + 1}: "
                f"{len(headers)} date/session headers"
            )

        if len(headers) > best_count:
            best_count = len(headers)
            best_row = row_idx

    # Require at least two headers for horizontal layout
    if best_count >= 2:
        return best_row, diagnostics

    return None, diagnostics


def find_vertical_header(df):
    """
    Detect vertical layout.

    Example:

    Date and session | ASC
    11-08-2026 FN    | 4
    11-08-2026 AN    | 1
    13-08-2026 FN    | 25 (5 Squad)

    This function finds the date/session column.
    """

    candidates = []

    for col_idx in range(df.shape[1]):

        count = 0

        for row_idx in range(len(df)):

            if normalize_date_session(
                df.iat[row_idx, col_idx]
            ):
                count += 1

        if count:
            candidates.append(
                (col_idx, count)
            )

    if not candidates:
        return None

    candidates.sort(
        key=lambda x: x[1],
        reverse=True
    )

    return candidates[0]


# ============================================================
# HORIZONTAL PARSER
# ============================================================

def parse_horizontal(df, header_row):
    """
    Parse normal Excel layout.

    Name | FN | AN | FN | AN ...
    """

    headers = {}

    for col_idx in range(df.shape[1]):

        value = normalize_date_session(
            df.iat[header_row, col_idx]
        )

        if value:
            headers[col_idx] = value

    if not headers:
        raise ValueError(
            "No date/session headers were found."
        )

    # Determine name columns
    name_col = None

    for col_idx in range(min(5, df.shape[1])):

        value = normalize_text(
            df.iat[header_row, col_idx]
        )

        if value in NAME_COLUMNS:
            name_col = col_idx
            break

    # If Name header is missing, infer it
    if name_col is None:

        for col_idx in range(
            min(5, df.shape[1])
        ):

            values = [
                clean_value(df.iat[r, col_idx])
                for r in range(
                    header_row + 1,
                    min(len(df), header_row + 20)
                )
            ]

            name_like = sum(
                looks_like_name(v)
                for v in values
            )

            if name_like >= 3:
                name_col = col_idx
                break

    if name_col is None:
        raise ValueError(
            "Could not determine the faculty name column."
        )

    records = []

    for row_idx in range(
        header_row + 1,
        len(df)
    ):

        raw_name = clean_value(
            df.iat[row_idx, name_col]
        )

        # Some workbooks have prefix and name in two columns
        if not raw_name:

            nearby = []

            for c in range(
                max(0, name_col - 2),
                min(df.shape[1], name_col + 2)
            ):
                value = clean_value(
                    df.iat[row_idx, c]
                )

                if value:
                    nearby.append(value)

            if nearby:
                possible = " ".join(nearby)

                if looks_like_name(possible):
                    raw_name = possible

        if not raw_name:
            continue

        if not looks_like_name(raw_name):
            continue

        for col_idx, date_session in headers.items():

            value = clean_value(
                df.iat[row_idx, col_idx]
            )

            if not looks_like_assignment(value):
                continue

            date_part, session = date_session.split()

            records.append(
                {
                    "Name": raw_name,
                    "Date": date_part,
                    "Session": session,
                    "Date & Session": date_session,
                    "Assignment": assignment_type(value),
                    "Raw Value": value,
                }
            )

    return pd.DataFrame(records)


# ============================================================
# VERTICAL PARSER
# ============================================================

def parse_vertical(df, date_col):
    """
    Parse a vertical/transposed workbook.

    We support layouts where date/session is stored vertically.

    Example:

        Date and session | Faculty A | Faculty B | Faculty C
        11-08-2026 FN    | ü         |           |
        11-08-2026 AN    |           | Squad     |

    We also attempt to locate faculty names in other rows/columns.
    """

    date_col_idx, date_count = date_col

    if date_count < 2:
        raise ValueError(
            "The vertical table was detected, but too few "
            "date/session entries were found."
        )

    date_rows = []

    for row_idx in range(len(df)):

        date_session = normalize_date_session(
            df.iat[row_idx, date_col_idx]
        )

        if date_session:
            date_rows.append(
                (row_idx, date_session)
            )

    if not date_rows:
        raise ValueError(
            "No date/session rows were found."
        )

    records = []

    # --------------------------------------------------------
    # Strategy 1:
    # Faculty names are column headers.
    # --------------------------------------------------------

    # Search rows above the date table for faculty names.
    for row_idx in range(
        max(0, date_rows[0][0] - 10),
        date_rows[0][0]
    ):

        faculty_columns = {}

        for col_idx in range(df.shape[1]):

            if col_idx == date_col_idx:
                continue

            value = clean_value(
                df.iat[row_idx, col_idx]
            )

            if looks_like_name(value):
                faculty_columns[col_idx] = value

        if len(faculty_columns) >= 2:

            for duty_row, date_session in date_rows:

                for col_idx, faculty_name in faculty_columns.items():

                    value = clean_value(
                        df.iat[duty_row, col_idx]
                    )

                    if looks_like_assignment(value):

                        date_part, session = (
                            date_session.split()
                        )

                        records.append(
                            {
                                "Name": faculty_name,
                                "Date": date_part,
                                "Session": session,
                                "Date & Session": date_session,
                                "Assignment": assignment_type(value),
                                "Raw Value": value,
                            }
                        )

    # --------------------------------------------------------
    # Strategy 2:
    # Search the entire matrix for assignment values and
    # associate them with nearby faculty names.
    # --------------------------------------------------------

    if not records:

        # Locate candidate faculty names
        faculty_positions = []

        for r in range(len(df)):
            for c in range(df.shape[1]):

                value = clean_value(
                    df.iat[r, c]
                )

                if looks_like_name(value):

                    faculty_positions.append(
                        (r, c, value)
                    )

        # For each date row, look across the row.
        for duty_row, date_session in date_rows:

            for col_idx in range(df.shape[1]):

                if col_idx == date_col_idx:
                    continue

                value = clean_value(
                    df.iat[duty_row, col_idx]
                )

                if not looks_like_assignment(value):
                    continue

                # Find the closest faculty name in the same column
                candidates = [
                    item
                    for item in faculty_positions
                    if item[1] == col_idx
                    and item[0] < duty_row
                ]

                if candidates:

                    candidates.sort(
                        key=lambda x: duty_row - x[0]
                    )

                    faculty_name = candidates[0][2]

                    date_part, session = (
                        date_session.split()
                    )

                    records.append(
                        {
                            "Name": faculty_name,
                            "Date": date_part,
                            "Session": session,
                            "Date & Session": date_session,
                            "Assignment": assignment_type(value),
                            "Raw Value": value,
                        }
                    )

    # --------------------------------------------------------
    # Strategy 3:
    # If vertical sheet is actually a two-column list:
    #
    # Date/session | assignment/name information
    #
    # Parse assignment text directly.
    # --------------------------------------------------------

    if not records:

        for duty_row, date_session in date_rows:

            row_values = []

            for col_idx in range(df.shape[1]):

                if col_idx == date_col_idx:
                    continue

                value = clean_value(
                    df.iat[duty_row, col_idx]
                )

                if value:
                    row_values.append(value)

            # We cannot safely invent faculty names.
            # Keep diagnostic information for the UI.

    return pd.DataFrame(records)


# ============================================================
# MASTER PARSER
# ============================================================

def parse_workbook(sheets):
    """
    Try every worksheet and both layouts.
    """

    diagnostics = []

    horizontal_results = []
    vertical_results = []

    for sheet_name, df in sheets.items():

        # Remove completely empty rows/columns
        df = df.dropna(
            axis=0,
            how="all"
        )

        df = df.dropna(
            axis=1,
            how="all"
        )

        if df.empty:
            continue

        # ---------------------------------------------
        # Horizontal
        # ---------------------------------------------

        header_row, horizontal_diag = (
            find_horizontal_header(df)
        )

        if header_row is not None:

            try:

                result = parse_horizontal(
                    df,
                    header_row
                )

                if not result.empty:

                    result["Sheet"] = sheet_name

                    horizontal_results.append(
                        result
                    )

            except Exception as exc:

                diagnostics.append(
                    f"{sheet_name}: "
                    f"Horizontal parser failed: {exc}"
                )

        # ---------------------------------------------
        # Vertical
        # ---------------------------------------------

        vertical_header = find_vertical_header(df)

        if vertical_header:

            try:

                result = parse_vertical(
                    df,
                    vertical_header
                )

                if not result.empty:

                    result["Sheet"] = sheet_name

                    vertical_results.append(
                        result
                    )

            except Exception as exc:

                diagnostics.append(
                    f"{sheet_name}: "
                    f"Vertical parser failed: {exc}"
                )

    # Prefer horizontal result if available
    if horizontal_results:

        result = pd.concat(
            horizontal_results,
            ignore_index=True
        )

        return clean_records(result), diagnostics

    if vertical_results:

        result = pd.concat(
            vertical_results,
            ignore_index=True
        )

        return clean_records(result), diagnostics

    raise ValueError(
        "No faculty duty assignments could be detected.\n\n"
        + "\n".join(diagnostics)
    )


# ============================================================
# DATA CLEANING
# ============================================================

def clean_records(df):

    if df.empty:
        return df

    df = df.copy()

    df["Name"] = (
        df["Name"]
        .astype(str)
        .str.replace(
            r"\s+",
            " ",
            regex=True
        )
        .str.strip()
    )

    df["Date"] = (
        df["Date"]
        .astype(str)
        .str.strip()
    )

    df["Session"] = (
        df["Session"]
        .astype(str)
        .str.upper()
        .str.strip()
    )

    df["Date & Session"] = (
        df["Date"]
        + " "
        + df["Session"]
    )

    # Remove duplicate assignments
    df = df.drop_duplicates(
        subset=[
            "Name",
            "Date",
            "Session",
            "Assignment",
        ]
    )

    return df.reset_index(drop=True)


# ============================================================
# DASHBOARD
# ============================================================

def dashboard(df):

    st.title("📋 Exam Invigilation Duty Dashboard")

    st.caption(
        "AMRITA SCHOOL OF COMPUTING — "
        "Mid Term Examination"
    )

    if df.empty:
        st.warning(
            "No duty assignments are currently loaded."
        )
        return

    # --------------------------------------------------------
    # Metrics
    # --------------------------------------------------------

    total_assignments = len(df)

    total_faculty = df["Name"].nunique()

    total_dates = df["Date"].nunique()

    squad_count = (
        df["Assignment"]
        .astype(str)
        .str.contains(
            "squad",
            case=False,
            na=False
        )
        .sum()
    )

    col1, col2, col3, col4 = st.columns(4)

    col1.metric(
        "Total Assignments",
        total_assignments
    )

    col2.metric(
        "Faculty Assigned",
        total_faculty
    )

    col3.metric(
        "Exam Dates",
        total_dates
    )

    col4.metric(
        "Squad Duties",
        squad_count
    )

    st.divider()

    # --------------------------------------------------------
    # Filters
    # --------------------------------------------------------

    st.subheader("🔎 Filter Duties")

    c1, c2, c3, c4 = st.columns(4)

    with c1:

        names = sorted(
            df["Name"].unique()
        )

        selected_names = st.multiselect(
            "Faculty",
            names
        )

    with c2:

        dates = sorted(
            df["Date"].unique(),
            key=lambda x: datetime.strptime(
                x,
                "%d-%m-%Y"
            )
        )

        selected_dates = st.multiselect(
            "Date",
            dates
        )

    with c3:

        sessions = sorted(
            df["Session"].unique()
        )

        selected_sessions = st.multiselect(
            "Session",
            sessions
        )

    with c4:

        assignment_types = sorted(
            df["Assignment"].unique()
        )

        selected_assignment = st.multiselect(
            "Assignment",
            assignment_types
        )

    filtered = df.copy()

    if selected_names:

        filtered = filtered[
            filtered["Name"].isin(
                selected_names
            )
        ]

    if selected_dates:

        filtered = filtered[
            filtered["Date"].isin(
                selected_dates
            )
        ]

    if selected_sessions:

        filtered = filtered[
            filtered["Session"].isin(
                selected_sessions
            )
        ]

    if selected_assignment:

        filtered = filtered[
            filtered["Assignment"].isin(
                selected_assignment
            )
        ]

    # --------------------------------------------------------
    # Table
    # --------------------------------------------------------

    st.subheader(
        f"📑 Duty List ({len(filtered)} assignments)"
    )

    display_df = filtered[
        [
            "Name",
            "Date",
            "Session",
            "Assignment",
        ]
    ].sort_values(
        by=[
            "Date",
            "Session",
            "Name",
        ]
    )

    st.dataframe(
        display_df,
        use_container_width=True,
        hide_index=True,
    )

    # --------------------------------------------------------
    # Download
    # --------------------------------------------------------

    csv = display_df.to_csv(
        index=False
    ).encode("utf-8")

    st.download_button(
        "⬇️ Download Filtered CSV",
        csv,
        "exam_duty_filtered.csv",
        "text/csv",
    )

    st.divider()

    # --------------------------------------------------------
    # Charts
    # --------------------------------------------------------

    left, right = st.columns(2)

    with left:

        date_counts = (
            filtered
            .groupby(
                "Date"
            )
            .size()
            .reset_index(
                name="Assignments"
            )
        )

        date_counts["SortDate"] = (
            pd.to_datetime(
                date_counts["Date"],
                dayfirst=True
            )
        )

        date_counts = (
            date_counts
            .sort_values("SortDate")
            .drop(columns="SortDate")
        )

        fig = px.bar(
            date_counts,
            x="Date",
            y="Assignments",
            title="Assignments by Date",
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    with right:

        session_counts = (
            filtered
            .groupby(
                "Session"
            )
            .size()
            .reset_index(
                name="Assignments"
            )
        )

        fig = px.pie(
            session_counts,
            names="Session",
            values="Assignments",
            title="FN vs AN",
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    # --------------------------------------------------------
    # Faculty workload
    # --------------------------------------------------------

    st.subheader(
        "👨‍🏫 Faculty Workload"
    )

    workload = (
        filtered
        .groupby("Name")
        .size()
        .reset_index(
            name="Duties"
        )
        .sort_values(
            "Duties",
            ascending=False
        )
    )

    fig = px.bar(
        workload,
        x="Name",
        y="Duties",
        title="Duties per Faculty",
    )

    fig.update_layout(
        xaxis_tickangle=-45
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    # --------------------------------------------------------
    # Faculty detailed view
    # --------------------------------------------------------

    st.subheader(
        "👤 Faculty Duty Details"
    )

    selected_faculty = st.selectbox(
        "Select Faculty",
        ["-- Select --"]
        + sorted(
            filtered["Name"].unique()
        )
    )

    if selected_faculty != "-- Select --":

        faculty_df = filtered[
            filtered["Name"]
            == selected_faculty
        ]

        st.dataframe(
            faculty_df[
                [
                    "Date",
                    "Session",
                    "Assignment",
                ]
            ].sort_values(
                ["Date", "Session"]
            ),
            use_container_width=True,
            hide_index=True,
        )


# ============================================================
# MAIN APPLICATION
# ============================================================

def main():

    st.sidebar.title(
        "⚙️ Exam Duty Manager"
    )

    st.sidebar.markdown(
        """
        ### Data Source

        Load the Excel workbook from:

        - SharePoint URL
        - Local `.xlsx` upload

        The parser automatically detects
        horizontal and vertical layouts.
        """
    )

    # --------------------------------------------------------
    # Source selection
    # --------------------------------------------------------

    source = st.sidebar.radio(
        "Input Source",
        [
            "SharePoint URL",
            "Upload Excel",
        ]
    )

    file_bytes = None

    if source == "SharePoint URL":

        default_url = (
            "https://amritauniv-my.sharepoint.com/"
            ":x:/r/personal/amalkumarak_am_amrita_edu/"
            "_layouts/15/Doc.aspx?"
            "sourcedoc=%7BE26F4808-9436-4194-BED0-0E4CE5311287%7D"
            "&file=1.%20Invigilation%20duty-Midterm%20Aug%2013"
            "%20-21-2026%20w%201.xlsx"
            "&action=default"
            "&mobileredirect=true"
        )

        url = st.sidebar.text_area(
            "SharePoint Excel URL",
            value=default_url,
            height=150,
        )

        load_button = st.sidebar.button(
            "🔄 Load Workbook",
            type="primary",
        )

        if load_button:

            with st.spinner(
                "Downloading workbook..."
            ):

                try:

                    file_bytes = (
                        download_sharepoint_file(
                            url.strip()
                        )
                    )

                    st.session_state[
                        "workbook_bytes"
                    ] = file_bytes

                    st.session_state[
                        "workbook_source"
                    ] = "SharePoint"

                    st.success(
                        "Workbook downloaded successfully."
                    )

                except Exception as exc:

                    st.error(
                        f"Could not download workbook:\n\n"
                        f"{exc}"
                    )

    else:

        uploaded = st.sidebar.file_uploader(
            "Upload Excel Workbook",
            type=[
                "xlsx",
                "xlsm",
            ]
        )

        if uploaded:

            file_bytes = uploaded.getvalue()

            st.session_state[
                "workbook_bytes"
            ] = file_bytes

            st.session_state[
                "workbook_source"
            ] = uploaded.name

    # --------------------------------------------------------
    # Get stored workbook
    # --------------------------------------------------------

    if file_bytes is None:

        file_bytes = st.session_state.get(
            "workbook_bytes"
        )

    if not file_bytes:

        st.title(
            "📋 Exam Invigilation Duty Dashboard"
        )

        st.info(
            "Enter the SharePoint URL and click "
            "**Load Workbook**, or upload the `.xlsx` file."
        )

        return

    # --------------------------------------------------------
    # Parse workbook
    # --------------------------------------------------------

    with st.spinner(
        "Reading and analysing workbook..."
    ):

        try:

            sheets = load_excel_bytes(
                file_bytes
            )

            df, diagnostics = parse_workbook(
                sheets
            )

        except Exception as exc:

            st.error(
                f"Could not load the workbook:\n\n"
                f"{exc}"
            )

            with st.expander(
                "🔧 Parser diagnostics"
            ):

                st.write(
                    "Sheets detected:"
                )

                for sheet_name, sheet_df in sheets.items():

                    st.write(
                        f"**{sheet_name}** — "
                        f"{sheet_df.shape[0]} rows × "
                        f"{sheet_df.shape[1]} columns"
                    )

                    st.dataframe(
                        sheet_df.head(25),
                        use_container_width=True,
                    )

            return

    # --------------------------------------------------------
    # Success
    # --------------------------------------------------------

    st.sidebar.success(
        f"Loaded {len(df)} assignments"
    )

    dashboard(df)


# ============================================================
# RUN
# ============================================================

if __name__ == "__main__":
    main()
