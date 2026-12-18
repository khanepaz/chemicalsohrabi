
import os
import re
import json
from datetime import date
import pandas as pd
import numpy as np


# =========================================================
# 1. PROJECT SETTINGS
# =========================================================

# All project files are expected to be in the same folder as this script.
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE = os.path.join(BASE_DIR, "Report.xlsx")
OUTPUT_EXCEL = os.path.join(BASE_DIR, "Emulsion_Analysis_Report.xlsx")
EMAIL_CONFIG = os.path.join(BASE_DIR, "email_config.json")


def gregorian_to_jalali(gy, gm, gd):
    """Convert Gregorian date to Jalali date without extra packages."""
    g_days_in_month = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    j_days_in_month = [31, 31, 31, 31, 31, 31, 30, 30, 30, 30, 30, 29]

    gy2 = gy + 1 if gm > 2 else gy
    days = (
        355666
        + 365 * gy
        + (gy2 + 3) // 4
        - (gy2 + 99) // 100
        + (gy2 + 399) // 400
        + gd
    )
    for i in range(gm - 1):
        days += g_days_in_month[i]
    jy = -1595 + 33 * (days // 12053)
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461

    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365

    if days < 186:
        jm = 1 + days // 31
        jd = 1 + days % 31
    else:
        jm = 7 + (days - 186) // 30
        jd = 1 + (days - 186) % 30

    return jy, jm, jd


_today = date.today()
_jy, _jm, _jd = gregorian_to_jalali(_today.year, _today.month, _today.day)
TODAY_JALALI = "{:04d}/{:02d}/{:02d}".format(_jy, _jm, _jd)
REPORT_TITLE = "Chemical AI Agent Report - " + TODAY_JALALI

# Use hyphens in the filename because slashes are not valid in Windows filenames.
OUTPUT_HTML = os.path.join(
    BASE_DIR,
    "Chemical AI Agent Report - " + TODAY_JALALI.replace("/", "-") + ".html"
)

# Automatically analyze every sheet in the workbook
SHEETS = pd.ExcelFile(INPUT_FILE).sheet_names

print("Sheets found:", SHEETS)


# =========================================================
# 2. HELPER FUNCTIONS
# =========================================================

def normalize_name(value):
    return str(value).strip().lower().replace("_", " ")


def clean_number(value):

    if pd.isna(value):
        return np.nan

    if isinstance(value, (int, float, np.number)):
        return float(value)

    value = str(value).strip()

    if not value:
        return np.nan

    value = value.replace("،", ".").replace(",", ".")

    try:
        return float(value)
    except (ValueError, TypeError):
        return np.nan


def find_column(columns, possible_names):

    for col in columns:

        if normalize_name(col) in [
            normalize_name(x) for x in possible_names
        ]:
            return col

    return None


def json_safe(obj):

    if isinstance(obj, dict):
        return {
            str(k): json_safe(v)
            for k, v in obj.items()
        }

    if isinstance(obj, list):
        return [json_safe(v) for v in obj]

    if isinstance(obj, (np.integer,)):
        return int(obj)

    if isinstance(obj, (np.floating, float)):

        if not np.isfinite(obj):
            return None

        return float(obj)

    if isinstance(obj, (np.bool_,)):
        return bool(obj)

    return obj


# =========================================================
# 3. READ SPECIFICATION LIMITS
# =========================================================

def read_limits(raw):

    parameter_col = find_column(
        raw.columns,
        ["Parameter"]
    )

    lower_col = find_column(
        raw.columns,
        ["Lower Limit"]
    )

    upper_col = find_column(
        raw.columns,
        ["Upper Limit"]
    )

    limits = {}

    if parameter_col is None:

        print("WARNING: Parameter column not found.")

        return limits

    if lower_col is None and upper_col is None:

        print("WARNING: Limit columns not found.")

        return limits

    for _, row in raw.iterrows():

        parameter = row[parameter_col]

        if pd.isna(parameter):
            continue

        parameter = str(parameter).strip()

        if not parameter or parameter.lower() == "nan":
            continue

        lower = (
            clean_number(row[lower_col])
            if lower_col is not None
            else np.nan
        )

        upper = (
            clean_number(row[upper_col])
            if upper_col is not None
            else np.nan
        )

        limits[normalize_name(parameter)] = {
            "parameter": parameter,
            "lower": lower,
            "upper": upper
        }

    return limits


# =========================================================
# 4. LOAD DATA FROM EACH SHEET
# =========================================================

def load_sheet(sheet_name):

    raw = pd.read_excel(
        INPUT_FILE,
        sheet_name=sheet_name,
        header=0
    )

    # Read specification limits from their actual columns
    limits = read_limits(raw)

    parameter_col = find_column(
        raw.columns,
        ["Parameter"]
    )

    lower_col = find_column(
        raw.columns,
        ["Lower Limit"]
    )

    upper_col = find_column(
        raw.columns,
        ["Upper Limit"]
    )

    # Remove specification table columns from measurement data
    limit_columns = [
        c for c in [parameter_col, lower_col, upper_col]
        if c is not None
    ]

    data = raw.drop(
        columns=limit_columns,
        errors="ignore"
    ).copy()

    # Remove empty columns
    data = data.dropna(axis=1, how="all")

    # Remove unnamed columns
    data = data.loc[
        :,
        [
            not str(c).strip().lower().startswith("unnamed")
            for c in data.columns
        ]
    ]

    data.columns = [
        str(c).strip() for c in data.columns
    ]

    # Remove rows without date, if Date exists
    if "Date" in data.columns:

        data = data.dropna(subset=["Date"])

        # Keep Jalali dates as strings
        data["Date"] = (
            data["Date"].astype(str).str.strip()
        )

        # Jalali YYYY/MM/DD strings sort chronologically
        data = data.sort_values(
            "Date",
            kind="stable"
        )

    # Convert measurement columns to numeric
    for col in data.columns:

        if col not in ["Date", "Sample", "Remarks"]:

            data[col] = data[col].apply(clean_number)

    return data, limits


# =========================================================
# 5. ANALYSIS AND LATEST RESULTS
# =========================================================

all_data = {}
all_limits = {}

all_summary = []
all_outliers = []
all_limit_records = []

chart_data = {}
latest_results = {}

for sheet in SHEETS:

    print("\nAnalyzing:", sheet)

    data, limits = load_sheet(sheet)

    all_data[sheet] = data
    all_limits[sheet] = limits

    chart_data[sheet] = {}

    # -----------------------------------------------------
    # Latest results: show ONLY parameters tested on the latest working day
    # -----------------------------------------------------

    latest_values = []

    if len(data) > 0 and "Date" in data.columns:

        # Data is already sorted by Date in load_sheet().
        # Identify the latest working day for this production line.
        latest_working_day = str(data["Date"].iloc[-1]).strip()

        # Keep rows from that date only. Do not pull older or later
        # results separately for parameters that were not tested that day.
        latest_day_data = data[
            data["Date"].astype(str).str.strip() == latest_working_day
        ]

    else:

        latest_working_day = "-"
        latest_day_data = data.tail(1)

    for col in data.columns:

        if col in ["Date", "Sample", "Remarks"]:
            continue

        # A parameter is displayed only if it has a result on the latest day.
        valid = latest_day_data[latest_day_data[col].notna()]

        if valid.empty:
            continue

        # If there are multiple samples for the same parameter on that day,
        # display the last recorded result from that day.
        latest_row = valid.iloc[-1]

        latest_values.append({
            "parameter": col,
            "value": float(latest_row[col]),
            "date": str(latest_row.get("Date", latest_working_day)),
            "sample": str(latest_row.get("Sample", "-"))
        })

    latest_results[sheet] = {
        "date": latest_working_day,
        "values": latest_values
    }

    # -----------------------------------------------------
    # Statistical analysis and specification checking
    # -----------------------------------------------------

    for col in data.columns:

        if col in ["Date", "Sample", "Remarks"]:
            continue

        values = data[col].dropna()

        if len(values) == 0:
            continue

        limit = limits.get(
            normalize_name(col),
            {
                "lower": np.nan,
                "upper": np.nan
            }
        )

        lower = limit["lower"]
        upper = limit["upper"]

        # Only Excel specification limits are used
        low_mask = pd.Series(
            False,
            index=values.index
        )

        high_mask = pd.Series(
            False,
            index=values.index
        )

        if pd.notna(lower):
            low_mask = values < lower

        if pd.notna(upper):
            high_mask = values > upper

        out_mask = low_mask | high_mask

        bad_indices = values.index[out_mask]

        # Statistical summary
        all_summary.append({

            "Line": sheet,

            "Parameter": col,

            "Sample Count": len(values),

            "Mean": values.mean(),

            "Median": values.median(),

            "Standard Deviation": values.std(),

            "Minimum": values.min(),

            "Maximum": values.max(),

            "Lower Limit": lower,

            "Upper Limit": upper,

            "Out of Specification": len(bad_indices),

            "Out of Specification Percent":
                100 * len(bad_indices) / len(values)

        })

        # Out of specification records
        for idx in bad_indices:

            row = data.loc[idx]

            all_outliers.append({

                "Line": sheet,

                "Parameter": col,

                "Date": row.get("Date", ""),

                "Sample": row.get("Sample", ""),

                "Measured Value": row[col],

                "Lower Limit": lower,

                "Upper Limit": upper

            })

        # Chart data
        x_values = []

        for idx in values.index:

            if "Date" in data.columns:

                x_values.append(
                    str(data.loc[idx, "Date"])
                )

            else:

                x_values.append(str(idx))

        y_values = [
            float(v) for v in values.tolist()
        ]

        out_x = []
        out_y = []

        for i, idx in enumerate(values.index):

            if idx in bad_indices:

                out_x.append(x_values[i])
                out_y.append(y_values[i])

        chart_data[sheet][col] = {

            "x": x_values,

            "y": y_values,

            "out_x": out_x,

            "out_y": out_y,

            "lower": (
                float(lower)
                if pd.notna(lower)
                else None
            ),

            "upper": (
                float(upper)
                if pd.notna(upper)
                else None
            )

        }

    # Save the actual specification limits
    for parameter, values in limits.items():

        all_limit_records.append({

            "Line": sheet,

            "Parameter": values["parameter"],

            "Lower Limit": values["lower"],

            "Upper Limit": values["upper"]

        })


# =========================================================
# 6. CREATE EXCEL REPORT
# =========================================================

summary_df = pd.DataFrame(all_summary)

outlier_df = pd.DataFrame(all_outliers)

limits_df = pd.DataFrame(all_limit_records)

with pd.ExcelWriter(
    OUTPUT_EXCEL,
    engine="openpyxl"
) as writer:

    summary_df.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

    outlier_df.to_excel(
        writer,
        sheet_name="Out of Specification",
        index=False
    )

    limits_df.to_excel(
        writer,
        sheet_name="Specification Limits",
        index=False
    )

    for sheet, data in all_data.items():

        safe_sheet_name = (
            sheet[:25] + "_Data"
        )[:31]

        data.to_excel(
            writer,
            sheet_name=safe_sheet_name,
            index=False
        )

    for ws in writer.book.worksheets:

        ws.freeze_panes = "A2"

        ws.auto_filter.ref = ws.dimensions

        for column_cells in ws.columns:

            max_length = max(
                len(str(cell.value or ""))
                for cell in column_cells
            )

            ws.column_dimensions[
                column_cells[0].column_letter
            ].width = min(max_length + 2, 30)


# =========================================================
# 7. PREPARE DASHBOARD DATA
# =========================================================

dashboard_summary = {}

for sheet in SHEETS:

    sheet_summary = summary_df[
        summary_df["Line"] == sheet
    ]

    measurement_columns = [
        c for c in all_data[sheet].columns
        if c not in ["Date", "Sample", "Remarks"]
    ]

    total_measurements = sum(
        all_data[sheet][c].count()
        for c in measurement_columns
    )

    dashboard_summary[sheet] = {

        "samples": int(total_measurements),

        "parameters": len(sheet_summary),

        "outliers": int(
            sheet_summary["Out of Specification"].sum()
        ),

        "charts": chart_data[sheet],

        "latest": latest_results[sheet]

    }


dashboard_json = json.dumps(
    json_safe(dashboard_summary),
    ensure_ascii=False
)


# =========================================================
# 8. HTML DASHBOARD
# =========================================================

html = r"""
<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<meta name="viewport"
content="width=device-width, initial-scale=1.0">

<title>CHEMICAL AI Dashboard</title>

<script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>

<style>

* {
    box-sizing: border-box;
}

body {
    margin: 0;
    font-family: Arial, sans-serif;
    background: #f1f4f8;
    color: #243247;
}

.sidebar {
    position: fixed;
    left: 0;
    top: 0;
    width: 260px;
    height: 100vh;
    overflow-y: auto;
    background: #17283f;
    color: white;
    padding: 22px 15px;
}

.logo {
    font-size: 21px;
    font-weight: bold;
    margin-bottom: 30px;
}

.menu-button {
    width: 100%;
    padding: 12px;
    margin-bottom: 8px;
    border: none;
    border-radius: 7px;
    text-align: left;
    background: #263d5a;
    color: white;
    cursor: pointer;
    font-size: 14px;
}

.menu-button:hover,
.menu-button.active {
    background: #2775b8;
}

.submenu {
    display: none;
    padding-left: 12px;
    margin-bottom: 12px;
}

.parameter-button {
    width: 100%;
    display: block;
    text-align: left;
    padding: 9px;
    border: none;
    margin: 3px 0;
    border-radius: 5px;
    background: transparent;
    color: #d7e3f0;
    cursor: pointer;
}

.parameter-button:hover,
.parameter-button.active {
    background: #385674;
    color: white;
}

.main {
    margin-left: 260px;
    padding: 28px;
}

.header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 25px;
}

.header h1 {
    margin: 0;
    font-size: 25px;
}

.subtitle {
    color: #718096;
    margin-top: 7px;
}

.cards {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin-bottom: 25px;
}

.card {
    background: white;
    padding: 20px;
    border-radius: 10px;
    box-shadow: 0 2px 8px #0000000c;
}

.card-title {
    color: #718096;
    font-size: 13px;
}

.card-value {
    font-size: 27px;
    font-weight: bold;
    margin-top: 10px;
    color: #183c63;
}

.panel {
    background: white;
    padding: 22px;
    border-radius: 10px;
    margin-bottom: 20px;
    box-shadow: 0 2px 8px #0000000c;
}

table {
    width: 100%;
    border-collapse: collapse;
}

th, td {
    padding: 12px;
    border-bottom: 1px solid #e8edf2;
    text-align: left;
}

th {
    background: #edf3f8;
}

.chart-container {
    background: white;
    padding: 18px;
    border-radius: 10px;
}

#chart {
    width: 100%;
    height: 570px;
}

.stat-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 12px;
    margin-bottom: 18px;
}

.stat {
    background: #edf3f8;
    padding: 15px;
    border-radius: 8px;
}

.stat small {
    color: #65758b;
}

.stat strong {
    display: block;
    margin-top: 8px;
    font-size: 20px;
}

.hidden {
    display: none;
}

.latest-table {
    overflow-x: auto;
}

.latest-table table {
    min-width: 500px;
}

.latest-table td,
.latest-table th {
    padding: 10px;
}

@media(max-width: 850px) {

    .sidebar {
        width: 210px;
    }

    .main {
        margin-left: 210px;
        padding: 15px;
    }

    .cards,
    .stat-grid {
        grid-template-columns: repeat(2, 1fr);
    }
}

@media(max-width: 600px) {

    .sidebar {
        width: 170px;
    }

    .main {
        margin-left: 170px;
        padding: 10px;
    }

    .cards,
    .stat-grid {
        grid-template-columns: 1fr;
    }
}

</style>

</head>

<body>

<div class="sidebar">

    <div class="logo">HAFTALMAS</div>

    <button class="menu-button active"
    onclick="showOverview(this)">
    Dashboard Overview
    </button>

    <hr>

    <div style="margin:15px 5px;color:#a9bdd2">
    PRODUCTION LINES
    </div>

    <div id="line-menus"></div>

</div>


<div class="main">

    <div class="header">
        <div>
            <h1 id="page-title">CHEMICAL AI Dashboard</h1>
            <div class="subtitle" id="page-subtitle">
                 Laboratory - Overview
            </div>
        </div>
    </div>


    <!-- MAIN OVERVIEW -->

    <div id="overview">

        <div class="cards">

            <div class="card">
                <div class="card-title">Total Lines</div>
                <div class="card-value" id="total-lines">0</div>
            </div>

            <div class="card">
                <div class="card-title">Total Measurements</div>
                <div class="card-value" id="total-samples">0</div>
            </div>

            <div class="card">
                <div class="card-title">Total Parameters</div>
                <div class="card-value" id="total-parameters">0</div>
            </div>

            <div class="card">
                <div class="card-title">Out of Specification</div>
                <div class="card-value" id="total-outliers">0</div>
            </div>

        </div>

        <div class="panel">

            <h2>Production Lines Summary</h2>

            <div style="overflow-x:auto">

                <table>

                    <thead>
                        <tr>
                            <th>Production Line</th>
                            <th>Measurements</th>
                            <th>Parameters</th>
                            <th>Out of Specification</th>
                        </tr>
                    </thead>

                    <tbody id="summary-table"></tbody>

                </table>

            </div>

        </div>

        <div class="panel">
            <h2>Dashboard Guide</h2>
            <p>
            Select a production line from the sidebar.
            The latest reported results will be displayed first.
            Select any parameter to open its interactive chart.
            </p>
            <p>
            Use the chart toolbar to zoom, pan, inspect values
            and download charts.
            </p>
        </div>

    </div>


    <!-- LINE OVERVIEW -->

    <div id="line-view" class="hidden">

        <div class="panel">

            <h2>Latest Working Day Results</h2>

            <div id="line-latest-date"
            style="color:#65758b;margin-bottom:12px">
            </div>

            <div class="latest-table">

                <table>

                    <thead>
                        <tr>
                            <th>Parameter</th>
                            <th>Latest Result</th>
                            <th>Result Date</th>
                            <th>Sample</th>
                        </tr>
                    </thead>

                    <tbody id="line-latest-table"></tbody>

                </table>

            </div>

        </div>

        <div class="panel">

            <h2>Parameter Selection</h2>

            <p>
            Select a parameter from the sidebar to view its chart.
            </p>

        </div>

    </div>


    <!-- PARAMETER VIEW -->

    <div id="parameter-view" class="hidden">

        <div class="panel">

            <h2>Latest Working Day Results</h2>

            <div id="latest-date"
            style="color:#65758b;margin-bottom:12px">
            </div>

            <div class="latest-table">

                <table>

                    <thead>
                        <tr>
                            <th>Parameter</th>
                            <th>Latest Result</th>
                            <th>Result Date</th>
                            <th>Sample</th>
                        </tr>
                    </thead>

                    <tbody id="latest-table"></tbody>

                </table>

            </div>

        </div>


        <div class="stat-grid">

            <div class="stat">
                <small>Sample Count</small>
                <strong id="sample-count">-</strong>
            </div>

            <div class="stat">
                <small>Average</small>
                <strong id="average">-</strong>
            </div>

            <div class="stat">
                <small>Minimum</small>
                <strong id="minimum">-</strong>
            </div>

            <div class="stat">
                <small>Maximum</small>
                <strong id="maximum">-</strong>
            </div>

        </div>

        <div class="chart-container">

            <h2 id="chart-title"></h2>

            <div id="limit-description"
            style="color:#65758b;margin-bottom:10px">
            </div>

            <div id="chart"></div>

        </div>

    </div>

</div>


<script>

const dashboard = __DASHBOARD_DATA__;

const lineNames = Object.keys(dashboard);


// =====================================================
// HELPER
// =====================================================

function formatNumber(value) {

    if (
        value === null ||
        value === undefined ||
        !Number.isFinite(value)
    ) {
        return "-";
    }

    return Number(value).toFixed(3);
}


function makeCell(row, value) {

    const cell = document.createElement("td");

    cell.textContent = value;

    row.appendChild(cell);

    return cell;
}


// =====================================================
// SIDEBAR
// =====================================================

const lineMenus = document.getElementById("line-menus");

lineNames.forEach(line => {

    const button = document.createElement("button");

    button.className = "menu-button";
    button.textContent = line;

    button.onclick = function() {
        toggleLine(line, button);
    };

    lineMenus.appendChild(button);

    const menu = document.createElement("div");

    menu.id = "menu-" + line;
    menu.className = "submenu";

    lineMenus.appendChild(menu);

    const parameters = Object.keys(
        dashboard[line].charts
    );

    parameters.forEach(parameter => {

        const parameterButton =
            document.createElement("button");

        parameterButton.className = "parameter-button";

        parameterButton.textContent = parameter;

        parameterButton.onclick = function() {

            document.querySelectorAll(".parameter-button")
                .forEach(b => b.classList.remove("active"));

            parameterButton.classList.add("active");

            showParameter(line, parameter);
        };

        menu.appendChild(parameterButton);

    });

});


// =====================================================
// OVERVIEW
// =====================================================

let totalSamples = 0;
let totalParameters = 0;
let totalOutliers = 0;

const summaryTable =
    document.getElementById("summary-table");

lineNames.forEach(line => {

    const item = dashboard[line];

    totalSamples += item.samples;
    totalParameters += item.parameters;
    totalOutliers += item.outliers;

    const row = document.createElement("tr");

    makeCell(row, line);
    makeCell(row, item.samples);
    makeCell(row, item.parameters);
    makeCell(row, item.outliers);

    summaryTable.appendChild(row);

});


document.getElementById("total-lines").textContent =
    lineNames.length;

document.getElementById("total-samples").textContent =
    totalSamples;

document.getElementById("total-parameters").textContent =
    totalParameters;

document.getElementById("total-outliers").textContent =
    totalOutliers;


// =====================================================
// VIEW MANAGEMENT
// =====================================================

function hideAllViews() {

    document.getElementById("overview")
        .classList.add("hidden");

    document.getElementById("line-view")
        .classList.add("hidden");

    document.getElementById("parameter-view")
        .classList.add("hidden");

}


function showOverview(button) {

    hideAllViews();

    document.getElementById("overview")
        .classList.remove("hidden");

    document.getElementById("page-title").textContent =
        "CHEMICAL AI Dashboard";

    document.getElementById("page-subtitle").textContent =
        "Laboratory - Overview";

    document.querySelectorAll(".menu-button")
        .forEach(b => b.classList.remove("active"));

    document.querySelectorAll(".parameter-button")
        .forEach(b => b.classList.remove("active"));

    if (button) {
        button.classList.add("active");
    }

}


function toggleLine(line, button) {

    hideAllViews();

    document.getElementById("line-view")
        .classList.remove("hidden");

    document.querySelectorAll(".submenu")
        .forEach(m => m.style.display = "none");

    document.querySelectorAll(".menu-button")
        .forEach(b => b.classList.remove("active"));

    button.classList.add("active");

    const menu = document.getElementById("menu-" + line);

    menu.style.display = "block";

    document.getElementById("page-title").textContent =
        line;

    document.getElementById("page-subtitle").textContent =
        "Latest Laboratory Results";

    renderLatestResults(line, "line");

}


// =====================================================
// LATEST RESULTS TABLE
// =====================================================

function renderLatestResults(line, mode) {

    const latest = dashboard[line].latest;

    let dateElement;
    let tableElement;

    if (mode === "line") {

        dateElement = document.getElementById(
            "line-latest-date"
        );

        tableElement = document.getElementById(
            "line-latest-table"
        );

    } else {

        dateElement = document.getElementById(
            "latest-date"
        );

        tableElement = document.getElementById(
            "latest-table"
        );

    }

    dateElement.textContent =
        "Latest Working Day: " + latest.date;

    tableElement.innerHTML = "";

    if (!latest.values || latest.values.length === 0) {

        const row = document.createElement("tr");

        makeCell(row, "No latest results available");

        tableElement.appendChild(row);

        return;
    }

    latest.values.forEach(item => {

        const row = document.createElement("tr");

        makeCell(row, item.parameter);

        makeCell(row, formatNumber(item.value));

        makeCell(row, item.date);

        makeCell(row, item.sample);

        tableElement.appendChild(row);

    });

}


// =====================================================
// PARAMETER CHART
// =====================================================

function showParameter(line, parameter) {

    const item = dashboard[line].charts[parameter];

    hideAllViews();

    document.getElementById("parameter-view")
        .classList.remove("hidden");

    document.getElementById("page-title").textContent =
        line + " - " + parameter;

    document.getElementById("page-subtitle").textContent =
        "Interactive Laboratory Analysis";

    document.getElementById("chart-title").textContent =
        parameter + " - " + line;


    // Latest results appear above the chart
    renderLatestResults(line, "parameter");


    const values = item.y;

    const average = values.length
        ? values.reduce((a,b) => a+b, 0) / values.length
        : null;

    const minimum = values.length
        ? Math.min(...values)
        : null;

    const maximum = values.length
        ? Math.max(...values)
        : null;


    document.getElementById("sample-count").textContent =
        values.length;

    document.getElementById("average").textContent =
        formatNumber(average);

    document.getElementById("minimum").textContent =
        formatNumber(minimum);

    document.getElementById("maximum").textContent =
        formatNumber(maximum);


    // Specification limits
    let limitText = [];

    if (item.lower !== null) {
        limitText.push("Lower Limit: " + item.lower);
    }

    if (item.upper !== null) {
        limitText.push("Upper Limit: " + item.upper);
    }

    if (limitText.length === 0) {

        limitText.push(
            "No specification limits defined in Excel."
        );

    }

    document.getElementById("limit-description")
        .textContent = limitText.join(" | ");


    // Main data trace
    const traces = [

        {
            x: item.x,
            y: item.y,
            type: "scatter",
            mode: "lines+markers",
            name: parameter,
            line: {width: 2},
            marker: {size: 6}
        },

        {
            x: item.out_x,
            y: item.out_y,
            type: "scatter",
            mode: "markers",
            name: "Out of Specification",
            marker: {
                color: "red",
                size: 11,
                symbol: "circle"
            }
        }

    ];


    let shapes = [];

    let annotations = [];


    // Lower limit line
    if (item.lower !== null) {

        shapes.push({

            type: "line",

            xref: "paper",

            x0: 0,
            x1: 1,

            y0: item.lower,
            y1: item.lower,

            line: {
                color: "red",
                width: 2,
                dash: "dash"
            }

        });

        annotations.push({

            xref: "paper",

            x: 1,

            y: item.lower,

            text: "Lower Limit",

            showarrow: false,

            xanchor: "right"

        });

    }


    // Upper limit line
    if (item.upper !== null) {

        shapes.push({

            type: "line",

            xref: "paper",

            x0: 0,
            x1: 1,

            y0: item.upper,
            y1: item.upper,

            line: {
                color: "red",
                width: 2,
                dash: "dash"
            }

        });

        annotations.push({

            xref: "paper",

            x: 1,

            y: item.upper,

            text: "Upper Limit",

            showarrow: false,

            xanchor: "right"

        });

    }


    const layout = {

        title: parameter + " - " + line,

        template: "plotly_white",

        height: 550,

        hovermode: "closest",

        xaxis: {
            title: "Date",
            showgrid: true,
            rangeslider: {visible: true}
        },

        yaxis: {
            title: parameter,
            showgrid: true
        },

        shapes: shapes,

        annotations: annotations,

        margin: {
            l: 70,
            r: 70,
            t: 60,
            b: 80
        }

    };


    Plotly.react(
        "chart",
        traces,
        layout,
        {
            responsive: true,
            scrollZoom: true,
            displaylogo: false,
            modeBarButtonsToAdd: [
                "drawline",
                "eraseshape"
            ]
        }
    );

}


// =====================================================
// INITIAL VIEW
// =====================================================

showOverview();

</script>

</body>
</html>
"""


html = html.replace(
    "__DASHBOARD_DATA__",
    dashboard_json
)

# Apply the report name and today's Jalali date to the browser tab and dashboard title.
html = html.replace("Emulsion AI Dashboard", REPORT_TITLE)


# =========================================================
# 9. SAVE HTML
# =========================================================

with open(
    OUTPUT_HTML,
    "w",
    encoding="utf-8"
) as file:

    file.write(html)


# =========================================================
# 10. EMAIL CONFIGURATION AND OUTLOOK SENDING
# =========================================================

def load_email_config():
    """Create the editable JSON settings file if it does not exist."""
    default_config = {
        "email": {
            "enabled": True,
            "to": [],
            "cc": [],
            "subject_prefix": "Chemical AI Agent Report",
            "body": "گزارش روزانه آزمایشگاه امولسیون نورد به پیوست ارسال شده است.",
            "attach_excel": True,
            "attach_html": True
        }
    }

    if not os.path.exists(EMAIL_CONFIG):
        with open(EMAIL_CONFIG, "w", encoding="utf-8") as config_file:
            json.dump(default_config, config_file, ensure_ascii=False, indent=4)
        print("Email config created:", EMAIL_CONFIG)
        print("Please add recipient addresses to the To and CC fields in email_config.json.")
        return default_config

    try:
        with open(EMAIL_CONFIG, "r", encoding="utf-8-sig") as config_file:
            return json.load(config_file)
    except Exception as exc:
        print("WARNING: Could not read email_config.json:", exc)
        return default_config


def normalize_recipients(value):
    """Accept either a JSON list or a semicolon-separated string."""
    if isinstance(value, str):
        return [item.strip() for item in value.split(";") if item.strip()]
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    return []


def send_report_with_outlook():
    config = load_email_config().get("email", {})

    if not config.get("enabled", True):
        print("Email sending is disabled in email_config.json.")
        return

    to_recipients = normalize_recipients(config.get("to", []))
    cc_recipients = normalize_recipients(config.get("cc", []))

    if not to_recipients:
        print("Email not sent: please enter at least one address in email_config.json -> email -> to.")
        return

    try:
        import win32com.client

        outlook = win32com.client.Dispatch("Outlook.Application")
        message = outlook.CreateItem(0)

        message.To = "; ".join(to_recipients)
        message.CC = "; ".join(cc_recipients)
        message.Subject = "{} - {}".format(
            config.get("subject_prefix", "Chemical AI Agent Report"),
            TODAY_JALALI
        )
        body_text = config.get(
            "body",
            "گزارش روزانه آزمایشگاه امولسیون نورد به پیوست ارسال شده است."
        )

        # قالب HTML راست‌چین
        message.HTMLBody = (
            "<div dir='rtl' style='text-align:right; "
            "font-family:Tahoma; font-size:11pt; line-height:1.6;'>"
            + body_text.replace("\n", "<br>")
            + "</div>"
        )
        if config.get("attach_html", True) and os.path.exists(OUTPUT_HTML):
            message.Attachments.Add(OUTPUT_HTML)

        message.Send()
        print("Email sent successfully through Outlook.")
        print("To:", "; ".join(to_recipients))
        print("CC:", "; ".join(cc_recipients))

    except ImportError:
        print("ERROR: pywin32 is not installed. Run: python -m pip install pywin32")
    except Exception as exc:
        print("ERROR: Outlook email could not be sent:", exc)
        print("Check that classic Outlook is installed, configured, and available for this Windows user.")


# Send the generated reports after both files have been saved.
send_report_with_outlook()


# =========================================================
# 11. FINISH
# =========================================================

print("\n==========================================")
print("EMULSION AI ANALYSIS COMPLETED")
print("==========================================")

print("Analyzed sheets:")

for sheet in SHEETS:
    print("-", sheet)

print("\nExcel:", OUTPUT_EXCEL)
print("HTML:", OUTPUT_HTML)

print("\nSpecification limits read from Excel.")
print("Three-sigma limits are NOT used.")

print("\nLatest reported results extracted.")

print("\nOnly two output files were created.")

print("==========================================")
