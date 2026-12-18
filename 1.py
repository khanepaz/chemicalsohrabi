
# -*- coding: utf-8 -*-
import os
import json
import html
import re
from datetime import date, datetime

import pandas as pd
import numpy as np


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_FILE = os.path.join(BASE_DIR, "Report.xlsx")
EMAIL_CONFIG = os.path.join(BASE_DIR, "email_config.json")


# --------------------------------------------------
# DATE FUNCTIONS
# --------------------------------------------------

def gregorian_to_jalali(gy, gm, gd):
    gdm = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    gy2 = gy + 1 if gm > 2 else gy

    days = (
        355666 + 365 * gy +
        (gy2 + 3) // 4 -
        (gy2 + 99) // 100 +
        (gy2 + 399) // 400 +
        gd
    )

    for i in range(gm - 1):
        days += gdm[i]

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


def norm_date(value):
    """
    Normalize dates to Jalali YYYY/MM/DD.

    Existing Jalali strings remain unchanged.
    Excel datetime values are converted from Gregorian to Jalali.
    """

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        y, m, d = gregorian_to_jalali(
            value.year, value.month, value.day
        )
        return "{:04d}/{:02d}/{:02d}".format(y, m, d)

    s = str(value).strip()

    if not s:
        return ""

    # Already formatted Jalali date
    m = re.match(
        r"^(\d{4})/(\d{1,2})/(\d{1,2})$",
        s
    )

    if m:
        return "{:04d}/{:02d}/{:02d}".format(
            int(m.group(1)),
            int(m.group(2)),
            int(m.group(3))
        )

    # Gregorian date written as YYYY-MM-DD
    m = re.match(
        r"^(\d{4})-(\d{1,2})-(\d{1,2})",
        s
    )

    if m:
        try:
            y, mo, d = gregorian_to_jalali(
                int(m.group(1)),
                int(m.group(2)),
                int(m.group(3))
            )

            return "{:04d}/{:02d}/{:02d}".format(
                y, mo, d
            )
        except Exception:
            return ""

    return ""


today = date.today()

jy, jm, jd = gregorian_to_jalali(
    today.year,
    today.month,
    today.day
)

TODAY = "{:04d}/{:02d}/{:02d}".format(
    jy, jm, jd
)

REPORT_FILENAME = (
    "Chemical AI Agent Report - " +
    TODAY.replace("/", "-") +
    ".html"
)

OUTPUT_HTML = os.path.join(
    BASE_DIR,
    REPORT_FILENAME
)


# --------------------------------------------------
# GENERAL FUNCTIONS
# --------------------------------------------------

def norm(value):

    if value is None:
        return ""

    return " ".join(
        str(value)
        .strip()
        .lower()
        .replace("_", " ")
        .split()
    )


def norm_sample(value):

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    if isinstance(value, (int, np.integer)):
        return str(int(value))

    if isinstance(value, (float, np.floating)):

        if not np.isfinite(value):
            return ""

        if float(value).is_integer():
            return str(int(value))

    s = str(value).strip()

    if s.endswith(".0"):
        try:
            return str(int(float(s)))
        except Exception:
            pass

    return " ".join(s.split())


def number(value):

    if pd.isna(value):
        return np.nan

    if isinstance(value, (int, float, np.number)):
        return float(value)

    s = str(value).strip()
    s = s.replace("،", ".")

    if "," in s and "." not in s:
        s = s.replace(",", ".")

    try:
        return float(s)
    except Exception:
        return np.nan


def find_col(columns, names):

    wanted = [norm(x) for x in names]

    for c in columns:
        if norm(c) in wanted:
            return c

    return None


def safe(obj):

    if isinstance(obj, dict):
        return {
            str(k): safe(v)
            for k, v in obj.items()
        }

    if isinstance(obj, list):
        return [safe(v) for v in obj]

    if isinstance(obj, np.integer):
        return int(obj)

    if isinstance(obj, (np.floating, float)):
        return (
            float(obj)
            if np.isfinite(obj)
            else None
        )

    if isinstance(obj, np.bool_):
        return bool(obj)

    return obj


def comment_text(value):

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    return str(value).strip()


# --------------------------------------------------
# CHECK INPUT FILE
# --------------------------------------------------

if not os.path.exists(INPUT_FILE):
    raise IOError(
        "Report.xlsx was not found beside main.py"
    )


excel = pd.ExcelFile(INPUT_FILE)

# comment_lab must never be treated as a production line.
SHEETS = [
    s for s in excel.sheet_names
    if norm(s) != "comment lab"
]


# --------------------------------------------------
# READ COMMENT SHEET
# --------------------------------------------------

comment_index = {}

comment_sheet = find_col(
    excel.sheet_names,
    ["comment_lab", "comment lab"]
)

if comment_sheet:

    try:

        comment_raw = pd.read_excel(
            INPUT_FILE,
            sheet_name=comment_sheet,
            header=0
        )

        c_date = find_col(
            comment_raw.columns,
            ["Date"]
        )

        c_line = find_col(
            comment_raw.columns,
            ["Line"]
        )

        c_param = find_col(
            comment_raw.columns,
            ["Parameter", "Paramater"]
        )

        c_sample = find_col(
            comment_raw.columns,
            ["Sample_No", "Sample No", "Sample"]
        )

        c_comment = find_col(
            comment_raw.columns,
            ["Comment"]
        )

        c_author = find_col(
            comment_raw.columns,
            ["Author"]
        )

        c_action = find_col(
            comment_raw.columns,
            ["Action"]
        )

        c_status = find_col(
            comment_raw.columns,
            ["status", "Status"]
        )

        required = [
            c_date,
            c_line,
            c_param,
            c_sample,
            c_comment
        ]

        if all(x is not None for x in required):

            for _, row in comment_raw.iterrows():

                d = norm_date(row[c_date])
                line = norm(row[c_line])
                param = norm(row[c_param])
                sample = norm_sample(row[c_sample])

                comment = comment_text(
                    row[c_comment]
                )

                if not all([
                    d,
                    line,
                    param,
                    sample,
                    comment
                ]):
                    continue

                key = (
                    d,
                    line,
                    param,
                    sample
                )

                comment_index.setdefault(
                    key,
                    []
                ).append({

                    "date": d,

                    "sample": sample,

                    "comment": comment,

                    "author": (
                        comment_text(row[c_author])
                        if c_author is not None
                        else ""
                    ),

                    "action": (
                        comment_text(row[c_action])
                        if c_action is not None
                        else ""
                    ),

                    "status": (
                        comment_text(row[c_status])
                        if c_status is not None
                        else ""
                    )

                })

        else:

            print(
                "WARNING: comment_lab is missing required columns."
            )

    except Exception as exc:

        print(
            "WARNING: comment_lab could not be read:",
            exc
        )

else:

    print(
        "INFO: comment_lab was not found."
    )


print(
    "Comment records loaded:",
    sum(len(v) for v in comment_index.values())
)


# --------------------------------------------------
# PROCESS PRODUCTION SHEETS
# --------------------------------------------------

dashboard = {}

for sheet in SHEETS:

    raw = pd.read_excel(
        INPUT_FILE,
        sheet_name=sheet,
        header=0
    )

    pc = find_col(
        raw.columns,
        ["Parameter"]
    )

    lc = find_col(
        raw.columns,
        ["Lower Limit"]
    )

    uc = find_col(
        raw.columns,
        ["Upper Limit"]
    )

    limits = {}

    if pc is not None:

        for _, r in raw.iterrows():

            p = r[pc]

            if pd.isna(p) or not str(p).strip():
                continue

            lo = (
                number(r[lc])
                if lc is not None
                else np.nan
            )

            hi = (
                number(r[uc])
                if uc is not None
                else np.nan
            )

            limits[norm(p)] = {

                "lower": (
                    float(lo)
                    if pd.notna(lo)
                    else None
                ),

                "upper": (
                    float(hi)
                    if pd.notna(hi)
                    else None
                )

            }

    data = raw.drop(
        columns=[
            c for c in [pc, lc, uc]
            if c is not None
        ],
        errors="ignore"
    )

    data = data.dropna(
        axis=1,
        how="all"
    )

    data = data.loc[
        :,
        [
            not str(c).strip().lower().startswith("unnamed")
            for c in data.columns
        ]
    ]

    data.columns = [
        str(c).strip()
        for c in data.columns
    ]

    data = data.loc[
        :,
        ~data.columns.duplicated()
    ].copy()

    date_col = find_col(
        data.columns,
        ["Date"]
    )

    sample_col = find_col(
        data.columns,
        ["Sample", "Sample_No", "Sample No"]
    )

    if date_col is not None and date_col != "Date":
        data.rename(
            columns={date_col: "Date"},
            inplace=True
        )

    if sample_col is not None and sample_col != "Sample":
        data.rename(
            columns={sample_col: "Sample"},
            inplace=True
        )

    if "Date" in data.columns:

        data = data.dropna(
            subset=["Date"]
        ).copy()

        data["Date"] = data["Date"].apply(
            norm_date
        )

        data = data[
            data["Date"].str.match(
                r"^\d{4}/\d{2}/\d{2}$",
                na=False
            )
        ]

        data = data.sort_values(
            "Date",
            kind="stable"
        )

    meta = [
        "Date",
        "Sample",
        "Shift",
        "Remarks",
        "Description",
        "Describtion"
    ]

    params = [
        c for c in data.columns
        if c not in meta
    ]

    for c in params:

        data[c] = data[c].apply(number)

    latest = (
        str(data["Date"].iloc[-1])
        if len(data) and "Date" in data.columns
        else "-"
    )

    day = (
        data[data["Date"] == latest]
        if latest != "-"
        else data.tail(1)
    )

    latest_rows = []

    charts = {}

    volumes = []

    within = 0
    outside = 0
    unlimited = 0
    total = 0

    for c in params:

        vals = data[c].dropna()

        total += int(len(vals))

        if vals.empty:
            continue

        lim = limits.get(
            norm(c),
            {}
        )

        lo = lim.get("lower")
        hi = lim.get("upper")

        bad = (
            vals < lo
            if lo is not None
            else pd.Series(
                False,
                index=vals.index
            )
        ) | (
            vals > hi
            if hi is not None
            else pd.Series(
                False,
                index=vals.index
            )
        )

        if lo is None and hi is None:

            unlimited += len(vals)

        else:

            outside += int(bad.sum())

            within += int(
                len(vals) - bad.sum()
            )

        xs = []
        ys = []
        out_x = []
        out_y = []

        point_meta = []
        history = []

        for idx in vals.index:

            point_date = (
                str(data.loc[idx, "Date"])
                if "Date" in data.columns
                else ""
            )

            sample_value = (
                norm_sample(data.loc[idx, "Sample"])
                if "Sample" in data.columns
                else ""
            )

            matched = comment_index.get(
                (
                    point_date,
                    norm(sheet),
                    norm(c),
                    sample_value
                ),
                []
            )

            result_value = float(
                vals.loc[idx]
            )

            xs.append(
                point_date
                if point_date
                else str(idx)
            )

            ys.append(result_value)

            comment_lines = [
                "{}: {}".format(
                    cm.get("author") or "بدون نام",
                    cm["comment"]
                )
                for cm in matched
            ]

            point_meta.append([

                sample_value or "—",

                point_date or "—",

                "\n".join(comment_lines)
                if comment_lines
                else "بدون کامنت"

            ])

            if bool(bad.loc[idx]):

                out_x.append(
                    point_date
                    if point_date
                    else str(idx)
                )

                out_y.append(result_value)

            for cm in matched:

                history.append({

                    "date": cm["date"],

                    "sample": cm["sample"],

                    "comment": cm["comment"],

                    "author": cm["author"],

                    "action": cm["action"],

                    "status": cm["status"]

                })

        charts[str(c)] = {

            "x": xs,

            "y": ys,

            "out_x": out_x,

            "out_y": out_y,

            "point_meta": point_meta,

            "comment_history": history,

            "lower": lo,

            "upper": hi,

            "count": int(len(vals)),

            "mean": float(vals.mean()),

            "min": float(vals.min()),

            "max": float(vals.max()),

            "std": (
                float(vals.std())
                if len(vals) > 1
                else None
            )

        }

        volumes.append({

            "parameter": str(c),

            "count": int(len(vals))

        })

        v = day[
            day[c].notna()
        ]

        if not v.empty:

            r = v.iloc[-1]

            latest_rows.append({

                "parameter": str(c),

                "value": float(r[c]),

                "date": str(
                    r.get("Date", latest)
                ),

                "sample": str(
                    r.get(
                        "Sample",
                        r.get("Shift", "-")
                    )
                )

            })

    volumes.sort(
        key=lambda x: x["count"],
        reverse=True
    )

    dashboard[sheet] = {

        "samples": total,

        "latest_date": latest,

        "latest": latest_rows,

        "charts": charts,

        "volumes": volumes,

        "compliance": {

            "within": within,

            "outside": outside,

            "unlimited": unlimited

        }

    }

    print(
        "Analyzed",
        sheet,
        "- numeric results:",
        total
    )


data_json = json.dumps(
    safe(dashboard),
    ensure_ascii=False,
    separators=(",", ":")
).replace("</", "<\\/")


# --------------------------------------------------
# HTML DASHBOARD
# --------------------------------------------------

PAGE = r'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">

<title>__TITLE__</title>

<script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>

<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">

<style>

:root{
--navy:#101d33;
--blue:#3478e5;
--cyan:#25b7c8;
--ink:#1b2b43;
--muted:#7d8ba0;
--line:#e7edf5;
--bg:#f4f7fb;
--green:#18a77e;
--red:#e45c69;
--shadow:0 12px 32px #1c365012
}

*{box-sizing:border-box}

body{
margin:0;
background:var(--bg);
color:var(--ink);
font-family:Inter,"Segoe UI",Arial,sans-serif
}

.sidebar{
position:fixed;
inset:0 auto 0 0;
width:265px;
background:linear-gradient(180deg,#101d33,#173252);
color:white;
padding:24px 16px;
overflow:auto;
z-index:5;
display:flex;
flex-direction:column
}

.brand{
padding:8px 10px 25px;
border-bottom:1px solid #ffffff19;
font-size:16px;
font-weight:800;
letter-spacing:1.5px
}

.brand small{
display:block;
color:#8da5c4;
font-size:9px;
letter-spacing:2px;
margin-top:6px
}

.navlabel{
font-size:10px;
letter-spacing:1.8px;
color:#8196b2;
padding:25px 10px 9px;
font-weight:700
}

.navbtn{
width:100%;
border:0;
background:transparent;
color:#c5d2e3;
padding:12px;
border-radius:10px;
text-align:left;
cursor:pointer;
font-size:12px;
font-weight:600;
display:flex;
gap:10px;
align-items:center
}

.navbtn:hover{background:#ffffff12}

.navbtn.active{
background:linear-gradient(100deg,#397ded,#2865d2);
color:white
}

.chev{
margin-left:auto;
color:#9eb0c8;
transition:.2s
}

.navbtn.expanded .chev{
transform:rotate(90deg)
}

.submenu{
display:none;
margin:3px 0 8px 13px;
padding-left:12px;
border-left:1px solid #3c5575
}

.submenu.open{display:block}

.parambtn{
width:100%;
border:0;
background:transparent;
color:#9fb1ca;
text-align:left;
padding:8px;
border-radius:7px;
cursor:pointer;
font-size:11px;
white-space:nowrap;
overflow:hidden;
text-overflow:ellipsis
}

.parambtn:hover,
.parambtn.active{
background:#ffffff18;
color:white
}

.sidefoot{
margin-top:auto;
padding:18px 9px 5px;
border-top:1px solid #ffffff18;
color:#8298b6;
font-size:10px
}

.main{
margin-left:265px;
padding:30px 34px 50px;
max-width:1800px
}

.top{
display:flex;
justify-content:space-between;
align-items:center;
margin-bottom:25px;
gap:15px
}

.kicker{
font-size:10px;
color:var(--blue);
font-weight:800;
letter-spacing:2px;
margin-bottom:8px
}

h1{
font-size:26px;
margin:0;
font-weight:800;
letter-spacing:-.7px
}

.subtitle{
font-size:12px;
color:var(--muted);
margin-top:8px
}

.datechip{
background:white;
border:1px solid var(--line);
border-radius:11px;
padding:10px 13px;
color:#687991;
font-size:10px;
white-space:nowrap
}

.hero{
padding:28px 30px;
border-radius:20px;
background:linear-gradient(115deg,#18375f,#24578e 60%,#25839a);
color:white;
margin-bottom:25px;
box-shadow:0 15px 32px #1c497026;
position:relative;
overflow:hidden
}

.hero:after{
content:"";
position:absolute;
width:270px;
height:270px;
border:1px solid #ffffff24;
border-radius:50%;
right:5%;
top:-175px;
box-shadow:0 0 0 32px #ffffff09,0 0 0 70px #ffffff06
}

.hero small{
color:#a9d8e9;
letter-spacing:2px;
font-weight:700
}

.hero h2{
font-size:23px;
margin:11px 0 8px
}

.hero p{
font-size:12px;
color:#d0dfed;
margin:0;
line-height:1.7;
max-width:620px
}

.section{
display:flex;
justify-content:space-between;
align-items:end;
margin:25px 0 14px
}

.section h2{
font-size:15px;
margin:0
}

.section p{
font-size:10px;
color:var(--muted);
margin:5px 0 0
}

.grid{
display:grid;
grid-template-columns:repeat(3,minmax(0,1fr));
gap:16px
}

.card{
border:1px solid var(--line);
background:white;
border-radius:16px;
padding:19px;
cursor:pointer;
text-align:left;
color:var(--ink);
box-shadow:0 4px 15px #1c365008;
transition:.2s;
position:relative;
overflow:hidden
}

.card:before{
content:"";
position:absolute;
inset:0 0 auto;
height:3px;
background:linear-gradient(90deg,var(--blue),var(--cyan))
}

.card:hover{
transform:translateY(-4px);
box-shadow:var(--shadow);
border-color:#cbdaf0
}

.cardtop{
display:flex;
justify-content:space-between;
align-items:center;
margin-bottom:19px
}

.symbol{
width:36px;
height:36px;
border-radius:11px;
background:#edf4ff;
color:#3478e5;
display:grid;
place-items:center;
font-size:12px;
font-weight:800
}

.arrow{
color:#9eacc0;
font-size:19px
}

.linename{
font-size:16px;
font-weight:800
}

.caption{
font-size:9px;
color:#96a3b5;
margin-top:6px;
letter-spacing:.7px
}

.cardbottom{
display:flex;
justify-content:space-between;
align-items:end;
border-top:1px solid #edf1f6;
margin-top:17px;
padding-top:14px
}

.smalllabel{
font-size:9px;
color:#96a3b5;
text-transform:uppercase;
letter-spacing:.8px;
margin-bottom:6px
}

.lastdate{
font-size:11px;
font-weight:700;
color:#4c5d75
}

.count{text-align:right}

.count strong{
display:block;
font-size:20px;
color:#286dd7
}

.count span{
font-size:9px;
color:#9aa8b9;
letter-spacing:.8px
}

.view{display:none}

.view.active{display:block}

.intro{
background:linear-gradient(110deg,#fff,#f0f6ff);
border:1px solid #e2eaf5;
border-radius:17px;
padding:22px 25px;
display:flex;
justify-content:space-between;
align-items:center;
gap:15px;
margin-bottom:17px
}

.intro h2{
font-size:21px;
margin:0 0 7px
}

.intro p{
font-size:11px;
color:var(--muted);
margin:0
}

.chip{
font-size:10px;
color:#62738b;
background:white;
border:1px solid var(--line);
border-radius:9px;
padding:10px 12px;
white-space:nowrap
}

.panel{
background:white;
border:1px solid var(--line);
border-radius:17px;
padding:20px;
margin-bottom:17px;
box-shadow:0 4px 16px #1c365008;
min-width:0
}

.panelhead{
display:flex;
justify-content:space-between;
align-items:center;
margin-bottom:15px;
gap:10px
}

.panel h3{font-size:13px;margin:0}

.note{
font-size:10px;
color:var(--muted);
margin-top:5px
}

.tablewrap{
overflow:auto;
max-height:430px
}

table{
width:100%;
border-collapse:collapse;
min-width:500px
}

th{
position:sticky;
top:0;
background:#f5f8fc;
color:#77869b;
font-size:9px;
text-transform:uppercase;
letter-spacing:.7px
}

th,td{
text-align:left;
padding:12px;
border-bottom:1px solid #edf1f6
}

td{
font-size:11px;
color:#42536b
}

td.value{
font-weight:800;
color:#286dd7
}

tbody tr:hover{background:#fafcff}

.charts{
display:grid;
grid-template-columns:repeat(2,minmax(0,1fr));
gap:16px
}

.chart{
height:310px;
width:100%
}

.wide{grid-column:1/-1}

.wide .chart{height:500px}

.stats{
display:grid;
grid-template-columns:repeat(5,minmax(0,1fr));
gap:11px;
margin-bottom:17px
}

.stat{
background:white;
border:1px solid var(--line);
border-radius:13px;
padding:14px
}

.stat label{
font-size:9px;
color:#8b99aa;
text-transform:uppercase;
letter-spacing:.7px;
font-weight:700
}

.stat strong{
display:block;
font-size:18px;
margin-top:9px;
color:#28466f;
white-space:nowrap;
overflow:hidden;
text-overflow:ellipsis
}

.back{
border:0;
border-radius:9px;
padding:9px 12px;
background:#edf4ff;
color:#3478df;
font-size:11px;
font-weight:700;
cursor:pointer
}

.empty{
text-align:center;
padding:30px;
color:#8c9aad;
font-size:11px
}

.mobile{display:none}

.footer{
text-align:center;
color:#a1adbb;
font-size:9px;
padding:18px
}

.comment-panel{display:none}

.comment-panel table{min-width:760px}

.comment-cell{
white-space:pre-wrap;
min-width:260px;
line-height:1.7
}

.status-pill{
display:inline-block;
border-radius:20px;
padding:4px 8px;
background:#eef3f8;
color:#52647a;
font-size:10px
}

@media(max-width:1200px){
.grid{grid-template-columns:repeat(2,minmax(0,1fr))}
.stats{grid-template-columns:repeat(3,1fr)}
}

@media(max-width:850px){
.sidebar{
width:250px;
transform:translateX(-100%);
transition:.2s
}
.sidebar.open{transform:translateX(0)}
.main{margin:0;padding:20px}
.mobile{
display:inline-block;
border:1px solid var(--line);
background:white;
border-radius:9px;
padding:8px
}
.charts{grid-template-columns:1fr}
.wide{grid-column:auto}
}

@media(max-width:560px){
.main{padding:14px}
.grid{grid-template-columns:1fr}
.datechip{display:none}
.intro{
align-items:flex-start;
flex-direction:column
}
.stats{grid-template-columns:repeat(2,1fr)}
.panel{padding:15px}
.hero{padding:22px}
h1{font-size:22px}
}

</style>
</head>

<body>

<aside class="sidebar" id="sidebar">

<div class="brand">
CHEMICAL LAB
<small>INTELLIGENCE DASHBOARD</small>
</div>

<div class="navlabel">WORKSPACE</div>

<button class="navbtn active" id="overview-nav" onclick="overview()">
⌂ &nbsp; Overview
</button>

<div class="navlabel">PRODUCTION LINES</div>

<div id="menus"></div>

<div class="sidefoot">
LABORATORY ANALYTICS<br>
Generated __TODAY__
</div>

</aside>

<main class="main">

<header class="top">

<div style="display:flex;gap:12px;align-items:flex-start">

<button class="mobile"
onclick="document.getElementById('sidebar').classList.toggle('open')">
☰
</button>

<div>

<div class="kicker">
CHEMICAL INTELLIGENCE / LABORATORY
</div>

<h1 id="title">Laboratory Overview</h1>

<div class="subtitle" id="subtitle">
A unified view of production-line laboratory activity
</div>

</div>
</div>

<div class="datechip">
● &nbsp; REPORT DATE &nbsp; __TODAY__
</div>

</header>


<section class="view active" id="overview">

<div class="hero">

<small>LABORATORY PERFORMANCE AT A GLANCE</small>

<h2>Production Lines</h2>

<p>
Select a production line to explore its latest laboratory results,
analytical distribution and parameter trends.
</p>

</div>

<div class="section">

<div>
<h2>Production line directory</h2>
<p>Latest available laboratory date and total recorded measurements</p>
</div>

</div>

<div class="grid" id="cards"></div>

</section>


<section class="view" id="line">

<div class="intro">

<div>

<div class="kicker">PRODUCTION LINE / ANALYTICS</div>

<h2 id="line-title"></h2>

<p>Latest laboratory results and analytical overview</p>

</div>

<div class="chip" id="line-date"></div>

</div>


<div class="panel">

<div class="panelhead">

<div>

<h3>Latest working-day results</h3>

<div class="note">
Most recent available result for each parameter on the latest reported day
</div>

</div>

</div>

<div class="tablewrap">

<table>

<thead>
<tr>
<th>Parameter</th>
<th>Latest result</th>
<th>Result date</th>
<th>Sample / Shift</th>
</tr>
</thead>

<tbody id="latest"></tbody>

</table>

</div>

<div id="empty-latest" class="empty" style="display:none">
No latest results available.
</div>

</div>


<div class="section">

<div>
<h2>Line analytics</h2>
<p>Specification status and measurement distribution</p>
</div>

</div>


<div class="charts">

<div class="panel">

<div class="panelhead">
<div>
<h3>Specification status</h3>
<div class="note">Results with defined specification limits</div>
</div>
</div>

<div id="pie" class="chart"></div>

</div>


<div class="panel">

<div class="panelhead">
<div>
<h3>Results by parameter</h3>
<div class="note">Recorded numeric results per parameter</div>
</div>
</div>

<div id="volume" class="chart"></div>

</div>

</div>


<div class="section">

<div>
<h2>Parameter analysis</h2>
<p>Select a parameter from the sidebar to inspect its complete trend and statistics</p>
</div>

</div>

<div class="panel">
<div class="empty">
Choose a parameter from the expanded production-line menu.
</div>
</div>

</section>


<section class="view" id="parameter">

<div class="intro">

<div>

<div class="kicker">PARAMETER / TREND ANALYSIS</div>

<h2 id="param-title"></h2>

<p>Historical laboratory results and specification boundaries</p>

</div>

<button class="back" onclick="backLine()">
← Back to line
</button>

</div>


<div class="stats">

<div class="stat">
<label>Sample count</label>
<strong id="n"></strong>
</div>

<div class="stat">
<label>Average</label>
<strong id="avg"></strong>
</div>

<div class="stat">
<label>Minimum</label>
<strong id="min"></strong>
</div>

<div class="stat">
<label>Maximum</label>
<strong id="max"></strong>
</div>

<div class="stat">
<label>Std. deviation</label>
<strong id="std"></strong>
</div>

</div>


<div class="panel wide">

<div class="panelhead">

<div>

<h3 id="trend-title">Historical trend</h3>

<div class="note" id="limits"></div>

</div>

</div>

<div id="trend" class="chart" style="height:500px"></div>

</div>


<div class="panel wide comment-panel" id="comment-history-panel">

<div class="panelhead">

<div>

<h3>Comment history</h3>

<div class="note" id="comment-history-note">
Comments linked to the displayed parameter and its samples
</div>

</div>

</div>

<div class="tablewrap">

<table>

<thead>

<tr>
<th>Date</th>
<th>Sample No.</th>
<th>Comment</th>
<th>Author</th>
<th>Action</th>
<th>Status</th>
</tr>

</thead>

<tbody id="comment-history-body"></tbody>

</table>

</div>

</div>

</section>


<div class="footer">
CHEMICAL LABORATORY INTELLIGENCE · __TODAY__
</div>

</main>


<script>

const D = __DATA__;
const names = Object.keys(D);

let current = null;


function f(v,d=3){

    return (
        v === null ||
        v === undefined ||
        !Number.isFinite(Number(v))
    )
    ? "—"
    : Number(v).toLocaleString(
        "en-US",
        {maximumFractionDigits:d}
    );

}


function hide(){

    document.querySelectorAll(".view")
    .forEach(x => x.classList.remove("active"));

}


function clearNav(){

    document.querySelectorAll(".navbtn")
    .forEach(x => x.classList.remove("active","expanded"));

    document.querySelectorAll(".parambtn")
    .forEach(x => x.classList.remove("active"));

}


function overview(){

    hide();
    clearNav();

    document.getElementById("overview")
    .classList.add("active");

    document.getElementById("overview-nav")
    .classList.add("active");

    document.getElementById("title")
    .textContent = "Laboratory Overview";

    document.getElementById("subtitle")
    .textContent = "A unified view of production-line laboratory activity";

    current = null;

}


function showLine(line,btn){

    let menu = document.getElementById("menu-" + line);

    let opened =
        menu.classList.contains("open") &&
        btn.classList.contains("active");

    document.querySelectorAll(".submenu")
    .forEach(x => x.classList.remove("open"));

    clearNav();

    if(opened){
        overview();
        return;
    }

    menu.classList.add("open");

    btn.classList.add("active","expanded");

    current = line;

    hide();

    document.getElementById("line")
    .classList.add("active");

    document.getElementById("title")
    .textContent = line;

    document.getElementById("subtitle")
    .textContent = "Production line laboratory analytics";

    document.getElementById("line-title")
    .textContent = line;

    document.getElementById("line-date")
    .textContent = "Latest reported day · " + D[line].latest_date;

    renderLatest(line);
    renderLineCharts(line);

}


function renderLatest(line){

    let b = document.getElementById("latest");

    b.innerHTML = "";

    let a = D[line].latest || [];

    document.getElementById("empty-latest")
    .style.display = a.length ? "none" : "block";

    a.forEach(x => {

        let r = b.insertRow();

        [x.parameter,f(x.value),x.date,x.sample || "—"]
        .forEach((v,i) => {

            let c = r.insertCell();

            c.textContent = v;

            if(i === 1){
                c.className = "value";
            }

        });

    });

}


function renderLineCharts(line){

    let c = D[line].compliance;

    if(c.within + c.outside){

        Plotly.react(
            "pie",
            [{
                type:"pie",
                hole:.7,
                labels:["Within limits","Out of specification"],
                values:[c.within,c.outside],
                marker:{
                    colors:["#18a77e","#e45c69"]
                },
                textinfo:"percent",
                hovertemplate:
                    "%{label}<br>%{value:,} results<extra></extra>"
            }],
            {
                height:300,
                margin:{l:5,r:5,t:10,b:10},
                showlegend:true,
                legend:{orientation:"h",y:-.1},
                annotations:[{
                    text:"Specification<br>status",
                    showarrow:false
                }],
                paper_bgcolor:"transparent"
            },
            {
                responsive:true,
                displaylogo:false
            }
        );

    }else{

        document.getElementById("pie").innerHTML =
            '<div class="empty">No specification limits available.</div>';

    }


    let a = (D[line].volumes || [])
    .slice(0,15)
    .reverse();

    Plotly.react(
        "volume",
        [{
            type:"bar",
            orientation:"h",
            x:a.map(x => x.count),
            y:a.map(x => x.parameter),
            marker:{color:"#397ce2"},
            hovertemplate:
                "%{y}<br>%{x:,} results<extra></extra>"
        }],
        {
            height:Math.max(300,a.length*26+75),
            margin:{l:105,r:15,t:8,b:30},
            xaxis:{
                showgrid:true,
                gridcolor:"#edf1f6"
            },
            yaxis:{
                automargin:true,
                tickfont:{size:10}
            },
            paper_bgcolor:"transparent",
            plot_bgcolor:"transparent"
        },
        {
            responsive:true,
            displaylogo:false
        }
    );

}


// --------------------------------------------------
// COMMENT HISTORY
// --------------------------------------------------

function renderCommentHistory(items){

    const panel = document.getElementById(
        "comment-history-panel"
    );

    const body = document.getElementById(
        "comment-history-body"
    );

    body.textContent = "";

    if(!items || !items.length){

        panel.style.display = "none";

        return;
    }

    items.forEach(item => {

        const tr = document.createElement("tr");

        [
            "date",
            "sample",
            "comment",
            "author",
            "action",
            "status"
        ].forEach(key => {

            const td = document.createElement("td");

            td.textContent = item[key] || "—";

            if(key === "comment"){
                td.className = "comment-cell";
            }

            if(key === "status" && item[key]){

                const span = document.createElement("span");

                span.className = "status-pill";

                span.textContent = item[key];

                td.textContent = "";

                td.appendChild(span);

            }

            tr.appendChild(td);

        });

        body.appendChild(tr);

    });

    panel.style.display = "block";

    document.getElementById("comment-history-note")
    .textContent =
        items.length +
        " comment record(s) linked to this parameter";

}


// --------------------------------------------------
// PARAMETER TREND
// --------------------------------------------------

function showParam(line,p,btn){

    document.querySelectorAll(".parambtn")
    .forEach(x => x.classList.remove("active"));

    btn.classList.add("active");

    let x = D[line].charts[p];

    hide();

    document.getElementById("parameter")
    .classList.add("active");

    document.getElementById("title")
    .textContent = line + " / " + p;

    document.getElementById("subtitle")
    .textContent = "Interactive historical analysis";

    document.getElementById("param-title")
    .textContent = p;

    document.getElementById("trend-title")
    .textContent = p + " · Historical trend";


    document.getElementById("n")
    .textContent = f(x.count,0);

    document.getElementById("avg")
    .textContent = f(x.mean);

    document.getElementById("min")
    .textContent = f(x.min);

    document.getElementById("max")
    .textContent = f(x.max);

    document.getElementById("std")
    .textContent = f(x.std);


    let lim = [];

    if(x.lower !== null){
        lim.push("Lower limit: " + f(x.lower));
    }

    if(x.upper !== null){
        lim.push("Upper limit: " + f(x.upper));
    }

    document.getElementById("limits")
    .textContent = lim.length
        ? lim.join(" · ")
        : "No specification limits defined for this parameter.";


    let meta = x.point_meta || x.x.map(
        () => ["—","—","بدون کامنت"]
    );


    let traces = [

        {

            x:x.x,

            y:x.y,

            customdata:meta,

            type:"scatter",

            mode:"lines+markers",

            name:p,

            line:{
                color:"#3478e5",
                width:2.5
            },

            marker:{
                size:6
            },

            hovertemplate:
                "Date: %{customdata[1]}" +
                "<br>Sample: %{customdata[0]}" +
                "<br>Result: %{y}" +
                "<br>Comments:<br>%{customdata[2]}" +
                "<extra></extra>"

        }

    ];


    if(x.out_x.length){

        traces.push({

            x:x.out_x,

            y:x.out_y,

            type:"scatter",

            mode:"markers",

            name:"Out of specification",

            marker:{
                color:"#e45c69",
                size:10
            },

            hovertemplate:
                "%{x}<br>%{y}<extra></extra>"

        });

    }


    let shapes = [];

    if(x.lower !== null){

        shapes.push({

            type:"line",

            xref:"paper",

            x0:0,

            x1:1,

            y0:x.lower,

            y1:x.lower,

            line:{
                color:"#e45c69",
                dash:"dash",
                width:2
            }

        });

    }

    if(x.upper !== null){

        shapes.push({

            type:"line",

            xref:"paper",

            x0:0,

            x1:1,

            y0:x.upper,

            y1:x.upper,

            line:{
                color:"#e45c69",
                dash:"dash",
                width:2
            }

        });

    }


    Plotly.react(

        "trend",

        traces,

        {

            template:"plotly_white",

            height:500,

            hovermode:"closest",

            shapes:shapes,

            margin:{
                l:65,
                r:30,
                t:25,
                b:70
            },

            xaxis:{
                title:"Jalali date",
                rangeslider:{
                    visible:true,
                    thickness:.08
                },
                showgrid:true,
                gridcolor:"#edf1f6"
            },

            yaxis:{
                title:p,
                showgrid:true,
                gridcolor:"#edf1f6"
            },

            legend:{
                orientation:"h",
                y:1.12
            },

            paper_bgcolor:"transparent"

        },

        {

            responsive:true,

            scrollZoom:true,

            displaylogo:false,

            modeBarButtonsToAdd:[
                "drawline",
                "eraseshape"
            ]

        }

    );


    renderCommentHistory(
        x.comment_history || []
    );

}


function backLine(){

    if(!current){
        return;
    }

    hide();

    document.getElementById("line")
    .classList.add("active");

    document.getElementById("title")
    .textContent = current;

    document.getElementById("subtitle")
    .textContent = "Production line laboratory analytics";

}


// --------------------------------------------------
// BUILD NAVIGATION AND CARDS
// --------------------------------------------------

function build(){

    let menus = document.getElementById("menus");

    let cards = document.getElementById("cards");

    names.forEach((line,i) => {

        let wrap = document.createElement("div");

        let b = document.createElement("button");

        b.className = "navbtn";

        b.innerHTML =
            "▦ <span></span><span class='chev'>›</span>";

        b.querySelector("span").textContent = line;

        b.onclick = () => showLine(line,b);


        let m = document.createElement("div");

        m.className = "submenu";

        m.id = "menu-" + line;


        Object.keys(D[line].charts).forEach(p => {

            let q = document.createElement("button");

            q.className = "parambtn";

            q.textContent = p;

            q.title = p;

            q.onclick = () => showParam(line,p,q);

            m.appendChild(q);

        });


        wrap.append(b,m);

        menus.appendChild(wrap);


        let card = document.createElement("button");

        card.className = "card";

        card.innerHTML =
            "<div class='cardtop'>" +
                "<div class='symbol'>" +
                    String(i+1).padStart(2,"0") +
                "</div>" +
                "<div class='arrow'>↗</div>" +
            "</div>" +
            "<div class='linename'></div>" +
            "<div class='caption'>LABORATORY PRODUCTION LINE</div>" +
            "<div class='cardbottom'>" +
                "<div>" +
                    "<div class='smalllabel'>Last laboratory date</div>" +
                    "<div class='lastdate'></div>" +
                "</div>" +
                "<div class='count'>" +
                    "<strong></strong>" +
                    "<span>TOTAL RESULTS</span>" +
                "</div>" +
            "</div>";


        card.querySelector(".linename")
        .textContent = line;

        card.querySelector(".lastdate")
        .textContent = D[line].latest_date;

        card.querySelector(".count strong")
        .textContent = Number(
            D[line].samples
        ).toLocaleString("en-US");

        card.onclick = () => showLine(line,b);

        cards.appendChild(card);

    });

}


build();

overview();

</script>

</body>
</html>'''


page = (
    PAGE
    .replace(
        "__TITLE__",
        html.escape(
            "Chemical AI Agent Report - " + TODAY
        )
    )
    .replace(
        "__TODAY__",
        html.escape(TODAY)
    )
    .replace(
        "__DATA__",
        data_json
    )
)


with open(
    OUTPUT_HTML,
    "w",
    encoding="utf-8"
) as f:

    f.write(page)


print(
    "HTML dashboard created:",
    OUTPUT_HTML
)


# --------------------------------------------------
# EMAIL
# --------------------------------------------------

def load_email_config():

    default = {

        "email": {

            "enabled": True,

            "to": [],

            "cc": [],

            "subject_prefix": "Chemical AI Agent Report",

            "body": "گزارش روزانه آزمایشگاه امولسیون نورد به پیوست ارسال شده است.",

            "attach_html": True

        }

    }

    if not os.path.exists(EMAIL_CONFIG):

        with open(
            EMAIL_CONFIG,
            "w",
            encoding="utf-8"
        ) as f:

            json.dump(
                default,
                f,
                ensure_ascii=False,
                indent=4
            )

        print(
            "Created email_config.json; add recipients."
        )

        return default

    try:

        with open(
            EMAIL_CONFIG,
            "r",
            encoding="utf-8-sig"
        ) as f:

            return json.load(f)

    except Exception as e:

        print(
            "WARNING: email_config.json could not be read:",
            e
        )

        return default


def recipients(v):

    if isinstance(v,str):

        return [
            x.strip()
            for x in v.split(";")
            if x.strip()
        ]

    if isinstance(v,list):

        return [
            str(x).strip()
            for x in v
            if str(x).strip()
        ]

    return []


def send_email():

    cfg = load_email_config().get(
        "email",
        {}
    )

    if not cfg.get("enabled",True):

        print("Email disabled.")

        return

    to = recipients(
        cfg.get("to",[])
    )

    cc = recipients(
        cfg.get("cc",[])
    )

    if not to:

        print(
            "Email not sent: no recipient configured."
        )

        return

    if not cfg.get("attach_html",True):

        print(
            "Email not sent: attach_html is disabled."
        )

        return

    try:

        import win32com.client

        app = win32com.client.Dispatch(
            "Outlook.Application"
        )

        msg = app.CreateItem(0)

        msg.To = "; ".join(to)

        msg.CC = "; ".join(cc)

        msg.Subject = "{} - {}".format(
            cfg.get(
                "subject_prefix",
                "Chemical AI Agent Report"
            ),
            TODAY
        )

        body = html.escape(
            str(
                cfg.get(
                    "body",
                    "گزارش روزانه آزمایشگاه امولسیون نورد به پیوست ارسال شده است."
                )
            )
        ).replace("\n","<br>")

        msg.HTMLBody = (
            "<div dir='rtl' style='text-align:right;"
            "font-family:Tahoma;line-height:1.8'>"
            + body +
            "</div>"
        )

        msg.Attachments.Add(
            OUTPUT_HTML
        )

        msg.Send()

        print(
            "Email sent successfully."
        )

    except ImportError:

        print(
            "ERROR: pywin32 is not installed."
        )

    except Exception as e:

        print(
            "ERROR: Outlook email could not be sent:",
            e
        )


send_email()

print(
    "Completed. HTML:",
    OUTPUT_HTML
)

print(
    "Excel report generation is intentionally disabled."
)
