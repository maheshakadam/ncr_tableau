"""Build the NCR Ride Operations Tableau workbook (.twbx) from ncr_ride_bookings.csv.

The packaged workbook embeds a cleaned copy of the data under Data/ with a relative
path, so it opens on Windows and macOS without repointing the data source.

Usage:  python3 build_dashboard.py
"""
import csv
import os
import re
import uuid
import zipfile
from xml.sax.saxutils import escape

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "ncr_ride_bookings.csv")
DATA_DIR = "Data"
CSV_NAME = "ncr_rides_clean.csv"
TWB_NAME = "NCR Ride Operations Dashboard.twb"
TWBX_PATH = os.path.join(HERE, "NCR Ride Operations Dashboard.twbx")

DS = "federated.0ncr2024r1d3b00k1ngs0ds01"
DSQ = f"[{DS}]"
CONN = "textscan.0ncr2024r1d3sclean0csv0001"
OBJ = "ncr_rides_clean.csv_6B1D2E3F4A5B4C6D8E9F0A1B2C3D4E5F"
DASH = "NCR Ride Operations"
W, H = 1440, 900

# ---------------------------------------------------------------- palette
NAVY = "#0B1F3A"
BLUE = "#2563EB"
TEAL = "#0D9488"
AMBER = "#F59E0B"
RED = "#DC2626"
ORANGE = "#F97316"
SLATE = "#94A3B8"
INK = "#0F172A"
MUTED = "#64748B"
FAINT = "#94A3B8"
BORDER = "#E2E8F0"
PAGE = "#F1F5F9"


# ---------------------------------------------------------------- data prep
def prepare_data():
    df = pd.read_csv(SRC, na_values=["null"], keep_default_na=False)
    for c in ("Booking ID", "Customer ID"):
        df[c] = df[c].astype(str).str.strip('"')
    hour = pd.to_datetime(df["Time"], format="%H:%M:%S").dt.hour
    df["Hour"] = hour
    df["Time of Day"] = pd.cut(
        hour, bins=[-1, 5, 11, 16, 21, 23],
        labels=["Night", "Morning", "Afternoon", "Evening", "Night2"],
    ).astype(str).replace("Night2", "Night")
    d = pd.to_datetime(df["Date"])
    df["Quarter"] = "Q" + d.dt.quarter.astype(str) + " " + d.dt.year.astype(str)
    status = df["Booking Status"]
    df["Status Group"] = status.map({
        "Completed": "Completed",
        "Cancelled by Driver": "Cancelled",
        "Cancelled by Customer": "Cancelled",
        "No Driver Found": "Unfulfilled",
        "Incomplete": "Unfulfilled",
    })
    df["Revenue"] = df["Booking Value"].where(status == "Completed")
    df["Is Completed"] = (status == "Completed").astype(int)
    df["Is Cancelled"] = status.str.startswith("Cancelled").astype(int)
    df["Cancellation Reason"] = df["Driver Cancellation Reason"].fillna(
        df["Reason for cancelling by Customer"]).replace({
            "Driver is not moving towards pickup location": "Driver not moving to pickup",
            "More than permitted people in there": "Too many passengers",
            "Personal & Car related issues": "Personal / car issues",
            "The customer was coughing/sick": "Customer was unwell",
        })
    df["Cancelled By"] = status.map(
        {"Cancelled by Driver": "Driver", "Cancelled by Customer": "Customer"})
    for c in ("Cancelled Rides by Customer", "Cancelled Rides by Driver", "Incomplete Rides"):
        df[c] = df[c].astype("Int64")
    return df


# column name -> tableau datatype
COLTYPES = {
    "Date": "date", "Time": "string", "Booking ID": "string", "Booking Status": "string",
    "Customer ID": "string", "Vehicle Type": "string", "Pickup Location": "string",
    "Drop Location": "string", "Avg VTAT": "real", "Avg CTAT": "real",
    "Cancelled Rides by Customer": "integer", "Reason for cancelling by Customer": "string",
    "Cancelled Rides by Driver": "integer", "Driver Cancellation Reason": "string",
    "Incomplete Rides": "integer", "Incomplete Rides Reason": "string",
    "Booking Value": "real", "Ride Distance": "real", "Driver Ratings": "real",
    "Customer Rating": "real", "Payment Method": "string", "Hour": "integer",
    "Time of Day": "string", "Quarter": "string", "Status Group": "string",
    "Revenue": "real", "Is Completed": "integer", "Is Cancelled": "integer",
    "Cancellation Reason": "string", "Cancelled By": "string",
}
REMOTE = {"string": 129, "integer": 20, "real": 5, "date": 133}
AGG = {"string": "Count", "integer": "Sum", "real": "Sum", "date": "Year"}
DIM_INTS = {"Hour"}  # integer columns treated as discrete dimensions


def base_col_xml(name):
    t = COLTYPES[name]
    if t in ("string", "date") or name in DIM_INTS:
        role, typ = "dimension", ("nominal" if t == "string" else "ordinal")
    else:
        role, typ = "measure", "quantitative"
    return f"<column datatype='{t}' name='[{escape(name)}]' role='{role}' type='{typ}' />"


# ---------------------------------------------------------------- parameters
QUARTERS = ["All", "Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024"]
VEHICLES = ["All", "Auto", "Bike", "eBike", "Go Mini", "Go Sedan", "Premier Sedan", "Uber XL"]
DAYPARTS = ["All", "Morning", "Afternoon", "Evening", "Night"]
PARAMS = [
    ("Parameter 1", "Quarter", QUARTERS),
    ("Parameter 2", "Vehicle Type", VEHICLES),
    ("Parameter 3", "Time of Day", DAYPARTS),
]


def q(s):
    return escape(f'"{s}"', {"'": "&apos;", '"': "&quot;"})


def param_xml(members=True):
    out = []
    for pid, cap, vals in PARAMS:
        x = (f"<column caption='{cap}' datatype='string' name='[{pid}]' param-domain-type='list' "
             f"role='measure' type='nominal' value='{q('All')}'>"
             f"<calculation class='tableau' formula='{q('All')}' />")
        if members:
            x += "<members>" + "".join(f"<member value='{q(v)}' />" for v in vals) + "</members>"
        out.append(x + "</column>")
    return "\n".join(out)


# ---------------------------------------------------------------- calculations
# id -> (caption, datatype, role, type, formula, base deps, calc deps)
FILTER_FORMULA = (
    "([Parameters].[Parameter 1] = 'All' OR [Quarter] = [Parameters].[Parameter 1])\r\n"
    "AND ([Parameters].[Parameter 2] = 'All' OR [Vehicle Type] = [Parameters].[Parameter 2])\r\n"
    "AND ([Parameters].[Parameter 3] = 'All' OR [Time of Day] = [Parameters].[Parameter 3])"
)
CALCS = {
    "C_Bookings": ("Bookings", "integer", "measure", "quantitative", "COUNT([Booking ID])", ["Booking ID"], []),
    "C_CompRate": ("Completion Rate", "real", "measure", "quantitative",
                   "SUM([Is Completed]) / COUNT([Booking ID])", ["Is Completed", "Booking ID"], []),
    "C_CancRate": ("Cancellation Rate", "real", "measure", "quantitative",
                   "SUM([Is Cancelled]) / COUNT([Booking ID])", ["Is Cancelled", "Booking ID"], []),
    "C_RevM": ("Revenue (INR M)", "real", "measure", "quantitative", "SUM([Revenue]) / 1000000", ["Revenue"], []),
    "C_RevK": ("Revenue (INR K)", "real", "measure", "quantitative", "SUM([Revenue]) / 1000", ["Revenue"], []),
    "C_AvgFare": ("Avg Fare", "real", "measure", "quantitative",
                  "SUM([Revenue]) / SUM([Is Completed])", ["Revenue", "Is Completed"], []),
    "C_Rating": ("Avg Driver Rating", "real", "measure", "quantitative", "AVG([Driver Ratings])", ["Driver Ratings"], []),
    "C_CustRating": ("Avg Customer Rating", "real", "measure", "quantitative", "AVG([Customer Rating])", ["Customer Rating"], []),
    "C_ETA": ("Avg Pickup ETA (min)", "real", "measure", "quantitative", "AVG([Avg VTAT])", ["Avg VTAT"], []),
    "C_Dist": ("Avg Ride Distance (km)", "real", "measure", "quantitative", "AVG([Ride Distance])", ["Ride Distance"], []),
    "C_Total": ("Filtered Total Bookings", "integer", "measure", "quantitative",
                "{FIXED : COUNT(IF [Calculation_C_Filter] THEN [Booking ID] END)}",
                ["Booking ID"], ["C_Filter"]),
    "C_Share": ("Share of Bookings", "real", "measure", "quantitative",
                "COUNT([Booking ID]) / MIN([Calculation_C_Total])",
                ["Booking ID"], ["C_Total"]),
    "C_Filter": ("Dashboard Filter", "boolean", "dimension", "nominal", FILTER_FORMULA,
                 ["Quarter", "Vehicle Type", "Time of Day"], []),
    "C_FilterCanc": ("Cancellation Filter", "boolean", "dimension", "nominal",
                     "[Calculation_C_Filter] AND NOT ISNULL([Cancellation Reason])",
                     ["Cancellation Reason"], ["C_Filter"]),
    "C_FilterPay": ("Payment Filter", "boolean", "dimension", "nominal",
                    "[Calculation_C_Filter] AND NOT ISNULL([Payment Method])",
                    ["Payment Method"], ["C_Filter"]),
}


def cname(cid):
    return f"Calculation_{cid}"


def calc_col_xml(cid):
    cap, dt, role, typ, formula, _, _ = CALCS[cid]
    f = escape(formula, {"'": "&apos;", '"': "&quot;", "\r": "&#13;", "\n": "&#10;"})
    return (f"<column caption='{escape(cap)}' datatype='{dt}' name='[{cname(cid)}]' role='{role}' type='{typ}'>"
            f"<calculation class='tableau' formula='{f}' /></column>")


def resolve(calcs, bases):
    calcs, bases = list(calcs), set(bases)
    seen, stack = [], list(calcs)
    while stack:
        c = stack.pop()
        if c in seen:
            continue
        seen.append(c)
        bases.update(CALCS[c][5])
        stack.extend(CALCS[c][6])
    return seen, sorted(bases)


# ---------------------------------------------------------------- field refs
def usr(cid):
    return f"usr:{cname(cid)}:qk"


def none_nk(col):
    return f"none:{col}:nk"


def ref(inst):
    return f"{DSQ}.[{inst}]"


def instance_xml(inst):
    deriv, col, suffix = inst.split(":")
    dmap = {"usr": "User", "none": "None", "tmn": "Month-Trunc", "sum": "Sum", "cnt": "Count"}
    typ = {"nk": "nominal", "ok": "ordinal", "qk": "quantitative"}[suffix]
    return (f"<column-instance column='[{escape(col)}]' derivation='{dmap[deriv]}' "
            f"name='[{escape(inst)}]' pivot='key' type='{typ}' />")


def cdata(s):
    return f"<![CDATA[{s}]]>"


def run(text, color=INK, size=9, font="Tableau Book", bold=False, raw=False):
    b = " bold='true'" if bold else ""
    body = text if raw else escape(text)
    return f"<run{b} fontcolor='{color}' fontname='{font}' fontsize='{size}'>{body}</run>"


NL = "<run>Æ&#10;</run>"


def field_run(inst, prefix="", suffix="", **kw):
    return run(cdata(f"{prefix}<{ref(inst)}>{suffix}"), raw=True, **kw)


# ---------------------------------------------------------------- worksheet builder
def worksheet(name, *, title=None, calcs=(), bases=(), instances=(), filter_calc="C_Filter",
              extra_filters="", sort=None, mark="Bar", encodings="", tooltip=None, label=None,
              mark_style="", styles="", rows="", cols=""):
    calc_ids, base_cols = resolve(list(calcs) + [filter_calc], bases)
    filt_inst = f"none:{cname(filter_calc)}:nk"
    insts = list(dict.fromkeys(list(instances) + [filt_inst]))
    deps = "\n".join([base_col_xml(b) for b in base_cols] + [calc_col_xml(c) for c in calc_ids]
                     + [instance_xml(i) for i in insts])
    slices = [ref(filt_inst)]
    filt = (f"<filter class='categorical' column='{ref(filt_inst)}'>"
            f"<groupfilter function='member' level='[{filt_inst}]' member='true' "
            f"user:ui-domain='database' user:ui-enumeration='inclusive' user:ui-marker='enumerate' /></filter>")
    if extra_filters:
        filt += extra_filters[0]
        slices = [extra_filters[1]] + slices
    sort_xml = ""
    if sort:
        sort_xml = f"<computed-sort column='{ref(sort[0])}' direction='DESC' using='{ref(sort[1])}' />"
    title_xml = ""
    if title:
        title_xml = f"<layout-options><title><formatted-text>{title}</formatted-text></title></layout-options>"
    tt = f"<customized-tooltip><formatted-text>{tooltip}</formatted-text></customized-tooltip>" if tooltip else ""
    lb = f"<customized-label><formatted-text>{label}</formatted-text></customized-label>" if label else ""
    enc = f"<encodings>{encodings}</encodings>" if encodings else ""
    base_style = (
        "<style-rule element='worksheet'>"
        "<format attr='display-field-labels' scope='rows' value='false' />"
        "<format attr='display-field-labels' scope='cols' value='false' /></style-rule>"
        "<style-rule element='gridline'><format attr='line-visibility' value='off' />"
        "<format attr='stroke-size' value='0' /></style-rule>"
        "<style-rule element='zeroline'><format attr='line-visibility' value='off' />"
        "<format attr='stroke-size' value='0' /></style-rule>"
        "<style-rule element='table-div'><format attr='line-visibility' scope='rows' value='off' />"
        "<format attr='line-visibility' scope='cols' value='off' /></style-rule>"
        "<style-rule element='header'><format attr='font-family' value='Tableau Book' />"
        f"<format attr='color' value='{MUTED}' /><format attr='font-size' value='9' /></style-rule>"
        "<style-rule element='axis'><format attr='font-family' value='Tableau Book' />"
        f"<format attr='color' value='{MUTED}' /><format attr='font-size' value='8' /></style-rule>"
    )
    return f"""
    <worksheet name='{escape(name)}'>
      {title_xml}
      <table>
        <view>
          <datasources>
            <datasource caption='NCR Ride Bookings' name='{DS}' />
            <datasource name='Parameters' />
          </datasources>
          <datasource-dependencies datasource='Parameters'>
            {param_xml(members=False)}
          </datasource-dependencies>
          <datasource-dependencies datasource='{DS}'>
            {deps}
          </datasource-dependencies>
          {filt}
          {sort_xml}
          <slices>{''.join(f'<column>{s}</column>' for s in slices)}</slices>
          <aggregation value='true' />
        </view>
        <style>
          {merge_rules(styles + base_style)}
        </style>
        <panes>
          <pane selection-relaxation-option='selection-relaxation-allow'>
            <view><breakdown value='auto' /></view>
            <mark class='{mark}' />
            {enc}
            {tt}
            {lb}
            <style><style-rule element='mark'>{mark_style}</style-rule></style>
          </pane>
        </panes>
        <rows>{rows}</rows>
        <cols>{cols}</cols>
      </table>
      <simple-id uuid='{{{str(uuid.uuid5(uuid.NAMESPACE_URL, name)).upper()}}}' />
    </worksheet>"""


def merge_rules(xml):
    """Combine repeated <style-rule element='X'> blocks into one per element (first-seen order)."""
    order, body = [], {}
    for el, inner in re.findall(r"<style-rule element='([^']+)'>(.*?)</style-rule>", xml, re.S):
        if el not in body:
            order.append(el)
            body[el] = ""
        body[el] += inner.strip()
    return "".join(f"<style-rule element='{el}'>{body[el]}</style-rule>" for el in order)


def text_format(inst, fmt):
    return f"<format attr='text-format' field='{ref(inst)}' value='{escape(fmt, {chr(39): '&apos;', chr(34): '&quot;'})}' />"


def cell_formats(*pairs):
    return "<style-rule element='cell'>" + "".join(text_format(i, f) for i, f in pairs) + "</style-rule>"


def hide_axis(inst, scope):
    return (f"<style-rule element='axis'><format attr='display' class='0' field='{ref(inst)}' "
            f"scope='{scope}' value='false' /></style-rule>")


def label_style(color=INK):
    return ("<format attr='mark-labels-show' value='true' />"
            "<format attr='mark-labels-cull' value='true' />")


def card_title(main, sub=None, legend=None):
    s = run(main, INK, 11, "Tableau Semibold")
    if sub:
        s += NL + run(sub, MUTED, 9)
    if legend:
        s += NL
        for i, (lbl, col) in enumerate(legend):
            s += run("●", col, 10) + run(f" {lbl}" + ("    " if i < len(legend) - 1 else ""), MUTED, 9)
    return s


def tip(header_inst, lines):
    s = field_run(header_inst, bold=True, color=INK, size=10) if header_inst else ""
    for lbl, inst, pre, suf in lines:
        s += (NL if s else "") + run(f"{lbl}: ", MUTED, 9) + field_run(inst, pre, suf, bold=True, color=INK, size=9)
    return s


# ---------------------------------------------------------------- sheets
def build_sheets():
    sheets = []
    B, CR, XR = usr("C_Bookings"), usr("C_CompRate"), usr("C_CancRate")
    RM, RK, FARE = usr("C_RevM"), usr("C_RevK"), usr("C_AvgFare")
    RAT, ETA, SHARE, DIST = usr("C_Rating"), usr("C_ETA"), usr("C_Share"), usr("C_Dist")
    fmts = [(B, "#,##0"), (CR, "0.0%"), (XR, "0.0%"), (RM, "#,##0.00"), (RK, "#,##0"),
            (FARE, "#,##0"), (RAT, "0.00"), (ETA, "0.0"), (SHARE, "0.0%"), (DIST, "0.0")]
    allf = cell_formats(*fmts)

    # KPI cards
    kpis = [
        ("KPI Bookings", "C_Bookings", "TOTAL BOOKINGS", "", "", "ride requests"),
        ("KPI Completion", "C_CompRate", "COMPLETION RATE", "", "", "rides completed"),
        ("KPI Cancellation", "C_CancRate", "CANCELLATION RATE", "", "", "by driver or customer"),
        ("KPI Revenue", "C_RevM", "REVENUE", "₹", "M", "from completed rides"),
        ("KPI Avg Fare", "C_AvgFare", "AVG FARE", "₹", "", "per completed ride"),
        ("KPI Pickup ETA", "C_ETA", "AVG PICKUP ETA", "", " min", "vehicle arrival time"),
        ("KPI Driver Rating", "C_Rating", "DRIVER RATING", "", " ★", "average out of 5"),
    ]
    for name, cid, cap, pre, suf, sub in kpis:
        inst = usr(cid)
        label = (run(cap, MUTED, 8, "Tableau Semibold") + NL
                 + field_run(inst, pre, suf, color=INK, size=20, font="Tableau Bold") + NL
                 + run(sub, FAINT, 8))
        sheets.append(worksheet(
            name, calcs=[cid], instances=[inst], mark="Text",
            encodings=f"<text column='{ref(inst)}' />",
            tooltip=run(f"{cap.title()}: ", MUTED, 9) + field_run(inst, pre, suf, bold=True, size=9),
            label=label, mark_style=label_style(), styles=allf))

    # Monthly trend by status group (stacked area)
    month, sg = "tmn:Date:qk", none_nk("Status Group")
    sheets.append(worksheet(
        "Monthly Booking Trend",
        title=card_title("Monthly Booking Volume", legend=[("Completed", BLUE), ("Cancelled", RED), ("Unfulfilled", SLATE)]),
        calcs=["C_Bookings"], bases=["Date", "Status Group"], instances=[month, sg, B],
        mark="Area", encodings=f"<color column='{ref(sg)}' />",
        tooltip=(run(cdata(f"<{ref(month)}>"), INK, 10, bold=True, raw=True) + NL
                 + run("Status: ", MUTED, 9) + field_run(sg, bold=True, size=9) + NL
                 + run("Bookings: ", MUTED, 9) + field_run(B, bold=True, size=9)),
        mark_style="<format attr='mark-transparency' value='230' />",
        styles=allf + f"""
          <style-rule element='mark'>
            <encoding attr='color' field='{ref(sg)}' type='palette'>
              <map to='{BLUE}'><bucket>&quot;Completed&quot;</bucket></map>
              <map to='{RED}'><bucket>&quot;Cancelled&quot;</bucket></map>
              <map to='{SLATE}'><bucket>&quot;Unfulfilled&quot;</bucket></map>
            </encoding>
          </style-rule>
          <style-rule element='axis'>
            <format attr='title' class='0' field='{ref(month)}' scope='cols' value='' />
            <format attr='subtitle' class='0' field='{ref(month)}' scope='cols' value='' />
            <format attr='title' class='0' field='{ref(B)}' scope='rows' value='' />
            <format attr='subtitle' class='0' field='{ref(B)}' scope='rows' value='' />
          </style-rule>
          <style-rule element='gridline'>
            <format attr='line-visibility' scope='rows' value='on' />
            <format attr='stroke-color' scope='rows' value='#EEF2F7' />
            <format attr='stroke-size' scope='rows' value='1' />
          </style-rule>""",
        rows=ref(B), cols=ref(month)))

    # Booking status breakdown
    bs = none_nk("Booking Status")
    status_colors = [("Completed", "#16A34A"), ("Cancelled by Driver", RED), ("No Driver Found", SLATE),
                     ("Cancelled by Customer", ORANGE), ("Incomplete", AMBER)]
    sheets.append(worksheet(
        "Booking Status Mix",
        title=card_title("Booking Outcomes", "Bookings and share of total by status"),
        calcs=["C_Bookings", "C_Share"], bases=["Booking Status"], instances=[bs, B, SHARE],
        sort=(bs, B), mark="Bar",
        encodings=f"<color column='{ref(bs)}' /><text column='{ref(B)}' /><text column='{ref(SHARE)}' />",
        tooltip=tip(bs, [("Bookings", B, "", ""), ("Share", SHARE, "", "")]),
        label=field_run(B, color=INK, size=9, font="Tableau Semibold") + run("  ·  ", FAINT, 9)
        + field_run(SHARE, color=MUTED, size=9),
        mark_style=label_style(),
        styles=allf + hide_axis(B, "cols") + "<style-rule element='mark'>"
        + f"<encoding attr='color' field='{ref(bs)}' type='palette'>"
        + "".join(f"<map to='{c}'><bucket>&quot;{s}&quot;</bucket></map>" for s, c in status_colors)
        + "</encoding></style-rule>",
        rows=ref(bs), cols=ref(B)))

    # Top 10 pickup locations by revenue
    pl = none_nk("Pickup Location")
    topn = (f"<filter class='categorical' column='{ref(pl)}'>"
            "<groupfilter count='10' end='top' function='end' units='records' user:ui-marker='end' user:ui-top-by-field='true'>"
            "<groupfilter direction='DESC' expression='SUM(IF [Calculation_C_Filter] THEN [Revenue] END)' "
            "function='order' user:ui-marker='order'>"
            f"<groupfilter function='level-members' level='[{pl}]' user:ui-enumeration='all' user:ui-marker='enumerate' />"
            "</groupfilter></groupfilter></filter>")
    sheets.append(worksheet(
        "Top Pickup Locations",
        title=card_title("Top 10 Pickup Hotspots", "Revenue from completed rides (₹ thousands)"),
        calcs=["C_RevK", "C_Bookings", "C_CompRate"], bases=["Pickup Location", "Revenue"],
        instances=[pl, RK, B, CR], extra_filters=(topn, ref(pl)), sort=(pl, RK), mark="Bar",
        encodings=f"<text column='{ref(RK)}' />",
        tooltip=tip(pl, [("Revenue", RK, "₹", "K"), ("Bookings", B, "", ""), ("Completion rate", CR, "", "")]),
        label=field_run(RK, "₹", "K", color=INK, size=9, font="Tableau Semibold"),
        mark_style=label_style() + f"<format attr='mark-color' value='{TEAL}' />",
        styles=allf + hide_axis(RK, "cols"), rows=ref(pl), cols=ref(RK)))

    # Revenue by vehicle type
    vt = none_nk("Vehicle Type")
    sheets.append(worksheet(
        "Revenue by Vehicle",
        title=card_title("Revenue by Vehicle Type", "Completed-ride revenue (₹ millions)"),
        calcs=["C_RevM", "C_Bookings", "C_CompRate", "C_AvgFare"], bases=["Vehicle Type"],
        instances=[vt, RM, B, CR, FARE], sort=(vt, RM), mark="Bar",
        encodings=f"<text column='{ref(RM)}' />",
        tooltip=tip(vt, [("Revenue", RM, "₹", "M"), ("Bookings", B, "", ""),
                         ("Completion rate", CR, "", ""), ("Avg fare", FARE, "₹", "")]),
        label=field_run(RM, "₹", "M", color=INK, size=9, font="Tableau Semibold"),
        mark_style=label_style() + f"<format attr='mark-color' value='{BLUE}' />",
        styles=allf + hide_axis(RM, "cols"), rows=ref(vt), cols=ref(RM)))

    # Hourly demand profile
    hr = "none:Hour:ok"
    seq = ["#DBEAFE", "#BFDBFE", "#93C5FD", "#60A5FA", "#3B82F6", "#2563EB", "#1D4ED8", "#1E3A8A"]
    sheets.append(worksheet(
        "Hourly Demand",
        title=card_title("Demand by Hour of Day", "Bookings per hour, 00–23 (peaks at 10:00 and 18:00)"),
        calcs=["C_Bookings", "C_CompRate"], bases=["Hour"], instances=[hr, B, CR], mark="Bar",
        encodings=f"<color column='{ref(B)}' />",
        tooltip=(run("Hour ", INK, 10, bold=True) + field_run(hr, bold=True, size=10) + NL
                 + run("Bookings: ", MUTED, 9) + field_run(B, bold=True, size=9) + NL
                 + run("Completion rate: ", MUTED, 9) + field_run(CR, bold=True, size=9)),
        styles=allf + hide_axis(B, "rows")
        + f"<style-rule element='mark'><encoding attr='color' field='{ref(B)}' type='custom-interpolated'>"
        + "<color-palette custom='true' name='' type='ordered-sequential'>"
        + "".join(f"<color>{c}</color>" for c in seq) + "</color-palette></encoding></style-rule>",
        rows=ref(B), cols=ref(hr)))

    # Cancellation reasons
    rsn, cb = none_nk("Cancellation Reason"), none_nk("Cancelled By")
    sheets.append(worksheet(
        "Cancellation Reasons",
        title=card_title("Why Rides Get Cancelled", legend=[("Driver", RED), ("Customer", ORANGE)]),
        calcs=["C_Bookings"], bases=["Cancellation Reason", "Cancelled By"],
        instances=[rsn, cb, B], filter_calc="C_FilterCanc", sort=(rsn, B), mark="Bar",
        encodings=f"<color column='{ref(cb)}' /><text column='{ref(B)}' />",
        tooltip=tip(rsn, [("Cancelled by", cb, "", ""), ("Cancellations", B, "", "")]),
        label=field_run(B, color=INK, size=9, font="Tableau Semibold"),
        mark_style=label_style(),
        styles=allf + hide_axis(B, "cols")
        + f"<style-rule element='mark'><encoding attr='color' field='{ref(cb)}' type='palette'>"
        + f"<map to='{RED}'><bucket>&quot;Driver&quot;</bucket></map>"
        + f"<map to='{ORANGE}'><bucket>&quot;Customer&quot;</bucket></map></encoding></style-rule>",
        rows=ref(rsn), cols=ref(B)))

    # Payment mix
    pm = none_nk("Payment Method")
    sheets.append(worksheet(
        "Payment Mix",
        title=card_title("Payment Methods", "Revenue (₹ millions)"),
        calcs=["C_RevM", "C_Bookings"], bases=["Payment Method"], instances=[pm, RM, B],
        filter_calc="C_FilterPay", sort=(pm, RM), mark="Bar",
        encodings=f"<text column='{ref(RM)}' />",
        tooltip=tip(pm, [("Revenue", RM, "₹", "M"), ("Rides", B, "", "")]),
        label=field_run(RM, "₹", "M", color=INK, size=9, font="Tableau Semibold"),
        mark_style=label_style() + f"<format attr='mark-color' value='{NAVY}' />",
        styles=allf + hide_axis(RM, "cols"), rows=ref(pm), cols=ref(RM)))
    return sheets


# ---------------------------------------------------------------- dashboard
_zid = [1]


def zid():
    _zid[0] += 1
    return _zid[0]


def zstyle(bg=None, border=None, padding=0):
    s = "<zone-style>"
    if border:
        s += f"<format attr='border-color' value='{border}' /><format attr='border-style' value='solid' /><format attr='border-width' value='1' />"
    else:
        s += "<format attr='border-color' value='#000000' /><format attr='border-style' value='none' /><format attr='border-width' value='0' />"
    s += f"<format attr='margin' value='0' /><format attr='padding' value='{padding}' />"
    if bg:
        s += f"<format attr='background-color' value='{bg}' />"
    return s + "</zone-style>"


def box(x, y, w, h):
    return (f"h='{round(h * 100000 / H)}' w='{round(w * 100000 / W)}' "
            f"x='{round(x * 100000 / W)}' y='{round(y * 100000 / H)}'")


def build_dashboard():
    z = []
    # header band + accent rule
    z.append(f"<zone {box(0, 0, W, 72)} id='{zid()}' type-v2='empty'>{zstyle(NAVY)}</zone>")
    z.append(f"<zone {box(0, 72, W, 3)} id='{zid()}' type-v2='empty'>{zstyle(BLUE)}</zone>")
    title = (run("NCR Ride Operations", "#FFFFFF", 20, "Tableau Bold", bold=True) + NL
             + run("Bookings, revenue and service quality across Delhi NCR  ·  Jan – Dec 2024  ·  150K bookings",
                   "#A9BCD6", 10))
    z.append(f"<zone forceUpdate='true' {box(24, 8, 760, 60)} id='{zid()}' type-v2='text'>"
             f"<formatted-text>{title}</formatted-text>{zstyle(NAVY, padding=4)}</zone>")
    pw, gap = 176, 12
    px = W - 24 - 3 * pw - 2 * gap
    for i, (pid, cap, _) in enumerate(PARAMS):
        z.append(f"<zone custom-title='true' {box(px + i * (pw + gap), 12, pw, 52)} id='{zid()}' mode='compact' "
                 f"param='[Parameters].[{pid}]' type-v2='paramctrl'>"
                 f"<formatted-text>{run(cap.upper(), '#A9BCD6', 8, 'Tableau Semibold')}</formatted-text>"
                 f"{zstyle(NAVY, padding=2)}</zone>")

    # KPI row
    kpis = [("KPI Bookings", BLUE), ("KPI Completion", "#16A34A"), ("KPI Cancellation", RED),
            ("KPI Revenue", TEAL), ("KPI Avg Fare", "#7C3AED"), ("KPI Pickup ETA", AMBER),
            ("KPI Driver Rating", "#0EA5E9")]
    m, g = 16, 12
    kw = (W - 2 * m - g * (len(kpis) - 1)) / len(kpis)
    ky, kh = 91, 96
    for i, (name, accent) in enumerate(kpis):
        x = m + i * (kw + g)
        z.append(f"<zone {box(x, ky, kw, kh)} id='{zid()}' name='{name}' show-title='false'>"
                 f"{zstyle('#FFFFFF', BORDER, 6)}</zone>")
        z.append(f"<zone {box(x, ky, 4, kh)} id='{zid()}' type-v2='empty'>{zstyle(accent)}</zone>")

    def row(y, h, items):
        x = m
        for name, w in items:
            z.append(f"<zone {box(x, y, w, h)} id='{zid()}' name='{name}'>{zstyle('#FFFFFF', BORDER, 12)}</zone>")
            x += w + g

    row(199, 330, [("Monthly Booking Trend", 620), ("Booking Status Mix", 382), ("Top Pickup Locations", 382)])
    row(541, 331, [("Revenue by Vehicle", 340), ("Hourly Demand", 400), ("Cancellation Reasons", 380),
                   ("Payment Mix", 252)])
    foot = run("Source: ncr_ride_bookings.csv  ·  Revenue counts completed rides only  ·  "
               "Header filters apply to every view  ·  Hover any mark for details", FAINT, 8)
    z.append(f"<zone forceUpdate='true' {box(m, 878, W - 2 * m, 18)} id='{zid()}' type-v2='text'>"
             f"<formatted-text>{foot}</formatted-text>{zstyle()}</zone>")

    names = [n for n, _ in kpis] + ["Monthly Booking Trend", "Booking Status Mix", "Top Pickup Locations",
                                    "Revenue by Vehicle", "Hourly Demand", "Cancellation Reasons", "Payment Mix"]
    dash = f"""
  <dashboards>
    <dashboard enable-sort-zone-taborder='true' name='{DASH}'>
      <style />
      <size maxheight='{H}' maxwidth='{W}' minheight='{H}' minwidth='{W}' />
      <datasources><datasource name='Parameters' /></datasources>
      <datasource-dependencies datasource='Parameters'>
        {param_xml(members=True)}
      </datasource-dependencies>
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>{zstyle(PAGE)}</zone>
        {''.join(z)}
      </zones>
      <simple-id uuid='{{{str(uuid.uuid5(uuid.NAMESPACE_URL, DASH)).upper()}}}' />
    </dashboard>
  </dashboards>"""
    return dash, names


def windows(names):
    vps = "".join(f"<viewpoint name='{escape(n)}'><zoom type='entire-view' /></viewpoint>" for n in sorted(names))
    out = [f"<window class='dashboard' maximized='true' name='{DASH}'><viewpoints>{vps}</viewpoints>"
           f"<active id='-1' /><simple-id uuid='{{{str(uuid.uuid5(uuid.NAMESPACE_DNS, DASH)).upper()}}}' /></window>"]
    for n in sorted(names):
        out.append(
            f"<window class='worksheet' hidden='true' name='{escape(n)}'><cards>"
            "<edge name='left'><strip size='160'><card type='pages' /><card type='filters' /><card type='marks' /></strip></edge>"
            "<edge name='top'><strip size='2147483647'><card type='columns' /></strip>"
            "<strip size='2147483647'><card type='rows' /></strip><strip size='31'><card type='title' /></strip></edge>"
            f"</cards><simple-id uuid='{{{str(uuid.uuid5(uuid.NAMESPACE_DNS, n)).upper()}}}' /></window>")
    return "<windows source-height='30'>" + "".join(out) + "</windows>"


# ---------------------------------------------------------------- datasource
def datasource(cols):
    rel_cols = "".join(f"<column datatype='{COLTYPES[c]}' name='{escape(c)}' ordinal='{i}' />" for i, c in enumerate(cols))
    rel = (f"<relation connection='{CONN}' name='{CSV_NAME}' table='[ncr_rides_clean#csv]' type='table'>"
           f"<columns character-set='UTF-8' header='yes' locale='en_US' separator=','>{rel_cols}</columns></relation>")
    recs = []
    for i, c in enumerate(cols):
        t = COLTYPES[c]
        extra = ("<scale>1</scale><width>1073741823</width>" if t == "string" else "")
        coll = "<collation flag='0' name='LEN_RUS' />" if t == "string" else ""
        if t == "real":
            extra = "<precision>15</precision>"
        recs.append(
            f"<metadata-record class='column'><remote-name>{escape(c)}</remote-name><remote-type>{REMOTE[t]}</remote-type>"
            f"<local-name>[{escape(c)}]</local-name><parent-name>[{CSV_NAME}]</parent-name>"
            f"<remote-alias>{escape(c)}</remote-alias><ordinal>{i}</ordinal><local-type>{t}</local-type>"
            f"<aggregation>{AGG[t]}</aggregation>{extra}<contains-null>true</contains-null>{coll}"
            f"<object-id>[{OBJ}]</object-id></metadata-record>")
    calc_cols = "".join(calc_col_xml(c) for c in CALCS)
    overrides = "".join(base_col_xml(c) for c in DIM_INTS)
    return f"""
    <datasource hasconnection='false' inline='true' name='Parameters' version='18.1'>
      <aliases enabled='yes' />
      {param_xml(members=True)}
    </datasource>
    <datasource caption='NCR Ride Bookings' inline='true' name='{DS}' version='18.1'>
      <connection class='federated'>
        <named-connections>
          <named-connection caption='ncr_rides_clean' name='{CONN}'>
            <connection class='textscan' directory='{DATA_DIR}' filename='{CSV_NAME}' password='' server='' />
          </named-connection>
        </named-connections>
        {rel}
        <metadata-records>{''.join(recs)}</metadata-records>
      </connection>
      <aliases enabled='yes' />
      {calc_cols}
      {overrides}
      <column caption='{CSV_NAME}' datatype='table' name='[__tableau_internal_object_id__].[{OBJ}]' role='measure' type='quantitative' />
      <layout dim-ordering='alphabetic' measure-ordering='alphabetic' show-structure='true' />
      <semantic-values><semantic-value key='[Country].[Name]' value='&quot;India&quot;' /></semantic-values>
      <datasource-dependencies datasource='Parameters'>
        {param_xml(members=False)}
      </datasource-dependencies>
      <object-graph><objects><object caption='{CSV_NAME}' id='{OBJ}'><properties context=''>{rel}</properties></object></objects></object-graph>
    </datasource>"""


def main():
    df = prepare_data()
    cols = list(COLTYPES)
    df = df[cols]
    csv_bytes = df.to_csv(index=False, quoting=csv.QUOTE_MINIMAL, lineterminator="\n").encode("utf-8")

    dash, names = build_dashboard()
    twb = f"""<?xml version='1.0' encoding='utf-8' ?>
<workbook original-version='18.1' source-build='2026.3.3 (20263.26.1214.1327)' source-platform='win' version='18.1' xmlns:user='http://www.tableausoftware.com/xml/user'>
  <document-format-change-manifest>
    <AccessibleZoneTabOrder />
    <AnimationOnByDefault />
    <MarkAnimation />
    <ObjectModelEncapsulateLegacy />
    <ObjectModelTableType />
    <SchemaViewerObjectModel />
    <SetMembershipControl />
    <SheetIdentifierTracking />
    <SortTagCleanup />
    <WindowsPersistSimpleIdentifiers />
    <WorksheetBackgroundTransparency />
  </document-format-change-manifest>
  <preferences>
    <preference name='ui.encoding.shelf.height' value='24' />
    <preference name='ui.shelf.height' value='26' />
  </preferences>
  <datasources>{datasource(cols)}
  </datasources>
  <worksheets>{''.join(build_sheets())}
  </worksheets>{dash}
  {windows(names)}
</workbook>
"""
    # sanity check: well-formed XML
    import xml.dom.minidom
    xml.dom.minidom.parseString(twb.encode("utf-8"))
    pretty = twb.encode("utf-8")

    if os.path.exists(TWBX_PATH):
        os.remove(TWBX_PATH)
    with zipfile.ZipFile(TWBX_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(TWB_NAME, pretty)
        zf.writestr(f"{DATA_DIR}/{CSV_NAME}", csv_bytes)
    print(f"Wrote {TWBX_PATH} ({os.path.getsize(TWBX_PATH) / 1e6:.1f} MB), {len(df):,} rows")


if __name__ == "__main__":
    main()
