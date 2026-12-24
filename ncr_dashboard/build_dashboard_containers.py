"""Build "NCR Ride Performance Dashboard.twbx": the same sheets, data and formulas as
build_dashboard.py, laid out with nested horizontal / vertical layout containers
(tiled) instead of hand-placed zones, so developers can drag in new charts and
Tableau re-flows the layout.

Container tree (open the Layout pane > Item hierarchy in Tableau to see it):

  Page (vertical)
  ├── Header (horizontal, navy)      title | Quarter | Vehicle Type | Time of Day
  ├── Accent rule (blank, 3 px)
  └── Body (vertical)
      ├── KPI Row (horizontal, distribute evenly)   7 cards = [accent bar | KPI sheet]
      ├── Chart Row 1 (horizontal)   Monthly Trend | Booking Status | Top Pickups
      ├── Chart Row 2 (horizontal, distribute evenly)   Vehicle | Hourly | Cancellations | Payment
      └── Footer text

Usage:  python3 build_dashboard_containers.py
"""
import os

import build_dashboard as bd
from build_dashboard import NAVY, BLUE, TEAL, AMBER, RED, BORDER, PAGE, FAINT, PARAMS, run, NL

bd.DASH = "NCR Ride Performance"
bd.TWB_NAME = "NCR Ride Performance Dashboard.twb"
bd.TWBX_PATH = os.path.join(bd.HERE, "NCR Ride Performance Dashboard.twbx")
W, H = bd.W, bd.H


# ---------------------------------------------------------------- layout tree
class Node:
    """A dashboard zone. kind: 'vert' / 'horz' containers, or a leaf."""

    def __init__(self, kind, children=(), fixed=None, attrs="", inner="", bg=None, border=None,
                 padding=0, margin=0, even=False):
        self.kind, self.children, self.fixed = kind, list(children), fixed
        self.attrs, self.inner, self.bg, self.border = attrs, inner, bg, border
        self.padding, self.margin, self.even = padding, margin, even


def vert(*children, **kw):
    return Node("vert", children, **kw)


def horz(*children, **kw):
    return Node("horz", children, **kw)


def sheet(name, title=True, **kw):
    st = "" if title else " show-title='false'"
    return Node("leaf", attrs=f"name='{name}'{st}", **kw)


def blank(**kw):
    return Node("leaf", attrs="type-v2='empty'", **kw)


def text(formatted, **kw):
    return Node("leaf", attrs="forceUpdate='true' type-v2='text'",
                inner=f"<formatted-text>{formatted}</formatted-text>", **kw)


def param(pid, caption, **kw):
    return Node("leaf", attrs=f"custom-title='true' mode='compact' param='[Parameters].[{pid}]' type-v2='paramctrl'",
                inner=f"<formatted-text>{run(caption.upper(), '#A9BCD6', 8, 'Tableau Semibold')}</formatted-text>",
                **kw)


def style(n):
    s = "<zone-style>"
    if n.border:
        s += (f"<format attr='border-color' value='{n.border}' /><format attr='border-style' value='solid' />"
              "<format attr='border-width' value='1' />")
    else:
        s += ("<format attr='border-color' value='#000000' /><format attr='border-style' value='none' />"
              "<format attr='border-width' value='0' />")
    s += f"<format attr='margin' value='{n.margin}' /><format attr='padding' value='{n.padding}' />"
    if n.bg:
        s += f"<format attr='background-color' value='{n.bg}' />"
    return s + "</zone-style>"


def render(n, x, y, w, h, ids):
    """Emit zone XML with pixel rect (x, y, w, h) converted to Tableau's 0-100000 units."""
    ids[0] += 1
    zid = ids[0]
    rect = (f"h='{round(h * 100000 / H)}' w='{round(w * 100000 / W)}' "
            f"x='{round(x * 100000 / W)}' y='{round(y * 100000 / H)}'")
    fixed = f" fixed-size='{n.fixed}' is-fixed='true'" if n.fixed else ""
    if n.kind == "leaf":
        return f"<zone {rect} id='{zid}'{fixed} {n.attrs}>{n.inner}{style(n)}</zone>"

    horizontal = n.kind == "horz"
    ix, iy, iw, ih = x + n.padding, y + n.padding, w - 2 * n.padding, h - 2 * n.padding
    span = iw if horizontal else ih
    flex = [c for c in n.children if not c.fixed]
    left = span - sum(c.fixed for c in n.children if c.fixed)
    each = left / max(len(flex), 1)
    kids, pos = [], (ix if horizontal else iy)
    for c in n.children:
        size = c.fixed or each
        if horizontal:
            kids.append(render(c, pos, iy, size, ih, ids))
        else:
            kids.append(render(c, ix, pos, iw, size, ids))
        pos += size
    even = " layout-strategy-id='distribute-evenly'" if n.even else ""
    return (f"<zone {rect} id='{zid}'{fixed}{even} param='{n.kind}' type-v2='layout-flow'>"
            f"{''.join(kids)}{style(n)}</zone>")


# ---------------------------------------------------------------- dashboard
CARD = dict(bg="#FFFFFF", border=BORDER)


def build_dashboard():
    title = (run("NCR Ride Performance", "#FFFFFF", 20, "Tableau Bold", bold=True) + NL
             + run("Bookings, revenue and service quality across Delhi NCR  ·  Jan – Dec 2024  ·  150K bookings",
                   "#A9BCD6", 10))
    header = horz(
        text(title, bg=NAVY, padding=4),
        *[param(pid, cap, fixed=176, bg=NAVY, padding=2, margin=4) for pid, cap, _ in PARAMS],
        fixed=72, bg=NAVY, padding=8)

    kpis = [("KPI Bookings", BLUE), ("KPI Completion", "#16A34A"), ("KPI Cancellation", RED),
            ("KPI Revenue", TEAL), ("KPI Avg Fare", "#7C3AED"), ("KPI Pickup ETA", AMBER),
            ("KPI Driver Rating", "#0EA5E9")]
    kpi_row = horz(
        *[horz(blank(fixed=4, bg=accent), sheet(name, title=False, padding=6), margin=6, **CARD)
          for name, accent in kpis],
        fixed=108, even=True)

    chart = dict(padding=12, margin=6, **CARD)
    row1 = horz(sheet("Monthly Booking Trend", fixed=620, **chart),
                sheet("Booking Status Mix", **chart),
                sheet("Top Pickup Locations", **chart),
                fixed=340)
    row2 = horz(sheet("Revenue by Vehicle", **chart), sheet("Hourly Demand", **chart),
                sheet("Cancellation Reasons", **chart), sheet("Payment Mix", **chart),
                even=True)
    footer = text(run("Source: ncr_ride_bookings.csv  ·  Revenue counts completed rides only  ·  "
                      "Header filters apply to every view  ·  Hover any mark for details", FAINT, 8),
                  fixed=22, padding=4, margin=6)

    page = vert(header, blank(fixed=3, bg=BLUE),
                vert(kpi_row, row1, row2, footer, padding=10, bg=PAGE),
                bg=PAGE)

    ids = [1]
    zones = render(page, 0, 0, W, H, ids)
    names = [n for n, _ in kpis] + ["Monthly Booking Trend", "Booking Status Mix", "Top Pickup Locations",
                                    "Revenue by Vehicle", "Hourly Demand", "Cancellation Reasons", "Payment Mix"]
    root = bd.zstyle(PAGE)
    dash = f"""
  <dashboards>
    <dashboard enable-sort-zone-taborder='true' name='{bd.DASH}'>
      <style />
      <size maxheight='{H}' maxwidth='{W}' minheight='{H}' minwidth='{W}' />
      <datasources><datasource name='Parameters' /></datasources>
      <datasource-dependencies datasource='Parameters'>
        {bd.param_xml(members=True)}
      </datasource-dependencies>
      <zones>
        <zone h='100000' id='1' type-v2='layout-basic' w='100000' x='0' y='0'>{zones}{root}</zone>
      </zones>
      <simple-id uuid='{{{str(bd.uuid.uuid5(bd.uuid.NAMESPACE_URL, bd.DASH)).upper()}}}' />
    </dashboard>
  </dashboards>"""
    return dash, names


bd.build_dashboard = build_dashboard

if __name__ == "__main__":
    bd.main()
