"""
Chatbot Performance Report — classified_chats.csv → chatbot_performance_report.xlsx
====================================================================================
Sheets:
  1. Dashboard          — Executive KPI cards + embedded charts
  2. Resolution Trend   — Daily breakdown table + line chart
  3. Failure Analysis   — Triggered keywords table + bar chart
  4. Confidence Analysis— Score distribution table + grouped bar chart
  5. User Breakdown     — Per-user resolution stats + colour coding
  6. Raw Data           — Full cleaned dataset with label highlighting
"""

import os
from datetime import date

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    from openpyxl.chart.series import DataPoint
    _HAS_DATAPOINT = True
except ImportError:
    _HAS_DATAPOINT = False

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
INPUT_CSV   = os.path.join(SCRIPT_DIR, "classified_chats.csv")
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, f"chatbot_performance_report_{date.today().strftime('%Y-%m-%d')}.xlsx")

# ── Palette ───────────────────────────────────────────────────────────────────
DARK_BLUE  = "1F4E79"
MID_BLUE   = "2E75B6"
GREEN      = "70AD47"
RED        = "C00000"
AMBER      = "ED7D31"
WHITE      = "FFFFFF"
LIGHT_GRAY = "F5F5F5"

# ── Load & prep ───────────────────────────────────────────────────────────────
df = pd.read_csv(INPUT_CSV)
df.columns = df.columns.str.strip()

df["created_date"] = pd.to_datetime(df["created_date"], errors="coerce")
df["date_only"] = df["created_date"].dt.date

total      = len(df)
pos_count  = int((df["label"] == "POSITIVE").sum())
neg_count  = int((df["label"] == "NEGATIVE").sum())
res_pct    = round(pos_count / total * 100, 1) if total else 0
avg_conf   = round(float(df["confidence"].mean()), 4) if "confidence" in df.columns else 0
uniq_users = df["username"].nunique() if "username" in df.columns else 0
date_from  = str(df["created_date"].min().date()) if df["created_date"].notna().any() else "N/A"
date_to    = str(df["created_date"].max().date()) if df["created_date"].notna().any() else "N/A"


# ── Helpers ───────────────────────────────────────────────────────────────────
def pct(n, d):
    return round(n / d * 100, 1) if d else 0


def _thin():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def style_headers(ws, bg=MID_BLUE):
    fill = PatternFill("solid", fgColor=bg)
    font = Font(bold=True, color=WHITE, size=11)
    for cell in ws[1]:
        if cell.value is not None:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center")


def autofit(ws):
    for col in ws.columns:
        w = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(w + 3, 12), 55)


def add_table(ws, df_in, name, style="TableStyleMedium9"):
    if df_in.empty:
        return
    end_col = get_column_letter(len(df_in.columns))
    tbl = Table(displayName=name, ref=f"A1:{end_col}{len(df_in) + 1}")
    tbl.tableStyleInfo = TableStyleInfo(
        name=style, showRowStripes=True,
        showFirstColumn=False, showLastColumn=False,
    )
    ws.add_table(tbl)


def write_df(ws, df_in):
    """Write a DataFrame to the sheet starting at A1."""
    for col_i, h in enumerate(df_in.columns, 1):
        ws.cell(1, col_i, h)
    for row_i, row in enumerate(df_in.itertuples(index=False), 2):
        for col_i, val in enumerate(row, 1):
            ws.cell(row_i, col_i, val)


def fill_merge(ws, r1, c1, r2, c2, fill_hex, value=None, font=None, align=None):
    """Fill every cell in a merged range and write value to top-left."""
    f = PatternFill("solid", fgColor=fill_hex)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).fill = f
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(r1, c1)
    if value is not None:
        cell.value = value
    if font:
        cell.font = font
    if align:
        cell.alignment = align
    return cell


# ── Computed DataFrames ───────────────────────────────────────────────────────

# Resolution by date
by_date = (
    df.dropna(subset=["date_only"])
      .groupby("date_only")["label"]
      .agg(Total="count",
           Positive=lambda x: (x == "POSITIVE").sum(),
           Negative=lambda x: (x == "NEGATIVE").sum())
      .reset_index()
)
by_date["Resolution Rate (%)"] = by_date.apply(
    lambda r: pct(r["Positive"], r["Total"]), axis=1)
by_date.rename(columns={"date_only": "Date"}, inplace=True)
by_date["Date"] = by_date["Date"].astype(str)

# Top triggered keywords
kw_counts = pd.DataFrame(columns=["Keyword", "Count", "% of Conversations"])
if "triggered_keyword" in df.columns:
    raw_kw = (df["triggered_keyword"].dropna().str.strip()
              .loc[lambda s: s != ""].value_counts().reset_index())
    raw_kw.columns = ["Keyword", "Count"]
    raw_kw["% of Conversations"] = raw_kw["Count"].apply(lambda c: pct(c, total))
    kw_counts = raw_kw.reset_index(drop=True)

# Confidence buckets
bins         = [0, 0.25, 0.5, 0.75, 1.01]
bucket_lbls  = ["0-25%", "26-50%", "51-75%", "76-100%"]
df["conf_bucket"] = pd.cut(df["confidence"], bins=bins,
                            labels=bucket_lbls, include_lowest=True)
conf_dist = (
    df.groupby("conf_bucket", observed=True)["label"]
      .agg(Total="count",
           Positive=lambda x: (x == "POSITIVE").sum(),
           Negative=lambda x: (x == "NEGATIVE").sum())
      .reset_index()
      .rename(columns={"conf_bucket": "Confidence Range"})
)
conf_dist["Resolution Rate (%)"] = conf_dist.apply(
    lambda r: pct(r["Positive"], r["Total"]), axis=1)

# Per-user stats
user_stats = pd.DataFrame(columns=["Username", "Total", "Positive",
                                    "Negative", "Resolution Rate (%)"])
if "username" in df.columns:
    us = (
        df.groupby("username")["label"]
          .agg(Total="count",
               Positive=lambda x: (x == "POSITIVE").sum(),
               Negative=lambda x: (x == "NEGATIVE").sum())
          .reset_index()
    )
    us["Resolution Rate (%)"] = us.apply(
        lambda r: pct(r["Positive"], r["Total"]), axis=1)
    us.rename(columns={"username": "Username"}, inplace=True)
    user_stats = us.sort_values("Total", ascending=False).reset_index(drop=True)

# Raw data (strip heavy/internal columns)
_drop = ["conversation_log", "conversation_jwt_token",
         "conversation_continuation_jwt_token", "conf_bucket", "date_only",
         "ArrowSphereAIStorage: Last Modified Date"]
raw_df = df.drop(columns=[c for c in _drop if c in df.columns],
                  errors="ignore").copy()


# ══════════════════════════════════════════════════════════════════════════════
# BUILD WORKBOOK
# ══════════════════════════════════════════════════════════════════════════════
wb = openpyxl.Workbook()
wb.remove(wb.active)


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 1 — DASHBOARD
# ─────────────────────────────────────────────────────────────────────────────
ws_d = wb.create_sheet("Dashboard")
ws_d.sheet_view.showGridLines = False

# Column widths:  A   B    C     D   E    F     G   H    I
for col, w in zip("ABCDEFGHI", [2, 22, 17, 3, 22, 17, 3, 22, 17]):
    ws_d.column_dimensions[col].width = w

# ── Title block ───────────────────────────────────────────────────────────────
ws_d.row_dimensions[1].height = 8
ws_d.row_dimensions[2].height = 44
ws_d.row_dimensions[3].height = 20
ws_d.row_dimensions[4].height = 10

fill_merge(ws_d, 2, 2, 2, 9, DARK_BLUE,
           value="Chatbot Performance Report",
           font=Font(bold=True, size=24, color=WHITE),
           align=Alignment(horizontal="center", vertical="center"))

fill_merge(ws_d, 3, 2, 3, 9, "D9E2F3",
           value=(f"Reporting Period: {date_from}  →  {date_to}"
                  f"     |     Report Generated: {date.today()}"),
           font=Font(italic=True, size=10, color="444444"),
           align=Alignment(horizontal="center", vertical="center"))

# ── KPI cards (2 rows × 3 cards) ─────────────────────────────────────────────
kpis = [
    ("Total Conversations",    str(total),                   DARK_BLUE),
    ("Resolution Rate",        f"{res_pct}%",                GREEN if res_pct >= 50 else RED),
    ("Avg Confidence Score",   f"{avg_conf * 100:.1f}%",     AMBER),
    ("Positive Outcomes",      str(pos_count),               GREEN),
    ("Negative Outcomes",      str(neg_count),               RED),
    ("Unique Users",           str(uniq_users),              MID_BLUE),
]
# (label_row, value_row, start_col)
positions = [(5, 6, 2), (5, 6, 5), (5, 6, 8),
             (10, 11, 2), (10, 11, 5), (10, 11, 8)]

for i in range(5, 15):
    ws_d.row_dimensions[i].height = 20

for (label, value, color), (lrow, vrow, scol) in zip(kpis, positions):
    ecol = scol + 1
    # Label stripe
    fill_merge(ws_d, lrow, scol, lrow, ecol, color,
               value=label,
               font=Font(size=9, bold=True, color=WHITE),
               align=Alignment(horizontal="center", vertical="center"))
    # Value block (3 rows)
    fill_merge(ws_d, vrow, scol, vrow + 2, ecol, LIGHT_GRAY,
               value=value,
               font=Font(bold=True, size=22, color=color),
               align=Alignment(horizontal="center", vertical="center"))

ws_d.row_dimensions[14].height = 12

# ── Hidden chart-source data ──────────────────────────────────────────────────
# Columns K-L: label split; Columns N-O: top-5 keywords
for col in ["K", "L", "N", "O"]:
    ws_d.column_dimensions[col].hidden = True

ws_d["K1"] = "Outcome"
ws_d["L1"] = "Count"
ws_d["K2"] = "POSITIVE"
ws_d["L2"] = pos_count
ws_d["K3"] = "NEGATIVE"
ws_d["L3"] = neg_count

top5 = kw_counts.head(5).reset_index(drop=True)
ws_d["N1"] = "Failure Trigger"
ws_d["O1"] = "Count"
for i, row_kw in enumerate(top5.itertuples(index=False), 2):
    ws_d.cell(i, 14, row_kw.Keyword)
    ws_d.cell(i, 15, row_kw.Count)

# ── Pie chart: resolution split ───────────────────────────────────────────────
pie = PieChart()
pie.title  = "Resolution Split"
pie.style  = 10
pie.width  = 13
pie.height = 11
pie.add_data(Reference(ws_d, min_col=12, min_row=1, max_row=3),
             titles_from_data=True)
pie.set_categories(Reference(ws_d, min_col=11, min_row=2, max_row=3))
if _HAS_DATAPOINT:
    from openpyxl.chart.series import DataPoint
    sp = DataPoint(idx=0)
    sp.graphicalProperties.solidFill = "70AD47"
    sn = DataPoint(idx=1)
    sn.graphicalProperties.solidFill = "C00000"
    pie.series[0].dPt = [sp, sn]
ws_d.add_chart(pie, "B15")

# ── Bar chart: top failure triggers ──────────────────────────────────────────
if not top5.empty:
    bar = BarChart()
    bar.type     = "bar"
    bar.grouping = "clustered"
    bar.title    = "Top Failure Triggers"
    bar.y_axis.title = "Keyword"
    bar.x_axis.title = "Count"
    bar.style    = 10
    bar.width    = 16
    bar.height   = 11
    n_kw = len(top5)
    bar.add_data(Reference(ws_d, min_col=15, min_row=1, max_row=n_kw + 1),
                 titles_from_data=True)
    bar.set_categories(Reference(ws_d, min_col=14, min_row=2, max_row=n_kw + 1))
    bar.series[0].graphicalProperties.solidFill = "C00000"
    ws_d.add_chart(bar, "F15")


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 2 — RESOLUTION TREND
# ─────────────────────────────────────────────────────────────────────────────
ws_trend = wb.create_sheet("Resolution Trend")
write_df(ws_trend, by_date)
style_headers(ws_trend)
autofit(ws_trend)
ws_trend.freeze_panes = "A2"
add_table(ws_trend, by_date, "tblTrend")

n_dates = len(by_date)
if n_dates > 0:
    line = LineChart()
    line.title = "Daily Resolution Rate (%)"
    line.y_axis.title = "Resolution Rate (%)"
    line.x_axis.title = "Date"
    line.style = 10
    line.width = 28
    line.height = 14
    line.y_axis.scaling.min = 0
    line.y_axis.scaling.max = 100

    # Resolution Rate (%) is the 5th column (index 4 → col 5)
    line.add_data(Reference(ws_trend, min_col=5, min_row=1,
                            max_row=n_dates + 1), titles_from_data=True)
    line.set_categories(Reference(ws_trend, min_col=1, min_row=2,
                                  max_row=n_dates + 1))
    line.series[0].graphicalProperties.line.solidFill = MID_BLUE
    line.series[0].graphicalProperties.line.width = 25000
    line.series[0].smooth = True
    ws_trend.add_chart(line, f"A{n_dates + 4}")


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 3 — FAILURE ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws_fail = wb.create_sheet("Failure Analysis")
write_df(ws_fail, kw_counts)
style_headers(ws_fail, bg=RED)
autofit(ws_fail)
ws_fail.freeze_panes = "A2"
add_table(ws_fail, kw_counts, "tblKeywords")

n_kw = len(kw_counts)
if n_kw > 0:
    bar2 = BarChart()
    bar2.type     = "bar"
    bar2.grouping = "clustered"
    bar2.title    = "Failure Trigger Frequency"
    bar2.y_axis.title = "Keyword"
    bar2.x_axis.title = "Count"
    bar2.style    = 10
    bar2.width    = 22
    bar2.height   = max(10, n_kw * 1.5)
    bar2.add_data(Reference(ws_fail, min_col=2, min_row=1, max_row=n_kw + 1),
                  titles_from_data=True)
    bar2.set_categories(Reference(ws_fail, min_col=1, min_row=2,
                                   max_row=n_kw + 1))
    bar2.series[0].graphicalProperties.solidFill = "C00000"
    ws_fail.add_chart(bar2, f"A{n_kw + 4}")


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 4 — CONFIDENCE ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws_conf = wb.create_sheet("Confidence Analysis")
write_df(ws_conf, conf_dist)
style_headers(ws_conf, bg=AMBER)
autofit(ws_conf)
ws_conf.freeze_panes = "A2"
add_table(ws_conf, conf_dist, "tblConfidence")

n_conf = len(conf_dist)
if n_conf > 0:
    bar3 = BarChart()
    bar3.grouping = "clustered"
    bar3.title    = "Conversations by Confidence Range"
    bar3.y_axis.title = "Count"
    bar3.x_axis.title = "Confidence Range"
    bar3.style    = 10
    bar3.width    = 22
    bar3.height   = 12
    # Positive (col 3) and Negative (col 4)
    bar3.add_data(Reference(ws_conf, min_col=3, min_row=1, max_row=n_conf + 1),
                  titles_from_data=True)
    bar3.add_data(Reference(ws_conf, min_col=4, min_row=1, max_row=n_conf + 1),
                  titles_from_data=True)
    bar3.set_categories(Reference(ws_conf, min_col=1, min_row=2,
                                   max_row=n_conf + 1))
    bar3.series[0].graphicalProperties.solidFill = "70AD47"
    bar3.series[1].graphicalProperties.solidFill = "C00000"
    ws_conf.add_chart(bar3, f"A{n_conf + 4}")


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 5 — USER BREAKDOWN
# ─────────────────────────────────────────────────────────────────────────────
ws_user = wb.create_sheet("User Breakdown")
write_df(ws_user, user_stats)
style_headers(ws_user, bg=DARK_BLUE)
autofit(ws_user)
ws_user.freeze_panes = "A2"
add_table(ws_user, user_stats, "tblUsers")

# Colour-code Resolution Rate column (col 5)
for row_i in range(2, len(user_stats) + 2):
    cell = ws_user.cell(row_i, 5)
    try:
        val = float(cell.value)
        if val >= 50:
            cell.fill = PatternFill("solid", fgColor="E2EFDA")
            cell.font = Font(color="375623", bold=True)
        else:
            cell.fill = PatternFill("solid", fgColor="FFE0E0")
            cell.font = Font(color="9C0006", bold=True)
    except (TypeError, ValueError):
        pass


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 6 — RAW DATA
# ─────────────────────────────────────────────────────────────────────────────
ws_raw = wb.create_sheet("Raw Data")
write_df(ws_raw, raw_df)
style_headers(ws_raw, bg="595959")
autofit(ws_raw)
ws_raw.freeze_panes = "A2"
add_table(ws_raw, raw_df, "tblRaw")

# Colour-code the label column
if "label" in raw_df.columns:
    lbl_col = list(raw_df.columns).index("label") + 1
    for row_i in range(2, len(raw_df) + 2):
        cell = ws_raw.cell(row_i, lbl_col)
        if cell.value == "POSITIVE":
            cell.fill = PatternFill("solid", fgColor="E2EFDA")
            cell.font = Font(color="375623")
        elif cell.value == "NEGATIVE":
            cell.fill = PatternFill("solid", fgColor="FFE0E0")
            cell.font = Font(color="9C0006")


# ── Save ──────────────────────────────────────────────────────────────────────
wb.save(OUTPUT_XLSX)
print(f"Report saved → {OUTPUT_XLSX}")
print(f"Sheets: {[s.title for s in wb.worksheets]}")
