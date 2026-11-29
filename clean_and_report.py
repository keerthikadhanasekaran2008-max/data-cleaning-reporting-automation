"""
Data Cleaning & Reporting Automation
------------------------------------
Usage:  python clean_and_report.py messy_sales_data.xlsx
Outputs (in ./output):
  cleaned_data.xlsx      cleaned data + cleaning log + summary tables + charts
  report.pdf             automated visual report
  chart_*.png            individual charts

Pipeline mirrors the 10 Excel steps from the tutorial:
  1 autofit  2 find/replace brackets  3 lower  4 trim+proper
  5 text-to-columns  6 remove duplicates  7 fill blanks with N/A
  8 IFERROR on profit margin  9 header formatting  10 hide gridlines
"""
import re
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OUT = Path("output")
OUT.mkdir(exist_ok=True)
log = []  # (step, what was done, rows/cells affected)


def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    log.append(("Load", "Rows loaded", len(df)))

    # tidy column names
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]

    # Step 2: remove text inside brackets (Find & Replace "(*)")
    before = df["Client"].copy()
    df["Client"] = df["Client"].astype(str).str.replace(r"\s*\(.*?\)", "", regex=True)
    log.append(("Client", "Removed bracketed text", int((before != df["Client"]).sum())))

    # Step 3: lowercase (LOWER) + strip
    df["Client"] = df["Client"].str.strip().str.lower()
    log.append(("Client", "Converted to lowercase", len(df)))

    # Step 4: TRIM + PROPER on contact
    before = df["Contact"].copy()
    df["Contact"] = (df["Contact"].astype(str)
                     .str.replace(r"\s+", " ", regex=True).str.strip().str.title())
    log.append(("Contact", "Trimmed spacing + proper case", int((before != df["Contact"]).sum())))

    # Step 5: text to columns  (Department_Region -> two columns)
    parts = df["Department"].astype(str).str.split("_", n=1, expand=True)
    df["Department"] = parts[0].str.strip()
    df["Region"] = parts[1].str.strip() if parts.shape[1] > 1 else None
    log.append(("Department", "Split into Department + Region", len(df)))

    # Dates: mixed formats -> one standard format
    bad_dates_before = df["Date"].isna().sum()
    df["Date"] = pd.to_datetime(df["Date"], format="mixed", dayfirst=True, errors="coerce")
    log.append(("Date", "Standardised mixed date formats", int(df["Date"].notna().sum())))
    log.append(("Date", "Unparseable dates left blank", int(df["Date"].isna().sum() - bad_dates_before)))

    # numeric columns: text like "N/A" -> NaN
    for col in ["Revenue", "Profit"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Step 6: remove duplicates
    n = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    log.append(("All", "Duplicate rows removed", n - len(df)))

    # Step 7: fill blanks in text columns with N/A
    for col in ["Payment Status", "Client", "Contact", "Department", "Region"]:
        blanks = df[col].isna() | df[col].astype(str).str.strip().isin(["", "nan", "None"])
        df.loc[blanks, col] = "N/A"
        if blanks.sum():
            log.append((col, "Blank cells filled with N/A", int(blanks.sum())))
    for col in ["Revenue", "Profit"]:
        log.append((col, "Missing numeric values (kept as N/A in Excel, ignored in charts)",
                    int(df[col].isna().sum())))

    # Step 8: IFERROR equivalent for profit margin
    margin = df["Profit"] / df["Revenue"]
    margin = margin.where(df["Revenue"].notna() & (df["Revenue"] != 0))
    df["Profit Margin"] = margin
    log.append(("Profit Margin", "Calculated (errors -> N/A)", int(margin.isna().sum())))

    log.append(("Final", "Rows after cleaning", len(df)))
    return df


def make_charts(df: pd.DataFrame) -> list:
    paths = []
    plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False})
    navy = "#1F3A93"

    def save(fig, name):
        p = OUT / name
        fig.tight_layout()
        fig.savefig(p, dpi=130)
        plt.close(fig)
        paths.append(p)

    reg = df.groupby("Region")["Revenue"].sum().drop("N/A", errors="ignore").sort_values()
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.barh(reg.index, reg.values, color=navy)
    ax.set_title("Total Revenue by Region"); ax.set_xlabel("Revenue")
    save(fig, "chart_revenue_by_region.png")

    m = df.dropna(subset=["Date"]).set_index("Date")["Revenue"].resample("MS").sum()
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.plot(m.index, m.values, marker="o", color=navy)
    ax.set_title("Monthly Revenue Trend"); ax.set_ylabel("Revenue")
    fig.autofmt_xdate()
    save(fig, "chart_monthly_trend.png")

    ps = df["Payment Status"].value_counts()
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.bar(ps.index, ps.values, color=navy)
    ax.set_title("Orders by Payment Status"); ax.set_ylabel("Orders")
    save(fig, "chart_payment_status.png")

    dm = (df.groupby("Department")["Profit Margin"].mean()
          .drop("N/A", errors="ignore").sort_values() * 100)
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.barh(dm.index, dm.values, color=navy)
    ax.set_title("Average Profit Margin by Department (%)")
    save(fig, "chart_margin_by_dept.png")

    top = df.groupby("Client")["Revenue"].sum().drop("N/A", errors="ignore").nlargest(5)[::-1]
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.barh(top.index, top.values, color=navy)
    ax.set_title("Top 5 Clients by Revenue")
    save(fig, "chart_top_clients.png")
    return paths


def export_excel(df, summaries, charts):
    path = OUT / "cleaned_data.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="DD-MMM-YYYY") as xw:
        df.to_excel(xw, "Cleaned Data", index=False, na_rep="N/A")
        pd.DataFrame(log, columns=["Column / Step", "Action", "Count"]).to_excel(
            xw, "Cleaning Log", index=False)
        row = 0
        for title, tbl in summaries.items():
            pd.DataFrame({title: []}).to_excel(xw, "Summary", startrow=row, index=False)
            tbl.to_excel(xw, "Summary", startrow=row + 1, na_rep="N/A")
            row += len(tbl) + 4

    wb = load_workbook(path)
    for ws in wb.worksheets:
        # Step 9: header formatting (bold white on dark blue)
        if ws.title != "Summary":
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3A93")
                c.alignment = Alignment(horizontal="center")
        # Step 1: autofit column widths
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 3, 45)
        ws.freeze_panes = "A2" if ws.title != "Summary" else None
        # Step 10: hide gridlines
        ws.sheet_view.showGridLines = False

    ws = wb["Cleaned Data"]
    headers = [c.value for c in ws[1]]
    if "Profit Margin" in headers:
        i = headers.index("Profit Margin") + 1
        for r in range(2, ws.max_row + 1):
            ws.cell(r, i).number_format = "0.0%"
    for col in ("Revenue", "Profit"):
        if col in headers:
            j = headers.index(col) + 1
            for r in range(2, ws.max_row + 1):
                ws.cell(r, j).number_format = "#,##0.00"

    cs = wb.create_sheet("Charts")
    cs.sheet_view.showGridLines = False
    for k, p in enumerate(charts):
        img = XLImage(str(p)); img.width, img.height = 520, 297
        cs.add_image(img, f"{'A' if k % 2 == 0 else 'L'}{1 + (k // 2) * 17}")
    wb.save(path)
    return path


def make_pdf(df, summaries, charts):
    path = OUT / "report.pdf"
    with PdfPages(path) as pdf:
        fig = plt.figure(figsize=(8.27, 11.69)); fig.patch.set_facecolor("white")
        fig.text(0.08, 0.93, "Data Cleaning & Reporting Summary", fontsize=20, weight="bold", color="#1F3A93")
        fig.text(0.08, 0.90, f"Generated {pd.Timestamp.now():%d %b %Y, %H:%M}", fontsize=9, color="gray")
        rev = df["Revenue"].sum(); prof = df["Profit"].sum()
        kpis = [("Rows (clean)", f"{len(df)}"), ("Total revenue", f"{rev:,.0f}"),
                ("Total profit", f"{prof:,.0f}"),
                ("Overall margin", f"{prof / rev:.1%}" if rev else "N/A")]
        for i, (k, v) in enumerate(kpis):
            fig.text(0.08 + i * 0.22, 0.83, v, fontsize=16, weight="bold")
            fig.text(0.08 + i * 0.22, 0.81, k, fontsize=9, color="gray")
        fig.text(0.08, 0.76, "What was cleaned", fontsize=13, weight="bold")
        y = 0.73
        for step, action, n in log:
            fig.text(0.08, y, f"- {step}: {action} ({n})", fontsize=9); y -= 0.022
        pdf.savefig(fig); plt.close(fig)
        for i in range(0, len(charts), 2):
            fig, axes = plt.subplots(2, 1, figsize=(8.27, 11.69))
            for ax, p in zip(axes, charts[i:i + 2]):
                ax.imshow(plt.imread(p)); ax.axis("off")
            for ax in axes[len(charts[i:i + 2]):]:
                ax.axis("off")
            pdf.savefig(fig); plt.close(fig)
    return path


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else "messy_sales_data.xlsx"
    raw = pd.read_excel(src) if src.endswith((".xlsx", ".xls")) else pd.read_csv(src)
    df = clean(raw)
    summaries = {
        "Revenue by Region": df.groupby("Region")[["Revenue", "Profit"]].sum().round(2),
        "Revenue by Department": df.groupby("Department")[["Revenue", "Profit"]].sum().round(2),
        "Orders by Payment Status": df["Payment Status"].value_counts().to_frame("Orders"),
    }
    charts = make_charts(df)
    x = export_excel(df, summaries, charts)
    p = make_pdf(df, summaries, charts)
    print("Done ->", x, p)
    for s in log:
        print(" ", s)


if __name__ == "__main__":
    main()
