"""Build the sales performance workbook from a raw sales CSV.

Usage: python build_report.py [input.csv] [output.xlsx]
"""
import sys
from io import BytesIO
from pathlib import Path

import matplotlib
matplotlib.use("Agg")  # draw charts without opening a window
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Font, PatternFill

BASE = Path(__file__).parent
COLUMNS = ["order_id", "order_date", "region", "salesperson", "product", "quantity", "unit_price"]


def load(path):
    df = pd.read_csv(path)
    missing = set(COLUMNS) - set(df.columns)
    if missing:
        sys.exit(f"Missing columns: {', '.join(sorted(missing))}")
    before = len(df)
    df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce")
    for col in ["region", "salesperson", "product"]:
        df[col] = df[col].str.strip()
    df = df.dropna(subset=COLUMNS).drop_duplicates(subset=COLUMNS).copy()
    if df.empty:
        sys.exit("No valid rows found")
    print(f"Loaded {len(df)} rows ({before - len(df)} bad/duplicate rows removed)")
    df["sales"] = df["quantity"] * df["unit_price"]
    df["month"] = df["order_date"].dt.strftime("%Y-%m")
    return df


def totals(df, key):
    return df.groupby(key)["sales"].sum().sort_values(ascending=False).reset_index()


def style(ws, header_row=1):
    for cell in ws[header_row]:
        if cell.value is not None:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 18
    for row in ws.iter_rows(min_row=header_row + 1):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0"


NAVY, TEAL, ORANGE, PURPLE = "1F3864", "00827F", "C55A11", "6B3FA0"


def add_chart(ws, table, kind, title, anchor, color, width):
    """Draw the chart as a picture so it looks the same in every spreadsheet app."""
    fig, ax = plt.subplots(figsize=(width / 100, 2.9), dpi=200)
    x, y = table.iloc[:, 0].astype(str), table["sales"] / 1e6
    if kind == "bar":
        ax.bar_label(ax.bar(x, y, color="#" + color, width=0.6), fmt="%.1f", fontsize=9, padding=2)
        ax.margins(y=0.15)
        ax.set_yticks([])
    elif kind == "barh":
        ax.bar_label(ax.barh(x, y, color="#" + color), fmt="%.1f", fontsize=9, padding=3)
        ax.invert_yaxis()
        ax.margins(x=0.12)
        ax.set_xticks([])
    else:
        months = pd.to_datetime(table.iloc[:, 0]).dt.strftime("%b")
        ax.plot(months, y, marker="o", linewidth=2.5, color="#" + color)
        ax.fill_between(months, y, alpha=0.12, color="#" + color)
        for i, value in enumerate(y):
            ax.annotate(f"{value:.1f}", (i, value), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=9)
        ax.set_ylim(0, y.max() * 1.25)
        ax.set_yticks([])
    ax.set_title(title + " (INR million)", fontweight="bold", color="#" + NAVY, loc="left")
    ax.spines[["top", "right"]].set_visible(False)
    ax.spines["left"].set_visible(kind == "barh")
    ax.spines["bottom"].set_visible(kind != "barh")
    fig.tight_layout()
    buffer = BytesIO()
    fig.savefig(buffer, format="png", dpi=200)
    plt.close(fig)
    picture = Image(buffer)
    picture.width, picture.height = width, 290
    ws.add_image(picture, anchor)


def block(ws, cells, value, color, size, font_color="FFFFFF"):
    """A merged, coloured, centred box."""
    for row in ws[cells]:
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=color)
    ws.merge_cells(cells)
    first = ws[cells.split(":")[0]]
    first.value = value
    first.font = Font(bold=True, size=size, color=font_color)
    first.alignment = Alignment(horizontal="center", vertical="center")


def dashboard(ws, df, by_product, by_region, by_rep, monthly):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for letter in "BCDEFGHIJKLM":
        ws.column_dimensions[letter].width = 12
    block(ws, "B1:M2", "SALES PERFORMANCE DASHBOARD", NAVY, 22)
    period = f"{df['order_date'].min():%d %b %Y}  to  {df['order_date'].max():%d %b %Y}"
    block(ws, "B3:M3", period, "D9E1F2", 11, NAVY)

    change = monthly["change_%"].iloc[-1]
    month = pd.to_datetime(monthly["month"].iloc[-1]).strftime("%b")
    cards = [
        [("TOTAL SALES", f"INR {df['sales'].sum() / 1e7:.2f} Cr", NAVY),
         ("ORDERS", f"{df['order_id'].nunique():,}", TEAL),
         ("AVG ORDER VALUE", f"INR {df.groupby('order_id')['sales'].sum().mean():,.0f}", ORANGE),
         (f"{month.upper()} vs PREVIOUS", "N/A" if pd.isna(change) else f"{change:+.1f}%",
          "C00000" if change < 0 else "2E7D32")],
        [("TOP PRODUCT", by_product.iloc[0, 0], PURPLE),
         ("TOP REGION", by_region.iloc[0, 0], TEAL),
         ("TOP SALESPERSON", by_rep.iloc[0, 0], ORANGE),
         ("PRODUCTS SOLD", f"{df['quantity'].sum():,} units", NAVY)],
    ]
    for top, row in zip([5, 8], cards):
        for (left, right), (label, value, color) in zip(["BD", "EG", "HJ", "KM"], row):
            block(ws, f"{left}{top}:{right}{top}", label, color, 10)
            block(ws, f"{left}{top + 1}:{right}{top + 1}", value, color, 20)
        ws.row_dimensions[top + 1].height = 34

    add_chart(ws, by_region, "bar", "Sales by Region", "B11", TEAL, 525)
    add_chart(ws, by_rep.head(5), "barh", "Top 5 Salespeople", "H11", ORANGE, 525)
    add_chart(ws, monthly, "line", "Monthly Sales", "B27", NAVY, 1060)
    add_chart(ws, by_product.head(10), "bar", "Top 10 Products", "B43", PURPLE, 1060)
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build(df, out):
    by_product, by_region, by_rep = (totals(df, k) for k in ["product", "region", "salesperson"])
    monthly = df.groupby("month")["sales"].sum().reset_index()
    monthly["change"] = monthly["sales"].diff()
    monthly["change_%"] = (monthly["sales"].pct_change() * 100).round(1)
    pivot = df.pivot_table(index=["region", "salesperson"], columns="product", values="sales",
                           aggfunc="sum", fill_value=0, margins=True, margins_name="Total").reset_index()

    sheets = {
        "Pivot": pivot, "By Product": by_product, "By Region": by_region,
        "By Salesperson": by_rep, "Top 10 Products": by_product.head(10),
        "Top 5 Salespeople": by_rep.head(5), "Month over Month": monthly,
        "Raw Data": df.drop(columns="month").assign(order_date=df["order_date"].dt.date),
    }
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        summary = writer.book.create_sheet("Summary", 0)
        for name, table in sheets.items():
            table.to_excel(writer, sheet_name=name, index=False)
            style(writer.sheets[name])
            writer.sheets[name].freeze_panes = "A2"

        dashboard(summary, df, by_product, by_region, by_rep, monthly)
        writer.book.active = 0
    print("Report saved:", out)


if __name__ == "__main__":
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "data" / "sales_raw.csv"
    dst = Path(sys.argv[2]) if len(sys.argv) > 2 else BASE / "output" / "sales_report.xlsx"
    dst.parent.mkdir(parents=True, exist_ok=True)
    build(load(src), dst)
