"""Automated sales report: Excel in -> analysed, chart-rich PDF report out (optionally emailed).

Usage:
    python report.py sample_sales.xlsx
    python report.py sample_sales.xlsx --output report.pdf --month 2026-06
    python report.py sample_sales.xlsx --email manager@example.com

Expected Excel columns: Date, Store, Product, Category, Units, Revenue
For --email, set SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD environment variables.
"""
import argparse
import os
import smtplib
import sys
import tempfile
from email.message import EmailMessage
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.pagesizes import A4  # noqa: E402
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet  # noqa: E402
from reportlab.lib.units import cm  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    Image,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

REQUIRED = ["Date", "Store", "Product", "Category", "Units", "Revenue"]
ACCENT = "#1F6F5C"
PALETTE = ["#1F6F5C", "#E09F3E", "#5B7DB1", "#9E2A2B", "#6C757D"]


# ---------------------------------------------------------------- data
def load_data(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path)
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        sys.exit(f"Error: missing column(s) in {path.name}: {', '.join(missing)}")
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    bad = df["Date"].isna().sum()
    if bad:
        print(f"Warning: dropped {bad} row(s) with invalid dates")
    df = df.dropna(subset=["Date"])
    df["Units"] = pd.to_numeric(df["Units"], errors="coerce").fillna(0)
    df["Revenue"] = pd.to_numeric(df["Revenue"], errors="coerce").fillna(0)
    df["Month"] = df["Date"].dt.to_period("M")
    return df


def analyse(df: pd.DataFrame, month: pd.Period) -> dict:
    cur = df[df["Month"] == month]
    prev = df[df["Month"] == month - 1]
    if cur.empty:
        sys.exit(f"Error: no data for {month}")

    def pct(a, b):
        return None if b == 0 else (a - b) / b * 100

    rev, prev_rev = cur["Revenue"].sum(), prev["Revenue"].sum()
    units, prev_units = cur["Units"].sum(), prev["Units"].sum()
    days = cur["Date"].dt.date.nunique()

    by_store = cur.groupby("Store")["Revenue"].sum().sort_values(ascending=False)
    prev_store = prev.groupby("Store")["Revenue"].sum()
    store_table = pd.DataFrame(
        {
            "Revenue": by_store,
            "Share": by_store / rev * 100,
            "vs prev": [pct(by_store[s], prev_store.get(s, 0)) for s in by_store.index],
        }
    )

    by_product = (
        cur.groupby("Product").agg(Units=("Units", "sum"), Revenue=("Revenue", "sum"))
        .sort_values("Revenue", ascending=False)
    )
    monthly = df.groupby(["Month", "Store"])["Revenue"].sum().unstack(fill_value=0)
    monthly = monthly[monthly.index <= month]

    return {
        "month": month,
        "revenue": rev,
        "revenue_change": pct(rev, prev_rev),
        "units": units,
        "units_change": pct(units, prev_units),
        "avg_daily": rev / days if days else 0,
        "store_table": store_table,
        "by_product": by_product,
        "by_category": cur.groupby("Category")["Revenue"].sum().sort_values(ascending=False),
        "monthly": monthly,
        "weekday": cur.groupby(cur["Date"].dt.day_name())["Revenue"].sum()
        .reindex(["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"])
        .fillna(0) / cur.groupby(cur["Date"].dt.day_name())["Date"].apply(lambda s: s.dt.date.nunique())
        .reindex(["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"])
        .replace(0, 1),
    }


def insights(a: dict) -> list[str]:
    out = []
    if a["revenue_change"] is not None:
        word = "up" if a["revenue_change"] >= 0 else "down"
        out.append(f"Total revenue is <b>{word} {abs(a['revenue_change']):.1f}%</b> compared with the previous month.")
    st = a["store_table"]
    out.append(f"<b>{st.index[0]}</b> is the top store with {st['Share'].iloc[0]:.0f}% of revenue.")
    growth = st["vs prev"].dropna()
    if not growth.empty:
        worst = growth.idxmin()
        if growth[worst] < 0:
            out.append(f"<b>{worst}</b> declined {abs(growth[worst]):.1f}% month-over-month and may need attention.")
    p = a["by_product"]
    out.append(f"Best-selling product by revenue: <b>{p.index[0]}</b> ({p['Revenue'].iloc[0]:,.0f} USD).")
    wd = a["weekday"]
    out.append(f"Strongest day on average: <b>{wd.idxmax()}</b>; weakest: <b>{wd.idxmin()}</b>.")
    return out


# ---------------------------------------------------------------- charts
def _style(ax, title):
    ax.set_title(title, loc="left", fontsize=12, fontweight="bold", color="#222")
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#999")
    ax.spines["bottom"].set_color("#999")
    ax.tick_params(colors="#444", labelsize=9)
    ax.grid(axis="y", color="#e5e5e5", linewidth=0.8)
    ax.set_axisbelow(True)


def make_charts(a: dict, folder: Path) -> dict:
    paths = {}

    fig, ax = plt.subplots(figsize=(8, 3.8))
    m = a["monthly"]
    for i, store in enumerate(m.columns):
        ax.plot(m.index.astype(str), m[store] / 1000, marker="o", lw=2, color=PALETTE[i % 5], label=store)
    _style(ax, "Monthly revenue by store (thousand USD)")
    ax.legend(frameon=False, fontsize=9, ncol=len(m.columns), loc="upper center", bbox_to_anchor=(0.5, -0.32))
    plt.xticks(rotation=45, ha="right")
    fig.tight_layout()
    paths["trend"] = folder / "trend.png"
    fig.savefig(paths["trend"], dpi=200)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(8, 3.6))
    p = a["by_product"].iloc[::-1]
    ax.barh(p.index, p["Revenue"], color=ACCENT)
    for y, v in enumerate(p["Revenue"]):
        ax.text(v, y, f" {v:,.0f}", va="center", fontsize=8, color="#333")
    ax.set_xlim(0, p["Revenue"].max() * 1.15)
    _style(ax, "Revenue by product (USD)")
    ax.grid(axis="y", visible=False)
    ax.grid(axis="x", color="#e5e5e5")
    fig.tight_layout()
    paths["products"] = folder / "products.png"
    fig.savefig(paths["products"], dpi=200)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(8, 3))
    wd = a["weekday"]
    ax.bar([d[:3] for d in wd.index], wd.values, color=PALETTE[1])
    _style(ax, "Average daily revenue by weekday (USD)")
    fig.tight_layout()
    paths["weekday"] = folder / "weekday.png"
    fig.savefig(paths["weekday"], dpi=200)
    plt.close(fig)
    return paths


# ---------------------------------------------------------------- pdf
def fmt_change(v):
    if v is None or pd.isna(v):
        return "–"
    return f"{'+' if v >= 0 else ''}{v:.1f}%"


def build_pdf(a: dict, charts: dict, output: Path, title: str) -> None:
    ss = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=ss["Title"], alignment=0, fontSize=20, textColor=colors.HexColor(ACCENT))
    h2 = ParagraphStyle("h2", parent=ss["Heading2"], textColor=colors.HexColor("#222"), spaceBefore=10)
    body = ParagraphStyle("b", parent=ss["BodyText"], fontSize=10, leading=14)
    small = ParagraphStyle("s", parent=body, fontSize=8, textColor=colors.grey)

    doc = SimpleDocTemplate(str(output), pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm,
                            topMargin=1.6 * cm, bottomMargin=1.6 * cm, title=title)
    width = A4[0] - 3.6 * cm
    month_name = a["month"].strftime("%B %Y")
    el = [Paragraph(title, h1), Paragraph(f"Reporting period: <b>{month_name}</b>", body), Spacer(1, 10)]

    kpi = [
        ["Revenue", "Units sold", "Avg. daily revenue"],
        [f"{a['revenue']:,.0f} USD", f"{a['units']:,.0f}", f"{a['avg_daily']:,.0f} USD"],
        [f"{fmt_change(a['revenue_change'])} vs prev. month", f"{fmt_change(a['units_change'])} vs prev. month", ""],
    ]
    t = Table(kpi, colWidths=[width / 3] * 3)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F2F7F5")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.grey),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 1), (-1, 1), 16),
        ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor(ACCENT)),
        ("FONTSIZE", (0, 2), (-1, 2), 8),
        ("TEXTCOLOR", (0, 2), (-1, 2), colors.grey),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LINEAFTER", (0, 0), (1, -1), 0.5, colors.white),
    ]))
    el += [t, Spacer(1, 8), Paragraph("Key insights", h2)]
    el += [Paragraph(f"• {s}", body) for s in insights(a)]
    el += [Spacer(1, 6), Image(str(charts["trend"]), width=width, height=width * 3.8 / 8)]

    el += [PageBreak(), Paragraph("Store performance", h2)]
    rows = [["Store", "Revenue (USD)", "Share", "vs prev. month"]]
    for store, r in a["store_table"].iterrows():
        rows.append([store, f"{r['Revenue']:,.0f}", f"{r['Share']:.1f}%", fmt_change(r["vs prev"])])
    st = Table(rows, colWidths=[width * 0.34, width * 0.24, width * 0.18, width * 0.24])
    st.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(ACCENT)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F6F6F6")]),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    el += [st, Spacer(1, 10)]
    el += [Image(str(charts["products"]), width=width, height=width * 3.6 / 8)]
    el += [Spacer(1, 6), Image(str(charts["weekday"]), width=width, height=width * 3 / 8)]
    el += [Spacer(1, 10), Paragraph("Generated automatically by report.py", small)]
    doc.build(el)


# ---------------------------------------------------------------- email
def send_email(to: str, pdf: Path, subject: str) -> None:
    host, user, pw = os.getenv("SMTP_HOST"), os.getenv("SMTP_USER"), os.getenv("SMTP_PASSWORD")
    if not all((host, user, pw)):
        sys.exit("Error: set SMTP_HOST, SMTP_USER and SMTP_PASSWORD to use --email")
    msg = EmailMessage()
    msg["Subject"], msg["From"], msg["To"] = subject, user, to
    msg.set_content("Hello,\n\nPlease find this month's sales report attached.\n")
    msg.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=pdf.name)
    with smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587"))) as s:
        s.starttls()
        s.login(user, pw)
        s.send_message(msg)
    print(f"Emailed report to {to}")


# ---------------------------------------------------------------- main
def main() -> None:
    ap = argparse.ArgumentParser(description="Generate a PDF sales report from an Excel file.")
    ap.add_argument("input", type=Path, help="Excel file with sales data")
    ap.add_argument("--output", type=Path, help="PDF path (default: sales_report_YYYY-MM.pdf)")
    ap.add_argument("--month", help="Month to report, YYYY-MM (default: latest month in data)")
    ap.add_argument("--title", default="Monthly Sales Report")
    ap.add_argument("--email", help="Send the PDF to this address (needs SMTP_* env vars)")
    args = ap.parse_args()

    if not args.input.exists():
        sys.exit(f"Error: file not found: {args.input}")
    df = load_data(args.input)
    month = pd.Period(args.month, "M") if args.month else df["Month"].max()
    a = analyse(df, month)
    output = args.output or Path(f"sales_report_{month}.pdf")

    with tempfile.TemporaryDirectory() as tmp:
        charts = make_charts(a, Path(tmp))
        build_pdf(a, charts, output, args.title)
    print(f"Report written to {output}")
    if args.email:
        send_email(args.email, output, f"{args.title} – {month.strftime('%B %Y')}")


if __name__ == "__main__":
    main()
