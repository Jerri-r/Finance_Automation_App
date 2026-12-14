
from pathlib import Path
from io import BytesIO
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from docx import Document
from docx.shared import Inches as DocInches, Pt as DocPt
from docx.shared import RGBColor as DocRGB
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR




NAVY = (18, 39, 66)
BLUE = (43, 83, 133)
TEAL = (24, 151, 136)
LIGHT = (244, 247, 251)
WHITE = (255, 255, 255)
DARK = (34, 50, 71)
GRAY = (108, 122, 141)
BORDER = (223, 230, 238)
AMBER = (198, 133, 45)
PALETTE = ["#2B5385", "#189788", "#82A5CB", "#E0A04B", "#91A1B4"]


def rgb(c):
    return RGBColor(*c)


def money(v):
    return f"${float(v):,.2f}"


def add_box(slide, x, y, w, h, fill=WHITE, radius=True):
    typ = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        typ, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.fill.background()
    return shape


def add_text(slide, value, x, y, w, h,
             size=15, color=DARK, bold=False,
             align=None):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = frame.paragraphs[0]
    p.text = str(value)
    p.font.name = "Aptos"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = rgb(color)

    if align is not None:
        p.alignment = align

    return box


def base_slide(prs, title, subtitle, page):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_box(slide, 0, 0, 13.333, 7.5, LIGHT, False)
    add_box(slide, 0, 0, 13.333, 0.13, TEAL, False)

    add_text(slide, "FINANCE AUTOMATION  /  MANAGEMENT REPORT",
             0.55, 0.30, 11.5, 0.30, 10, BLUE, True)

    add_text(slide, title, 0.55, 0.81, 12, 0.55,
             27, NAVY, True)
    add_text(slide, subtitle, 0.55, 1.38, 12, 0.35,
             11, GRAY)

    add_box(slide, 0.55, 7.13, 12.2, 0.012, BORDER, False)
    add_text(slide, "AUTOMATED ERP RECONCILIATION  |  USD",
             0.55, 7.19, 10, 0.20, 9, GRAY)
    add_text(slide, f"{page:02d} / 03",
             11.75, 7.18, 0.95, 0.20, 9, GRAY,
             align=PP_ALIGN.RIGHT)

    return slide


def card(slide, x, y, w, h, label, value, foot="", accent=BLUE):
    add_box(slide, x, y, w, h, WHITE)

    add_box(slide, x, y + 0.18, 0.055, h - 0.36,
            accent, False)

    add_text(slide, label.upper(), x + 0.23, y + 0.22,
             w - 0.40, 0.27, 10, GRAY, True)

    add_text(slide, value, x + 0.23, y + 0.65,
             w - 0.42, 0.55, 22, NAVY, True)

    if foot:
        add_text(slide, foot, x + 0.23, y + h - 0.43,
                 w - 0.42, 0.25, 10, GRAY)


def section_label(slide, text, x, y, width=5):
    add_text(slide, text, x, y, width, 0.30,
             14, NAVY, True)


def fig_to_image(fig):
    buf = BytesIO()
    fig.savefig(
        buf, format="png", dpi=180,
        bbox_inches="tight", facecolor="white"
    )
    plt.close(fig)
    buf.seek(0)
    return buf


def save_word(df, departments, unpaid, stats,
              reporting_month, path):
    doc = Document()

    section = doc.sections[0]
    section.top_margin = DocInches(0.75)
    section.bottom_margin = DocInches(0.70)

    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = DocPt(10)

    doc.add_heading("FINANCIAL RECONCILIATION REPORT", 0)
    doc.add_paragraph(f"Reporting Period: {reporting_month}")
    doc.add_paragraph("Subsidiary ERP A / Headquarters ERP B")

    doc.add_heading("1. Executive Summary", level=1)
    doc.add_paragraph(
        f"During {reporting_month}, {stats['count']:,} "
        f"transactions were reconciled across two ERP systems. "
        f"The total recorded amount was USD "
        f"{stats['total']:,.2f}, with outstanding payables of "
        f"USD {stats['outstanding']:,.2f}. "
        f"All supplied records are marked as reconciled."
    )

    doc.add_heading("2. Key Financial Indicators", level=1)

    indicators = [
        ("Total Transactions", str(stats["count"])),
        ("Total Recorded Amount", money(stats["total"])),
        ("Outstanding Payables", money(stats["outstanding"])),
        ("Outstanding Ratio", f"{stats['outstanding_ratio']:.1f}%"),
        ("Unresolved Exceptions", "0")
    ]

    table = doc.add_table(rows=1, cols=2)
    table.style = "Light Shading Accent 1"
    table.rows[0].cells[0].text = "Indicator"
    table.rows[0].cells[1].text = "Value"

    for name, value in indicators:
        cells = table.add_row().cells
        cells[0].text = name
        cells[1].text = value

    doc.add_heading("3. Department Expenditure", level=1)

    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Shading Accent 1"
    headers = [
        "Department", "Transactions",
        "Amount (USD)", "Share"
    ]

    for cell, name in zip(table.rows[0].cells, headers):
        cell.text = name

    for _, row in departments.iterrows():
        cells = table.add_row().cells
        cells[0].text = str(row["department_code"])
        cells[1].text = str(row["transactions"])
        cells[2].text = money(row["amount_usd"])
        cells[3].text = f"{row['share']:.1f}%"

    cells = table.add_row().cells
    for cell, value in zip(
        cells,
        ["TOTAL", str(stats["count"]), money(stats["total"]), "100%"]
    ):
        cell.text = value

    doc.add_heading("4. Outstanding Accounts Payable", level=1)

    table = doc.add_table(rows=1, cols=4)
    table.style = "Light Shading Accent 1"

    headers = [
        "Supplier", "Due Date", "Outstanding (USD)", "Status"
    ]

    for cell, value in zip(table.rows[0].cells, headers):
        cell.text = value

    for _, row in unpaid.iterrows():
        cells = table.add_row().cells
        cells[0].text = str(row["supplier_name"])
        cells[1].text = row["due_date"].strftime("%Y-%m-%d")
        cells[2].text = money(row["outstanding_amount_usd"])
        cells[3].text = str(row["due_status"])

    cells = table.add_row().cells
    cells[0].text = "TOTAL"
    cells[2].text = money(stats["outstanding"])

    doc.add_heading("5. Management Observations", level=1)

    largest = departments.iloc[0]
    doc.add_paragraph(
        f"The largest expenditure category was "
        f"{largest['department_code']}, accounting for "
        f"{largest['share']:.1f}% of recorded expenditure."
    )

    doc.add_paragraph(
        f"Outstanding accounts payable represented "
        f"{stats['outstanding_ratio']:.1f}% of total "
        f"recorded transaction value."
    )

    doc.add_paragraph(
        "These observations describe the supplied reporting "
        "period only. They do not establish historical trends "
        "or budget variances."
    )

    doc.add_heading("6. Reconciliation Statement", level=1)
    doc.add_paragraph(
        "All records in the supplied reconciled master are "
        "marked MATCHED. No unresolved discrepancies remain "
        "in this dataset. The original ERP records are not "
        "modified by this report generator."
    )

    footer = section.footer.paragraphs[0]
    footer.text = "Finance Automation | Confidential Management Report"
    footer.style = "Normal"

    doc.save(str(path))


def save_ppt(departments, suppliers, unpaid,
             stats, reporting_month, path, as_of):

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # ========================================================
    # SLIDE 1 - EXECUTIVE OVERVIEW
    # ========================================================
    slide = base_slide(
        prs,
        "Executive Financial Overview",
        f"{reporting_month}  |  Subsidiary EUR to HQ USD",
        1
    )

    metrics = [
        ("Transactions", str(stats["count"]),
         "Reconciled business records", BLUE),
        ("Recorded Amount", money(stats["total"]),
         "Converted to USD", TEAL),
        ("Outstanding AP", money(stats["outstanding"]),
         "Unpaid balance", AMBER),
        ("Unresolved Issues", "0",
         "Reconciliation completed", TEAL)
    ]

    for i, m in enumerate(metrics):
        card(slide, 0.55 + i * 3.11, 1.98,
             2.93, 1.64, *m)

    add_box(slide, 0.55, 3.88, 7.35, 2.77, WHITE)
    section_label(slide, "Financial Snapshot", 0.82, 4.13)

    add_text(slide, "Outstanding / Recorded Amount",
             0.82, 4.72, 5.0, 0.32, 13, GRAY)

    add_text(slide, f"{stats['outstanding_ratio']:.1f}%",
             0.82, 5.13, 3.8, 0.65, 32, NAVY, True)

    add_box(slide, 0.82, 6.05, 6.65, 0.15, BORDER)
    fill_width = 6.65 * min(
        max(stats["outstanding_ratio"] / 100, 0), 1
    )
    if fill_width > 0:
        add_box(slide, 0.82, 6.05,
                fill_width, 0.15, TEAL)

    add_box(slide, 8.12, 3.88, 4.65, 2.77, NAVY)
    add_text(slide, "EXECUTIVE HIGHLIGHTS",
             8.43, 4.14, 4.00, 0.35, 12, WHITE, True)

    largest = departments.iloc[0]

    highlights = [
        f"All {stats['count']} records reconciled",
        f"Top department: {largest['department_code']}",
        f"Outstanding AP: {money(stats['outstanding'])}"
    ]

    for i, item in enumerate(highlights):
        add_text(slide, "• " + item,
                 8.43, 4.76 + i * 0.53,
                 3.95, 0.42, 13, WHITE)

    # ========================================================
    # SLIDE 2 - SPENDING & SUPPLIER ANALYSIS
    # ========================================================
    slide = base_slide(
        prs,
        "Spending & Supplier Analysis",
        "Where was the recorded expenditure concentrated?",
        2
    )

    add_box(slide, 0.55, 1.91, 7.2, 4.79, WHITE)
    add_box(slide, 7.97, 1.91, 4.8, 4.79, WHITE)

    section_label(slide, "Department Expenditure", 0.84, 2.13)
    section_label(slide, "Top Suppliers", 8.25, 2.13)

    fig, ax = plt.subplots(figsize=(8.4, 4.5))

    dep_names = departments["department_code"].astype(str)
    dep_values = departments["amount_usd"]

    colors = [
        PALETTE[i % len(PALETTE)]
        for i in range(len(departments))
    ]

    bars = ax.barh(
        dep_names[::-1],
        dep_values[::-1],
        color=colors[::-1],
        height=0.52
    )

    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.grid(axis="x", alpha=0.15)
    ax.set_axisbelow(True)
    ax.set_xlabel("Amount (USD)")
    ax.tick_params(axis="y", length=0)
    ax.set_xlim(0, max(dep_values) * 1.27)

    for bar in bars:
        ax.text(
            bar.get_width() + max(dep_values) * 0.025,
            bar.get_y() + bar.get_height() / 2,
            f"${bar.get_width():,.0f}",
            va="center", fontsize=10
        )

    fig.tight_layout()
    picture = fig_to_image(fig)

    slide.shapes.add_picture(
        picture, Inches(0.78), Inches(2.67),
        width=Inches(6.75),
        height=Inches(3.50)
    )

    top = suppliers.head(5)
    max_supplier = float(top["amount_usd"].max())

    for i, (_, row) in enumerate(top.iterrows()):
        y = 2.76 + i * 0.66
        name = str(row["supplier_name"])

        if len(name) > 21:
            name = name[:19] + "..."

        add_text(slide, f"{i+1:02d}  {name}",
                 8.27, y, 2.6, 0.26,
                 11, DARK, True)

        add_text(slide, money(row["amount_usd"]),
                 10.92, y, 1.48, 0.26,
                 11, BLUE, True,
                 align=PP_ALIGN.RIGHT)

        add_box(slide, 8.28, y + 0.34,
                4.05, 0.075, BORDER)

        width = 4.05 * (
            float(row["amount_usd"]) / max_supplier
        )

        add_box(slide, 8.28, y + 0.34,
                width, 0.075, TEAL)

    add_text(
        slide,
        f"KEY INSIGHT: {largest['department_code']} "
        f"accounts for {largest['share']:.1f}% of "
        f"recorded expenditure.",
        0.84, 6.27, 11.55, 0.30,
        12, BLUE, True
    )

    # ========================================================
    # SLIDE 3 - AP & RECONCILIATION
    # ========================================================
    slide = base_slide(
        prs,
        "Accounts Payable & Reconciliation",
        f"Outstanding balance and payment timing  |  As of {as_of:%d %b %Y}",
        3
    )

    card(slide, 0.55, 1.93, 3.83, 1.45,
         "Outstanding Payables",
         money(stats["outstanding"]),
         "Unpaid at reporting cut-off", AMBER)

    card(slide, 4.74, 1.93, 3.83, 1.45,
         "Outstanding Ratio",
         f"{stats['outstanding_ratio']:.1f}%",
         "Share of total recorded amount", BLUE)

    card(slide, 8.94, 1.93, 3.83, 1.45,
         "Reconciliation",
         "PASSED",
         "0 unresolved exceptions", TEAL)

    add_box(slide, 0.55, 3.67, 4.62, 2.98, WHITE)
    add_box(slide, 5.38, 3.67, 7.39, 2.98, WHITE)

    section_label(slide, "Payment Structure", 0.84, 3.94)
    section_label(slide, "Outstanding Supplier Details", 5.69, 3.94)

    paid_part = max(
        stats["total"] - stats["outstanding"], 0
    )

    fig, ax = plt.subplots(figsize=(4.0, 3.3))
    ax.pie(
        [stats["outstanding"], paid_part],
        colors=[PALETTE[0], "#DFE7F0"],
        startangle=90,
        counterclock=False,
        wedgeprops={"width": 0.23, "edgecolor": "white"}
    )
    ax.text(
        0, 0.07,
        f"{stats['outstanding_ratio']:.1f}%",
        ha="center", va="center",
        fontsize=19, fontweight="bold",
        color="#122742"
    )
    ax.text(
        0, -0.17, "Outstanding",
        ha="center", fontsize=9, color="#6C7A8D"
    )

    img = fig_to_image(fig)
    slide.shapes.add_picture(
        img, Inches(0.82), Inches(4.34),
        width=Inches(3.35), height=Inches(2.08)
    )

    add_text(slide, "Supplier",
             5.71, 4.44, 3.30, 0.30, 11, GRAY, True)
    add_text(slide, "Due Date",
             9.05, 4.44, 1.35, 0.30, 11, GRAY, True)
    add_text(slide, "Outstanding",
             10.40, 4.44, 2.0, 0.30, 11, GRAY, True,
             align=PP_ALIGN.RIGHT)

    # Show largest 3 items; all items remain in Word report.
    for i, (_, row) in enumerate(
        unpaid.sort_values(
            "outstanding_amount_usd", ascending=False
        ).head(3).iterrows()
    ):
        y = 4.96 + i * 0.47
        name = str(row["supplier_name"])
        if len(name) > 25:
            name = name[:23] + "..."

        add_text(slide, name,
                 5.71, y, 3.30, 0.30, 11, DARK)
        add_text(slide,
                 row["due_date"].strftime("%d %b %Y"),
                 9.05, y, 1.35, 0.30, 10, GRAY)
        add_text(slide,
                 money(row["outstanding_amount_usd"]),
                 10.40, y, 2.0, 0.30, 11, NAVY, True,
                 align=PP_ALIGN.RIGHT)

    if unpaid.empty:
        add_text(slide, "No outstanding payables",
                 5.71, 5.05, 6.0, 0.40, 13, TEAL, True)

    add_text(
        slide,
        "CONTROL NOTE: Original ERP records remain unchanged. "
        "Only reconciled records are used for final reports.",
        5.70, 6.27, 6.65, 0.30,
        10, BLUE, True
    )

    prs.save(str(path))


# ============================================================
# REQUIRED GROUP INTERFACE - KEEP THIS FUNCTION NAME
# ============================================================
def create_word_and_ppt(
    master_csv_path="temp/reconciled_master.csv",
    summary_dict=None,
    word_path="output/Financial_Report_202611.docx",
    ppt_path="output/Management_Summary_202611.pptx"
) -> dict:

    try:
        df = pd.read_csv(
            master_csv_path,
            dtype={
                "supplier_id": str,
                "invoice_no": str,
                "document_no": str
            }
        )

        required = [
            "amount_usd",
            "department_code",
            "supplier_name",
            "due_date",
            "outstanding_amount_usd",
            "posting_date",
            "match_status"
        ]

        missing = [c for c in required if c not in df.columns]
        if missing:
            raise ValueError(
                "Missing required columns: " + ", ".join(missing)
            )

        if df.empty:
            raise ValueError("The reconciled master is empty.")

        for col in [
            "amount_usd",
            "outstanding_amount_usd"
        ]:
            df[col] = pd.to_numeric(df[col], errors="raise")

        for col in ["due_date", "posting_date"]:
            df[col] = pd.to_datetime(
                df[col], errors="raise"
            )

        if df[required].isna().any().any():
            raise ValueError("Required data contains missing values.")

        if (df["amount_usd"] < 0).any():
            raise ValueError(
                "Negative transaction amounts require separate treatment."
            )

        if (df["outstanding_amount_usd"] < 0).any():
            raise ValueError("Invalid negative outstanding balance.")

        status = (
            df["match_status"]
            .astype(str)
            .str.strip()
            .str.upper()
        )
        unresolved = int((status != "MATCHED").sum())

        if unresolved > 0:
            raise ValueError(
                f"{unresolved} records are not reconciled. "
                "Complete manual review before generating reports."
            )

        # Use each business transaction once, not A + B combined.
        count = len(df)
        total = float(df["amount_usd"].sum())
        outstanding = float(
            df["outstanding_amount_usd"].sum()
        )

        if total <= 0:
            raise ValueError(
                "Total recorded amount must be positive."
            )

        if outstanding > total + 0.01:
            raise ValueError(
                "Outstanding payables exceed the recorded amount."
            )

        df["department_code"] = (
            df["department_code"].astype(str).str.strip()
        )
        df["supplier_name"] = (
            df["supplier_name"].astype(str).str.strip()
        )

        departments = (
            df.groupby("department_code")
            .agg(
                transactions=("amount_usd", "size"),
                amount_usd=("amount_usd", "sum")
            )
            .reset_index()
            .sort_values("amount_usd", ascending=False)
        )

        departments["share"] = (
            departments["amount_usd"] / total * 100
        )

        suppliers = (
            df.groupby("supplier_name", as_index=False)
            .agg(amount_usd=("amount_usd", "sum"))
            .sort_values("amount_usd", ascending=False)
        )

        unpaid = df[
            df["outstanding_amount_usd"] > 0
        ].copy()

        # Use the end of the reporting month, NOT today's date.
        periods = df["posting_date"].dt.to_period("M").unique()
        if len(periods) != 1:
            raise ValueError(
                "This version supports one reporting month per run."
            )

        reporting_period = periods[0]
        as_of = reporting_period.to_timestamp(how="end").normalize()
        reporting_month = as_of.strftime("%B %Y")

        unpaid["due_status"] = unpaid["due_date"].apply(
            lambda d: (
                "Overdue" if d < as_of
                else "Due within 30 days"
                if d <= as_of + pd.Timedelta(days=30)
                else "Future due"
            )
        )

        stats = {
            "count": count,
            "total": total,
            "outstanding": outstanding,
            "outstanding_ratio": outstanding / total * 100,
            "unresolved": unresolved
        }

        Path(word_path).parent.mkdir(
            parents=True, exist_ok=True
        )
        Path(ppt_path).parent.mkdir(
            parents=True, exist_ok=True
        )

        save_word(
            df, departments, unpaid,
            stats, reporting_month, word_path
        )

        save_ppt(
            departments, suppliers, unpaid,
            stats, reporting_month, ppt_path, as_of
        )

        return {
            "isGenerated": True,
            "wordPath": word_path,
            "pptPath": ppt_path,
            "errorMessage": ""
        }

    except Exception as e:
        return {
            "isGenerated": False,
            "wordPath": "",
            "pptPath": "",
            "errorMessage": str(e)
        }


if __name__ == "__main__":
    result = create_word_and_ppt()
    print(result)
