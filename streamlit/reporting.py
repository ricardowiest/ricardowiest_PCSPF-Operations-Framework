"""Generate a PDF using the same scoped calculations as the app."""

from datetime import datetime, timezone
from io import BytesIO
from xml.sax.saxutils import escape

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import engine as en

NAVY = colors.HexColor("#102b41")
TEAL = colors.HexColor("#087e78")
PALE = colors.HexColor("#eff5f7")

STYLES = {
    "title": ParagraphStyle("Title", fontName="Helvetica-Bold", fontSize=26, leading=30,
                            textColor=NAVY, spaceAfter=9, keepWithNext=True),
    "section": ParagraphStyle("Section", fontName="Helvetica-Bold", fontSize=14, leading=18,
                              textColor=TEAL, spaceBefore=12, spaceAfter=7, keepWithNext=True),
    "body": ParagraphStyle("Body", fontName="Helvetica", fontSize=9, leading=13,
                           textColor=NAVY, spaceAfter=6),
    "cell": ParagraphStyle("Cell", fontName="Helvetica", fontSize=8, leading=10, textColor=NAVY),
    "header": ParagraphStyle("Header", fontName="Helvetica-Bold", fontSize=8, leading=10,
                             textColor=colors.white),
}


def fmt(value, pattern=",.2f"):
    return "N/A" if pd.isna(value) else format(value, pattern)


def money(value):
    return "N/A" if pd.isna(value) else f"${value:,.2f}"


def build_report(view, equipment, full_tx, full_eq, review, reference, alternative, scope, qa, liters_per_gallon):
    output = BytesIO()
    story = []

    def paragraph(text, style="body"):
        story.append(Paragraph(escape(str(text)), STYLES[style]))

    def grid(headers, rows, widths):
        cells = [[Paragraph(escape(str(value)), STYLES["header"]) for value in headers]]
        cells += [[Paragraph(escape(str(value)), STYLES["cell"]) for value in row] for row in rows]
        table = Table(cells, colWidths=widths, repeatRows=1, hAlign="LEFT")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), NAVY),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, PALE]),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story.extend([table, Spacer(1, 7)])

    summary = en.metrics(view, alternative)
    paragraph("PCSPF | Operations results", "title")
    paragraph("Port-Corridor SME Performance Framework · Ricardo Lopes Wiest")
    label = "Synthetic reference" if reference else "My records"
    paragraph(f"{label} · Review date {review.isoformat()} · USD and U.S. short tons")
    timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M")
    paragraph(f"Generated {timestamp} UTC · {len(view)} of {len(full_tx)} shipment rows · "
              f"{len(equipment)} of {len(full_eq)} equipment rows")
    paragraph(scope[:1500])

    paragraph("Performance and financial overview", "section")
    grid(["Indicator", "Computed result"], [
        ("Shipments / valid workbook records", f"{summary['loads']} / {summary['valid']}"),
        ("Baseline ticket matches / rate", f"{summary['base_matches']} / {fmt(summary['base_rate'], '.1%')}"),
        ("Alternative ticket matches / rate", f"{fmt(summary['alt_matches'], ',.0f')} / {fmt(summary['alt_rate'], '.1%')}"),
        ("Baseline total / median (min)", f"{fmt(summary['base_total'], ',.0f')} / {fmt(summary['base_median'], ',.1f')}"),
        ("Alternative total / median (min)", f"{fmt(summary['alt_total'], ',.0f')} / {fmt(summary['alt_median'], ',.1f')}"),
        ("Constructed time difference (min)", fmt(summary["delta"], ",.0f")),
        ("Billed revenue", money(summary["revenue"])),
        ("Recorded direct costs", money(summary["cost"])),
        ("Direct contribution", money(summary["contribution"])),
    ], [280, 212])
    paragraph("The alternative scenario uses hypothetical durations. Direct contribution excludes fixed overhead, "
              "depreciation, taxes and interest.")

    paragraph("Direct costs by commodity", "section")
    grid(["Commodity", "Loads", "Short tons", "Billed", "Direct costs", "Contribution", "Margin"], [
        (row.commodity, fmt(row.shipments, ",.0f"), fmt(row.volume), money(row.billed),
         money(row.direct_cost), money(row.contribution), fmt(row.margin, ".1%"))
        for row in en.cost_model(view).itertuples()
    ], [109, 40, 58, 71, 71, 81, 62])

    paragraph("Dispatch analysis", "section")
    grid(["Commodity", "Loads", "Base min", "Alt min", "Base mean", "Alt mean", "Delta min", "Reduction"], [
        (row.commodity, fmt(row.loads, ",.0f"), fmt(row.base_total, ",.0f"), fmt(row.alt_total, ",.0f"),
         fmt(row.base_mean), fmt(row.alt_mean), fmt(row.delta, ",.0f"), fmt(row.reduction, ".1%"))
        for row in en.dispatch(view, alternative).itertuples()
    ], [111, 39, 49, 49, 56, 55, 59, 74])

    paragraph("Accounts receivable", "section")
    grid(["Status", "Records", "Billed USD"], [
        (row.receivable_status, fmt(row.loads, ",.0f"), money(row.billed))
        for row in en.receivables(view).itertuples()
    ], [215, 95, 182])
    ar = en.receivable_metrics(view)
    paragraph(f"Outstanding {money(ar['outstanding'])} · Overdue {money(ar['overdue'])} · "
              f"Mean paid collection time {fmt(ar['average_collection_days'])} days.")

    paragraph("Independent equipment and fuel", "section")
    eq = en.equipment_metrics(equipment)
    grid(["Indicator", "Computed result"], [
        ("Equipment records", eq["records"]), ("Operating hours", fmt(eq["hours"])),
        ("Utilization", fmt(eq["utilization"], ".1%")), ("Fuel volume (L)", fmt(eq["liters"])),
        ("Weighted fuel (L/hr)", fmt(eq["fuel_lph"])),
        ("Weighted fuel (US gal/hr)", fmt(eq["fuel_lph"] / liters_per_gallon)),
        ("Fuel cost", money(eq["fuel_cost"])),
    ], [280, 212])
    paragraph("Equipment costs are tracked independently of shipment costs.")

    paragraph("Full-ledger quality and control assessment", "section")
    grid(["Control", "Count"], [
        ("Original transaction integrity exceptions", full_tx.integrity.eq("CHECK").sum()),
        ("Duplicate shipment ID rows", full_tx.duplicate_id.sum()),
        ("Payments after review date", full_tx.as_of_warning.ne("").sum()),
        ("Original equipment integrity exceptions", full_eq.integrity.eq("CHECK").sum()),
        ("Shipment rows needing review", (~full_tx.eligible).sum()),
        ("Equipment rows needing review", (~full_eq.eligible).sum()),
    ], [350, 142])
    if qa is not None:
        paragraph(f"Original reference QA · {qa.result.eq('PASS').sum()} / {len(qa)} passed")
        grid(["Original test", "Observed", "Expected", "Result"], [
            (row.test, fmt(row.observed), fmt(row.expected), row.result) for row in qa.itertuples()
        ], [277, 76, 76, 63])
        paragraph("Scope of verification: internal calculations using the original synthetic reference.")
    else:
        paragraph("Results include records that pass validation. Download the Excel workbook for the individual rows needing review.")

    def footer(canvas, document):
        canvas.setStrokeColor(TEAL)
        canvas.line(60, 45, 552, 45)
        canvas.setFillColor(NAVY)
        canvas.setFont("Helvetica", 8)
        canvas.drawString(60, 32, "PCSPF | Port-Corridor SME Performance Framework")
        canvas.drawRightString(552, 32, f"Page {document.page}")

    document = SimpleDocTemplate(output, pagesize=letter, rightMargin=54, leftMargin=54, topMargin=45,
                                 bottomMargin=60, title="PCSPF Operations Results", author="Ricardo Lopes Wiest")
    document.build(story, onFirstPage=footer, onLaterPages=footer)
    return output.getvalue()
