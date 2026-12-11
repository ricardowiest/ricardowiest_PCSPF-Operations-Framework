"""PCSPF Streamlit entry point."""

import io
import json
import mimetypes
from datetime import date
from functools import partial

import fitz
import pandas as pd
import plotly.express as px
import streamlit as st

import data_entry as entry
import engine as en
import workbook as wb
from reporting import build_report

st.set_page_config(
    page_title="PCSPF | Operations Toolkit", page_icon="📊",
    layout="wide", initial_sidebar_state="auto",
)

COLORS = ["#087e78", "#405d83", "#a76513", "#7a5888"]
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
STYLE = """
<style>
.stMainBlockContainer {max-width: 1440px; padding-top: 2.5rem;}
.pcspf-banner {background: radial-gradient(ellipse at top right,#1a5c5b,transparent 58%),
    linear-gradient(120deg,#102b41,#163b4e); color:#fff; border:1px solid #1e5661;
    border-radius:1rem; padding:clamp(1.2rem,4vw,2.5rem); margin:0 0 .35rem; }
.pcspf-banner h1 {font-size:clamp(1.9rem,4vw,3rem); line-height:1.12;
    letter-spacing:-.04em; color:#fff; padding:.2rem 0 .5rem;}
.pcspf-banner p {font-size:1.06rem; color:#d6e9ed; margin:0;}
.pcspf-banner small {color:#99ddd3; font-weight:650;}
[data-testid="stMetric"] {border:1px solid #cfdde5; border-radius:.8rem;
    padding:.9rem 1rem; background:rgba(100,147,170,.08);}
[data-testid="stMetricValue"] {font-size:clamp(1.33rem,2.15vw,2.1rem);}
[data-testid="stMetricLabel"] p {white-space:normal;}
@media (max-width:560px) {
    .stMainBlockContainer {padding-top:4rem;}
    .stMain [data-testid="stHorizontalBlock"]:has(> div [data-testid="stMetric"]) {
        display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:.55rem;
    }
    .stMain [data-testid="stHorizontalBlock"]:has(> div [data-testid="stMetric"]) > div {
        width:auto; min-width:0;
    }
    [data-testid="stMetric"] {padding:.65rem;}
}
</style>
"""

LABELS = {
    "base_minutes": "Baseline turnaround (min)", "alt_minutes": "Alternative turnaround (min)",
    "match_base": "Baseline match (0/1)", "match_alt": "Alternative match (0/1)",
    "base_mean": "Baseline mean (min)", "alt_mean": "Alternative mean (min)",
    "base_total": "Baseline total (min)", "alt_total": "Alternative total (min)",
    "delta": "Constructed difference (min)", "delta_minutes": "Constructed difference (min)",
    "reduction": "Duration reduction", "fuel_lph": "Fuel (L/hr)", "fuel_gph": "Fuel (US gal/hr)",
    "fuel_rate": "Fuel rate (USD/L)", "fuel_cost": "Fuel cost (USD)", "fuel_cost_per_ton": "Fuel cost (USD/ton)",
    "id_status": "Shipment ID uniqueness", "integrity": "Workbook integrity",
    "eligible": "Eligible for custom analytics", "quantity_tons": "Quantity (short tons)",
    "volume": "Volume (short tons)", "contribution_per_ton": "Contribution (USD/ton)",
    "billed": "Billed (USD)", "billed_revenue": "Billed revenue (USD)", "margin": "Contribution margin",
    "direct_cost": "Direct cost (USD)", "contribution": "Contribution (USD)",
    "material": "Material (USD)", "freight": "Freight (USD)", "other": "Other direct (USD)",
    "as_of_warning": "Review-date warning",
}


@st.cache_data
def load_reference():
    return wb.read_inputs()


@st.cache_data
def load_workbook_text():
    return wb.source_text()


@st.cache_data
def document_page(content, page):
    with fitz.open(stream=content, filetype="pdf") as document:
        pixmap = document[page - 1].get_pixmap(matrix=fitz.Matrix(1.5, 1.5))
        return pixmap.tobytes("png")


def fmt(value, pattern=",.0f"):
    return "—" if pd.isna(value) else format(value, pattern)


def usd(value):
    return "—" if pd.isna(value) else f"${value:,.2f}"


def kpis(items):
    for column, (label, value) in zip(st.columns(len(items)), items):
        column.metric(label, value)


def table(data, name, *, export=True, height="auto", csv_label="Export CSV"):
    config = {}
    for column in data:
        label = LABELS.get(column, column.replace("_", " ").title())
        if column == "product":
            config[column] = None
        elif column in {"margin", "utilization", "reduction"}:
            config[column] = st.column_config.NumberColumn(label, format="percent")
        elif pd.api.types.is_float_dtype(data[column]):
            config[column] = st.column_config.NumberColumn(label, format="%.2f")
        else:
            config[column] = st.column_config.Column(label)
    st.dataframe(data, hide_index=True, width="stretch", column_config=config, height=height)
    if export:
        st.download_button(csv_label, en.csv_bytes(data.drop(columns="product", errors="ignore")),
                           file_name=f"{name}.csv", mime="text/csv", key=f"csv_{name}", on_click="ignore")


def chart(figure, key):
    figure.update_layout(
        height=320, margin=dict(l=12, r=14, t=18, b=12),
        legend=dict(title_text="", orientation="h", y=-0.2, x=0),
    )
    st.plotly_chart(figure, width="stretch", key=key, config={"displaylogo": False})


def comparison(data, columns, measure, key, category="commodity", names=("Baseline", "Alternative")):
    selected = data.loc[data.loads.gt(0)] if "loads" in data else data
    if selected.empty:
        st.caption("No records match the current filters.")
        return
    long = selected.melt(id_vars=category, value_vars=columns, var_name="scenario", value_name=measure)
    long["scenario"] = long.scenario.map(dict(zip(columns, names)))
    chart(px.bar(long, x=category, y=measure, color="scenario", barmode="group",
                 color_discrete_sequence=COLORS, labels={category: category.replace("_", " ").title()}), key)


def subset(data, filters):
    mask = pd.Series(True, index=data.index)
    for column, values in filters.items():
        if values:
            mask &= data[column].isin(values)
    return data.loc[mask]


def select_values(ui, data, column, label, key):
    return ui.multiselect(label, sorted(data[column].dropna().unique().tolist()), key=key,
                          placeholder="All")


def filter_dates(ui, data, column, label, key):
    dates = data[column].dropna().dt.date
    if dates.empty:
        return data, None
    bounds = (dates.min(), dates.max())
    picked = ui.date_input(label, value=bounds, min_value=bounds[0], max_value=bounds[1], key=key)
    if len(picked) != 2:
        ui.caption("Choose an end date to apply the range.")
        return data, None
    return data.loc[data[column].dt.date.between(*picked)], (picked if picked != bounds else None)


def record_upload():
    with st.expander("Import from a file"):
        source_format = st.radio("Import format", ["Excel workbook", "CSV ledgers"], horizontal=True)
        with st.form("import_records"):
            if source_format == "Excel workbook":
                file = st.file_uploader("PCSPF workbook", type="xlsx", max_upload_size=15)
            else:
                uploads = {
                    kind: st.file_uploader(f"{label} CSV", type="csv", max_upload_size=15)
                    for kind, label in (("shipment", "Shipments"), ("equipment", "Equipment"))
                }
            replace = st.checkbox("Replace the records in the uploaded ledgers")
            submitted = st.form_submit_button("Import records")
    if not submitted:
        return
    try:
        if source_format == "Excel workbook":
            incoming = dict(zip(entry.LEDGER_FIELDS, wb.read_inputs(file.getvalue()))) if file else {}
        else:
            incoming = {kind: en.read_csv(upload.getvalue(), entry.LEDGER_FIELDS[kind])
                        for kind, upload in uploads.items() if upload is not None}
        if not incoming:
            st.info("Choose at least one file to import.")
            return
        entry.import_records(incoming, replace=replace)
        st.session_state["import_notice"] = "File imported. Review and edit its records below."
        st.rerun()
    except ValueError as error:
        st.error(str(error))


def page_entry():
    st.markdown("""<div class="pcspf-banner">
    <small>Port-Corridor SME Performance Framework</small>
    <h1>Enter your data</h1>
    <p>Add shipments and equipment. Results update when records pass validation.</p>
    </div>""", unsafe_allow_html=True)
    if reference:
        st.info("Select **My records** in the sidebar to start entering your own data.")
        st.page_link(pages["overview"], label="View the synthetic reference dashboard")
        return

    st.caption("Changes are saved as you leave each field. Download the Excel workbook to keep a copy and resume later.")
    if notice := st.session_state.pop("import_notice", ""):
        st.success(notice)
    record_upload()

    shipments, equipment = st.tabs(["Shipments", "Equipment"], key="entry_tab", on_change="rerun")
    with shipments:
        if shipments.open:
            st.caption("Enter 0 for any cost or fuel volume that does not apply. Leave Paid date blank for unpaid shipments.")
            entry.render_editor("shipment", tx, alternative=alternative)
    with equipment:
        if equipment.open:
            st.caption("Enter operating hours, volume and fuel for each equipment period.")
            entry.render_editor("equipment", eq)

    st.divider()
    st.subheader("Download your results")
    st.caption("The PDF summarizes validated results and review counts. Excel also includes your editable inputs and the rows that need review.")
    report_downloads()
    st.page_link(pages["overview"], label="Open dashboard", icon=":material/dashboard:")


def page_start():
    st.title("Start here")
    start = texts["START HERE"]
    for row_index in (4, 8, 12, 16, 20, 24, 28, 32):
        label, _, _, description = start[row_index][:4]
        st.markdown(f"**{label.title()}**  \n{description}")
    st.info(start[38][0])
    st.page_link(pages["entry"], label="Open data entry", icon=":material/edit_note:")
    st.caption("Select Synthetic reference in the sidebar to run the original QA checks.")
    st.page_link(pages["qa"], label="Open quality assurance", icon=":material/fact_check:")
    st.page_link(pages["reports"], label="Open reports and original documents", icon=":material/description:")


def dashboard_rows(summary):
    return pd.DataFrame([
        ("Total baseline turnaround (min)", summary["base_total"]),
        ("Total alternative turnaround (min)", summary["alt_total"]),
        ("Difference in total duration (min)", summary["delta"]),
        ("Median baseline turnaround (min)", summary["base_median"]),
        ("Median alternative turnaround (min)", summary["alt_median"]),
        ("Baseline matching records", summary["base_matches"]),
        ("Alternative matching records", summary["alt_matches"]),
        ("Recorded billed amount (USD)", summary["revenue"]),
        ("Total direct costs (USD)", summary["cost"]),
        ("Contribution (USD)", summary["contribution"]),
        ("Data integrity review flags", summary["flags"]),
        ("Duplicate shipment ID flags", summary["duplicates"]),
    ], columns=["Indicator", "Value"])


def page_overview():
    st.markdown("""<div class="pcspf-banner">
    <small>Port-Corridor SME Performance Framework</small>
    <h1>Operations dashboard</h1>
    <p>Review shipment performance, direct costs, receivables and equipment.</p>
    </div>""", unsafe_allow_html=True)
    if view.empty and eview.empty:
        with st.container(border=True):
            if valid_tx.empty and valid_eq.empty:
                st.subheader("Your dashboard is ready for data")
                st.write("Enter a shipment or equipment record. Once it passes validation, its results appear here.")
                st.page_link(pages["entry"], label="Enter a record", icon=":material/edit_note:")
            else:
                st.subheader("No records match the current filters")
                st.write("Adjust the dataset filters to review your results.")
        return

    if not view.empty:
        receivables = en.receivable_metrics(view)
        kpis([
            ("Shipments", fmt(m["loads"])), ("Billed revenue", usd(m["revenue"])),
            ("Direct contribution", usd(m["contribution"])), ("Outstanding receivables", usd(receivables["outstanding"])),
        ])
        kpis([
            ("Baseline ticket match", fmt(m["base_rate"], ".1%")),
            ("Alternative ticket match", fmt(m["alt_rate"], ".1%")),
            ("Baseline median (min)", fmt(m["base_median"], ",.1f")), ("Direct costs", usd(m["cost"])),
        ])
        left, right = st.columns(2)
        with left.container(border=True):
            st.subheader("Average dispatch time")
            columns = ["base_mean", "alt_mean"] if alternative else ["base_mean"]
            comparison(en.dispatch(view, alternative).iloc[:-1], columns, "Minutes", "overview_dispatch")
        with right.container(border=True):
            st.subheader("Ticket reconciliation")
            matches = pd.DataFrame([
                ("Baseline", m["base_matches"], m["loads"] - m["base_matches"]),
                ("Alternative", m["alt_matches"], m["loads"] - m["alt_matches"]),
            ][:2 if alternative else 1], columns=["Scenario", "Matched", "Unmatched"])
            chart(px.bar(matches, x="Scenario", y=["Matched", "Unmatched"], barmode="stack",
                         color_discrete_sequence=COLORS, labels={"value": "Shipments"}), "overview_matches")
        with st.expander("Workbook scenario totals"):
            table(dashboard_rows(m), "dashboard")

    if not eview.empty:
        st.subheader("Equipment & fuel")
        stats = en.equipment_metrics(eview)
        kpis([
            ("Equipment periods", fmt(stats["records"])), ("Operating hours", fmt(stats["hours"], ",.1f")),
            ("Equipment utilization", fmt(stats["utilization"], ".1%")), ("Fuel cost", usd(stats["fuel_cost"])),
        ])

    st.subheader("Full-ledger control alerts")
    kpis([
        ("Valid workbook records", fmt(m["valid"])),
        ("Workbook integrity flags", fmt(tx.integrity.eq("CHECK").sum())),
        ("Duplicate shipment ID rows", fmt(tx.duplicate_id.sum())),
        ("Payments after review date", fmt(tx.as_of_warning.ne("").sum())),
    ])
    if reference and tx.as_of_warning.ne("").any():
        st.caption("The workbook counts every dated payment as PAID. Review-date warnings are shown on the QA page.")


def control_rows():
    original = texts["CONTROL"]
    return pd.DataFrame([
        (original[5][0], original[5][1] if reference else "MY RECORDS"),
        (original[6][0], review.isoformat()),
        (original[7][0], f"{liters_per_gallon:.12g}"),
        (original[8][0], str(original[8][1])),
        (original[9][0], original[9][1]),
        (original[10][0], original[10][1] if reference else "Custom dataset · unvalidated"),
        (original[11][0], original[11][1]),
        ("Alternative scenario", "Enabled" if alternative else "Disabled"),
        ("Currency", "USD"),
    ], columns=["Control", "Value"])


def page_control():
    st.title("Control center")
    table(control_rows(), "controls")
    st.caption("The illustrative fuel price is a reference assumption. Equipment costs use the rate in each row.")
    st.subheader("Import templates")
    for label, fields in (("Shipment", wb.TX_FIELDS), ("Equipment", wb.EQ_FIELDS)):
        st.download_button(f"{label} CSV template", en.csv_bytes(pd.DataFrame(columns=fields)),
                           f"{label.lower()}_template.csv", mime="text/csv", on_click="ignore")
    st.download_button("Excel input template", wb.write_tables({
        "TRANSACTIONS": pd.DataFrame(columns=wb.TX_FIELDS), "EQUIPMENT LOG": pd.DataFrame(columns=wb.EQ_FIELDS),
    }), "PCSPF_input_template.xlsx", mime=XLSX, on_click="ignore")
    st.write("Open **Data entry** to fill in records or import CSV ledgers or a PCSPF workbook. Use ISO dates and "
             "timestamps in one consistent time zone for files. Enter one row per completed shipment.")
    st.caption("Workbook commodity list · " + " · ".join(en.PRODUCTS))
    with st.expander("Reference workbook identity"):
        st.json(json.loads((wb.ROOT / "streamlit" / "provenance.json").read_text(encoding="utf-8")))


def page_shipments():
    st.title("Shipments & reconciliation")
    kpis([
        ("Baseline matches", fmt(m["base_matches"])), ("Baseline match rate", fmt(m["base_rate"], ".1%")),
        ("Alternative matches", fmt(m["alt_matches"])), ("Alternative match rate", fmt(m["alt_rate"], ".1%")),
    ])
    filters = st.columns(2)
    modes = ["All tickets", "Baseline unmatched"]
    if alternative:
        modes += ["Alternative unmatched", "Either scenario unmatched"]
    mode = filters[0].selectbox("Ticket status", modes)
    query = filters[1].text_input("Find a shipment or ticket ID")
    rows = view
    if mode == "Baseline unmatched":
        rows = rows.loc[rows.match_base.eq(0)]
    elif mode == "Alternative unmatched":
        rows = rows.loc[rows.match_alt.eq(0)]
    elif mode == "Either scenario unmatched":
        rows = rows.loc[rows.match_base.eq(0) | rows.match_alt.eq(0)]
    if query:
        rows = rows.loc[
            rows.shipment_id.str.contains(query, case=False, regex=False)
            | rows.load_ticket_id.str.contains(query, case=False, regex=False)
        ]
    compact, full = st.tabs(["Reconciliation", "All source and calculated fields"])
    with compact:
        table(rows[["shipment_id", "service_date", "commodity", "load_ticket_id", "invoice_ref_base",
                    "invoice_ref_alt", "match_base", "match_alt", "base_minutes", "alt_minutes", "integrity"]],
              "reconciliation", height=420)
    with full:
        table(rows[wb.TX_FIELDS + wb.TX_OUTPUTS + ["integrity_issues", "as_of_warning", "eligible"]],
              "shipments_calculated", height=420)
    st.caption(f"{len(rows):,} matching shipment rows")


def page_equipment():
    st.title("Equipment & fuel")
    metrics = en.equipment_metrics(eview)
    kpis([
        ("Equipment periods", fmt(metrics["records"])), ("Operating hours", fmt(metrics["hours"], ",.1f")),
        ("Utilization", fmt(metrics["utilization"], ".1%")), ("Fuel cost", usd(metrics["fuel_cost"])),
    ])
    kpis([
        ("Fuel volume (L)", fmt(metrics["liters"], ",.1f")),
        ("Weighted fuel (L/hr)", fmt(metrics["fuel_lph"], ",.2f")),
        ("Weighted fuel (US gal/hr)", fmt(metrics["fuel_lph"] / liters_per_gallon, ",.2f")),
    ])
    if not eview.empty:
        assets = eview.groupby("asset_id", as_index=False).agg(liters=("fuel_liters", "sum"), hours=("total_hours", "sum"))
        assets["Fuel (L/hr)"] = en.ratio(assets.liters, assets.hours)
        chart(px.bar(assets, x="asset_id", y="Fuel (L/hr)", color_discrete_sequence=COLORS,
                     labels={"asset_id": "Equipment asset"}), "equipment")
    table(eview[wb.EQ_FIELDS + wb.EQ_OUTPUTS + ["integrity_issues"]], "equipment_calculated")
    st.caption("Equipment costs are tracked independently of shipment costs.")


def page_cost():
    st.title("Direct-cost model")
    costs = en.cost_model(view)
    total = costs.iloc[-1]
    kpis([
        ("Billed revenue", usd(total.billed)), ("Total direct costs", usd(total.direct_cost)),
        ("Direct contribution", usd(total.contribution)), ("Contribution margin", fmt(total.margin, ".1%")),
    ])
    breakdown = costs.iloc[:-1].rename(columns={name: name.title() for name in ("material", "freight", "other")})
    left, right = st.columns(2)
    with left:
        st.subheader("Contribution by commodity")
        chart(px.bar(breakdown, x="commodity", y="contribution", color_discrete_sequence=COLORS,
                     labels={"commodity": "Commodity", "contribution": "Contribution (USD)"}), "cost_contribution")
    with right:
        st.subheader("Direct cost breakdown")
        chart(px.bar(breakdown, x="commodity", y=["Material", "Freight", "Other"], barmode="stack",
                     color_discrete_sequence=COLORS, labels={"commodity": "Commodity", "value": "USD"}), "cost")
    table(costs, "direct_cost")
    st.caption("Direct contribution uses recorded shipment costs and excludes overhead, depreciation, interest and taxes.")


def page_dispatch():
    st.title("Dispatch analysis")
    dispatch = en.dispatch(view, alternative)
    kpis([
        ("Baseline total (min)", fmt(m["base_total"])), ("Alternative total (min)", fmt(m["alt_total"])),
        ("Constructed difference (min)", fmt(m["delta"])), ("Duration reduction", fmt(dispatch.iloc[-1].reduction, ".2%")),
    ])
    chart_mode = st.radio("Dispatch chart", ["Mean turnaround", "Total turnaround"], horizontal=True)
    base, alt = ("base_mean", "alt_mean") if chart_mode == "Mean turnaround" else ("base_total", "alt_total")
    comparison(dispatch.iloc[:-1], [base, alt] if alternative else [base], "Minutes", "dispatch_comparison")
    table(dispatch, "dispatch")
    if not view.empty:
        st.subheader("Baseline turnaround distribution")
        chart(px.histogram(view, x="base_minutes", color_discrete_sequence=COLORS,
                           labels={"base_minutes": "Baseline turnaround (min)"}), "dispatch_distribution")
    st.caption("The reference alternative is constructed. Aggregate dispatch differences sum record-level durations.")


def page_receivables():
    st.title("Accounts receivable")
    st.caption(f"Review date · {review.isoformat()}")
    summary = en.receivables(view)
    ar = en.receivable_metrics(view)
    kpis([
        ("Outstanding billed", usd(ar["outstanding"])), ("Overdue billed", usd(ar["overdue"])),
        ("Mean paid collection days", fmt(ar["average_collection_days"], ",.2f")),
    ])
    chart(px.bar(summary.iloc[:-1], x="receivable_status", y="billed", color="receivable_status",
                 color_discrete_sequence=COLORS, labels={"receivable_status": "Status", "billed": "Billed USD"}),
          "receivables")
    summary["interpretation"] = ["Paid date is present.", "Unpaid and due on or after the review date.",
                                 "Unpaid and due before the review date.", "Total across statuses."]
    table(summary, "receivables_summary")
    status = st.selectbox("Receivable status", ["All statuses", *en.AR_STATUSES])
    rows = view if status == "All statuses" else view.loc[view.receivable_status.eq(status)]
    export_status = "all" if status == "All statuses" else status.lower()
    table(rows[["shipment_id", "commodity", "invoice_date", "due_date", "paid_date", "billed_revenue",
                "receivable_status", "days_past_due", "collection_days", "as_of_warning"]], "receivables_detail",
          csv_label=f"Export {export_status} receivables CSV")
    st.caption(f"Receivables in view · {len(rows):,}")
    st.caption("Mean paid collection time measures payment lag. DSO requires a separate credit-sales denominator.")


def page_qa():
    st.title("Quality assurance")
    st.caption("Checks use the full dataset, regardless of the current filters.")
    if reference:
        passed = int(qa.result.eq("PASS").sum())
        (st.success if passed == len(qa) else st.error)(f"{passed} / {len(qa)} original checks passed")
        table(qa, "reference_qa")
    else:
        st.info("The checks below cover your records. Select Synthetic reference to run the 13 original workbook checks.")
    bad = tx.loc[~tx.eligible]
    equipment_bad = eq.loc[~eq.eligible]
    kpis([("Shipment review rows", fmt(len(bad))), ("Duplicate shipment rows", fmt(tx.duplicate_id.sum())),
          ("Equipment review rows", fmt(len(equipment_bad)))])
    st.subheader("Shipment exceptions")
    table(bad[["shipment_id", "service_date", "commodity", "integrity", "id_status", "paid_date",
               "as_of_warning", "integrity_issues"]], "shipment_exceptions")
    st.subheader("Equipment exceptions")
    table(equipment_bad[["record_id", "period_start", "asset_id", "integrity", "integrity_issues"]],
          "equipment_exceptions")


def page_dictionary():
    st.title("Data dictionary")
    rows = texts["DATA DICTIONARY"]
    table(pd.DataFrame([row[:6] for row in rows[6:] if row and row[0]], columns=rows[5][:6]), "data_dictionary")
    st.caption("The original dictionary describes the days-past-due date as the earlier date. Formula AI uses the paid "
               "date when present and the review date for unpaid rows. The app follows the original formula.")


def page_technical():
    st.title("Technical notes")
    with st.expander("Original formula reference"):
        st.caption("Repeated ledger and commodity formulas are shown using their first source row.")
        table(wb.formula_reference(), "original_formulas")
    for row in texts["TECHNICAL NOTES"][4:]:
        if row and row[0]:
            st.markdown(f"**{row[0]}**  \n{row[2]}")


def page_changes():
    st.title("Change log")
    rows = texts["CHANGE LOG"]
    changes = pd.DataFrame([row[:6] for row in rows[6:8]], columns=rows[5][:6])
    changes["Date"] = pd.to_datetime(changes["Date"], format="mixed").dt.date
    table(changes, "original_change_log")
    st.caption(rows[10][0])
    st.subheader("Streamlit edition 1.0")
    st.write("Python implementation of the corrected workbook, with interactive analysis, import controls, "
             "data exports, PDF reporting and automated verification.")
    st.caption("Project author · Ricardo Lopes Wiest")


def result_tables():
    overview = pd.concat([
        pd.DataFrame([("Shipments", m["loads"]), ("Baseline ticket match rate", m["base_rate"]),
                      ("Alternative ticket match rate", m["alt_rate"]), ("Valid workbook records", m["valid"])],
                     columns=["Indicator", "Value"]),
        dashboard_rows(m),
    ], ignore_index=True)
    tables = {
        "Controls": control_rows(), "Overview": overview,
        "TRANSACTIONS": raw_tx, "EQUIPMENT LOG": raw_eq,
        "Calculated shipments": view.drop(columns="product"), "Calculated equipment": eview,
        "Direct costs": en.cost_model(view), "Dispatch": en.dispatch(view, alternative),
        "Receivables": en.receivables(view),
        "Receivable indicators": pd.DataFrame([{"review_date": review.isoformat(), **en.receivable_metrics(view)}]),
        "Shipment exceptions": tx.loc[~tx.eligible].drop(columns="product"),
        "Equipment exceptions": eq.loc[~eq.eligible],
    }
    if reference:
        tables["Reference QA"] = qa
    return tables


def report_downloads():
    left, right = st.columns(2)
    empty = raw_tx.empty and raw_eq.empty
    pdf = partial(build_report, view, eview, tx, eq, review, reference, alternative, scope, qa, liters_per_gallon)
    left.download_button("Download PDF report", pdf, "PCSPF_operations_results.pdf", "application/pdf",
                         icon=":material/download:", type="primary", on_click="ignore", disabled=empty)
    right.download_button("Download Excel workbook", lambda: wb.write_tables(result_tables()),
                          "PCSPF_operations_results.xlsx", XLSX, icon=":material/download:",
                          on_click="ignore", disabled=empty)


def page_reports():
    st.title("Reports & documents")
    st.caption("Reports use the current shipment and equipment filters. QA covers the full input ledgers.")
    report_downloads()
    st.subheader("Original document reader")
    pdfs = {label: path for label, path in wb.DOCUMENTS.items() if path.suffix == ".pdf"}
    choice = st.selectbox("Document", list(pdfs))
    content = pdfs[choice].read_bytes()
    with fitz.open(stream=content, filetype="pdf") as original:
        page_count = len(original)
    number = st.number_input("Page", 1, page_count, 1, step=1, key=f"pdf_page_{choice}")
    st.image(io.BytesIO(document_page(content, number)), caption=f"{choice} · Page {number} of {page_count}",
             width="stretch")
    with st.expander("Download the original files", expanded=True):
        for label, path in wb.DOCUMENTS.items():
            mime = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
            st.download_button(label, path.read_bytes(), path.name, mime=mime, on_click="ignore")


pages = {
    "entry": st.Page(page_entry, title="Data entry", icon=":material/edit_note:", default=True),
    "overview": st.Page(page_overview, title="Dashboard", icon=":material/dashboard:", url_path="overview"),
    "shipments": st.Page(page_shipments, title="Shipments", icon=":material/local_shipping:"),
    "equipment": st.Page(page_equipment, title="Equipment & fuel", icon=":material/precision_manufacturing:"),
    "cost": st.Page(page_cost, title="Direct-cost model", icon=":material/payments:"),
    "dispatch": st.Page(page_dispatch, title="Dispatch analysis", icon=":material/timer:"),
    "receivables": st.Page(page_receivables, title="Receivables", icon=":material/receipt_long:"),
    "control": st.Page(page_control, title="Control center", icon=":material/tune:"),
    "qa": st.Page(page_qa, title="Quality assurance", icon=":material/fact_check:"),
    "reports": st.Page(page_reports, title="Reports & documents", icon=":material/description:"),
    "start": st.Page(page_start, title="Start here", icon=":material/flag:"),
    "dictionary": st.Page(page_dictionary, title="Data dictionary", icon=":material/table_chart:"),
    "technical": st.Page(page_technical, title="Technical notes", icon=":material/functions:"),
    "changes": st.Page(page_changes, title="Change log", icon=":material/history:"),
}
page = st.navigation({
    "Operations": [pages[key] for key in ("entry", "overview", "shipments", "equipment", "cost", "dispatch", "receivables")],
    "Controls & reports": [pages[key] for key in ("control", "qa", "reports")],
    "Reference library": [pages[key] for key in ("start", "dictionary", "technical", "changes")],
}, expanded=True)

st.markdown(STYLE, unsafe_allow_html=True)
st.sidebar.header("PCSPF")
st.sidebar.caption("Operations toolkit · Ricardo Lopes Wiest")
mode = st.sidebar.radio("Dataset", ["My records", "Synthetic reference"])
reference = mode == "Synthetic reference"
filter_key = "reference" if reference else "my_records"
texts = load_workbook_text()
if reference:
    raw_tx, raw_eq = load_reference()
    review = date.fromisoformat(en.AS_OF)
    alternative = True
    liters_per_gallon = en.LITERS_PER_GALLON
else:
    st.sidebar.caption("Use synthetic or anonymized records in this hosted workspace.")
    review = st.sidebar.date_input("Review date", value=date.today())
    alternative = st.sidebar.checkbox("Enable hypothetical alternative")
    liters_per_gallon = st.sidebar.number_input("Liters per U.S. gallon", min_value=0.01, max_value=100.0,
                                               value=en.LITERS_PER_GALLON, format="%.9f")
    raw_tx = entry.active_rows(entry.ledger("shipment"))
    raw_eq = entry.active_rows(entry.ledger("equipment"))

tx = en.transactions(raw_tx, review, alternative, liters_per_gallon).set_axis(raw_tx.index)
eq = en.equipment(raw_eq, liters_per_gallon).set_axis(raw_eq.index)
valid_tx = tx if reference else tx.loc[tx.eligible]
valid_eq = eq if reference else eq.loc[eq.eligible]
qa = en.reference_qa(tx, eq, texts["QA TESTS"]) if reference else None
st.caption(f"{mode}  •  Review date {review.isoformat()}  •  USD and U.S. short tons")

view, eview = valid_tx, valid_eq
scope_parts = []
if page.url_path != pages["entry"].url_path:
    with st.expander("Dataset filters"):
        shipment_panel, equipment_panel = st.tabs(["Shipments", "Equipment"])
        commodities = select_values(shipment_panel, valid_tx, "product", "Commodity", f"{filter_key}_commodity")
        shipment_assets = select_values(shipment_panel, valid_tx, "asset_id", "Shipment asset",
                                        f"{filter_key}_shipment_asset")
        dated_tx, service_range = filter_dates(shipment_panel, valid_tx, "service_date", "Shipment service dates",
                                              f"{filter_key}_shipment_period")
        view = subset(dated_tx, {"product": commodities, "asset_id": shipment_assets})
        equipment_assets = select_values(equipment_panel, valid_eq, "asset_id", "Equipment asset",
                                         f"{filter_key}_equipment_asset")
        classes = select_values(equipment_panel, valid_eq, "equipment_class", "Equipment class",
                                f"{filter_key}_equipment_class")
        dated_eq, equipment_range = filter_dates(equipment_panel, valid_eq, "period_start", "Equipment periods",
                                                f"{filter_key}_equipment_period")
        eview = subset(dated_eq, {"asset_id": equipment_assets, "equipment_class": classes})
    st.caption(f"{len(view):,} of {len(tx):,} shipment rows  •  {len(eview):,} of {len(eq):,} equipment rows in scope")
    if not reference and (len(tx) > len(valid_tx) or len(eq) > len(valid_eq)):
        st.warning("Rows needing review are excluded from results and listed under Quality assurance.")
    for label, values in (("Commodities", commodities), ("Shipment assets", shipment_assets),
                          ("Service dates", service_range), ("Equipment assets", equipment_assets),
                          ("Equipment classes", classes), ("Equipment periods", equipment_range)):
        if values:
            scope_parts.append(f"{label}: {', '.join(map(str, values))}")
scope = " | ".join(scope_parts) if scope_parts else "Scope: all eligible shipment and equipment records"
m = en.metrics(view, alternative)
page.run()
st.divider()
st.caption("PCSPF · Port-Corridor SME Performance Framework · Ricardo Lopes Wiest")
