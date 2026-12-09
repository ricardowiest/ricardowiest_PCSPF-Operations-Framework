"""Session-only records, editable fields, and validation feedback for data entry."""

from datetime import datetime
from math import isfinite

import pandas as pd
import streamlit as st

import engine as en
import workbook as wb


LEDGER_FIELDS = {"shipment": wb.TX_FIELDS, "equipment": wb.EQ_FIELDS}
ENTRY_LABELS = {
    "shipment_id": "Shipment ID",
    "record_id": "Record ID",
    "asset_id": "Asset ID",
    "service_date": "Service date",
    "period_start": "Period start",
    "quantity_tons": "Quantity (short tons)",
    "load_ticket_id": "Load ticket ID",
    "invoice_ref_base": "Baseline invoice ticket",
    "invoice_ref_alt": "Alternative invoice ticket",
    "arrival": "Arrival date and time",
    "departure_base": "Baseline departure date and time",
    "departure_alt": "Alternative departure date and time",
    "quoted_rate": "Quoted rate (USD/ton)",
    "billed_revenue": "Billed revenue (USD)",
    "invoice_date": "Invoice date",
    "due_date": "Due date",
    "material_cost": "Material cost (USD)",
    "freight_cost": "Freight cost (USD)",
    "other_direct_cost": "Other direct cost (USD)",
    "fuel_liters": "Fuel (L)",
    "equipment_hours": "Equipment hours",
    "paid_date": "Paid date (optional)",
    "tons_handled": "Tons handled (short tons)",
    "fuel_rate": "Fuel rate (USD/L)",
    "other_variable_cost": "Other variable cost (USD)",
    "source_note": "Notes (optional)",
    "note": "Notes (optional)",
}
NUMERIC_FIELDS = set(en.TX_NUM + en.EQ_NUM)
TIMESTAMP_FIELDS = {"arrival", "departure_base", "departure_alt"}
DATE_FIELDS = set(en.TX_DATE + ["period_start"]) - TIMESTAMP_FIELDS
OPTIONAL_FIELDS = {"paid_date", "source_note", "note"}
ALTERNATIVE_FIELDS = {"invoice_ref_alt", "departure_alt"}
SHIPMENT_SECTIONS = [
    ("Shipment details", [("shipment_id", "service_date", "commodity"), ("asset_id", "quantity_tons")]),
    ("Tickets & dispatch", [("load_ticket_id", "invoice_ref_base"), ("arrival", "departure_base")]),
    ("Billing", [("quoted_rate", "billed_revenue"), ("invoice_date", "due_date", "paid_date")]),
    ("Direct costs & fuel", [("material_cost", "freight_cost", "other_direct_cost"),
                            ("fuel_liters", "equipment_hours"), ("source_note",)]),
]
EQUIPMENT_SECTIONS = [
    ("Equipment details", [("record_id", "asset_id"), ("period_start", "equipment_class")]),
    ("Hours & volume", [("productive_hours", "idle_hours", "tons_handled")]),
    ("Fuel & variable costs", [("fuel_liters", "fuel_rate", "other_variable_cost"), ("note",)]),
]


def empty_row(kind):
    return dict.fromkeys(LEDGER_FIELDS[kind], "")


def ledger(kind):
    key = f"ledger_{kind}"
    if key not in st.session_state:
        st.session_state[key] = pd.DataFrame([empty_row(kind)], columns=LEDGER_FIELDS[kind])
    return st.session_state[key]


def active_rows(rows):
    """Keep partial records and discard rows that have no input values."""
    return rows.loc[rows.apply(lambda column: column.str.strip().ne("")).any(axis=1)]


def selection_key(kind):
    return f"selected_{kind}_{st.session_state.get(f'ledger_version_{kind}', 0)}"


def add_record(kind):
    rows = ledger(kind)
    sequence = f"last_row_{kind}"
    row_id = max(max(rows.index, default=-1), st.session_state.get(sequence, -1)) + 1
    st.session_state[sequence] = row_id
    rows.loc[row_id] = empty_row(kind)
    st.session_state[selection_key(kind)] = row_id


def remove_record(kind):
    rows = ledger(kind)
    selection = selection_key(kind)
    rows.drop(st.session_state[selection], inplace=True)
    if rows.empty:
        add_record(kind)
    st.session_state[selection] = rows.index[-1]


def save_input(kind, row_id, field, widget_key):
    value = st.session_state[widget_key]
    if isinstance(value, datetime):
        value = value.isoformat(sep=" ")
    text = "" if value is None else str(value).strip()
    if en.INVALID_CELL_TEXT.search(text):
        st.session_state[f"input_warning_{kind}"] = f"{input_label(field)} contains unsupported characters."
        st.session_state[widget_key] = ledger(kind).at[row_id, field]
        return
    ledger(kind).at[row_id, field] = text


def import_records(incoming, *, replace):
    """Prepare all requested ledgers before updating the session."""
    updates = {}
    for kind, uploaded in incoming.items():
        prior = active_rows(ledger(kind)).iloc[:0] if replace else active_rows(ledger(kind))
        combined = pd.concat([prior, active_rows(uploaded)], ignore_index=True)
        if len(combined) > wb.MAX_ROWS:
            raise ValueError(f"The {kind} ledger would exceed {wb.MAX_ROWS:,} records.")
        updates[kind] = combined if len(combined) else pd.DataFrame([empty_row(kind)], columns=LEDGER_FIELDS[kind])

    for kind, rows in updates.items():
        st.session_state[f"ledger_{kind}"] = rows
        version = f"ledger_version_{kind}"
        st.session_state[version] = st.session_state.get(version, 0) + 1


def input_label(field):
    return ENTRY_LABELS.get(field, field.replace("_", " ").title())


def edit_field(ui, kind, row_id, field, existing):
    version = st.session_state.get(f"ledger_version_{kind}", 0)
    key = f"entry_{kind}_{version}_{row_id}_{field}"
    options = {"key": key, "on_change": save_input, "args": (kind, row_id, field, key)}
    label = input_label(field)
    if field == "commodity":
        product = en.PRODUCT_NAMES.get(existing.casefold())
        index = en.PRODUCTS.index(product) if product else None
        ui.selectbox(label, en.PRODUCTS, index=index, placeholder="Select commodity", **options)
    elif field in NUMERIC_FIELDS:
        try:
            value = float(existing)
        except ValueError:
            value = None
        if value is not None and not isfinite(value):
            value = None
        ui.number_input(label, value=value, step=0.01, format="%.4f", placeholder="Enter a number", **options)
    elif field in DATE_FIELDS or field in TIMESTAMP_FIELDS:
        try:
            value = datetime.fromisoformat(existing)
        except ValueError:
            value = None
        if value is not None and value.tzinfo is not None:
            value = None
        if field in TIMESTAMP_FIELDS:
            ui.datetime_input(label, value=value, format="YYYY-MM-DD", step=60, **options)
        else:
            ui.date_input(label, value=value.date() if value else None, format="YYYY-MM-DD", **options)
    else:
        ui.text_input(label, value=existing, max_chars=32767, **options)


def record_messages(raw, checked, *, alternative):
    """Turn the calculation engine's checks into actionable editing feedback."""
    excluded = OPTIONAL_FIELDS if alternative else OPTIONAL_FIELDS | ALTERNATIVE_FIELDS
    missing = [input_label(field) for field, value in raw.items() if field not in excluded and not value.strip()]
    issues = list(filter(None, checked.integrity_issues.split("; ")))
    if missing:
        issues = [issue for issue in issues if not issue.startswith("Missing")]
        issues.insert(0, "Complete these fields: " + ", ".join(missing))
    if checked.get("duplicate_id", False):
        issues.append("Use a unique shipment ID.")
    if checked.get("as_of_warning", ""):
        issues.append(checked.as_of_warning + ".")
    return issues


def live_results(ui, kind, results):
    ui.subheader("Live results")
    ready = results.loc[results.eligible]
    if ready.empty:
        ui.caption("Complete a valid record to see results here.")
        return

    count = len(ready)
    ui.caption(f"{count:,} included · {len(results) - count:,} to review")
    if kind == "shipment":
        ui.metric("Billed revenue", f"${ready.billed_revenue.sum():,.2f}")
        ui.metric("Direct contribution", f"${ready.contribution.sum():,.2f}")
        ui.metric("Baseline ticket match", f"{ready.match_base.mean():.1%}")
    else:
        summary = en.equipment_metrics(ready)
        ui.metric("Operating hours", f"{summary['hours']:,.2f}")
        ui.metric("Fuel cost", f"${summary['fuel_cost']:,.2f}")
        ui.metric("Fuel per operating hour", f"{summary['fuel_lph']:,.2f} L")


def render_editor(kind, results, *, alternative=False):
    rows = ledger(kind)
    name = "shipment" if kind == "shipment" else "equipment record"
    row_label = "Shipment" if kind == "shipment" else "Equipment record"
    id_column = LEDGER_FIELDS[kind][0]

    selector, new = st.columns([3, 1], vertical_alignment="bottom")
    positions = {row_id: number for number, row_id in enumerate(rows.index, 1)}
    row_id = selector.selectbox(
        "Record to edit", rows.index.tolist(), key=selection_key(kind),
        format_func=lambda idx: f"{row_label} {positions[idx]} · {rows.at[idx, id_column] or 'Untitled'}",
    )
    new.button(f"Add {name}", type="primary", key=f"add_{kind}", on_click=add_record, args=(kind,),
               disabled=len(rows) >= wb.MAX_ROWS, width="stretch")
    record = rows.loc[row_id]

    fields, feedback = st.columns([2, 1], gap="large")
    with feedback.container(border=True):
        if notice := st.session_state.pop(f"input_warning_{kind}", ""):
            st.error(notice)
        checked = results.loc[row_id] if row_id in results.index else None
        if checked is not None:
            if checked.eligible:
                st.success("Record validated and included in results.")
            else:
                st.warning("Review this record before it can contribute to results.")
                for message in record_messages(record, checked, alternative=alternative):
                    st.write(message)
        live_results(st, kind, results)

    with fields:
        sections = SHIPMENT_SECTIONS if kind == "shipment" else EQUIPMENT_SECTIONS
        for title, field_rows in sections:
            st.subheader(title)
            if title == "Tickets & dispatch" and alternative:
                field_rows = [*field_rows, ("invoice_ref_alt", "departure_alt")]
            for row in field_rows:
                columns = st.columns(len(row)) if len(row) > 1 else [st]
                for ui, field in zip(columns, row, strict=True):
                    edit_field(ui, kind, row_id, field, record[field])
        st.button(f"Remove {name}", key=f"remove_{kind}", on_click=remove_record, args=(kind,),
                  disabled=len(rows) == 1 and checked is None)
