"""Python implementation of the PCSPF workbook calculations and import controls."""

import csv
from io import StringIO
import re

import numpy as np
import pandas as pd

from workbook import EQ_FIELDS, EQ_OUTPUTS, MAX_ROWS, MAX_UPLOAD_BYTES, TX_FIELDS, TX_OUTPUTS

AS_OF = "2026-11-09"
LITERS_PER_GALLON = 3.785411784
PRODUCTS = ["Crushed Stone", "Manufactured Sand", "Aggregate Base", "Riprap"]
PRODUCT_NAMES = {name.casefold(): name for name in PRODUCTS}
TX_NUM = TX_FIELDS[4:5] + TX_FIELDS[11:18]
TX_DATE = ["service_date", "invoice_date", "due_date", "paid_date", "arrival", "departure_base", "departure_alt"]
EQ_NUM = EQ_FIELDS[4:10]
AR_STATUSES = ["PAID", "OPEN", "OVERDUE"]
DATE_PATTERN = r"\d{4}-\d{2}-\d{2}"
TIME_PATTERN = r"(?:[ T]\d{2}:\d{2}(?::\d{2}(?:\.\d{1,6})?)?)?"
INVALID_CELL_TEXT = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
# Leave room to sum the largest ledger and then combine its three cost totals.
NUMERIC_LIMIT = np.finfo(np.float64).max / (4 * MAX_ROWS)
NUMERIC_RANGE_MESSAGE = "A number or calculated value is too large to calculate safely"


def read_csv(content, fields):
    if len(content) > MAX_UPLOAD_BYTES:
        raise ValueError("CSV exceeds 15 MiB.")
    try:
        reader = csv.reader(StringIO(content.decode("utf-8-sig"), newline=""), strict=True)
        if next(reader, None) != fields:
            raise ValueError("CSV headers must match the downloadable template, in order.")
        rows = []
        for row in reader:
            if not any(value.strip() for value in row):
                continue
            if len(row) != len(fields):
                raise ValueError(f"CSV line {reader.line_num} has {len(row)} fields. Expected {len(fields)}.")
            if any(len(value) > 32_767 or INVALID_CELL_TEXT.search(value) for value in row):
                raise ValueError(f"CSV line {reader.line_num} contains a value Excel cannot store.")
            if len(rows) >= MAX_ROWS:
                raise ValueError(f"CSV exceeds {MAX_ROWS:,} input records.")
            rows.append(row)
    except (UnicodeError, csv.Error) as error:
        raise ValueError(f"CSV could not be read as UTF-8: {error}") from error
    return pd.DataFrame(rows, columns=fields)


def prepare(raw, fields, numeric, dates):
    if list(raw.columns) != fields:
        raise ValueError("Unexpected input schema.")
    source = raw.fillna("").astype(str)
    active = source.apply(lambda column: column.str.strip().ne("")).any(axis=1)
    source = source.loc[active].reset_index(drop=True)
    data = source.copy()
    for column in numeric:
        data[column] = pd.to_numeric(source[column], errors="coerce").astype(float).replace([np.inf, -np.inf], np.nan)
    for column in dates:
        text = source[column].str.strip()
        pattern = DATE_PATTERN + TIME_PATTERN
        parsed = pd.to_datetime(text.where(text.str.fullmatch(pattern)), format="mixed", errors="coerce")
        # Microseconds preserve input precision and keep widely separated dates subtractable.
        data[column] = parsed.astype("datetime64[us]")
    return data, source


def ratio(numerator, denominator):
    with np.errstate(over="ignore", invalid="ignore"):
        return numerator.div(denominator.where(denominator.gt(0)))


def scalar_ratio(numerator, denominator):
    return numerator / denominator if denominator > 0 else np.nan


def minutes(start, end):
    elapsed = (end - start).dt.total_seconds() / 60
    # Excel ROUND rounds a half away from zero.
    return np.sign(elapsed) * np.floor(np.abs(elapsed) + 0.5)


def issue_text(index, rules):
    flags = pd.Series("", index=index, dtype=str)
    for mask, message in rules:
        selected = flags.loc[mask]
        flags.loc[mask] = np.where(selected.eq(""), message, selected + "; " + message)
    return flags


def mask_out_of_range(data, inputs, outputs):
    outside = data[inputs + outputs].abs().gt(NUMERIC_LIMIT).any(axis=1)
    data.loc[outside, outputs] = np.nan
    return outside


def transactions(raw, as_of=AS_OF, alternative=True, liters_per_gallon=LITERS_PER_GALLON):
    data, source = prepare(raw, TX_FIELDS, TX_NUM, TX_DATE)
    review = pd.Timestamp(as_of)
    if pd.isna(review) or review.tz is not None:
        raise ValueError("Invalid review date.")
    review = review.normalize()

    has_id = data.shipment_id.ne("")
    data["duplicate_id"] = has_id & data.shipment_id.str.casefold().duplicated(keep=False)
    tickets = data.load_ticket_id.str.casefold()
    data["match_base"] = (tickets.ne("") & tickets.eq(data.invoice_ref_base.str.casefold())).astype(int)
    data["match_alt"] = (tickets.ne("") & tickets.eq(data.invoice_ref_alt.str.casefold())).astype(int) if alternative else np.nan
    data["base_minutes"] = minutes(data.arrival, data.departure_base)
    data["alt_minutes"] = minutes(data.arrival, data.departure_alt) if alternative else np.nan
    with np.errstate(over="ignore", invalid="ignore"):
        data["expected_revenue"] = data.quantity_tons.fillna(0) * data.quoted_rate.fillna(0)
        data["pricing_variance"] = data.billed_revenue.fillna(0) - data.expected_revenue
        data["direct_cost"] = data[["material_cost", "freight_cost", "other_direct_cost"]].sum(axis=1)
        data["contribution"] = data.billed_revenue.fillna(0) - data.direct_cost
        data["margin"] = ratio(data.contribution, data.billed_revenue)
        data["fuel_lph"] = ratio(data.fuel_liters.fillna(0), data.equipment_hours)
        data["fuel_gph"] = data.fuel_lph / liters_per_gallon
    out_of_range = mask_out_of_range(data, TX_NUM, [
        "expected_revenue", "pricing_variance", "direct_cost", "contribution", "margin", "fuel_lph", "fuel_gph",
    ])
    data["collection_days"] = (data.paid_date - data.invoice_date).dt.total_seconds() / 86_400
    effective_date = data.paid_date.fillna(review)
    data["days_past_due"] = ((effective_date - data.due_date).dt.total_seconds() / 86_400).clip(lower=0)
    data["receivable_status"] = np.select(
        [data.paid_date.notna(), data.due_date.isna() | data.due_date.lt(review)],
        ["PAID", "OVERDUE"], default="OPEN",
    )
    data["delta_minutes"] = data.base_minutes.fillna(0) - data.alt_minutes.fillna(0) if alternative else np.nan

    baseline_reversed = data.departure_base.lt(data.arrival) | (data.departure_base.isna() & data.arrival.notna())
    alternative_reversed = data.departure_alt.lt(data.arrival) | (data.departure_alt.isna() & data.arrival.notna())
    due_reversed = data.due_date.lt(data.invoice_date) | (data.due_date.isna() & data.invoice_date.notna())
    original_check = (
        data.service_date.isna() | data.commodity.eq("") | tickets.eq("")
        | data.quantity_tons.fillna(0).le(0) | data[TX_NUM].lt(0).any(axis=1)
        | data.equipment_hours.fillna(0).le(0) | baseline_reversed
        | data.invoice_date.isna() | due_reversed
    )
    if alternative:
        original_check |= alternative_reversed
    data["integrity"] = np.where(original_check, "CHECK", "PASS")
    data["id_status"] = np.where(data.duplicate_id, "DUPLICATE", "UNIQUE")
    data[TX_OUTPUTS] = data[TX_OUTPUTS].where(has_id, axis=0)

    required = ["shipment_id", "commodity", "asset_id", "load_ticket_id", "invoice_ref_base"]
    dates = ["service_date", "arrival", "departure_base", "invoice_date", "due_date"]
    if alternative:
        required.append("invoice_ref_alt")
        dates.append("departure_alt")
    known_product = data.commodity.str.casefold().isin(PRODUCT_NAMES)
    rules = [
        (source[required].apply(lambda col: col.str.strip().eq("")).any(axis=1), "Missing required identifier"),
        (~known_product & data.commodity.ne(""), "Commodity outside the workbook list"),
        (data[dates].isna().any(axis=1), "Missing or invalid required date"),
        (data[TX_NUM].isna().any(axis=1), "Missing or invalid numeric input"),
        (data[TX_NUM].lt(0).any(axis=1), "Negative numeric input"),
        (out_of_range, NUMERIC_RANGE_MESSAGE),
        (data.quantity_tons.le(0), "Quantity must be positive"),
        (data.equipment_hours.le(0), "Equipment hours must be positive"),
        (data.departure_base.lt(data.arrival), "Baseline departure precedes arrival"),
        (data.due_date.lt(data.invoice_date), "Due date precedes invoice"),
        (data.paid_date.lt(data.invoice_date), "Payment precedes invoice"),
        (data.invoice_date.gt(review), "Invoice after review date"),
        (source.paid_date.str.strip().ne("") & data.paid_date.isna(), "Invalid paid date"),
    ]
    if alternative:
        rules.append((data.departure_alt.lt(data.arrival), "Alternative departure precedes arrival"))
    data["integrity_issues"] = issue_text(data.index, rules)
    data["as_of_warning"] = np.where(data.paid_date.gt(review), "Payment after review date", "")
    data["eligible"] = data.integrity_issues.eq("") & ~data.duplicate_id & data.as_of_warning.eq("")
    data["product"] = data.commodity.str.casefold().map(PRODUCT_NAMES)
    return data


def equipment(raw, liters_per_gallon=LITERS_PER_GALLON):
    data, source = prepare(raw, EQ_FIELDS, EQ_NUM, ["period_start"])
    with np.errstate(over="ignore", invalid="ignore"):
        data["total_hours"] = data.productive_hours.fillna(0) + data.idle_hours.fillna(0)
        data["utilization"] = ratio(data.productive_hours.fillna(0), data.total_hours)
        data["fuel_lph"] = ratio(data.fuel_liters.fillna(0), data.total_hours)
        data["fuel_gph"] = data.fuel_lph / liters_per_gallon
        data["fuel_cost"] = data.fuel_liters.fillna(0) * data.fuel_rate.fillna(0)
        data["fuel_cost_per_ton"] = ratio(data.fuel_cost, data.tons_handled)
    original_check = (data[["productive_hours", "idle_hours", "fuel_liters", "fuel_rate"]].lt(0).any(axis=1)
                      | data.tons_handled.fillna(0).le(0) | data.total_hours.le(0))
    out_of_range = mask_out_of_range(data, EQ_NUM, ["total_hours", "utilization", "fuel_lph", "fuel_gph",
                                                    "fuel_cost", "fuel_cost_per_ton"])
    data["integrity"] = np.where(original_check, "CHECK", "PASS")
    data[EQ_OUTPUTS] = data[EQ_OUTPUTS].where(data.record_id.ne(""), axis=0)
    data["integrity_issues"] = issue_text(data.index, [
        (source[["record_id", "asset_id", "equipment_class"]].apply(lambda col: col.str.strip().eq("")).any(axis=1),
         "Missing required identifier"),
        (data.period_start.isna(), "Missing or invalid period"),
        (data[EQ_NUM].isna().any(axis=1), "Missing or invalid numeric input"),
        (data[EQ_NUM].lt(0).any(axis=1), "Negative numeric input"),
        (out_of_range, NUMERIC_RANGE_MESSAGE),
        (data.total_hours.le(0), "Total hours must be positive"),
        (data.tons_handled.le(0), "Tons must be positive"),
        (data.record_id.ne("") & data.record_id.str.casefold().duplicated(keep=False), "Duplicate equipment record"),
    ])
    data["eligible"] = data.integrity_issues.eq("")
    return data


def metrics(data, alternative=True):
    loads = int(data.shipment_id.ne("").sum())
    base_matches = int(data.match_base.sum())
    base_total = data.base_minutes.sum()
    alt_matches = int(data.match_alt.sum()) if alternative else np.nan
    alt_total = data.alt_minutes.sum() if alternative else np.nan
    return {
        "loads": loads, "valid": int(data.integrity.eq("PASS").sum()),
        "base_matches": base_matches, "alt_matches": alt_matches,
        "base_rate": base_matches / loads if loads else 0,
        "alt_rate": (alt_matches / loads if loads else 0) if alternative else np.nan,
        "base_total": base_total, "alt_total": alt_total,
        "base_median": data.base_minutes.median() if data.base_minutes.notna().any() else np.nan,
        "alt_median": data.alt_minutes.median() if alternative and data.alt_minutes.notna().any() else np.nan,
        "delta": base_total - alt_total,
        "revenue": data.billed_revenue.sum(), "cost": data.direct_cost.sum(),
        "contribution": data.contribution.sum(), "flags": int(data.integrity.eq("CHECK").sum()),
        "duplicates": int(data.duplicate_id.sum()),
    }


def with_total(table, label, columns):
    totals = {column: table[column].sum() for column in columns}
    return pd.concat([table, pd.DataFrame([{"commodity": label, **totals}])], ignore_index=True)


def cost_model(data):
    groups = data.groupby("product").agg(
        shipments=("shipment_id", "size"), volume=("quantity_tons", "sum"), billed=("billed_revenue", "sum"),
        material=("material_cost", "sum"), freight=("freight_cost", "sum"), other=("other_direct_cost", "sum"),
    ).reindex(PRODUCTS, fill_value=0).rename_axis("commodity").reset_index()
    groups = with_total(groups, "ALL COMMODITIES", groups.columns[1:])
    groups["direct_cost"] = groups[["material", "freight", "other"]].sum(axis=1)
    groups["contribution"] = groups.billed - groups.direct_cost
    groups["margin"] = ratio(groups.contribution, groups.billed).replace([np.inf, -np.inf], np.nan)
    groups["contribution_per_ton"] = ratio(groups.contribution, groups.volume).replace([np.inf, -np.inf], np.nan)
    return groups


def dispatch(data, alternative=True):
    groups = data.groupby("product").agg(
        loads=("shipment_id", "size"), base_total=("base_minutes", "sum"), alt_total=("alt_minutes", "sum"),
    ).reindex(PRODUCTS, fill_value=0).rename_axis("commodity").reset_index()
    groups = with_total(groups, "TOTAL / SAMPLE", groups.columns[1:])
    if not alternative:
        groups["alt_total"] = np.nan
    groups["base_mean"] = ratio(groups.base_total, groups.loads)
    groups["alt_mean"] = ratio(groups.alt_total, groups.loads)
    groups["delta"] = groups.base_total - groups.alt_total
    groups["reduction"] = ratio(groups.delta, groups.base_total)
    return groups


def receivables(data):
    groups = data.groupby("receivable_status").agg(loads=("shipment_id", "size"), billed=("billed_revenue", "sum"))
    groups = groups.reindex(AR_STATUSES, fill_value=0)
    groups.loc["ALL"] = {"loads": groups.loads.sum(), "billed": groups.billed.sum()}
    return groups.reset_index()


def receivable_metrics(data):
    collection_days = data.collection_days.dropna()
    unpaid = data.receivable_status.isin(["OPEN", "OVERDUE"])
    return {
        "average_collection_days": collection_days.mean() if len(collection_days) else 0,
        "outstanding": data.loc[unpaid, "billed_revenue"].sum(),
        "overdue": data.loc[data.receivable_status.eq("OVERDUE"), "billed_revenue"].sum(),
    }


def equipment_metrics(data):
    hours = data.total_hours.sum()
    liters = data.fuel_liters.sum()
    return {
        "records": len(data), "hours": hours, "liters": liters,
        "utilization": scalar_ratio(data.productive_hours.sum(), hours),
        "fuel_lph": scalar_ratio(liters, hours), "fuel_cost": data.fuel_cost.sum(),
    }


def reference_qa(data, equipment_data, source_rows):
    summary = metrics(data)
    observed = [
        summary["loads"], summary["base_matches"], summary["alt_matches"],
        summary["base_total"], summary["alt_total"], summary["base_median"], summary["alt_median"],
        data.delta_minutes.sum(), summary["duplicates"], summary["flags"],
        int(equipment_data.integrity.eq("CHECK").sum()), cost_model(data).iloc[-1].shipments,
        receivables(data).iloc[-1].loads,
    ]
    checks = []
    for row, result in zip(source_rows[6:19], observed, strict=True):
        test, _, expected, _, evidence = row[:5]
        status = "PASS" if abs(result - expected) < 0.000001 else "FAIL"
        checks.append((test, result, expected, status, evidence))
    return pd.DataFrame(checks, columns=["test", "observed", "expected", "result", "evidence"])


def csv_bytes(data):
    """Escape formula-like text while preserving numeric negative values."""
    def escaped(value):
        if isinstance(value, str) and (value.startswith(("\t", "\r", "\n")) or value.lstrip().startswith(("=", "+", "-", "@", "＝", "＋", "－", "＠"))):
            return "'" + value
        return value

    safe = data.copy()
    for column in safe.select_dtypes(include=["object", "string"]):
        safe[column] = safe[column].map(escaped)
    return safe.to_csv(index=False).encode("utf-8-sig")
