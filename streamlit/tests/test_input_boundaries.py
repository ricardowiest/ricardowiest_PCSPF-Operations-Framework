from datetime import datetime
from io import BytesIO

import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook

import engine as en
import workbook as wb


@pytest.fixture(scope="module")
def reference():
    return wb.read_inputs()


def test_blank_workbook_has_an_actionable_error():
    book = Workbook()
    book.active.title = "TRANSACTIONS"
    book.create_sheet("EQUIPMENT LOG")
    file = BytesIO()
    book.save(file)
    with pytest.raises(ValueError, match="TRANSACTIONS headers must match"):
        wb.read_inputs(file.getvalue())


def test_large_date_span_can_be_reconciled(reference):
    start, end = datetime(1900, 1, 2, 9), datetime(2200, 1, 1, 10)
    raw = reference[0].iloc[:1].assign(
        arrival=start.isoformat(),
        departure_base=end.isoformat(),
        invoice_date="1900-01-02",
        due_date="1900-01-03",
        paid_date="2200-01-02",
    )
    row = en.transactions(raw, "2200-01-02", alternative=False).iloc[0]
    assert row.eligible
    assert row.base_minutes == (end - start).total_seconds() / 60
    assert row.collection_days > 100_000
    assert row.days_past_due > 100_000


@pytest.mark.parametrize("changes,output", [
    ({"quantity_tons": "1e160", "quoted_rate": "1e160"}, "expected_revenue"),
    ({"material_cost": "1e308", "freight_cost": "1e308", "other_direct_cost": "1e308"}, "direct_cost"),
    ({"equipment_hours": "1e-320"}, "fuel_lph"),
    ({"billed_revenue": "1e308"}, "contribution"),
])
def test_shipment_overflow_is_flagged_before_analytics(reference, changes, output):
    row = en.transactions(reference[0].iloc[:1].assign(**changes), alternative=False).iloc[0]
    assert not row.eligible
    assert en.NUMERIC_RANGE_MESSAGE in row.integrity_issues
    assert np.isnan(row[output])


@pytest.mark.parametrize("changes,output", [
    ({"fuel_liters": "1e160", "fuel_rate": "1e160"}, "fuel_cost"),
    ({"productive_hours": "1e308", "idle_hours": "1e308"}, "total_hours"),
    ({"tons_handled": "1e-320"}, "fuel_cost_per_ton"),
])
def test_equipment_overflow_is_flagged_before_analytics(reference, changes, output):
    row = en.equipment(reference[1].iloc[:1].assign(**changes)).iloc[0]
    assert not row.eligible
    assert en.NUMERIC_RANGE_MESSAGE in row.integrity_issues
    assert np.isnan(row[output])


@pytest.mark.parametrize("changes,message", [
    ({"shipment_id": ""}, "Missing required identifier"),
    ({"commodity": "Unlisted"}, "Commodity outside the workbook list"),
    ({"quantity_tons": "0"}, "Quantity must be positive"),
    ({"equipment_hours": "0"}, "Equipment hours must be positive"),
    ({"arrival": "2026-10-01 09:00", "departure_base": "2026-10-01 08:00"}, "Baseline departure precedes arrival"),
    ({"paid_date": "2026-02-30"}, "Invalid paid date"),
    ({"due_date": "2020-01-01"}, "Due date precedes invoice"),
    ({"paid_date": "2020-01-01"}, "Payment precedes invoice"),
    ({"arrival": "2026-10-01 09:00", "departure_alt": "2026-10-01 08:00"}, "Alternative departure precedes arrival"),
    ({"invoice_ref_alt": ""}, "Missing required identifier"),
])
def test_invalid_shipment_stays_available_for_review(reference, changes, message):
    row = en.transactions(reference[0].iloc[:1].assign(**changes)).iloc[0]
    assert not row.eligible
    assert message in row.integrity_issues


@pytest.mark.parametrize("changes,message", [
    ({"equipment_class": ""}, "Missing required identifier"),
    ({"period_start": "invalid"}, "Missing or invalid period"),
    ({"idle_hours": "-1"}, "Negative numeric input"),
    ({"productive_hours": "0", "idle_hours": "0"}, "Total hours must be positive"),
    ({"tons_handled": "0"}, "Tons must be positive"),
])
def test_invalid_equipment_stays_available_for_review(reference, changes, message):
    row = en.equipment(reference[1].iloc[:1].assign(**changes)).iloc[0]
    assert not row.eligible
    assert message in row.integrity_issues


def test_review_date_boundary_and_case_insensitive_equipment_id(reference):
    ship = reference[0].iloc[:4].copy().reset_index(drop=True)
    ship["invoice_date"] = "2026-11-01"
    ship["due_date"] = ["2026-11-09", "2026-11-08", "2026-11-08", "2026-11-08"]
    ship["paid_date"] = ["", "", "2026-11-09", "2026-11-10"]
    rows = en.transactions(ship, "2026-11-09", alternative=False)
    assert rows.receivable_status.to_list() == ["OPEN", "OVERDUE", "PAID", "PAID"]
    assert rows.days_past_due.to_list() == [0, 1, 1, 2]
    assert rows.eligible.to_list() == [True, True, True, False]
    eq = reference[1].iloc[:2].copy().reset_index(drop=True)
    eq.loc[1, "record_id"] = eq.loc[0, "record_id"].swapcase()
    checked = en.equipment(eq)
    assert not checked.eligible.any()
    assert checked.integrity_issues.str.contains("Duplicate equipment record").all()


def test_csv_exactly_at_row_limit_and_one_over():
    fields = wb.EQ_FIELDS
    header = (",".join(fields) + "\n").encode()
    one = ("X" + "," * (len(fields) - 1) + "\n").encode()
    bounded = header + one * wb.MAX_ROWS
    assert len(en.read_csv(bounded, fields)) == wb.MAX_ROWS
    with pytest.raises(ValueError, match="50,000 input records"):
        en.read_csv(bounded + one, fields)


@pytest.mark.parametrize("reader", [
    lambda blob: en.read_csv(blob, wb.EQ_FIELDS), wb.read_inputs,
])
def test_upload_larger_than_maximum_is_rejected(reader):
    with pytest.raises(ValueError, match="exceeds 15 MiB"):
        reader(b" " * (wb.MAX_UPLOAD_BYTES + 1))


def test_large_aggregate_ratio_is_blank_instead_of_infinite(reference):
    raw = reference[0].iloc[:2].copy().reset_index(drop=True)
    raw["commodity"] = "Crushed Stone"
    raw["billed_revenue"] = ["0", "1e-200"]
    raw["material_cost"] = ["1e200", "0"]
    raw["freight_cost"] = ["0", "0"]
    raw["other_direct_cost"] = ["0", "0"]
    checked = en.transactions(raw, alternative=False)
    assert checked.eligible.all()
    grouped = en.cost_model(checked)
    assert pd.isna(grouped.loc[grouped.commodity.eq("Crushed Stone"), "margin"]).all()
