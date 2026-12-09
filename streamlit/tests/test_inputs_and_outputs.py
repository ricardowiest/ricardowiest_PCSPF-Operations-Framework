from datetime import date
from io import BytesIO

import fitz
import pandas as pd
import pytest
from openpyxl import load_workbook

import engine as en
import workbook as wb
from reporting import build_report


@pytest.fixture
def ledgers():
    return wb.read_inputs()


def test_case_insensitive_duplicates_and_original_rule_mutations(ledgers):
    ship, equipment = ledgers
    ship.loc[1, "shipment_id"] = ship.loc[0, "shipment_id"].lower()
    ship.loc[2, "invoice_ref_base"] = "WRONG"
    ship.loc[3, "quantity_tons"] = "-7"
    equipment.loc[0, "fuel_liters"] = "-1"
    tx, eq = en.transactions(ship), en.equipment(equipment)
    qa = en.reference_qa(tx, eq, wb.source_text()["QA TESTS"]).set_index("test")
    assert tx.duplicate_id.sum() == 2
    assert tx.integrity.iloc[3] == "CHECK"
    for name in ("Duplicate shipment IDs", "Baseline matched tickets",
                 "Transaction integrity exceptions", "Equipment integrity exceptions"):
        assert qa.loc[name, "result"] == "FAIL"


def test_review_date_keeps_workbook_and_import_controls_distinct(ledgers):
    ship, _ = ledgers
    tx = en.transactions(ship)
    assert tx.as_of_warning.ne("").sum() == 21
    assert tx.eligible.sum() == 79
    assert tx.loc[tx.as_of_warning.ne(""), "receivable_status"].eq("PAID").all()
    new_date = en.transactions(ship, date(2027, 1, 1))
    assert new_date.as_of_warning.eq("").all()
    assert en.receivable_metrics(new_date)["overdue"] == pytest.approx(9743.28)


def test_baseline_only_and_invalid_import_fields(ledgers):
    ship, equipment = ledgers
    ship[["departure_alt", "invoice_ref_alt"]] = ""
    ship.loc[0, "commodity"] = "Unknown"
    ship.loc[1, "paid_date"] = "invalid"
    ship.loc[2, "equipment_hours"] = "0"
    ship.loc[3, "arrival"] = "2026-10-01T09:00:00+01:00"
    equipment.loc[0, "other_variable_cost"] = "-1"
    tx = en.transactions(ship, alternative=False)
    eq = en.equipment(equipment)
    assert tx.alt_minutes.isna().all()
    assert tx.match_alt.isna().all()
    assert not tx.eligible.iloc[:4].any()
    assert tx.integrity.iloc[:3].tolist() == ["PASS", "PASS", "CHECK"]
    assert pd.isna(tx.fuel_lph.iloc[2])
    assert en.dispatch(tx, alternative=False).alt_total.isna().all()
    assert eq.integrity.iloc[0] == "PASS"
    assert not eq.eligible.iloc[0]


def test_rounding_and_fuel_conversion(ledgers):
    ship, equipment = ledgers
    ship.loc[0, "arrival"] = "2026-10-01 07:44:00"
    ship.loc[0, "departure_base"] = "2026-10-01 07:44:30"
    ship.loc[1, "arrival"] = "2026-10-01 07:44:30"
    ship.loc[1, "departure_base"] = "2026-10-01 07:44:00"
    tx = en.transactions(ship, liters_per_gallon=4)
    eq = en.equipment(equipment, liters_per_gallon=4)
    assert tx.base_minutes.iloc[:2].tolist() == [1, -1]
    assert tx.fuel_gph.iloc[0] == pytest.approx(tx.fuel_lph.iloc[0] / 4)
    assert eq.fuel_gph.iloc[0] == pytest.approx(eq.fuel_lph.iloc[0] / 4)


def test_empty_ledgers():
    tx = en.transactions(pd.DataFrame(columns=wb.TX_FIELDS), alternative=False)
    eq = en.equipment(pd.DataFrame(columns=wb.EQ_FIELDS))
    assert en.cost_model(tx).iloc[-1].shipments == 0
    assert en.dispatch(tx).iloc[-1].loads == 0
    assert en.metrics(tx, alternative=False)["loads"] == 0
    assert en.receivables(tx).iloc[-1].loads == 0
    assert en.equipment_metrics(eq)["records"] == 0


def test_csv_roundtrip_and_malformed_rows(ledgers):
    ship, _ = ledgers
    content = en.csv_bytes(ship)
    pd.testing.assert_frame_equal(en.read_csv(content, wb.TX_FIELDS), ship)
    with pytest.raises(ValueError, match="headers"):
        en.read_csv(b"bad,heading\n1,2", wb.TX_FIELDS)
    with pytest.raises(ValueError, match="2 fields"):
        en.read_csv(content + b"shipment,2026-11-09\n", wb.TX_FIELDS)
    with pytest.raises(ValueError, match="as UTF-8"):
        en.read_csv(content + b"\xff", wb.TX_FIELDS)


def test_csv_with_midnight_timestamps_matches_workbook(ledgers):
    ship, equipment = ledgers
    for column in ("service_date", "invoice_date", "due_date", "paid_date"):
        ship[column] = ship[column].map(lambda value: value + " 00:00:00" if value else value)
    equipment["period_start"] += " 00:00:00"
    tx = en.transactions(en.read_csv(en.csv_bytes(ship), wb.TX_FIELDS))
    eq = en.equipment(en.read_csv(en.csv_bytes(equipment), wb.EQ_FIELDS))
    qa = en.reference_qa(tx, eq, wb.source_text()["QA TESTS"])
    assert qa.result.eq("PASS").all()
    assert tx.integrity_issues.eq("").all()
    assert eq.eligible.all()


def test_csv_literal_protection():
    result = en.csv_bytes(pd.DataFrame({"values": ["=1+1", " +1", "\tdata", "＝1+1"], "quantity": [-1] * 4}))
    assert result.decode("utf-8-sig").splitlines() == ["values,quantity", "'=1+1,-1", "' +1,-1", "'\tdata,-1", "'＝1+1,-1"]


def test_workbook_export_roundtrip_and_literal_cells(ledgers):
    ship, equipment = ledgers
    ship.loc[0, "source_note"] = "=1+1"
    output = wb.write_tables({"TRANSACTIONS": ship, "EQUIPMENT LOG": equipment})
    reimport_ship, reimport_equipment = wb.read_inputs(output)
    pd.testing.assert_frame_equal(reimport_ship, ship)
    pd.testing.assert_frame_equal(reimport_equipment, equipment)
    book = load_workbook(BytesIO(output))
    assert book["TRANSACTIONS"]["V2"].data_type == "s"
    book["TRANSACTIONS"]["V2"] = "=1+1"
    modified = BytesIO()
    book.save(modified)
    book.close()
    with pytest.raises(ValueError, match="Paste formulas as values"):
        wb.read_inputs(modified.getvalue())


@pytest.mark.parametrize("reference", [True, False])
def test_pdf_contains_calculations_and_selected_scope(ledgers, reference):
    ship, equipment = ledgers
    review = date.fromisoformat(en.AS_OF)
    tx, eq = en.transactions(ship, review, alternative=reference), en.equipment(equipment)
    qa = en.reference_qa(tx, eq, wb.source_text()["QA TESTS"]) if reference else None
    view = tx if reference else tx.loc[tx.eligible & tx["product"].eq("Crushed Stone")]
    scope = "Commodities: Crushed Stone & context <restricted>" if not reference else "All reference records"
    output = build_report(view, eq.iloc[:4], tx, eq, review, reference, reference, scope, qa, en.LITERS_PER_GALLON)
    with fitz.open(stream=output, filetype="pdf") as document:
        text = " ".join(page.get_text() for page in document)
        assert document.metadata["author"] == "Ricardo Lopes Wiest"
        assert scope in text
        assert "Direct contribution" in text and "Weighted fuel (US gal/hr)" in text
        if reference:
            assert "47,461.52" in text and "13,623.36" in text and "13 / 13 passed" in text
        else:
            assert "13 / 13 passed" not in text
            assert f"{len(view)} of 100 shipment rows" in text
