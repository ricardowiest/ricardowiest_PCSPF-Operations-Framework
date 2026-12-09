from datetime import date, datetime
from pathlib import Path

from streamlit.testing.v1 import AppTest


APP = Path(__file__).resolve().parents[1] / "app.py"
FIRST = "entry_shipment_0_0_"


def open_workspace():
    return AppTest.from_file(APP).run()


def test_workspace_starts_with_blank_inputs():
    app = open_workspace()
    assert not app.exception
    assert next(widget.value for widget in app.radio if widget.label == "Dataset") == "My records"
    assert app.session_state.ledger_shipment.iloc[0].eq("").all()
    assert app.session_state.ledger_equipment.iloc[0].eq("").all()
    assert app.text_input(FIRST + "shipment_id").value == ""
    assert app.number_input(FIRST + "billed_revenue").value is None
    assert app.date_input(FIRST + "service_date").value is None
    assert not app.metric
    assert all(button.proto.disabled for button in app.get("download_button"))


def test_entry_checks_and_recalculates_before_export():
    app = open_workspace()
    app.text_input(FIRST + "shipment_id").set_value("NEW-001").run()
    assert not app.exception
    assert any("before it can contribute" in warning.value for warning in app.warning)
    assert not app.metric

    for field, value in {"asset_id": "TRK-1", "load_ticket_id": "T-1", "invoice_ref_base": "T-1"}.items():
        app.text_input(FIRST + field).set_value(value)
    for field, value in {"quantity_tons": 5.0, "quoted_rate": 100.0, "billed_revenue": 500.0,
                         "material_cost": 80.0, "freight_cost": 20.0, "other_direct_cost": 0.0,
                         "fuel_liters": 0.0, "equipment_hours": 1.0}.items():
        app.number_input(FIRST + field).set_value(value)
    for field, value in {"service_date": date(2026, 1, 1), "invoice_date": date(2026, 1, 2),
                         "due_date": date(2026, 1, 20)}.items():
        app.date_input(FIRST + field).set_value(value)
    app.datetime_input(FIRST + "arrival").set_value(datetime(2026, 1, 1, 8, 0))
    app.datetime_input(FIRST + "departure_base").set_value(datetime(2026, 1, 1, 8, 20))
    app.selectbox(FIRST + "commodity").set_value("Riprap").run()
    assert not app.exception
    assert {metric.label: metric.value for metric in app.metric} == {
        "Billed revenue": "$500.00", "Direct contribution": "$400.00", "Baseline ticket match": "100.0%",
    }
    assert not any(button.proto.disabled for button in app.get("download_button"))

    app.number_input(FIRST + "material_cost").set_value(-5.0).run()
    assert not app.exception
    assert not app.metric
    assert any("Negative numeric input" in text.value for text in app.markdown)
    app.number_input(FIRST + "material_cost").set_value(90.0).run()
    assert next(metric.value for metric in app.metric if metric.label == "Direct contribution") == "$390.00"

    app.button("add_shipment").click().run()
    assert not app.exception
    assert app.text_input("entry_shipment_0_1_shipment_id").value == ""
    assert app.number_input("entry_shipment_0_1_billed_revenue").value is None
    assert next(metric.value for metric in app.metric if metric.label == "Billed revenue") == "$500.00"
    app.button("remove_shipment").click().run()
    assert not app.exception
    assert app.text_input(FIRST + "shipment_id").value == "NEW-001"
