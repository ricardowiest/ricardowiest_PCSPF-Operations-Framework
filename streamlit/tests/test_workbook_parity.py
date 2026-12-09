from collections import Counter
from hashlib import sha256
import json

from openpyxl.utils.cell import get_column_letter
import pandas as pd
import pytest

import engine as en
import workbook as wb


@pytest.fixture(scope="module")
def reference():
    raw_tx, raw_eq = wb.read_inputs()
    tx = en.transactions(raw_tx)
    eq = en.equipment(raw_eq)
    qa = en.reference_qa(tx, eq, wb.source_text()["QA TESTS"])
    return tx, eq, qa


def test_source_identity():
    provenance = json.loads((wb.ROOT / "streamlit" / "provenance.json").read_text())
    assert sha256(wb.SOURCE.read_bytes()).hexdigest() == provenance["sha256"]
    assert len(wb.DOCUMENTS) == 5
    assert all(path.is_file() for path in wb.DOCUMENTS.values())


@pytest.mark.parametrize("index", range(13))
def test_original_acceptance_check(index, reference):
    check = reference[2].iloc[index]
    assert check.result == "PASS", check.test
    assert check.observed == pytest.approx(check.expected, abs=1e-7)


def assign_grid(cells, first_column, row_numbers, table):
    for number, values in zip(row_numbers, table.itertuples(index=False, name=None), strict=True):
        for column, value in enumerate(values, start=first_column):
            cells[f"{get_column_letter(column)}{number}"] = value


def python_cells(tx, eq, qa):
    summary = en.metrics(tx)
    receivable = en.receivable_metrics(tx)
    cells = {
        "DASHBOARD": dict(
            zip(
                ["A6", "E6", "I6", "M6", *[f"B{row}" for row in range(12, 24)]],
                [summary[key] for key in (
                    "loads", "base_rate", "alt_rate", "valid", "base_total", "alt_total", "delta",
                    "base_median", "alt_median", "base_matches", "alt_matches", "revenue",
                    "cost", "contribution", "flags", "duplicates",
                )],
                strict=True,
            )
        ),
        "TRANSACTIONS": {},
        "EQUIPMENT LOG": {},
        "COST MODEL": {},
        "DISPATCH ANALYSIS": {},
        "RECEIVABLES": {
            "B14": receivable["average_collection_days"], "B15": receivable["outstanding"],
            "B16": pd.Timestamp(en.AS_OF),
        },
        "QA TESTS": {"B22": int(qa.result.eq("PASS").sum()), "C22": len(qa), "D22": "PASS"},
    }
    assign_grid(cells["TRANSACTIONS"], 23, range(7, 207), tx[wb.TX_OUTPUTS].reindex(range(200)))
    assign_grid(cells["EQUIPMENT LOG"], 12, range(7, 47), eq[wb.EQ_OUTPUTS].reindex(range(40)))
    assign_grid(cells["COST MODEL"], 2, [7, 8, 9, 10, 12], en.cost_model(tx).iloc[:, 1:])
    assign_grid(cells["DISPATCH ANALYSIS"], 2, [7, 8, 9, 10, 12], en.dispatch(tx).iloc[:, 1:])
    assign_grid(cells["RECEIVABLES"], 2, [7, 8, 9, 11], en.receivables(tx).iloc[:, 1:])
    for number, row in enumerate(qa.itertuples(), start=7):
        cells["QA TESTS"][f"B{number}"] = row.observed
        cells["QA TESTS"][f"D{number}"] = row.result
    return cells


def test_every_original_formula_cell(reference):
    values = python_cells(*reference)
    counts = Counter()
    with wb.open_workbook() as formulas, wb.open_workbook(data_only=True) as expected:
        assert formulas.sheetnames == [
            "START HERE", "DASHBOARD", "CONTROL", "TRANSACTIONS", "EQUIPMENT LOG", "COST MODEL",
            "DISPATCH ANALYSIS", "RECEIVABLES", "QA TESTS", "DATA DICTIONARY", "TECHNICAL NOTES", "CHANGE LOG",
        ]
        for title in formulas.sheetnames:
            for formula_row, cached_row in zip(formulas[title].rows, expected[title].values, strict=True):
                for formula, cached in zip(formula_row, cached_row, strict=True):
                    if formula.data_type != "f":
                        continue
                    key = (title, formula.coordinate)
                    observed = values[title][formula.coordinate]
                    if cached is None or cached == "":
                        assert pd.isna(observed), key
                    elif isinstance(cached, (int, float)):
                        assert observed == pytest.approx(cached, abs=1e-8, rel=1e-12), key
                    else:
                        assert observed == cached, key
                    counts[title] += 1
    assert {title: len(sheet) for title, sheet in values.items()} == counts


def test_source_controls_and_commodity_validation():
    with wb.open_workbook(data_only=True) as book:
        assert book["CONTROL"]["B7"].value.date().isoformat() == en.AS_OF
        assert book["CONTROL"]["B8"].value == en.LITERS_PER_GALLON
    from openpyxl import load_workbook
    book = load_workbook(wb.SOURCE)
    try:
        rule, = book["TRANSACTIONS"].data_validations.dataValidation
        assert rule.formula1.strip('"').split(",") == en.PRODUCTS
    finally:
        book.close()
