# PCSPF Operations Toolkit

**Port-Corridor SME Performance Framework · Project author Ricardo Lopes Wiest**

The Python 3.12 application recalculates the corrected PCSPF workbook for shipment reconciliation, dispatch, direct contribution, receivables, and equipment. The reference inputs and definitions come directly from the original workbook. The technical report, implementation guide, editable report, workbook, and project README are available from **Reports & documents**.

## Run locally

From the repository root:

```sh
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install -r streamlit/requirements.txt
cd streamlit
python -m streamlit run app.py
```

On Windows, activate the environment with `.venv\Scripts\Activate.ps1`. Keep the original files at the root of the checkout.

## Streamlit Community Cloud

In [Streamlit Community Cloud](https://share.streamlit.io/), create an app using this repository and the branch containing the implementation. Set the entry point to `streamlit/app.py` and select **Python 3.12** in Advanced settings. Community Cloud discovers `streamlit/requirements.txt` beside the entry point. The service requires no keys, databases, paid dependencies, or external APIs. Keep the repository checkout intact so the app can read the original source files. See the [Community Cloud deployment guide](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy).

## Workbook sections

| Original worksheet | Application page |
| --- | --- |
| START HERE | Start here |
| DASHBOARD | Dashboard |
| CONTROL | Control center |
| TRANSACTIONS | Shipments |
| EQUIPMENT LOG | Equipment & fuel |
| COST MODEL | Direct-cost model |
| DISPATCH ANALYSIS | Dispatch analysis |
| RECEIVABLES | Receivables |
| QA TESTS | Quality assurance |
| DATA DICTIONARY | Data dictionary |
| TECHNICAL NOTES | Technical notes |
| CHANGE LOG | Change log |

**Technical notes** includes the source formulas and cell addresses. **Reports & documents** includes a PDF reader and reports based on the current filters. CSV tables can be downloaded individually. The Excel export includes the complete source ledgers for reimport, filtered calculations, controls, receivable indicators and full-ledger exceptions. It also includes the 13 checks in reference mode.

## Enter data and download results

1. The app opens on **Data entry** in **My records**, with blank shipment and equipment fields. Enter one record per completed shipment or equipment period. Use **Add shipment** or **Add equipment record** for another record. Select an existing record to edit it.
2. The app saves each committed field to the current session and validates the record immediately. Live results include only records that pass validation. Open **Quality assurance** to review all flagged records and **Dashboard** to explore and filter the validated results.
3. Use **Download your results** at the end of **Data entry** to download a PDF summary or an Excel workbook with your records, calculated results, and review details. Reimport that workbook to resume in another session.
4. To upload existing data, open **Import from a file** on **Data entry**. Imports append by default. Select the replacement option to replace only the ledgers present in the upload. Download CSV and Excel templates from **Control center**.

CSV accepts separate shipment and equipment ledgers. XLSX accepts the original PCSPF layout or the app template, with sheets named `TRANSACTIONS` and `EQUIPMENT LOG`. Use the workbook’s controlled commodity list and ISO dates or local timestamps in a consistent time zone. Alternative inputs are required when the hypothetical scenario is enabled. Leave paid dates blank for unpaid invoices.

XLSX imports read source inputs as literal values. The app computes formula columns from those inputs. Uploads are limited to 15 MiB per file and 50,000 input records per ledger. Upload synthetic or anonymized data on public deployments. The app keeps data for the current session and does not write uploads to disk.

Select **Synthetic reference** from the sidebar to inspect the original example and the 13 workbook QA checks. This mode uses the workbook review date of **2026-11-09**. The workbook marks all present payment dates as `PAID`, including 21 dates after that review date. The app shows those rows in QA and includes them in the original reference results. In **My records**, results exclude invalid rows, duplicate shipment or equipment IDs, and payments after the selected review date. The exception ledgers retain the affected rows.

## Reference results

| Indicator | Recomputed |
| --- | ---: |
| Shipments / independent equipment periods | 100 / 12 |
| Baseline / alternative ticket match | 85% / 97% |
| Baseline / alternative dispatch total | 5,885 / 5,383 min |
| Baseline / alternative dispatch median | 59.0 / 53.5 min |
| Constructed difference | 502 min |
| Billed revenue | $47,461.52 |
| Direct costs | $33,838.16 |
| Direct contribution | $13,623.36 |
| Open plus overdue receivables | $9,743.28 |
| Original QA | 13 / 13 passed |

The sample illustrates deterministic calculations with fabricated data. Direct contribution excludes fixed overhead, depreciation, tax and interest. Equipment costs are independent of shipment costs. The original validation report covers the Excel edition.

## Automated verification

From the repository root:

```sh
python -m pip install -r streamlit/requirements-dev.txt
cd streamlit
python -m pytest -q
```

The suite compares Python results to the original workbook’s cached cell values, verifies the 13 acceptance tests, and exercises input mutations, review dates, upload and export round trips, and PDF generation.
