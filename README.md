# FinAutomate | Excel/VBA financial analysis and valuation platform

[![tests](https://github.com/KartikPawar1411/FinAutomate/actions/workflows/tests.yml/badge.svg)](https://github.com/KartikPawar1411/FinAutomate/actions/workflows/tests.yml)
![platform](https://img.shields.io/badge/Excel_VBA-16_modules_·_1%2C303_lines-0A2540)
![ledger](https://img.shields.io/badge/Python_%2B_SQLite-point--in--time_ledger-1F5AA6)
![data](https://img.shields.io/badge/demo_data-100%25_synthetic-B42318)

**One Excel workbook that takes raw financial extracts to a finished valuation: it imports and validates filings, quarantines bad records, reconciles LTM periods, and builds annual company reports, trading comps, a football field and a five-year DCF, with every number traceable to its source row.**

> **Demo data is synthetic.** Every company, filing, share price and FX rate in this repository is invented for demonstration. The workbook does not connect to a market-data service, and its outputs are not audited analysis or investment recommendations.

**Result (synthetic ACME case, valuation date 31 March 2024, LTM to 31 December 2023).** Against three peers, the median EV/EBITDA multiple of **22.93x** implies **$65.24 per diluted share**. The four comps methods put the peer interquartile range at **$62.08–$78.00**. The five-year DCF gives **$23.01** at an **8.57% WACC** and 2.5% terminal growth. Before any of that runs, the ledger accepted **58 of 61** dated records and quarantined **3** for review. Separately, all **340** annual ratio outputs match an independent Python calculation.

[![ACME valuation summary](docs/img/valuation-case.png)](reports/Valuation_Case.pdf)
<sub>The valuation summary page as exported by the workbook. Click it for the PDF.</sub>

| Open | What it is |
|---|---|
| [**Workbook**](FinAutomate.xlsm) | The platform: 24 sheets driven from a Home control sheet, with VBA for import, cleaning, validation, ratios, reporting, comps and DCF |
| [**Valuation report**](reports/Valuation_Case.pdf) | One A4 page: implied prices by method, football field, DCF, operating commentary and basis |
| [**Annual company report**](reports/ACME_Annual_Review.pdf) | ACME FY2020–FY2023 trends, margins, leverage and multiples in reporting currency |
| [**Peer comparison**](reports/Peer_Comparison.pdf) | Latest filing for each of the six annual issuers, each in its own period and currency |
| [**VBA source**](vba_modules/) | All 16 modules as text, checked in CI against the code inside the workbook |
| [**Valuation guide**](docs/VALUATION_PLATFORM.md) · [**User guide**](docs/USER_GUIDE.md) | Input contracts, review actions, LTM methods and the operator workflow |
| [**Presentation design**](design/) | A 9-slide web deck, a valuation one-pager and a dashboard concept, read from the saved workbook |

## The case in numbers

| | |
|---|---:|
| Annual workflow: issuers / filings imported / accepted / rejected | 6 / 21 / **20** / 1 |
| Ratios per accepted filing / outputs reconciled independently | 17 / **340 of 340** |
| Dated ledger: files / rows imported / accepted / quarantined | 2 / 61 / **58** / 3 |
| ACME LTM revenue / EBITDA (USD m) | 7,000.0 / 1,540.0 |
| Peer median EV/revenue · EV/EBITDA · EV/EBIT · P/E | 5.49x · **22.93x** · 26.78x · 35.71x |
| Implied price at peer median: EV/revenue · EV/EBITDA · EV/EBIT · P/E | $71.50 · **$65.24** · $62.13 · $65.00 |
| DCF: enterprise value / equity value (USD m) | 14,189.09 / 11,504.09 |
| DCF price per diluted share (WACC 8.57%, g 2.5%) | **$23.01** |
| Native Excel valuation assertions passed | 17 / 17 |
| Excel refresh at 50,000 imported records (one measured run) | 5.324 s |

## What the workbook shows

**1. Trading comps turn into a price range, method by method.** Peer statistics exclude the target. Each quartile multiple is applied to ACME's LTM metric and bridged from enterprise value to equity value per diluted share, with minority and preferred claims in the bridge.

![Trading comps: peer statistics and implied prices](docs/img/trading-comps.png)

**2. The football field puts the four methods side by side.** Interquartile ranges run from $62.08 (EV/EBIT P25) to $78.00 (EV/revenue P75). EV/revenue gives the widest range.

![Football field: implied price per diluted share](docs/img/football-field.png)

**3. The DCF is a separate check, and it lands well below the comps.** Five forecast years at 6.0% revenue growth and a 22.0% EBITDA margin, end-year discounting, a CAPM WACC of 8.57% and a 2.5% perpetual growth terminal value give $23.01 per share. The sensitivity grid runs from $14.10 to $49.19 across WACC ±2 points and growth 1.5–3.5%. The workbook shows the difference rather than blending it away: the operating assumptions, terminal value and peer set are all on the sheet for review.

![Five-year DCF with WACC and growth sensitivity](docs/img/dcf.png)

**4. Bad data is stopped before it reaches a model.** In the dated ledger, two versions of the same quarter published on the same day with different revenue are quarantined as a conflict, and a record with revenue reported as "TBD" is quarantined as invalid. A reviewer must record a review before an approval, and the decision log is append-only. Source revenue ties to normalised revenue with zero difference for every file, period type and currency.

![Quarantined records in the lineage ledger](docs/img/quarantine.png)
![Quality control: dispositions and revenue tie-out](docs/img/quality-control.png)

**5. The annual workflow keeps every filing and says why it was kept or rejected.** One of 21 imported filings (DBRA FY2023, `Other_OpEx = TBD`) is rejected; the other 20 feed the 17 ratios, the dashboard and the reports. Each row keeps its source file and row, record ID, batch ID and SHA-256 of the source file.

![Annual import: validation status and cleaning notes](docs/img/annual-validation.png)

<details>
<summary><b>Gallery: Home controls, dashboard, annual reports, LTM reconciliation, benchmark</b></summary>

![Home control sheet](docs/img/home.png)
![Annual dashboard](docs/img/dashboard.png)
![ACME annual review PDF](docs/img/annual-report.png)
![Peer comparison PDF](docs/img/peer-comparison.png)
![LTM reconciliation: four quarters, or FY + YTD - prior YTD](docs/img/ltm-reconciliation.png)
![Measured benchmark stages](screenshots/Performance.svg)

</details>

## Built to be checked

- **Five checks on every push (GitHub Actions), none of them needing Excel:**
  - **VBA source lint.** [`check_vba_source.py`](scripts/check_vba_source.py) opens the workbook's `vbaProject.bin`, decompresses each module and confirms that all 16 files in `vba_modules/` match the code inside `FinAutomate.xlsm` line by line, that nothing is missing on either side, and that every module declares `Option Explicit`.
  - **Annual ratios.** [`test_workbook.py`](scripts/test_workbook.py) recomputes all 17 ratios for the 20 accepted filings from the raw CSVs and compares them with the values Excel saved: 340 of 340 match, each cell is a live formula, and no sheet holds a cached error.
  - **Dated financial engine.** [`test_valuation.py`](scripts/test_valuation.py) runs 30 checks on the SQLite ledger: duplicate files, publication cutoffs, revisions, missing or overlapping quarters, currency changes, leap-day and fiscal-year transitions, the FY + YTD − prior YTD bridge, review rules and the EV bridge.
  - **Reproducible fixture.** The synthetic filings, prices and FX inputs regenerate byte for byte from [`valuation_fixture.py`](scripts/valuation_fixture.py).
  - **Reproducible staging.** [`check_staged_tables.py`](scripts/check_staged_tables.py) rebuilds all seven tables the workbook loads (153 rows) from the source filings and confirms they match the committed copies.
- **Excel-side tests (Windows, run locally).** [`test_excel.ps1`](scripts/test_excel.ps1) drives the real VBA through import, duplicates, conflicts, the selector, PDF export and error paths. [`test_valuation_excel.ps1`](scripts/test_valuation_excel.ps1) checks the DCF, peer valuation, sensitivities and file safety against independent values: 17 of 17 pass ([results](docs/valuation_excel_tests.json)).
- **Missing is not zero.** Missing inputs show as N/A and non-meaningful denominators (negative EBITDA, zero earnings) as N/M rather than a number.
- **Traceable.** Every LTM figure lists the signed source record IDs it was built from, and **Trace source records** filters the lineage ledger to them.
- **Measured, not estimated.** The annual demo run took 4.018 s from loading six files through two PDF exports; one native scale run measured 0.889 s, 1.428 s and 5.324 s for 1,000, 10,000 and 50,000 records. These are single local runs, not guarantees, and no manual baseline was measured. Details: [benchmark report](docs/BENCHMARKING.md), [upgrade report](docs/UPGRADE_REPORT.md).

## How it works

```mermaid
flowchart LR
    A[Annual CSV or XLSX] --> B[VBA import, cleaning, validation]
    B --> C[Financial statements and 17 ratios]
    C --> D[Dashboard and PDF reports]
    E[Dated quarterly and annual CSVs] --> F[Python validation and SQLite ledger]
    F --> G[LTM reconciliation and lineage]
    H[Prices, FX, assumptions, peer choices] --> I[Excel trading comps and DCF]
    G --> I
    I --> J[Valuation summary and PDF]
```

The two workflows use separate input contracts. The annual workflow runs entirely in the saved workbook. Refreshing dated valuation inputs and submitting exception reviews require Python 3 and SQLite.

## Run it

1. Clone the repository to a writable folder.

   ```powershell
   git clone https://github.com/KartikPawar1411/FinAutomate.git
   cd FinAutomate
   ```

2. Open `FinAutomate.xlsm` in Excel Desktop for Windows with your normal macro-security settings.
3. On **Dashboard**, change the company selector to inspect another issuer. ACME reports USD 7,000 million of FY2023 revenue; ENFL reports EUR 3,500 million. Each company stays in its reporting currency.
4. On **Home**, choose **Company** or **Comparison**, then **Export PDF**.
5. Choose **Open valuation workspace** on **Home**. The saved case is ready to inspect. Python 3 on `PATH` is needed only to refresh dated inputs or submit a review.

For an import demo, use **Import financial data**, then **Run full workflow**, starting from the [input template](templates/import_template.csv).

## Check and rebuild

The checks CI runs (Python 3, standard library only, any OS):

```powershell
python scripts/check_vba_source.py
python scripts/test_workbook.py
python scripts/test_valuation.py
python scripts/check_staged_tables.py
```

The Excel integration tests and the build need Excel Desktop for Windows:

```powershell
.\scripts\test_excel.ps1
.\scripts\test_valuation_excel.ps1
python scripts/valuation_data.py           # restage valuation tables from valuation/filings
.\scripts\assemble_workbook.ps1            # rebuild FinAutomate.xlsm from the template and vba_modules/
.\scripts\export_readme_images.ps1         # refresh docs/img/ (needs: pip install pymupdf pillow)
python design/build_design.py              # rebuild the presentation layer (needs: pip install openpyxl)
```

The build imports `vba_modules/` through Excel COM and needs VBA project access; see the [developer guide](docs/DEVELOPER_GUIDE.md). The image export works on a read-only copy with macros disabled, so it shows only saved outputs. The benchmarks ran on Windows 11, Excel 16.0 build 20527 and Python 3.15.2; the current reports and images were exported with Excel 16.0 build 20625.

```
FinAutomate.xlsm           the platform (template: FinAutomate_Template.xlsx)
vba_modules/               16 VBA modules: import, cleaning, validation, ratios, dashboard,
                           reporting, export, logging, provenance, valuation, comps, DCF
scripts/                   Python ledger (periods.py, valuation_data.py), fixture, tests,
                           Excel COM build/test/benchmark scripts, README image export
sample_data/ templates/    synthetic annual extracts, edge cases, import template
valuation/                 synthetic dated filings, market and FX inputs, staged tables
reports/                   exported PDF reports
docs/                      guides, formulas, QA checklist, benchmarks, test results, img/
design/                    presentation layer: web deck, one-pager and dashboard concept
```

## Presentation design

`design/` adds a presentation layer in the same navy and blue palette as the workbook and its reports.
`python design/build_design.py` regenerates all of it from the values saved in `FinAutomate.xlsm` (no VBA runs):

- `design/slides/project/`: a 9-slide web deck (one HTML file per slide plus a shared `deck.css`)
- `design/canvas/project/`: a valuation one-pager (`Main.dc.html`) and a dashboard concept (`Dashboard.dc.html`)

Like the rest of the repository, every company, filing, price and FX rate in it is synthetic.

| One-pager | Deck |
|---|---|
| ![Valuation one-pager](design/preview/one_pager.png) | ![Deck slides](design/preview/deck_slides_1.png) |

## Financial basis and limitations

- All company financials, prices and FX observations are synthetic.
- Annual statements stay in each issuer's reporting currency; the annual workflow does not translate or pool currencies.
- Dated valuations use the supplied inputs. Analysts remain responsible for sources, reporting basis, peer selection and assumptions.
- The DCF uses configurable operating drivers and terminal assumptions. It does not model a debt schedule, tax-loss carryforwards or a changing capital structure.
- Outputs are analytical examples. They are not independently audited and are not investment recommendations.

More detail: [formula dictionary](docs/FORMULAS.md), [QA checklist](docs/QA_CHECKLIST.md), [troubleshooting](docs/TROUBLESHOOTING.md).

Created by [Kartik Pawar](https://github.com/KartikPawar1411).
