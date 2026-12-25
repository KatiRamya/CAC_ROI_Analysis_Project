# Customer Acquisition Cost and ROI Analysis — Data Analytics Mini Project (Teks Academy)

**Company (fictional):** Khata Cloud, a Pune-based GST billing and accounting SaaS for small Indian businesses
**Stack:** Microsoft Excel (data) + Power BI Desktop (dashboard)
**Data:** 10,000 paying customers acquired Jan 2023 – Dec 2025 through 8 channels, monthly spend / leads / trials / targets per channel, 20 Indian cities, INR

## Folders
| Folder | Contents |
|---|---|
| `data/` | `CAC_ROI_Data.xlsx`: README, 8 named Excel Tables (tblCustomers, tblChannels, tblPlans, tblSegments, tblGeography, tblChannelSpend, tblTargets, tblKPIThresholds), Data_Dictionary, Validation (63 live formula checks) |
| `powerbi/` | `01` Power Query M (FilePath parameter + 9 queries, incl. plan-margin merge, bands and survival flag) · `02` DAX Date table + 4 calculated columns · `03` 40 DAX measures with format/folder · `04` DAX query view script that creates all measures at once · `05` 47 DAX unit tests · `06` theme JSON · `07` page-by-page dashboard design |
| `screens/` | Power BI-style reference renders of the 5 dashboard pages |
| `eda/` | 10 EDA charts used in Chapter 7 |
| `report/` | Project report (`.docx` and `.pdf`), its figures, and the scripts that build it and verify its TOC page numbers |
| `trainer_plan/` | 10-day trainer plan with daily goals, tasks, deliverables, checkpoints, answer key and rubric |
| `scripts/` | Trainer-only Python scripts that regenerate everything |

## Rebuilding everything (trainers, optional)
Requires Python 3.10+ (pandas, numpy, matplotlib, openpyxl, pillow), Node.js with the `docx` package, and LibreOffice.
```
python scripts/01_generate_data.py          # synthetic data (seed 2030) -> data/_generated/*.csv
python scripts/02_build_workbook.py         # Excel workbook
#   recalculate the workbook once (open + save in Excel, or LibreOffice headless) so formula values are cached
python scripts/03_compute_metrics.py        # independent Python figures
python scripts/04_build_powerbi_files.py    # DAX measures, query-view script, unit tests
python scripts/05_eda_charts.py             # EDA charts
python scripts/06_diagrams_and_mockups.py   # diagrams, dashboard mock-ups, page design md
python scripts/07_report_data.py            # report data
node report/build_report.js && python report/verify_pages.py   # repeat until verify_pages exits 0
python scripts/08_trainer_plan.py           # trainer plan
python scripts/09_verify_all.py             # final checks
```
The deliberate business patterns built into the data are listed at the top of `scripts/01_generate_data.py` and in the trainer plan's answer key.
