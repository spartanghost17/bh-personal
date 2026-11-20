# DigDB excavation correlation migration

The deliverable is [the complete migration notebook](src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb), now version 5.89. It is self-contained: it does not import an unavailable migration module or depend on previous kernel state.

Open it with this project's Python environment, restart the kernel, and run all cells. The default `EXECUTION_MODE = 'plan'` discovers and validates mappings without launching Excel. To generate macro-enabled workbooks, select `EXECUTION_MODE = 'excel'` in the settings cell and run all cells again. Full migration is enabled; `RUN_MIGRATION_PILOT = True` limits processing to the configured KMI pilot contracts.

Install the declared environment with `uv sync --extra excel --group dev`. Production requires Windows desktop Excel, pywin32 and psutil. The notebook reports the exact kernel executable when a dependency is missing. PDF/VBA inspection tools used during development are not runtime dependencies.

Outputs, audits, stage logs and `checkpoint.json` are written under `discovery_output/optimized_migration`. Each job has a private Excel process and a 300-second default deadline. Completed jobs are reused only when the source, template, authorities, notebook, configuration and output hash still match. Failed or interrupted jobs are retried. Never run two Excel batches against the same output folder simultaneously.

`PLANNED` means preparation only. `PASSED_WITH_REVIEW` passes the same persisted-value gates as `PASSED`, but still requires the documented business reviews. A workbook belonging to a failed job is a diagnostic artifact, not an accepted migration. The register and contract audits identify the original worksheet and row for each mapped record.

The implementation streams source rows, includes hidden/filtered data, resolves repeated headers within their business sections, and validates saved output from one sequential read. It sets text formatting before COM time writes and writes dates as Excel serial values to prevent timezone shifts. The existing Final Tolerance button requires click context; the worker instead invokes its public VBA `FindSpec` function, caches identical queries, and applies the same comparisons. No button click is falsely reported.

POD/POI/POS follow `migration_input_config/POD, POI & POS rules.pdf`, including detection thresholds and exclusions. Per backend confirmation, this migration always uses 80% certainty. Section 7 requires a blank plus review when a necessary input is unavailable; there is no guessed sizing tolerance. The mapped legacy NDE `DEFECT POF Category` is retained, with its original source cell and a review flag, if missing positive dimensions/wall thickness prevent recalculation and the control cannot return a valid category. Valid new calculations take priority. Cluster POF is a different measurement and is never used as this fallback.

The selectable values and RCA pairs in `Magnetics Dig Verification Correlation Form (1).xlsm` are authoritative. `unique_cleansing_values.xlsx` and the legacy `Defect Type`, `Error Codes`, and `RCA process for Metal Loss` sheets in `453667_12C Excavation Results Correlation (All Points) @80_.xlsm` are additive authorities. `mapping_status` is retained as metadata and is not an approval gate. Spec Type comes from legacy `HR or SHR Reported` for both MFL3 and MFL4: `HR` -> `MFL - HR`, `SHR` -> `MFL - SHR+`, and `MFL`, `MLF`, or blank -> `MFL - SHR`.

The mapping workbook separates NDE Peak Information (rows 41–43) from ILI Defect Data – REASSESSED (rows 80–90). New NDE Peak Length/Width use the legacy NDE block. New Peak LENGTH/WIDTH Reassessed (mapping rows 85–86) use the legacy ILI reassessed block, despite the repeated `DEFECT Length/Width` headings. Per the confirmed instruction, an ILI source blank stays blank. If an NDE dimension exists, `REASSESSED_ILI_DIMENSION_MISSING` identifies both source columns for review; it does not substitute that different measurement.

The follow-up Excel run regenerated 29 affected jobs, restored 274 existing legacy peak POF categories and recovered 1,091 previously blank performance cells. No previously populated performance flags were lost or changed. `peak_pof_before_after.json` records the comparison. `missing_values_source_trace.xlsx` lists dimension comparisons, blank ILI fields with NDE measurements, POF source cells and preflight blockers.

The approved period mapping is quarter-start: Q1→January, Q2→April, Q3→July, Q4→October, stored as a real Excel date and displayed as `mm-yyyy`. Valid quarters are converted directly. A year without a month/quarter, invalid date text, or contradictory date information must be flagged instead of assigning a guessed month. Report dates are also normalized before COM: ambiguous day/month strings and two-digit years require review rather than Excel's locale-dependent interpretation. Several distributed RCA category cells are blank; the existing category fallbacks are retained and explicitly flagged. Unapproved RCA values are failures, not fuzzy matches.

Run the regression suite with `.venv/Scripts/python.exe -m unittest discover -s tests -v`. Tests load the delivered notebook directly and cover real KMI records, hidden rows, differing layouts, row-specific values, exact dropdowns, dates/times, missing formula caches, strict persisted validation, the supplied performance rules and a simulated blocked worker.

Validation artifacts from this repair are under `discovery_output/delivery_validation`; the two KMI pilot artifacts are under `discovery_output/excel_regression`. The historical v43 master register was not present, so comparison with the previous successful outputs and exact selection of its 25 failed jobs could not be performed. The current source set was tested directly instead.

Validation on 20 November 2026 covered 46 workbooks, 111 contract jobs and 3,150 source records. The corrected checkpoint-resume desktop Excel batch finished in 757.45 seconds (12 minutes 37 seconds), with zero Excel/automation failures or timeouts. The 777-row `452643_24A` job remains unaccepted only because required source performance inputs are blank. Audit export is timed separately.

The final saved-workbook reconciliation is:

| Result | Jobs |
| --- | ---: |
| Passed | 6 |
| Passed with business review | 25 |
| Failed validation / requires source input or an explicit business decision | 80 |
| Already uses the target schema | 5 |
| Not a correlation source | 1 |

All 38 regression tests pass. Both requested KMI contracts reconcile (6 and 17 rows), retain six valid performance flags per row, and have no source-to-output value mismatches. They still carry explicitly documented review items. Across the final saved audits, 184,327 mapped cells are exact persisted matches and 29,972 are legitimate calculated outputs; there are zero source-to-target persistence mismatches. Missing performance values were not replaced with guesses.

Start with `failed_row_source_reconciliation_v589.xlsx` for the exact source-versus-target trace, `latest_failure_analysis.xlsx` for aggregate causes, and `migration_master_register.xlsx` for job status. The reconciliation covers all 1,097 persisted failed source rows and 17 planning failures. The principal blockers are blank NDE POF categories, blank context-specific NDE dimensions, blank reassessed ID/OD and depth fields, ten unmatched specification combinations, ambiguous legacy dates/periods, and invalid numeric/orientation inputs. No source-to-target value mismatches remain. `validation_evidence.json`, the per-contract audits and the stage logs provide the supporting evidence. Original source files and templates were preserved.
