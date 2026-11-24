# DigDB excavation correlation migration

The workflow entry point is [the complete migration notebook](src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb), now version 5.95. It uses only code bundled in this repository, including the target-schema calculation worker in `src/digdb/target_schema.py`, and does not depend on previous kernel state.

Open it with this project's Python environment, restart the kernel, and run all cells. The default execution mode is `excel`, which generates macro-enabled workbooks, performs persisted validation, and builds `discovery_output/emma-review`. Set `DIGDB_EXECUTION_MODE=plan` only for a dry run; plan output is isolated under `discovery_output/planning` and cannot replace the production register used by the UI. `DIGDB_OUTPUT_ROOT` can select a different output folder. Full migration is enabled; `RUN_MIGRATION_PILOT = True` limits processing to the configured KMI pilot contracts.

Install the declared environment with `uv sync --extra excel --group dev`. Production requires Windows desktop Excel, pywin32 and psutil. The notebook reports the exact kernel executable when a dependency is missing. PDF/VBA inspection tools used during development are not runtime dependencies.

Outputs, audits, stage logs and `checkpoint.json` are written under `discovery_output/optimized_migration`. Each job has a private Excel process and a 300-second default deadline. Completed jobs are reused only when the source, template, authorities, notebook, configuration and output hash still match. Failed or interrupted jobs are retried. Never run two Excel batches against the same output folder simultaneously.

The local review app in [`visualisation`](visualisation/README.md) turns those outputs into a progress dashboard and a side-by-side Excel evidence viewer. It supports dark and light themes, contract/status filtering, deep links, failure-cause navigation, and two-way cell lineage: click a migrated cell to locate its original source, or click a source cell to trace it forward. From `visualisation/`, run `npm install` once and then `npm run dev`.

`PLANNED` means preparation only. `PASSED_WITH_REVIEW` passes the same persisted-value gates as `PASSED`, but still requires the documented business reviews. `FAILED_VALIDATION` can still have a useful migrated workbook: it means the workbook was generated but must not be accepted until the listed missing inputs or decisions are resolved. The register and contract audits identify the original worksheet, source cell, target cell and reason for each finding.

The implementation streams source rows, always includes hidden/filtered data per Emma's confirmed instruction, resolves repeated headers within their business sections, and validates saved output from one sequential read. The first notebook cell exposes `INCLUDE_FILTERED_HIDDEN_ROWS = True` so an Excel filter cannot silently remove migration records. It sets text formatting before COM time writes and writes dates as Excel serial values to prevent timezone shifts. The existing Final Tolerance button requires click context; the worker instead invokes its public VBA `FindSpec` function, caches identical queries, applies the same comparisons, and formats the displayed bounds to the template's one-decimal precision. No button click is falsely reported.

Workbooks that already use a correlation target schema are no longer skipped. The notebook preserves each historical layout, copies the workbook, and runs a calculation-only route for orientation, field depth, peak POF, residuals, `FindSpec`, and POD/POI/POS. Six supplied target generations are bound by semantic header occurrence, including older KMI files whose initial and reassessed fields share the same label. The template Check rules are applied without opening its blocking dialog: inconsistent cells are coloured orange, matching the VBA, and each failed prerequisite is written to the audit. The original workbook is never edited.

The template's tolerance buttons count rows using the Region column, although the mapping says Region is absent from legacy files. On migrated workbooks the worker writes a visually blank formula in Region at the last data row, allowing the original VBA buttons to find every row while leaving the displayed Region blank. The formula is present only in newly generated v5.95 workbooks; older output must be regenerated to gain this fix.

POD/POI/POS follow `migration_input_config/POD, POI & POS rules.pdf`, including detection thresholds and exclusions. Per backend confirmation, this migration always uses 80% certainty. Section 7 requires a blank plus review when a necessary input is unavailable; there is no guessed sizing tolerance. The mapped legacy NDE `DEFECT POF Category` is retained, with its original source cell and a review flag, if missing positive dimensions/wall thickness prevent recalculation and the control cannot return a valid category. Valid new calculations take priority. Cluster POF is a different measurement and is never used as this fallback.

The selectable values and RCA pairs in `Magnetics Dig Verification Correlation Form (1).xlsm` are authoritative. `unique_cleansing_values.xlsx` and the legacy `Defect Type`, `Error Codes`, and `RCA process for Metal Loss` sheets in `453667_12C Excavation Results Correlation (All Points) @80_.xlsm` are additive authorities. `mapping_status` is retained as metadata and is not an approval gate. Spec Type comes from legacy `HR or SHR Reported` for both MFL3 and MFL4: `HR` -> `MFL - HR`, `SHR` -> `MFL - SHR+`, and `MFL`, `MLF`, or blank -> `MFL - SHR`.

The mapping workbook separates NDE Peak Information (rows 41–43) from ILI Defect Data – REASSESSED (rows 80–90). New NDE Peak Length/Width use the legacy NDE block. New Peak LENGTH/WIDTH Reassessed (mapping rows 85–86) use the legacy ILI reassessed block, despite the repeated `DEFECT Length/Width` headings. Per the confirmed instruction, an ILI source blank stays blank. If an NDE dimension exists, `REASSESSED_ILI_DIMENSION_MISSING` identifies both source columns for review; it does not substitute that different measurement.

The final clean notebook run regenerated every job from an empty canonical output folder. It restored existing legacy peak POF categories where the calculation prerequisites were unavailable and retained source-to-target audit evidence for every mapped field. Missing performance inputs remain explicit validation findings rather than guessed values.

The approved period mapping is quarter-start: Q1→January, Q2→April, Q3→July, Q4→October, stored as a real Excel date and displayed as `mm-yyyy`. Both `YYYY Qn` and `Qn YYYY` are converted directly. When Period contains only a year or is blank, the month and year come from the row's ILI Receive Date and the audit records that fallback. Invalid report-date text, malformed numerics/orientations and unapproved selectable values no longer abort the whole contract: the unsafe target cell stays blank and receives an exact review item. Several distributed RCA category cells are blank; the existing category fallbacks are retained and explicitly flagged rather than linked to an unrelated Period cell.

Run the regression suite with `.venv/Scripts/python.exe -m unittest discover -s tests -v`. Tests load the delivered notebook directly and cover real KMI records, hidden rows, differing layouts, row-specific values, exact dropdowns, dates/times, missing formula caches, strict persisted validation, the supplied performance rules and a simulated blocked worker.

The canonical generated outputs are under `discovery_output/optimized_migration`. The historical v43 master register was not present, so the current source set was tested directly instead.

The 21 November 2026 v5.90 baseline covered 46 source workbooks, 111 contract jobs and 3,150 accepted source records. That desktop Excel batch finished in 913.85 seconds, created every migrated workbook and had zero Excel/automation failures. Those figures predate the expanded 2025 data and are retained only as a historical performance baseline.

The last clean v5.93 run against the expanded source set, before target-schema calculation-only processing was enabled, regenerated 190 legacy contract workbooks with zero technical failures:

| Result | Jobs |
| --- | ---: |
| Passed | 6 |
| Passed with business review | 92 |
| Failed validation / migrated but requires performance inputs | 92 |
| Target-schema source files identified for calculation-only processing | 41 files / 42 worksheets |
| Not a correlation source | 1 |

The v5.94 calculation-only pilot used the named 2025 HydroForm workbook end to end. It preserved VBA, processed 63 data rows, populated all six POD/POI/POS outputs on every row, generated an audit/register/Emma package, and correctly classified remaining template consistency findings as validation failures rather than automation failures. Missing performance values are explained from saved Performance Evidence rather than replaced with guesses.

Start with the visualisation dashboard or `discovery_output/optimized_migration/migration_master_register.xlsx` for job status. Each contract's audit workbook contains Field Comparison, Row Lineage, Review Items, Validation Failures, calculation evidence and source scans. The remaining acceptance blockers are performance prerequisites such as blank NDE POF categories, context-specific dimensions, reassessed ID/OD/depth inputs, or unmatched specification combinations. Dirty dates, numerics, orientations and dropdown values are migrated around safely: only the unsafe target cell stays blank and is linked to a precise review item. Original source files and templates were preserved.
