here is what the initial Microsoft Copilot did and summary:
---

Project Handoff: Excavation Correlation Excel Migration
1. Project objective

We are developing a Python/Jupyter notebook that migrates data from historical pipeline excavation-correlation Excel workbooks into a newer standard workbook/template.

The migration must support:

Single-contract source workbooks.
Multi-contract source workbooks.
Multiple excavation-correlation worksheets within one source workbook.
Contract-specific output files.
Directly copied columns.
Derived columns.
Columns populated by Excel macros.
Correct preservation of POI, POS, and POD logic.
Excel workbooks containing hidden or filtered rows.
Macro-enabled .xlsm source and output files where applicable.

The final deliverable must be a clean, complete .ipynb notebook, not fragments, patches, hotfix scripts, or a .py file.

The latest notebook version discussed was v5_83, although the replacement agent must inspect the actual supplied notebook rather than assuming that version is correct.

2. Main example source workbook

A major test case is:

KMI Q4 2023 MFL3 Excavation Results Correlation.xlsm

This workbook is important because it contains:

Multiple contracts.
Multiple excavation records.
Multiple relevant correlation worksheets.
Hidden or filtered source rows.
Contract identifiers such as:
452053_30G
452055_26B

Relevant source worksheets encountered include:

Excavation Correlation (ML)
Excavation Correlation (DENT)

The notebook must not assume that one workbook corresponds to one contract or that only one correlation worksheet exists.

3. Required output behaviour
Multi-contract processing

For a source workbook containing multiple contracts:

Discover all applicable excavation-correlation sheets.
Read all valid source records, including records hidden by Excel filters.
Determine the contract associated with each row.
Group records by contract.
Create the correct output workbook for each contract.
Preserve the distinction between records originating from different source worksheets.
Prevent rows or values from one contract leaking into another contract’s output.

A repeated value across every row is not automatically valid. Values must be checked at the correct granularity:

Workbook-level
Worksheet-level
Contract-level
Excavation-level
Individual defect/feature-level
4. Source-row handling

A previous source of confusion was that the visible Excel sheet appeared to contain fewer entries than the program detected.

This was caused by source rows being hidden or filtered in Excel. The data still existed in the worksheet and was readable programmatically.

The notebook must therefore:

Read valid hidden/filtered data rows.
Not treat “currently visible in Excel” as the true row count.
Exclude template rows, totals, blank formatted rows, notes, headers, and other non-record rows.
Clearly report:
Physical worksheet rows examined.
Rows identified as valid data records.
Rows rejected.
Rejection reasons.
Valid rows grouped by contract.

The row-validity test must rely on meaningful key fields, not formatting or max_row alone.

5. Column-mapping requirements

Every target column must belong to one of four explicitly documented categories:

Direct copy
Copied from a specified source column.
Derived
Calculated from one or more source values.
Macro-populated
Intentionally left for an Excel macro.
Intentionally blank
No reliable source or derivation exists.

The notebook should contain one central mapping/configuration structure rather than scattered hard-coded column assignments.

For each target column, the mapping should identify:

Target header.
Source sheet type.
Source header or source-header aliases.
Processing category.
Transformation function, if any.
Required or optional status.
Behaviour when the source value is missing.
Whether a macro later overwrites/populates it.

Do not silently leave a column blank merely because an exact header match failed. Header aliases, whitespace, line breaks, punctuation, % symbols, and case differences must be normalised.

6. Columns that have repeatedly caused problems

The replacement agent must pay particular attention to these columns.

ILI Final Peak Depth (%)

This must come from the correct source record and must remain associated with the correct contract and defect/feature.

It must not be:

Taken from the first row and repeated.
Taken from an unrelated worksheet.
Shifted because of bad positional mapping.
Replaced by a workbook-level scalar.
Peak LENGTH Reassessed

This was associated with target cell/column area such as BV, with previous discussion referring to BV4.

It is expected to map from the appropriate source defect-length/reassessed-length field where that source data exists.

It must not be left blank just because the target header differs from the source wording.

The agent must verify the actual business mapping from source headers and values instead of assuming that “peak length” and generic excavation length are interchangeable.

Peak WIDTH Reassessed

This was associated with target cell/column area such as BW, with previous discussion referring to BW4.

It is expected to map from the appropriate source defect-width/reassessed-width field where present.

As with length, the agent must confirm the precise source field and row relationship.

Main RCA Category

This was also being left blank in multi-contract output.

The agent must determine whether it is:

Directly available from the historical source.
Derived through existing logic.
Populated by a macro.
Truly unavailable.

It must not be classified as intentionally blank without evidence.

Nominal Wall Thickness

There was evidence that one nominal-wall-thickness value might have been repeated for all rows, particularly around contract 452055_26B.

The correct scope must be established. If wall thickness varies per excavation or record, it must be copied row by row. If it is contract-level, that should be demonstrated by the source data rather than assumed.

POI, POS, and POD

These were working in an earlier version, then were accidentally removed during later edits.

They must be retained.

The replacement agent must first inspect the current and earlier notebook logic to determine the established definitions. Do not invent new formulas.

The final notebook must explain, in plain language:

What POI means.
What POS means.
What POD means.
Which source fields feed each result.
The calculation or decision logic.
The order in which they are calculated.
Whether a macro is involved.
How blanks and invalid values are handled.
How the result was validated.
7. Macro requirements

Some output columns may be populated by Excel macros rather than Python.

The notebook must distinguish between:

Values written by Python.
Values intentionally left blank before macro execution.
Values calculated by macros.
Values that require Excel recalculation.
Values expected to remain blank.

The final documentation/logging must state:

Which macro or macro stage is used.
When it runs.
Which columns it populates.
Whether it has to run once per workbook, worksheet, contract, or row.
Whether Windows desktop Excel is required.
Whether the resulting workbook must be recalculated and saved.

Important environment constraint:

Python libraries such as openpyxl can preserve VBA when correctly configured but do not execute Excel VBA.
Running VBA normally requires desktop Excel automation, typically through pywin32/COM on Windows.
A Linux VPS/container cannot natively execute desktop Excel macros.

The notebook must not claim that a macro ran if it only preserved the VBA project.

8. Existing configuration and code expectations

A variable named:

PERFORMANCE_OUTPUT_COLS

was previously omitted or left undefined.

The next implementation must:

Define every referenced configuration variable.
Define every function before it is used.
Avoid dependencies on hidden notebook state.
Run successfully after:
Clearing all outputs.
Restarting the kernel.
Running all cells from top to bottom.

The notebook should fail early with a clear message when required files, sheets, headers, templates, macros, or dependencies are missing.

9. Notebook quality requirements

The final deliverable must be a properly structured .ipynb.

Do not provide:

A .py file.
An update script.
A patch.
Isolated replacement cells.
Instructions telling the user what to paste.
One enormous code cell.
Literal \n text embedded throughout Markdown or code.
An unrelated Word document.

Use clearly separated cells, for example:

Purpose and usage.
Imports.
User configuration.
Constants and column aliases.
Workbook/sheet discovery.
Header normalisation.
Source-row extraction.
Contract identification and grouping.
Column mapping.
POI/POS/POD calculation.
Output workbook generation.
Macro handling or macro handoff.
Validation.
Full-migration runner.
Final summary.

Remove obsolete report-generation features, including:

Charts previously produced for John.
Historical schema/report files produced for John and Emma.
Unnecessary diagnostic Excel files from earlier development.

Useful validation logs should remain.

10. Migration modes

Earlier versions included settings such as:

RUN_MIGRATION_PILOT = False

The current goal is full migration rather than only running selected pilot contracts.

If pilot mode remains in the notebook, it must be clearly separated:

RUN_MIGRATION_PILOT = True
Process only configured test contracts.
RUN_MIGRATION_PILOT = False
Process every valid contract discovered in the inputs.

Full-migration mode must not generate the old charts or auxiliary reports.

11. Validation that must be performed

Do not declare the notebook fixed merely because it executes without an exception.

Structural validation

For each output workbook, report:

Source workbook.
Source worksheet.
Contract.
Source record count.
Output record count.
Duplicate count.
Rejected-row count.
Missing required-column count.

The expected relationship should normally be:

valid source records for contract = migrated output records for contract

Any mismatch must be explained.

Field-level validation

At minimum, compare source and output values for:

Contract ID.
Excavation/record identifier.
ILI Final Peak Depth (%).
Peak LENGTH Reassessed.
Peak WIDTH Reassessed.
Nominal Wall Thickness.
Main RCA Category.
POI.
POS.
POD.

Use multiple records from each contract, not only the first row.

Anti-repetition tests

For columns expected to vary:

Compare source unique-value count with output unique-value count.
Flag an output column that contains one repeated value when the source contains several.
Flag suspicious “first value copied down” behaviour.
Check that one contract’s values do not appear in another contract’s output.
Blank-value tests

For each important target column:

Count nonblank source values.
Count nonblank output values.
Identify source rows where a populated value became blank.
Identify output rows populated without a corresponding source value or valid derivation.
POI/POS/POD tests

For selected records:

Print or log the source inputs.
Show the intermediate calculation.
Show the final POI/POS/POD output.
Compare it with established prior behaviour or a trusted workbook.
12. Known regression pattern

The development suffered from repeated regressions:

Fixing multi-contract handling removed or broke POI/POS/POD.
Restoring POI/POS/POD missed reassessed length and width.
Adding mappings introduced undefined functions or variables.
Some row-level values were apparently reduced to contract-level or first-row values.
Notebook structure was damaged by putting code into one blob.
Literal \n characters appeared in generated content.
Partial scripts were supplied instead of a complete notebook.
A claimed fix was not consistently validated against both contracts and all relevant sheets.

The replacement agent must modify the notebook systematically rather than rewriting unrelated working sections.

13. Recommended implementation approach

The agent should use a row-oriented intermediate representation.

Each extracted record should retain fields such as:

Plain Text
source_workbook
source_sheet
source_excel_row
contract_id
record_id
source_values
normalised_source_values

Recommended processing flow:

Plain Text
Discover source workbooks
-> discover correlation worksheets
-> detect header row
-> normalise headers
-> extract valid records, including hidden rows
-> assign each record to its contract
-> apply field mappings per record
-> derive POI/POS/POD
-> write one contract-specific output
-> preserve/run macros as appropriate
-> validate source against output
-> produce a concise migration report

Avoid converting record-level fields into global variables unless they are proven to be constant at that scope.

14. Definition of done

The project is complete only when all of the following are true:

A complete .ipynb is delivered with a working download link.
It runs from a clean kernel without undefined names.
It supports multiple contracts in one source workbook.
It processes all relevant correlation sheets.
It correctly handles hidden and filtered source rows.
It preserves the correct values for each individual row.
ILI Final Peak Depth (%) is correct.
Peak LENGTH Reassessed is correctly mapped.
Peak WIDTH Reassessed is correctly mapped.
Nominal Wall Thickness is at the correct granularity.
Main RCA Category is populated or its blank state is properly justified.
POI, POS, and POD are present and validated.
Macro-populated columns are explicitly identified.
Source/output row counts reconcile by contract.
No cross-contract contamination exists.
No old charts or John/Emma reporting files are generated.
The notebook is cleanly divided into cells.
No literal \n formatting corruption exists.
Validation evidence is included, not just a statement that testing passed.
Prompt to give the next agent

Inspect the attached migration notebook and all supplied source, template, and generated Excel workbooks. Fix the existing notebook in place and return a complete, clean .ipynb, not a patch or separate script.

First establish the actual source-to-target mappings from the workbook headers and row values. Pay particular attention to multi-contract handling, hidden/filtered source rows, ILI Final Peak Depth (%), Peak LENGTH Reassessed, Peak WIDTH Reassessed, Nominal Wall Thickness, Main RCA Category, and the existing POI/POS/POD logic.

Preserve working functionality. Do not remove POI/POS/POD while fixing mappings. Do not replace row-specific values with workbook-level or first-row values. Define all functions and configuration variables, including PERFORMANCE_OUTPUT_COLS, and ensure the notebook runs after a kernel restart using Run All.

Test it against KMI Q4 2023 MFL3 Excavation Results Correlation.xlsm, including Excavation Correlation (ML), Excavation Correlation (DENT), contract 452053_30G, and contract 452055_26B.

Reconcile valid source rows against output rows for each contract. Perform record-level comparisons for the critical columns and tests for repeated-value, blank-value, and cross-contract contamination errors. Clearly distinguish direct-copy, derived, macro-populated, and intentionally blank target columns.

Remove obsolete charts and historical John/Emma schema-report generation, but retain concise validation logs. Return the finished notebook with a direct download link and a short evidence-based summary of the tests performed and any remaining limitations.


---
Here is what the Github copilot agent did

Review and fix the migration notebook:

src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb

Use discovery_output/full_migration/migration_master_register_v43.xlsx as the
authoritative failure register. Preserve strict validation and do not silently
accept missing calculated values.

Fix these defects:

1. Exact dropdown normalization
- Normalize NDE/ILI feature type "NOTHING FOUND" to exact target value
  "Nothing Found" before writing.
- Apply final controlled-value normalization after Emma/taxonomy lookup.
- Add tests for uppercase, lowercase, and mixed-case source values.

2. Main RCA mapping
- Inspect "Defect Types & Error Codes" in the target reference workbook.
- Add approved aliases for:
  FN - A.Spec, FN A.SPEC, FP (ID/OD), REBOUND/REROUND,
  FP - ILI>=10 (Fitting mis-classified as ML), MOR - A.SPEC.
- Resolve each alias to an exact target RCA Error/Category pair.
- Do not invent mappings. Keep unknown values as explicit review/failure items.

3. Excel COM value serialization
- Convert datetime.time values to target-compatible HH:MM text before COM writes.
- Set NumberFormat="@" before writing orientation/time strings.
- Add tests ensuring no datetime.time reaches COM.

4. Workbook layout detection
- Do not run legacy reassessed-block resolution against already-new correlation
  workbooks.
- Introduce explicit legacy/new schema profiles.
- Improve contract-column aliases and worksheet-name recognition.
- Handle differing correlation-sheet layouts through header-based remapping;
  still fail when a required field is ambiguous.

5. Calculation and performance failures
- Persist the complete control log before strict validation raises.
- Report which prerequisites and output columns caused zero valid macro output.
- Diagnose unresolved POS rather than classifying it as Excel automation failure.
- Preserve strict validation for genuinely missing calculated outputs.

6. Exception classification
- Replace substring matching for "com"; it currently matches "Incomplete".
- Use exception types and specific error codes/messages.
- Classify incomplete POD/POI/POS as PERFORMANCE_OUTPUT_INCOMPLETE.

Optimize the batch:

- Cache taxonomy, RCA lookup, Emma review, relationships, and template metadata
  once per batch instead of loading them for every contract.
- Open each source workbook once and stage all its contracts in one pass.
- Consolidate the four post-save openpyxl output reads into one bounded
  iter_rows(values_only=True) read. Do not call .cell() repeatedly on a
  read_only worksheet because it repeatedly reparses worksheet XML.
- Run one validation pass from an in-memory value matrix.
- Write all audit sheets with one ExcelWriter session.
- Reduce Excel CalculateFullRebuild and Save calls. The current flow performs
  them after each control and then opens a second Excel instance for another
  performance pass. Recalculate/save only at required dependency boundaries.
- Reuse one private Excel Application for sequential jobs when cleanup and
  workbook isolation can be guaranteed. Do not run Excel COM concurrently.
- Add perf_counter timings for discovery, staging, planning, COM startup,
  writes, controls, recalculation, validation, audit writing, and total time.

Acceptance criteria:

- Rerun the 25 failed jobs individually and regenerate the master register.
- No exact-dropdown failures for "NOTHING FOUND".
- No datetime.time COM errors.
- No false EXCEL_AUTOMATION_FAILED classification for incomplete performance.
- Every accepted row has six POD/POI/POS values in {-1, 0, 1}.
- Strict macro-output validation remains enabled.
- Add focused regression tests, then run the complete test suite.
- Compare migrated values and audit lineage against the previous successful jobs.
- Report before/after timings, especially for contract 452643_24A.