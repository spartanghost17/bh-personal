# DIGDB Migration Review

A local, read-only visualisation of the migration register, source workbooks,
migrated workbooks, and cell-level audit evidence.

## Start the app

From `visualisation/`:

```powershell
npm install
npm run dev
```

`npm install` is required once on every fresh clone because `node_modules` is
generated locally and is intentionally not committed to Git.

Open <http://127.0.0.1:5173>. The command starts both the Python API and the
Vite frontend. The Non-LaserScan and EMAT tabs use the registers in
`discovery_output/non-laserscan` and `discovery_output/laserscan`. EMAT checks for
the register on each request. If you opened the tab before Excel saved a register,
use **Check again**. EMAT can also open archive runs and saved checkpoints.
Set `DIGDB_EMAT_OUTPUT_ROOT` before starting the API if your LaserScan notebook
wrote to a custom output folder.

Select one or more **Source years** to filter the progress overview and file
register within each dataset. In EMAT, include **2021** to download the staged review workbook
when available. The original `.xlsb` is packaged with Emma's review files.

To serve a production build on one port:

```powershell
npm run serve
```

`npm run serve` now builds the frontend before starting the API. Then open
<http://127.0.0.1:8765>.

Set `DIGDB_OUTPUT_ROOT` before starting the app to review a different migration
output directory.

## What the colours mean

- Blue: the cell selected by the reviewer.
- Green: the cell on the other side linked by the audit trail.
- Amber: a migrated fallback/review value, or an available rule input.
- Red: a genuinely missing or invalid value.

Clicking a migrated cell traces it to its original workbook cell. Clicking an
original cell traces it forward. Selecting a failure in the right panel moves
and centres both grids on the relevant cells. Performance findings explain
whether POD (detection), POI (identification), or POS (sizing) is missing, why
it could not be calculated, and which prerequisite cells were blank. Cause and
row lists scroll independently with edge shadows even though their scrollbars
are intentionally hidden.

Grid headers keep both the Excel alias and full field name visible while rows
scroll. Selecting evidence highlights the complete original and migrated rows
and shows an explicit row/column lineage banner. Derived RCA and calculation
findings include their governing rule, required columns, current values, and
the exact original RCA cell where one exists.

## File register and handoff exports

The **File register** tab groups original files into Succeeded, Needs approval,
Failed, and Skipped outcomes. Each audited file has a colour-coded Excel
download and an unformatted CSV containing its affected rows, exact migrated
cell, original row/cell evidence, Excel column aliases, full column names,
missing inputs, their original cell references, values, and reasons. The file
register and contract register can be filtered by primary cause, and returning
from a workbook retains the selected dashboard tab and filters.

**Download Emma handoff** creates one Excel workbook with a colour-coded
`File Summary` sheet and a filterable `Findings` sheet covering the complete
migration run. The workbook is generated from the current master register and
audit files when it is requested.

After an Excel-mode notebook run, the same handoff is also assembled under
`discovery_output/emma-review/<file-type>/<success|review-required|failed>/<year>/<original-file-name>/<contract>/`.
The original workbook sits once in its file folder. Each contract folder has
its migrated workbook when available and a styled findings workbook. The Emma
package contains no CSV files; unusually long folder names get a stable hash
suffix so Windows can open the files. Run `generate_emma_review_package.ipynb` from the
project root to rebuild this package from the existing migration register,
without rerunning Excel migration. Generated handoff files remain outside Git.
