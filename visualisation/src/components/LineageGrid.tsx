import { useEffect, useMemo, useState } from 'react'
import { Box, CircularProgress, Stack, Typography } from '@mui/material'
import { AgGridReact } from 'ag-grid-react'
import type { CellClickedEvent, CellClassParams, ColDef, GridApi, GridReadyEvent, ValueFormatterParams } from 'ag-grid-community'
import type { CellRef, GridData } from '../types'

interface LineageGridProps {
  title: string
  data?: GridData
  loading: boolean
  selected?: CellRef
  linked?: CellRef
  issueCells: CellRef[]
  reviewCells: CellRef[]
  dependencyCells: CellRef[]
  missingDependencyCells: CellRef[]
  columnHeaders: Record<number, string>
  highlightedRow?: number
  onCellClick: (cell: CellRef) => void
  darkMode: boolean
}

function matches(cell: CellRef | undefined, side: string, sheet: string, row: number, column: number) {
  return Boolean(cell && cell.side === side && cell.sheet === sheet && cell.row === row && cell.column === column)
}

export default function LineageGrid({ title, data, loading, selected, linked, issueCells, reviewCells, dependencyCells, missingDependencyCells, columnHeaders, highlightedRow, onCellClick, darkMode }: LineageGridProps) {
  const [gridApi, setGridApi] = useState<GridApi>()
  const columnDefs = useMemo<ColDef[]>(() => {
    if (!data) return []
    const cellsInView = (cells: CellRef[]) => new Set(
      cells.filter((cell) => cell.side === data.side && cell.sheet === data.sheet
          && cell.row >= data.rowStart && cell.row <= data.rowEnd)
        .map((cell) => `${cell.row}:${cell.column}`),
    )
    const missingInputs = cellsInView(missingDependencyCells)
    const issues = cellsInView(issueCells)
    const reviews = cellsInView(reviewCells)
    const availableInputs = cellsInView(dependencyCells)
    const cellClass = (params: CellClassParams) => {
      const row = Number(params.data?.__row)
      const column = Number(params.colDef.context?.excelColumn)
      const key = `${row}:${column}`
      if (matches(selected, data.side, data.sheet, row, column)) return 'cell-selected'
      if (matches(linked, data.side, data.sheet, row, column)) return 'cell-linked'
      if (missingInputs.has(key)) return 'cell-missing-dependency'
      if (issues.has(key)) return 'cell-issue'
      if (reviews.has(key)) return 'cell-review'
      if (availableInputs.has(key)) return 'cell-dependency'
      return ''
    }
    return [
      { field: '__row', headerName: '#', pinned: 'left', width: 64, sortable: false, filter: false, cellClass: 'row-number' },
      ...data.columns.map(({ field, excelColumn }) => ({
        field,
        headerName: columnHeaders[excelColumn] ? `${field} · ${columnHeaders[excelColumn]}` : field,
        headerTooltip: columnHeaders[excelColumn] ? `${field} = ${columnHeaders[excelColumn]}` : field,
        width: columnHeaders[excelColumn] ? 190 : 126,
        minWidth: columnHeaders[excelColumn] ? 130 : 86,
        wrapHeaderText: true,
        context: { excelColumn },
        cellClass,
        valueFormatter: ({ value }: ValueFormatterParams) => value == null ? '' : String(value),
      })),
    ]
  }, [columnHeaders, data, dependencyCells, issueCells, linked, missingDependencyCells, reviewCells, selected])

  useEffect(() => {
    if (!gridApi || !data) return
    const focus = [selected, linked].find((cell) => cell?.side === data.side && cell.sheet === data.sheet)
    if (!focus) return
    const rowIndex = data.rows.findIndex((row) => Number(row.__row) === focus.row)
    const column = data.columns.find((item) => item.excelColumn === focus.column)?.field
    if (rowIndex < 0 || !column) return
    const frame = window.requestAnimationFrame(() => {
      gridApi.ensureIndexVisible(rowIndex, 'middle')
      gridApi.ensureColumnVisible(column, 'middle')
      gridApi.setFocusedCell(rowIndex, column)
      const rowNode = gridApi.getDisplayedRowAtIndex(rowIndex)
      if (rowNode) gridApi.flashCells({ rowNodes: [rowNode], columns: [column] })
    })
    return () => window.cancelAnimationFrame(frame)
  }, [data, gridApi, linked, selected])

  const handleClick = (event: CellClickedEvent) => {
    if (!data || event.colDef.field === '__row') return
    const column = Number(event.colDef.context?.excelColumn)
    if (!column) return
    onCellClick({ side: data.side, sheet: data.sheet, row: Number(event.data.__row), column })
  }

  return (
    <Box className="workbook-panel">
      <Stack direction="row" justifyContent="space-between" alignItems="center" px={1.4} py={1}>
        <div>
          <Typography variant="subtitle2">{title}</Typography>
          <Typography variant="caption" color="text.secondary">
            {data ? `${data.sheet} · rows ${data.rowStart}–${data.rowEnd} of ${data.maxRow}` : 'No workbook window loaded'}
          </Typography>
        </div>
        {loading && <CircularProgress size={18} />}
      </Stack>
      <Box className={darkMode ? 'ag-theme-quartz-dark grid-shell' : 'ag-theme-quartz grid-shell'}>
        <AgGridReact
          rowData={data?.rows ?? []}
          columnDefs={columnDefs}
          onGridReady={(event: GridReadyEvent) => setGridApi(event.api)}
          onCellClicked={handleClick}
          defaultColDef={{ resizable: true, sortable: false, filter: false }}
          rowClassRules={{ 'row-lineage': (params) => Number(params.data?.__row) === highlightedRow }}
          rowHeight={30}
          headerHeight={52}
          suppressCellFocus={false}
          enableCellTextSelection
        />
      </Box>
    </Box>
  )
}
