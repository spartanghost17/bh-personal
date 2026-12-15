import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  Alert,
  Box,
  Button,
  Card,
  CardContent,
  Chip,
  Divider,
  FormControl,
  InputLabel,
  MenuItem,
  Pagination,
  Paper,
  Select,
  Skeleton,
  Stack,
  TextField,
  Tooltip,
  Typography,
} from '@mui/material'
import ArrowBackIcon from '@mui/icons-material/ArrowBack'
import ArrowForwardIcon from '@mui/icons-material/ArrowForward'
import CenterFocusStrongIcon from '@mui/icons-material/CenterFocusStrong'
import ErrorOutlineIcon from '@mui/icons-material/ErrorOutline'
import { api } from '../api'
import type { CellRef, Dataset, GridData, Issue, Job, JobDetail, Mapping, PerformanceEvidence, RowTrace } from '../types'
import LineageGrid from './LineageGrid'

interface WindowState {
  rowStart: number
  columnStart: number
}

const DEFAULT_WINDOW: WindowState = { rowStart: 1, columnStart: 1 }
const ISSUE_PAGE_SIZE = 50

function numberToColumn(value: number) {
  let number = value
  let output = ''
  while (number > 0) {
    number -= 1
    output = String.fromCharCode(65 + (number % 26)) + output
    number = Math.floor(number / 26)
  }
  return output || '?'
}

function displayValue(value: unknown) {
  if (value === null || value === undefined || value === '') return '∅ blank'
  if (typeof value === 'object') return JSON.stringify(value)
  return String(value)
}

function mappingSourceCell(mapping: Mapping): CellRef | undefined {
  if (!mapping.sourceSheet || !mapping.sourceRow || !mapping.sourceColumn) return undefined
  return { side: 'source', sheet: mapping.sourceSheet, row: Number(mapping.sourceRow), column: Number(mapping.sourceColumn) }
}

function isBlank(value: unknown) {
  return value === null || value === undefined || (typeof value === 'string' && value.trim() === '')
}

function differsFromSnapshot(current: unknown, saved: unknown) {
  if (isBlank(current) && isBlank(saved)) return false
  if (!isBlank(current) && !isBlank(saved) && Number.isFinite(Number(current)) && Number.isFinite(Number(saved))) {
    return Math.abs(Number(current) - Number(saved)) > Math.max(1e-8, Math.abs(Number(saved)) * 1e-9)
  }
  return displayValue(current) !== displayValue(saved)
}

function imperialConversion(mapping: Mapping) {
  if (mapping.treatment === 'SOURCE_COLUMN_UNIT_CONVERSION') return mapping.reason
  if (mapping.sourceUnit !== 'IMPERIAL' || isBlank(mapping.oldValue) || isBlank(mapping.expectedValue)) return undefined
  const column = Number(mapping.targetColumn)
  const millimetres = [23, 26, 32, 33, 36, 37, 50, 55, 56, 59, 60, 69, 74, 75, 77, 78]
  const metres = [40, 47]
  const rule = millimetres.includes(column)
    ? { source: 'in', target: 'mm', factor: 25.4 }
    : metres.includes(column)
      ? { source: 'ft', target: 'm', factor: 0.3048 }
      : column === 45
        ? { source: 'ft/s', target: 'm/s', factor: 0.3048 }
        : undefined
  if (!rule) return undefined
  const oldValue = Number(mapping.oldValue)
  const migratedValue = Number(mapping.expectedValue)
  if (!Number.isFinite(oldValue) || !Number.isFinite(migratedValue)
      || Math.abs(oldValue * rule.factor - migratedValue) > Math.max(1e-8, Math.abs(migratedValue) * 1e-9)) return undefined
  return `${oldValue} ${rule.source} × ${rule.factor} = ${Number(migratedValue.toPrecision(10))} ${rule.target}`
}

function mappingTargetCell(mapping: Mapping, targetSheet: string): CellRef | undefined {
  if (!targetSheet || !mapping.targetRow || !mapping.targetColumn) return undefined
  return { side: 'target', sheet: targetSheet, row: Number(mapping.targetRow), column: Number(mapping.targetColumn) }
}

function cellMatch(cell: CellRef, row?: number, column?: number, sheet?: string) {
  return Number(row) === cell.row && Number(column) === cell.column && (!sheet || sheet === cell.sheet)
}

function cellLabel(cell: CellRef, includeSheet = false) {
  const address = `${numberToColumn(cell.column)} · row ${cell.row}`
  return includeSheet ? `${cell.sheet} · ${address}` : address
}

const PERFORMANCE_LABELS: Record<string, string> = {
  pod_i: 'Initial POD (detection)',
  poi_i: 'Initial POI (identification)',
  pos_i: 'Initial POS (sizing)',
  pod: 'Reassessed POD (detection)',
  poi: 'Reassessed POI (identification)',
  pos: 'Reassessed POS (sizing)',
}

const PERFORMANCE_HELP: Record<string, string> = {
  pod_i: 'Was the feature detectable using the initial NDE depth and applicable specification threshold?',
  pod: 'Was the feature detectable using the reassessed NDE depth and applicable specification threshold?',
  poi_i: 'Do the initial NDE and ILI feature classification and ID/OD location agree?',
  poi: 'Do the NDE and reassessed ILI feature classification and ID/OD location agree?',
  pos_i: 'Is the initial depth within the selected sizing tolerance?',
  pos: 'Is the reassessed depth within the selected sizing tolerance?',
}

const PERFORMANCE_RULES: Record<string, string> = {
  pod_i: 'Initial POD needs the initial NDE peak depth, NDE POF category, NDE peak length and width, pipeline diameter, and specification type. Those inputs select the applicable detection threshold.',
  pod: 'Reassessed POD uses the reassessed NDE peak depth together with the NDE POF category, peak dimensions, pipeline diameter, and specification type to select the applicable detection threshold.',
  poi_i: 'Initial POI compares NDE and reported ILI feature type, ID/OD location, and associations. Two blank association fields count as a match.',
  poi: 'Reassessed POI compares NDE and reassessed ILI feature type, ID/OD location, and associations. Two blank association fields count as a match.',
  pos_i: 'Initial POS compares initial NDE depth with initial ILI depth using the selected specification type, sizing mode and certainty.',
  pos: 'Reassessed POS compares reassessed NDE depth with final ILI depth using the selected specification type, sizing mode and certainty.',
}

const REVIEW_RELATED_COLUMNS: Record<string, number[]> = {
  // The category is a new derived field; the old workbook only contains the
  // RCA error that the reviewer must use to choose that category.
  MANUAL_RCA_REQUIRED: [84],
  EXISTING_RCA_CATEGORY_FALLBACK: [84],
  RCA_MAPPING_REVIEW_REQUIRED: [84],
  RCA_PAIR_MISMATCH: [84],
}

const CALCULATION_RELATED_COLUMNS: Record<number, number[]> = {
  25: [24], // NDE orientation degrees <- NDE clock orientation
  49: [48], // ILI orientation degrees <- ILI clock orientation
  58: [54, 55, 56, 50], // ILI POF <- depth, dimensions and wall thickness
}

interface DerivedRule {
  title: string
  rule: string
  columns: number[]
}

function derivedRuleForIssue(issue: Issue): DerivedRule | undefined {
  if (issue.issue_code === 'MANUAL_RCA_REQUIRED') {
    return {
      title: 'RCA requirement',
      rule: 'If any initial POD, POI or POS result is 0, Main RCA Error and Main RCA Category must contain one exact approved pair. The category is derived from the approved error/category authority; it is never guessed from a similar description.',
      columns: [84, 83, 90, 91, 92],
    }
  }
  if (issue.issue_code === 'EXISTING_RCA_CATEGORY_FALLBACK') {
    return {
      title: 'RCA category fallback',
      rule: 'The legacy Main RCA Error is retained. Its category comes from the explicitly approved fallback list because the supplied template authority has a blank category for this exact error.',
      columns: [84, 83],
    }
  }
  if (issue.issue_code === 'RCA_MAPPING_REVIEW_REQUIRED' || issue.issue_code === 'RCA_PAIR_MISMATCH') {
    return {
      title: 'RCA pair validation',
      rule: 'Main RCA Error and Main RCA Category must match one exact approved pair from the authoritative template and cleansing list. Unknown, partial or conflicting pairs remain blank for review.',
      columns: [84, 83],
    }
  }
  if (issue.issue_code === 'CALCULATION_OUTPUT_INCOMPLETE') {
    const targetColumn = Number(issue.target_col)
    const labels: Record<number, string> = {
      25: 'NDE orientation degrees require a valid NDE clock orientation.',
      49: 'ILI orientation degrees require a valid ILI clock orientation.',
      58: 'ILI Peak POF requires ILI peak depth, ILI dimensions and nominal wall thickness.',
    }
    return {
      title: 'Calculated output requirement',
      rule: labels[targetColumn] ?? 'This calculated output is blank because one or more required calculation inputs or workbook controls did not produce a valid value.',
      columns: [targetColumn, ...(CALCULATION_RELATED_COLUMNS[targetColumn] ?? [])],
    }
  }
  if (issue.issue_code === 'REASSESSED_ILI_DIMENSION_MISSING') {
    const targetColumn = Number(issue.target_col)
    return {
      title: 'Reassessed ILI dimension requirement',
      rule: 'The reassessed target must come from the reassessed ILI section. An NDE dimension is a different measurement and cannot be substituted when the ILI value is blank.',
      columns: [targetColumn, targetColumn === 74 ? 36 : 37],
    }
  }
  if (issue.issue_code === 'LEGACY_PEAK_POF_RETAINED') {
    return {
      title: 'Peak POF fallback requirement',
      rule: 'The legacy NDE Peak POF is retained only when it is an approved category and the new calculation cannot run because wall thickness or peak dimensions are missing. A calculated result takes priority.',
      columns: [35, 26, 36, 37],
    }
  }
  if (issue.issue_code === 'PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE') {
    return {
      title: 'Period fallback requirement',
      rule: 'A year-only or blank Period has no month. The current notebook rule uses the month and year from ILI Receive Date and flags the result for review.',
      columns: [2, 11],
    }
  }
  if (issue.issue_code === 'PERIOD_INFERRED_FROM_ILI_REPORT_DATE') {
    return {
      title: 'Previous Period fallback',
      rule: 'This saved output was generated by the previous rule using ILI Report Received Date. Notebook 5.91 now uses ILI Receive Date; regenerate this migration output to apply the corrected fallback.',
      columns: [2, 12],
    }
  }
  return undefined
}

function columnToNumber(value: string) {
  return [...value.toUpperCase()].reduce((total, character) => total * 26 + character.charCodeAt(0) - 64, 0)
}

function performanceReason(evidence: PerformanceEvidence) {
  const reason = evidence.reason?.trim() ?? ''
  const field = evidence.field?.split('_')[0]
  const reasons = reason.split('; ').filter(Boolean)
  const relevant = reasons.filter((part) => {
    if (part.startsWith('POS ')) return field === 'pos'
    if (part.startsWith('ID/OD ')) return field === 'poi'
    if (part.startsWith('POD ')) return field !== 'poi' || evidence.below_spec == null
    return true
  })
  return relevant.join('; ') || reason
}

function performanceRelatedColumns(evidence?: PerformanceEvidence) {
  if (!evidence?.field) return []
  const reason = performanceReason(evidence)
  if (reason.startsWith('Feature input missing or unapproved:')) {
    return (reason.match(/\b(?:R|AO)\b/g) ?? []).map(columnToNumber)
  }
  const prerequisiteColumns: Record<string, number[]> = {
    pod_i: [30, 35, 36, 37, 10, 52],
    pod: [31, 35, 36, 37, 10, 52],
    poi_i: [18, 28, 41, 51],
    poi: [18, 28, 41, 70],
    pos_i: [30, 54, 52, 53, 35],
    pos: [31, 73, 52, 53, 35],
  }
  const columns = new Set<number>(prerequisiteColumns[evidence.field] ?? [])
  if (reason.includes('ID/OD identification input missing')) {
    columns.add(28)
    columns.add(evidence.field.endsWith('_i') ? 51 : 70)
  }
  for (const token of reason.match(/\b(?:R|AO|AB|AY|AD|AE|AI|AJ|AK|AZ|BR|CB|CC|CD|CF|H|J|Z)\b/g) ?? []) {
    columns.add(columnToNumber(token))
  }
  const selected = reason.match(/result ([A-Z]{1,2}) missing/)
  if (selected) columns.add(columnToNumber(selected[1]))
  return [...columns]
}

function issueButtonLabel(issue: Issue) {
  const performanceFields = ['pod_i', 'poi_i', 'pos_i', 'pod', 'poi', 'pos']
  const performanceField = issue.performance_evidence?.field ?? (issue.issue_code === 'PERFORMANCE_OUTPUT_INCOMPLETE'
    ? performanceFields[Number(issue.target_col) - 90]
    : undefined)
  if (performanceField) return `${PERFORMANCE_LABELS[performanceField]} · row ${issue.target_row}`
  if (issue.target_row) {
    const field = issue.target_header || (issue.target_col ? numberToColumn(Number(issue.target_col)) : 'row')
    return `${field} · row ${issue.target_row}`
  }
  return `Source row ${issue.source_row ?? '?'}`
}

interface CompareViewProps {
  dataset: Dataset
  job: Job
  onBack: () => void
  darkMode: boolean
}

export default function CompareView({ dataset, job, onBack, darkMode }: CompareViewProps) {
  const scopedApi = api[dataset]
  const [detail, setDetail] = useState<JobDetail>()
  const [error, setError] = useState('')
  const [sourceSheet, setSourceSheet] = useState('')
  const [targetSheet, setTargetSheet] = useState('')
  const [sourceWindow, setSourceWindow] = useState<WindowState>(DEFAULT_WINDOW)
  const [targetWindow, setTargetWindow] = useState<WindowState>(DEFAULT_WINDOW)
  const [sourceGrid, setSourceGrid] = useState<GridData>()
  const [targetGrid, setTargetGrid] = useState<GridData>()
  const [loadingSource, setLoadingSource] = useState(false)
  const [loadingTarget, setLoadingTarget] = useState(false)
  const [selectedCell, setSelectedCell] = useState<CellRef>()
  const [linkedCell, setLinkedCell] = useState<CellRef>()
  const [activeMapping, setActiveMapping] = useState<Mapping>()
  const [activeIssue, setActiveIssue] = useState<Issue>()
  const [issuePages, setIssuePages] = useState<Record<string, number>>({})
  const [traceLoading, setTraceLoading] = useState(false)
  const [activeTrace, setActiveTrace] = useState<RowTrace>()
  const traceRequest = useRef<AbortController>(undefined)
  const traceCache = useRef(new Map<number, RowTrace>())

  useEffect(() => {
    setDetail(undefined)
    setError('')
    setSelectedCell(undefined)
    setLinkedCell(undefined)
    setActiveMapping(undefined)
    setActiveIssue(undefined)
    setIssuePages({})
    setSourceWindow(DEFAULT_WINDOW)
    setTargetWindow(DEFAULT_WINDOW)
    setSourceGrid(undefined)
    setTargetGrid(undefined)
    const listing = job.source_worksheets ?? ''
    const laserListing = job.migration_route === 'LASERSCAN_TEMPLATE_COPY' && job.output_exists
      && ['source data individual box', 'digcom listing', 'digcom output'].includes(listing.toLowerCase())
    setSourceSheet(laserListing ? listing : '')
    setTargetSheet(laserListing ? 'Excavation Correlation' : '')
    const request = new AbortController()
    scopedApi.job(job.job_id, request.signal)
      .then((payload) => {
        if (request.signal.aborted) return
        setDetail(payload)
        const lineageSheet = String(payload.rowLineage[0]?.source_sheet ?? '')
        const source = payload.sourceSheets.includes(lineageSheet)
          ? lineageSheet
          : payload.sourceSheets.includes('Excavation Correlation')
            ? 'Excavation Correlation'
            : payload.sourceSheets[0] ?? ''
        const target = payload.targetSheets.includes('Excavation Correlation')
          ? 'Excavation Correlation'
          : payload.targetSheets[0] ?? ''
        setSourceSheet((current) => payload.sourceSheets.includes(current) ? current : source)
        setTargetSheet((current) => payload.targetSheets.includes(current) ? current : target)
      })
      .catch((reason: Error) => { if (!request.signal.aborted) setError(reason.message) })
    return () => {
      request.abort()
      traceRequest.current?.abort()
    }
  }, [scopedApi, job.job_id, job.migration_route, job.output_exists, job.source_worksheets])

  useEffect(() => {
    if (!sourceSheet) return
    const request = new AbortController()
    setLoadingSource(true)
    scopedApi.grid(job.job_id, 'source', sourceSheet, sourceWindow.rowStart, sourceWindow.rowStart + 89, 1, 120, request.signal)
      .then((payload) => { if (!request.signal.aborted) setSourceGrid(payload) })
      .catch((reason: Error) => { if (!request.signal.aborted) setError(reason.message) })
      .finally(() => { if (!request.signal.aborted) setLoadingSource(false) })
    return () => request.abort()
  }, [scopedApi, job.job_id, sourceSheet, sourceWindow.rowStart])

  useEffect(() => {
    if (!targetSheet) return
    const request = new AbortController()
    setLoadingTarget(true)
    scopedApi.grid(job.job_id, 'target', targetSheet, targetWindow.rowStart, targetWindow.rowStart + 89, 1, 120, request.signal)
      .then((payload) => { if (!request.signal.aborted) setTargetGrid(payload) })
      .catch((reason: Error) => { if (!request.signal.aborted) setError(reason.message) })
      .finally(() => { if (!request.signal.aborted) setLoadingTarget(false) })
    return () => request.abort()
  }, [scopedApi, job.job_id, targetSheet, targetWindow.rowStart])

  const revealCell = useCallback((cell: CellRef) => {
    const next = { rowStart: Math.max(1, cell.row - 16), columnStart: Math.max(1, cell.column - 3) }
    if (cell.side === 'source') {
      setSourceSheet(cell.sheet)
      setSourceWindow(next)
    } else {
      setTargetSheet(cell.sheet)
      setTargetWindow(next)
    }
  }, [])

  const selectMapping = useCallback((mapping: Mapping, selectedSide: 'source' | 'target', issue?: Issue) => {
    const source = mappingSourceCell(mapping)
    const target = mappingTargetCell(mapping, targetSheet)
    const selected = selectedSide === 'source' ? source : target
    const linked = selectedSide === 'source' ? target : source
    setActiveMapping(mapping)
    setActiveIssue(issue)
    setSelectedCell(selected)
    setLinkedCell(linked)
    if (selected) revealCell(selected)
    if (linked) revealCell(linked)
  }, [revealCell, targetSheet])

  async function showTrace(row: number | undefined, show: (trace: RowTrace) => void) {
    if (!detail) return
    traceRequest.current?.abort()
    setTraceLoading(false)
    if (!detail.rowTraceAvailable || !row || row < 6 || row >= 6 + (job.output_rows ?? 0)) {
      setActiveTrace(undefined)
      show(detail)
      return
    }
    const cached = traceCache.current.get(row)
    if (cached) {
      setActiveTrace(cached)
      show(cached)
      return
    }
    const request = new AbortController()
    traceRequest.current = request
    setTraceLoading(true)
    setActiveTrace(undefined)
    setActiveMapping(undefined)
    setActiveIssue(undefined)
    setLinkedCell(undefined)
    try {
      const trace = await scopedApi.trace(job.job_id, row, request.signal)
      if (request.signal.aborted) return
      if (traceCache.current.size >= 30) {
        const oldest = traceCache.current.keys().next().value
        if (oldest !== undefined) traceCache.current.delete(oldest)
      }
      traceCache.current.set(row, trace)
      setActiveTrace(trace)
      show(trace)
    } catch (reason) {
      if (!request.signal.aborted) setError(`Could not read row ${row} evidence. ${String(reason)}`)
    } finally {
      if (!request.signal.aborted) setTraceLoading(false)
    }
  }

  function handleCellClick(cell: CellRef) {
    if (!detail) return
    const targetRow = cell.side === 'target' && cell.sheet === 'Excavation Correlation'
      ? cell.row
      : cell.side === 'source'
        ? Number(detail.rowLineage.find((item) => item.source_sheet === cell.sheet && Number(item.source_row) === cell.row)?.target_row)
        : undefined
    setSelectedCell(cell)
    void showTrace(targetRow, (trace) => inspectCell(cell, trace))
  }

  function inspectCell(cell: CellRef, trace: RowTrace) {
    if (!detail) return
    if (cell.side === 'target' && cell.sheet !== 'Excavation Correlation') {
      setActiveIssue(undefined)
      setActiveMapping(undefined)
      setLinkedCell(undefined)
      return
    }
    const directIssue = cell.side === 'target'
      ? detail.issues.find((item) => cellMatch(cell, item.target_row, item.target_col))
      : undefined
    const relatedRcaIssue = cell.side === 'target' && cell.column === 83
      ? detail.issues.find((item) => Number(item.target_row) === cell.row && (
          item.issue_code === 'MANUAL_RCA_REQUIRED'
          || item.issue_code === 'EXISTING_RCA_CATEGORY_FALLBACK'
          || item.issue_code === 'RCA_MAPPING_REVIEW_REQUIRED'
          || item.issue_code === 'RCA_PAIR_MISMATCH'
        ))
      : undefined
    const issue = directIssue ?? relatedRcaIssue
    if (issue) {
      inspectIssue(issue, trace)
      return
    }
    const mapping = cell.side === 'target'
      ? trace.mappings.find((item) => cellMatch(cell, item.targetRow, item.targetColumn))
      : trace.mappings.find((item) => cellMatch(cell, item.sourceRow, item.sourceColumn, item.sourceSheet))
    setSelectedCell(cell)
    setActiveIssue(undefined)
    if (!mapping) {
      setActiveMapping(undefined)
      const lineage = cell.side === 'source'
        ? detail.rowLineage.find((item) => item.source_sheet === cell.sheet && Number(item.source_row) === cell.row)
        : detail.rowLineage.find((item) => Number(item.target_row) === cell.row)
      const rowLink = lineage && cell.side === 'source'
        ? { side: 'target' as const, sheet: targetSheet, row: Number(lineage.target_row), column: 2 }
        : lineage
          ? { side: 'source' as const, sheet: String(lineage.source_sheet), row: Number(lineage.source_row), column: 1 }
          : undefined
      setLinkedCell(rowLink)
      if (rowLink) revealCell(rowLink)
      return
    }
    selectMapping(mapping, cell.side)
  }

  function handleIssue(issue: Issue) {
    void showTrace(Number(issue.target_row), (trace) => inspectIssue(issue, trace))
  }

  function inspectIssue(issue: Issue, trace: RowTrace) {
    if (!detail) return
    const evidence = issue.performance_evidence ?? trace.performanceEvidence.find((item) =>
      Number(item.target_excel_row) === Number(issue.target_row) && Number(item.target_col) === Number(issue.target_col),
    )
    if (evidence) issue = { ...issue, performance_evidence: evidence, reason: performanceReason(evidence) || issue.reason }
    setActiveIssue(issue)
    if (issue.performance_evidence && issue.target_row && issue.target_col) {
      const target = {
        side: 'target' as const,
        sheet: 'Excavation Correlation',
        row: Number(issue.target_row),
        column: Number(issue.target_col),
      }
      const relatedColumns = performanceRelatedColumns(issue.performance_evidence)
      const prerequisites = trace.mappings.filter((item) =>
        Number(item.targetRow) === Number(issue.target_row)
        && relatedColumns.includes(Number(item.targetColumn))
        && item.sourceColumn,
      )
      const evidenceInputs = issue.performance_evidence.inputs ?? {}
      const prerequisite = prerequisites.find((item) => {
        const value = evidenceInputs[numberToColumn(Number(item.targetColumn))]
        return value === null || value === undefined || value === ''
      }) ?? prerequisites[0]
      const source = prerequisite && mappingSourceCell(prerequisite)
      setActiveMapping(undefined)
      setSelectedCell(target)
      setLinkedCell(source)
      revealCell(target)
      if (source) revealCell(source)
      return
    }
    const explicitSource = issue.source_sheet && issue.source_row && issue.source_column
      ? {
          side: 'source' as const,
          sheet: issue.source_sheet,
          row: Number(issue.source_row),
          column: Number(issue.source_column),
        }
      : undefined
    let mapping = issue.target_row
      ? trace.mappings.find((item) => Number(item.targetRow) === Number(issue.target_row) && Number(item.targetColumn) === Number(issue.target_col))
      : undefined
    const mappingSource = mapping && (explicitSource ?? mappingSourceCell(mapping))
    if (mapping && mappingSource) {
      const target = mappingTargetCell(mapping, 'Excavation Correlation')
      const source = mappingSource
      setActiveMapping(mapping)
      setSelectedCell(target ?? source)
      setLinkedCell(target ? source : undefined)
      if (target) revealCell(target)
      if (source) revealCell(source)
      return
    }
    const relatedColumns = issue.issue_code === 'CALCULATION_OUTPUT_INCOMPLETE'
      ? CALCULATION_RELATED_COLUMNS[Number(issue.target_col)] ?? []
      : issue.issue_code
        ? REVIEW_RELATED_COLUMNS[issue.issue_code] ?? []
        : []
    const relatedMapping = issue.target_row
      ? trace.mappings.find((item) =>
          Number(item.targetRow) === Number(issue.target_row)
          && relatedColumns.includes(Number(item.targetColumn))
          && item.sourceColumn,
        )
      : undefined
    if (issue.target_row && relatedMapping) {
      const target = { side: 'target' as const, sheet: 'Excavation Correlation', row: Number(issue.target_row), column: Number(issue.target_col || 1) }
      const source = mappingSourceCell(relatedMapping)
      setSelectedCell(target)
      setLinkedCell(source)
      setActiveMapping(relatedMapping)
      revealCell(target)
      if (source) revealCell(source)
      return
    }
    if (issue.target_row) {
      const cell = { side: 'target' as const, sheet: 'Excavation Correlation', row: Number(issue.target_row), column: Number(issue.target_col || 1) }
      setSelectedCell(cell)
      setLinkedCell(explicitSource)
      setActiveMapping(undefined)
      revealCell(cell)
      if (explicitSource) revealCell(explicitSource)
    } else if (explicitSource) {
      setSelectedCell(explicitSource)
      setLinkedCell(undefined)
      setActiveMapping(undefined)
      revealCell(explicitSource)
    }
  }

  const issueMarkers = useMemo(() => {
    const missing: CellRef[] = []
    const review: CellRef[] = []
    if (!detail) return { missing, review }
    const byTarget = new Map(detail.mappings.map((mapping) => [`${mapping.targetRow}:${mapping.targetColumn}`, mapping]))
    const bySource = new Map<string, Mapping>()
    for (const mapping of detail.mappings) {
      if (mapping.sourceColumn) bySource.set(`${mapping.sourceSheet}:${mapping.sourceRow}`, mapping)
    }
    for (const issue of detail.issues) {
      if (issue.target_row && issue.target_col && targetSheet === 'Excavation Correlation') {
        const cell = { side: 'target' as const, sheet: targetSheet, row: Number(issue.target_row), column: Number(issue.target_col) }
        const mapping = byTarget.get(`${issue.target_row}:${issue.target_col}`)
        const savedValue = issue.performance_evidence?.value
          ?? mapping?.persistedValue
          ?? mapping?.expectedValue
          ?? issue.actual
        if (issue.kind === 'review' && !isBlank(savedValue)) review.push(cell)
        else missing.push(cell)
        continue
      }
      if (issue.source_row && issue.source_sheet) {
        const mapping = bySource.get(`${issue.source_sheet}:${issue.source_row}`)
        const cell = mapping && mappingSourceCell(mapping)
        if (cell) missing.push(cell)
      }
    }
    return { missing, review }
  }, [detail, targetSheet])

  const activeDependencies = useMemo(() => {
    const provided: CellRef[] = []
    const missing: CellRef[] = []
    if (!detail || !activeIssue?.target_row) return { provided, missing }

    const columns = activeIssue.performance_evidence
      ? performanceRelatedColumns(activeIssue.performance_evidence)
      : derivedRuleForIssue(activeIssue)?.columns ?? []
    const evidenceInputs = activeIssue.performance_evidence?.inputs ?? {}

    for (const column of columns) {
      if (column === Number(activeIssue.target_col)) continue
      const mapping = (activeTrace?.mappings ?? detail.mappings).find((item) =>
        Number(item.targetRow) === Number(activeIssue.target_row)
        && Number(item.targetColumn) === column,
      )
      const target = mappingTargetCell(mapping ?? {
        targetRow: activeIssue.target_row,
        targetColumn: column,
      }, targetSheet)
      const alias = numberToColumn(column)
      const targetValue = Object.prototype.hasOwnProperty.call(evidenceInputs, alias)
        ? evidenceInputs[alias]
        : mapping?.persistedValue ?? mapping?.expectedValue
      const targetBucket = isBlank(targetValue) ? missing : provided
      if (target) targetBucket.push(target)

      const source = mapping && mappingSourceCell(mapping)
      if (source) {
        const sourceBucket = isBlank(mapping.oldValue) ? missing : provided
        sourceBucket.push(source)
      }
    }
    return { provided, missing }
  }, [activeIssue, activeTrace, detail, targetSheet])

  const issueGroups = useMemo(() => {
    const grouped = new Map<string, Issue[]>()
    for (const issue of detail?.issues ?? []) {
      const key = issue.issue_code ?? 'REVIEW_REQUIRED'
      const group = grouped.get(key)
      if (group) group.push(issue)
      else grouped.set(key, [issue])
    }
    return [...grouped.entries()].sort((a, b) => b[1].length - a[1].length)
  }, [detail])

  const sourceColumnHeaders = useMemo(() => {
    const headers: Record<number, string> = sourceSheet === job.source_worksheets ? { ...detail?.sourceColumnHeaders } : {}
    for (const mapping of activeTrace?.mappings ?? detail?.mappings ?? []) {
      if (mapping.sourceSheet === sourceSheet && mapping.sourceColumn && mapping.sourceHeader) {
        headers[Number(mapping.sourceColumn)] = mapping.sourceHeader
      }
    }
    return headers
  }, [activeTrace, detail, job.source_worksheets, sourceSheet])

  const targetColumnHeaders = useMemo(() => {
    const headers: Record<number, string> = {}
    for (const row of detail?.columnMapping ?? []) {
      if (row.target_col && row.target_name) headers[Number(row.target_col)] = String(row.target_name)
    }
    for (const mapping of detail?.mappings ?? []) {
      if (mapping.targetColumn && mapping.targetHeader) headers[Number(mapping.targetColumn)] = mapping.targetHeader
    }
    return headers
  }, [detail])

  const inspectorSourceCell = [selectedCell, linkedCell].find((cell) => cell?.side === 'source')
  const inspectorTargetCell = [selectedCell, linkedCell].find((cell) => cell?.side === 'target')
  const visibleSourceRow = inspectorSourceCell && sourceGrid?.sheet === inspectorSourceCell.sheet
    ? sourceGrid.rows.find((row) => Number(row.__row) === inspectorSourceCell.row)
    : undefined
  const currentSourceLoaded = Boolean(visibleSourceRow && inspectorSourceCell)
  const currentSourceValue = visibleSourceRow && inspectorSourceCell
    ? visibleSourceRow[numberToColumn(inspectorSourceCell.column)]
    : undefined

  if (!detail && !error && (!sourceSheet || !targetSheet)) {
    return <Stack spacing={2}><Skeleton height={55} /><Skeleton variant="rounded" height={650} /></Stack>
  }

  return (
    <Stack spacing={1.5}>
      <Stack direction={{ xs: 'column', md: 'row' }} justifyContent="space-between" alignItems={{ md: 'center' }} gap={1}>
        <Stack direction="row" alignItems="center" gap={1}>
          <Button startIcon={<ArrowBackIcon />} onClick={onBack}>Dashboard</Button>
          <Divider orientation="vertical" flexItem />
          <Box>
            <Typography variant="h5">{job.contract_id}</Typography>
            <Typography color="text.secondary" variant="body2">Source-to-target evidence viewer</Typography>
          </Box>
        </Stack>
        <Stack direction="row" gap={1} flexWrap="wrap">
          <Chip label={job.status?.replaceAll('_', ' ') ?? 'RUNNING'} color={job.status?.startsWith('FAILED') ? 'error' : 'default'} />
          {detail && <Chip label={detail.rowTraceAvailable ? `${detail.rowLineage.length.toLocaleString()} traced rows` : `${detail.mappings.length} mapped cells`} variant="outlined" />}
          {detail && <Chip label={`${detail.issues.length} findings`} variant="outlined" />}
          {detail?.performanceCertainty != null && (
            <Chip label={`Saved POS certainty · ${Math.round(detail.performanceCertainty * 100)}%`}
              color={detail.performanceCertainty === 0.9 ? 'warning' : 'default'} variant="outlined" />
          )}
        </Stack>
      </Stack>

      <Paper variant="outlined" className="source-identity">
        <Box className="source-identity-heading">
          <Typography variant="overline" color="text.secondary">Original source</Typography>
          <Typography variant="subtitle2">Workbook provenance</Typography>
        </Box>
        <Box className="source-identity-item">
          <Typography variant="caption" color="text.secondary">Year</Typography>
          <Typography variant="body2" fontWeight={800}>{job.source_year ?? 'Unknown'}</Typography>
        </Box>
        <Box className="source-identity-item">
          <Typography variant="caption" color="text.secondary">Type</Typography>
          <Typography variant="body2" fontWeight={800}>{job.source_type ?? 'Unclassified'}</Typography>
        </Box>
        <Box className="source-identity-file">
          <Typography variant="caption" color="text.secondary">File</Typography>
          <Tooltip title={job.source_workbook ?? ''} placement="bottom-start">
            <Typography variant="body2" fontWeight={800}>{job.source_file ?? job.source_workbook?.split(/[\\/]/).at(-1) ?? 'Unknown workbook'}</Typography>
          </Tooltip>
        </Box>
      </Paper>

      {error && <Alert severity="error" onClose={() => setError('')}>{error}</Alert>}
      {!job.output_exists && <Alert severity="warning">
        {detail?.sourceNotes?.length ? detail.sourceNotes.join(' ') : job.error || job.failure_code?.replaceAll('_', ' ') || 'This job has no migrated workbook.'}
      </Alert>}

      <Box className="compare-layout">
        <Box className="compare-main">
          <Stack direction={{ xs: 'column', xl: 'row' }} gap={1} mb={1}>
            <WindowControls
              label="Original workbook"
              sheets={detail?.sourceSheets ?? (sourceSheet ? [sourceSheet] : [])}
              sheet={sourceSheet}
              setSheet={setSourceSheet}
              window={sourceWindow}
              setWindow={setSourceWindow}
              maxRow={sourceGrid?.maxRow}
              maxColumn={sourceGrid?.maxColumn}
            />
            <WindowControls
              label="Migrated workbook"
              sheets={detail?.targetSheets ?? (targetSheet ? [targetSheet] : [])}
              sheet={targetSheet}
              setSheet={setTargetSheet}
              window={targetWindow}
              setWindow={setTargetWindow}
              maxRow={targetGrid?.maxRow}
              maxColumn={targetGrid?.maxColumn}
            />
          </Stack>

          <Paper variant="outlined" className="evidence-legend">
            <Typography variant="caption" fontWeight={800}>Cell evidence</Typography>
            <Box className="evidence-legend-items">
              <span><i className="legend-swatch legend-selected" />Selected</span>
              <span><i className="legend-swatch legend-linked" />Exact counterpart</span>
              <span><i className="legend-swatch legend-review" />Migrated value needs review</span>
              <span><i className="legend-swatch legend-dependency" />Available rule input</span>
              <span><i className="legend-swatch legend-missing" />Missing or invalid</span>
            </Box>
          </Paper>

          {inspectorSourceCell && inspectorTargetCell && (
            <Paper variant="outlined" className="lineage-trace">
              <Stack direction={{ xs: 'column', md: 'row' }} alignItems={{ md: 'center' }} gap={1}>
                <Typography variant="overline" color="primary.main">Ported row</Typography>
                <Chip size="small" color="success" variant="outlined" label={`Original ${cellLabel(inspectorSourceCell, true)}`} />
                <ArrowForwardIcon fontSize="small" color="action" />
                <Chip size="small" color="primary" variant="outlined" label={`Migrated ${cellLabel(inspectorTargetCell)}`} />
                <Typography variant="body2" color="text.secondary">
                  {activeMapping
                    ? `${activeMapping.sourceHeader ?? sourceColumnHeaders[inspectorSourceCell.column] ?? 'Original column'} → ${activeMapping.targetHeader ?? targetColumnHeaders[inspectorTargetCell.column] ?? 'migrated column'}`
                    : 'This row was ported, but the selected cell has no one-to-one target column.'}
                </Typography>
              </Stack>
            </Paper>
          )}

          <Box className="grid-pair">
            <LineageGrid
              title="Original"
              data={sourceGrid}
              loading={loadingSource}
              selected={selectedCell}
              linked={linkedCell}
              issueCells={issueMarkers.missing}
              reviewCells={issueMarkers.review}
              dependencyCells={activeDependencies.provided}
              missingDependencyCells={activeDependencies.missing}
              columnHeaders={sourceColumnHeaders}
              highlightedRow={inspectorSourceCell?.row}
              onCellClick={handleCellClick}
              darkMode={darkMode}
            />
            <LineageGrid
              title="Migrated"
              data={targetGrid}
              loading={loadingTarget}
              selected={selectedCell}
              linked={linkedCell}
              issueCells={issueMarkers.missing}
              reviewCells={issueMarkers.review}
              dependencyCells={activeDependencies.provided}
              missingDependencyCells={activeDependencies.missing}
              columnHeaders={targetColumnHeaders}
              highlightedRow={inspectorTargetCell?.row}
              onCellClick={handleCellClick}
              darkMode={darkMode}
            />
          </Box>

          {traceLoading ? (
            <Alert severity="info" role="status">Reading evidence for the selected row…</Alert>
          ) : activeIssue ? (
            <IssueInspector issue={activeIssue} mapping={activeMapping} mappings={activeTrace?.mappings ?? detail?.mappings ?? []} sourceCell={inspectorSourceCell} targetCell={inspectorTargetCell} currentSourceLoaded={currentSourceLoaded} currentSourceValue={currentSourceValue} />
          ) : (
            <MappingInspector mapping={activeMapping} sourceCell={activeMapping && mappingSourceCell(activeMapping)} targetCell={activeMapping && mappingTargetCell(activeMapping, targetSheet)} currentSourceLoaded={currentSourceLoaded} currentSourceValue={currentSourceValue} />
          )}
        </Box>

        <Paper className="issues-panel" variant="outlined">
          <Stack direction="row" alignItems="center" gap={1} mb={0.5}>
            <ErrorOutlineIcon color="error" />
            <Typography variant="h6">Why this needs attention</Typography>
          </Stack>
          <Typography color="text.secondary" variant="body2" mb={1.5}>
            Select a cause, then a row. The related source and migrated cells will move into view.
          </Typography>
          {detail?.mappingLimitReached && (
            <Alert severity="info" sx={{ mb: 1 }}>
              This workbook exceeds the in-app cell trace limit. The audit workbook contains the complete trace.
            </Alert>
          )}
          {!detail && !error && <Typography color="text.secondary" variant="body2">Reading audit findings…</Typography>}
          {detail && !detail.auditAvailable && <Alert severity="info">No calculation audit is available for this job.</Alert>}
          {detail?.auditAvailable && issueGroups.length === 0 && <Alert severity="success">No audit findings for this contract.</Alert>}
          <Stack spacing={1} className="issue-list">
            {issueGroups.map(([code, issues]) => {
              const page = issuePages[code] ?? 1
              const first = (page - 1) * ISSUE_PAGE_SIZE
              return (
                <Card key={code} variant="outlined" className="issue-card">
                  <CardContent sx={{ p: '12px !important' }}>
                    <Stack direction="row" justifyContent="space-between" alignItems="center" gap={1}>
                      <Tooltip title={code}><Typography variant="subtitle2" className="cause-title">{code.replaceAll('_', ' ')}</Typography></Tooltip>
                      <Chip size="small" label={issues.length} />
                    </Stack>
                    <Stack direction="column" gap={0.6} mt={1} className="issue-row-list">
                      {issues.slice(first, first + ISSUE_PAGE_SIZE).map((issue, index) => (
                        <Button key={`${code}-${first + index}`} size="small" variant={activeIssue?.issue_code === issue.issue_code && activeIssue?.target_row === issue.target_row && activeIssue?.target_col === issue.target_col && activeIssue?.source_row === issue.source_row ? 'contained' : 'outlined'} onClick={() => handleIssue(issue)} className="issue-row-button">
                          {issueButtonLabel(issue)}
                        </Button>
                      ))}
                    </Stack>
                    {issues.length > ISSUE_PAGE_SIZE && (
                      <Pagination
                        aria-label={`${code.replaceAll('_', ' ')} rows`}
                        size="small"
                        page={page}
                        count={Math.ceil(issues.length / ISSUE_PAGE_SIZE)}
                        onChange={(_event, next) => setIssuePages((pages) => ({ ...pages, [code]: next }))}
                        sx={{ mt: 1 }}
                      />
                    )}
                    <Typography variant="caption" color="text.secondary" display="block" mt={1}>
                      {code === 'PERFORMANCE_OUTPUT_INCOMPLETE' ? 'Select an output to see its calculation rule and the missing or invalid inputs.' : issues[0]?.reason || 'See the selected row and cell evidence.'}
                    </Typography>
                  </CardContent>
                </Card>
              )
            })}
          </Stack>
        </Paper>
      </Box>
    </Stack>
  )
}

function WindowControls({ label, sheets, sheet, setSheet, window, setWindow, maxRow, maxColumn }: {
  label: string
  sheets: string[]
  sheet: string
  setSheet: (value: string) => void
  window: WindowState
  setWindow: (value: WindowState) => void
  maxRow?: number
  maxColumn?: number
}) {
  return (
    <Paper variant="outlined" sx={{ p: 1, flex: 1 }}>
      <Stack direction={{ xs: 'column', sm: 'row' }} gap={1} alignItems={{ sm: 'center' }}>
        <Typography variant="caption" fontWeight={800} sx={{ minWidth: 112 }}>{label}</Typography>
        <FormControl size="small" sx={{ minWidth: 190, flex: 1 }}>
          <InputLabel>Worksheet</InputLabel>
          <Select label="Worksheet" value={sheet} onChange={(event) => setSheet(event.target.value)}>
            {sheets.map((name) => <MenuItem key={name} value={name}>{name}</MenuItem>)}
          </Select>
        </FormControl>
        <TextField
          size="small"
          type="number"
          label="Row"
          value={window.rowStart}
          onChange={(event) => setWindow({ ...window, rowStart: Math.max(1, Number(event.target.value)) })}
          inputProps={{ min: 1, max: maxRow }}
          sx={{ width: 95 }}
        />
        <TextField
          size="small"
          type="number"
          label="Column"
          value={window.columnStart}
          onChange={(event) => setWindow({ ...window, columnStart: Math.max(1, Number(event.target.value)) })}
          inputProps={{ min: 1, max: maxColumn }}
          sx={{ width: 95 }}
        />
      </Stack>
    </Paper>
  )
}

function IssueInspector({ issue, mapping, mappings, sourceCell, targetCell, currentSourceLoaded, currentSourceValue }: {
  issue: Issue
  mapping?: Mapping
  mappings: Mapping[]
  sourceCell?: CellRef
  targetCell?: CellRef
  currentSourceLoaded: boolean
  currentSourceValue?: unknown
}) {
  const evidence = issue.performance_evidence
  if (evidence?.field) {
    const related = performanceRelatedColumns(evidence)
    const inputs = evidence.inputs ?? {}
    const inputDetails = related.map((column) => {
      const rowMapping = mappings.find((item) => Number(item.targetRow) === Number(issue.target_row) && Number(item.targetColumn) === column)
      const headerMapping = rowMapping ?? mappings.find((item) => Number(item.targetColumn) === column && item.targetHeader)
      const letter = numberToColumn(column)
      const value = inputs[letter]
      return {
        column,
        letter,
        value,
        blank: value === null || value === undefined || value === '',
        targetHeader: headerMapping?.targetHeader ?? `Target column ${letter}`,
        sourceHeader: rowMapping?.sourceHeader ?? headerMapping?.sourceHeader,
      }
    })
    return (
      <Card variant="outlined" className="evidence-inspector">
        <CardContent>
          <Stack direction={{ xs: 'column', lg: 'row' }} justifyContent="space-between" gap={1}>
            <Box>
              <Typography variant="overline" color="error.main">Performance output incomplete</Typography>
              <Typography variant="h6">{PERFORMANCE_LABELS[evidence.field] ?? evidence.field.toUpperCase()} · target row {issue.target_row}</Typography>
              <Typography color="text.secondary" variant="body2">{PERFORMANCE_HELP[evidence.field]}</Typography>
            </Box>
            <Stack direction="row" gap={0.7} flexWrap="wrap" alignContent="flex-start">
              {evidence.certainty != null && <Chip size="small" label={`${Math.round(evidence.certainty * 100)}% certainty`} />}
              {evidence.group && <Chip size="small" label={`Feature: ${evidence.group}`} />}
              {evidence.tech && <Chip size="small" label={`Technology: ${evidence.tech}`} />}
            </Stack>
          </Stack>
          <Paper variant="outlined" className="performance-rule">
            <Typography variant="overline" color="primary.main">Rule used</Typography>
            <Typography variant="body2">{PERFORMANCE_RULES[evidence.field] ?? PERFORMANCE_HELP[evidence.field]}</Typography>
          </Paper>
          <Alert severity="warning" sx={{ my: 1.2 }}>
            <strong>Why it is blank:</strong> {performanceReason(evidence) || 'A required performance input could not be resolved.'}
          </Alert>
          <Stack direction="row" gap={0.7} flexWrap="wrap" mb={1}>
            {sourceCell && <Chip size="small" color="success" variant="outlined" label={`Original link: ${cellLabel(sourceCell, true)}`} />}
            {targetCell && <Chip size="small" color="primary" variant="outlined" label={`Migrated link: ${cellLabel(targetCell)}`} />}
          </Stack>
          {related.length > 0 && (
            <Box>
              <Typography variant="subtitle2">Required inputs and column key</Typography>
              <Typography variant="caption" color="text.secondary">Red rows are blank or unresolved. Hover a row for its original-column name.</Typography>
              <Box className="performance-input-grid" mt={0.75}>
                {inputDetails.map((input) => (
                  <Tooltip
                    key={input.letter}
                    placement="top-start"
                    title={`${input.letter} = ${input.targetHeader}${input.sourceHeader ? `; original column: ${input.sourceHeader}` : ''}`}
                  >
                    <Box className={`performance-input-row ${input.blank ? 'input-missing' : ''}`}>
                      <Chip size="small" color={input.blank ? 'error' : 'default'} label={input.letter} />
                      <Box className="performance-input-name">
                        <Typography variant="body2" fontWeight={700}>{input.targetHeader}</Typography>
                        {input.sourceHeader && <Typography variant="caption" color="text.secondary">Original: {input.sourceHeader}</Typography>}
                      </Box>
                      <Typography variant="body2" fontWeight={700}>{displayValue(input.value)}</Typography>
                    </Box>
                  </Tooltip>
                ))}
              </Box>
            </Box>
          )}
          {evidence.spec_inputs && (
            <Stack direction="row" gap={0.7} flexWrap="wrap" mt={1}>
              {Object.entries(evidence.spec_inputs).map(([name, value]) => (
                <Chip key={name} size="small" variant="outlined" label={`${name}: ${displayValue(value)}`} />
              ))}
            </Stack>
          )}
        </CardContent>
      </Card>
    )
  }

  const derivedRule = derivedRuleForIssue(issue)
  const derivedInputs = (derivedRule?.columns ?? []).map((column) => {
    const rowMapping = mappings.find((item) => Number(item.targetRow) === Number(issue.target_row) && Number(item.targetColumn) === column)
    const headerMapping = rowMapping ?? mappings.find((item) => Number(item.targetColumn) === column && item.targetHeader)
    const value = rowMapping?.persistedValue ?? rowMapping?.expectedValue
    return {
      column,
      value,
      blank: value === null || value === undefined || value === '',
      targetHeader: headerMapping?.targetHeader ?? `Target column ${numberToColumn(column)}`,
      sourceHeader: rowMapping?.sourceHeader ?? headerMapping?.sourceHeader,
    }
  })
  const linkedSourceMapping = sourceCell
    ? mappings.find((item) => Number(item.sourceRow) === sourceCell.row && Number(item.sourceColumn) === sourceCell.column && item.sourceSheet === sourceCell.sheet)
    : undefined

  return (
    <Card variant="outlined" className="evidence-inspector">
      <CardContent>
        <Typography variant="overline" color="warning.main">{issue.kind === 'review' ? 'Review item' : 'Validation gap'}</Typography>
        <Typography variant="h6">{issue.issue_code?.replaceAll('_', ' ') ?? 'Review required'}</Typography>
        <Stack direction="row" gap={0.7} flexWrap="wrap" my={1}>
          {targetCell && <Chip size="small" color="primary" variant="outlined" label={`Migrated link: ${issue.target_header ?? numberToColumn(targetCell.column)} · ${cellLabel(targetCell)}`} />}
          {sourceCell && <Chip size="small" color="success" variant="outlined" label={`Original link: ${cellLabel(sourceCell, true)}`} />}
          {issue.source_value !== undefined && <Chip size="small" variant="outlined" label={`Source value: ${displayValue(issue.source_value)}`} />}
        </Stack>
        {currentSourceLoaded && linkedSourceMapping && differsFromSnapshot(currentSourceValue, linkedSourceMapping.oldValue) && (
          <Alert severity="warning" variant="outlined" sx={{ mb: 1.2 }}>
            The current original workbook shows {displayValue(currentSourceValue)} at {sourceCell && cellLabel(sourceCell, true)};
            this migration used {displayValue(linkedSourceMapping.oldValue)}. Rebuild this output from the updated source file.
          </Alert>
        )}
        {derivedRule && (
          <Paper variant="outlined" className="performance-rule" sx={{ mb: 1.2 }}>
            <Typography variant="overline" color="primary.main">{derivedRule.title}</Typography>
            <Typography variant="body2">{derivedRule.rule}</Typography>
            <Box className="performance-input-grid" mt={1}>
              {derivedInputs.map((input) => (
                <Tooltip
                  key={input.column}
                  placement="top-start"
                  title={`${numberToColumn(input.column)} = ${input.targetHeader}${input.sourceHeader ? `; original column: ${input.sourceHeader}` : ''}`}
                >
                  <Box className={`performance-input-row ${input.blank ? 'input-missing' : ''}`}>
                    <Chip size="small" color={input.blank ? 'error' : 'default'} label={numberToColumn(input.column)} />
                    <Box className="performance-input-name">
                      <Typography variant="body2" fontWeight={700}>{input.targetHeader}</Typography>
                      {input.sourceHeader && <Typography variant="caption" color="text.secondary">Original: {input.sourceHeader}</Typography>}
                    </Box>
                    <Typography variant="body2" fontWeight={700}>{displayValue(input.value)}</Typography>
                  </Box>
                </Tooltip>
              ))}
            </Box>
          </Paper>
        )}
        {mapping && (
          <Box mb={1.2}>
            <Typography variant="caption" color="text.secondary" display="block" mb={0.5}>
              Related input: {mapping.sourceHeader ?? linkedSourceMapping?.sourceHeader ?? 'original field'} → {mapping.targetHeader ?? 'migrated field'}
            </Typography>
            <Stack direction={{ xs: 'column', lg: 'row' }} gap={1.5} alignItems={{ lg: 'center' }}>
              <Box className="value-block">
                <Typography variant="caption" color="text.secondary">Original value</Typography>
                <Typography variant="body2" fontWeight={700}>{displayValue(linkedSourceMapping?.oldValue ?? issue.source_value ?? mapping.oldValue)}</Typography>
              </Box>
              <ArrowForwardIcon color="action" />
              <Box className="value-block">
                <Typography variant="caption" color="text.secondary">Expected correction</Typography>
                <Typography variant="body2" fontWeight={700}>{displayValue(mapping.expectedValue)}</Typography>
              </Box>
              <ArrowForwardIcon color="action" />
              <Box className="value-block">
                <Typography variant="caption" color="text.secondary">Migrated value</Typography>
                <Typography variant="body2" fontWeight={700}>{displayValue(mapping.persistedValue)}</Typography>
              </Box>
            </Stack>
            {imperialConversion(mapping) && (
              <Alert severity="info" variant="outlined" sx={{ mt: 1.2 }}>
                Unit conversion: {imperialConversion(mapping)}
              </Alert>
            )}
          </Box>
        )}
        <Alert severity="warning" variant="outlined">
          <strong>Why this is missing or needs review:</strong> {issue.reason || 'This field needs a human decision before it can be accepted.'}
        </Alert>
      </CardContent>
    </Card>
  )
}

function MappingInspector({ mapping, sourceCell, targetCell, currentSourceLoaded, currentSourceValue }: {
  mapping?: Mapping
  sourceCell?: CellRef
  targetCell?: CellRef
  currentSourceLoaded: boolean
  currentSourceValue?: unknown
}) {
  if (!mapping) {
    return (
      <Alert icon={<CenterFocusStrongIcon />} severity="info" sx={{ mt: 1 }}>
        Click any migrated cell to show its original cell, mapping treatment, values, and explanation. Click an original cell to trace it forward.
      </Alert>
    )
  }
  const documentName = mapping.sourceDocument?.split(/[\\/]/).pop()
  return (
    <Card variant="outlined" sx={{ mt: 1 }}>
      <CardContent sx={{ py: '12px !important' }}>
        <Stack direction={{ xs: 'column', lg: 'row' }} gap={1.5} alignItems={{ lg: 'center' }}>
          <Box className="value-block">
            <Typography variant="caption" color="text.secondary" title={mapping.sourceDocument}>
              {documentName
                ? [documentName, mapping.sourcePdfPage ? `page ${mapping.sourcePdfPage}` : null].filter(Boolean).join(' · ')
                : sourceCell ? `Original ${cellLabel(sourceCell, true)}` : 'Original value'}
            </Typography>
            <Typography variant="body2" fontWeight={700}>{displayValue(mapping.oldValue)}</Typography>
          </Box>
          <ArrowForwardIcon color="action" />
          <Box className="value-block">
            <Typography variant="caption" color="text.secondary">Expected · {mapping.treatment ?? mapping.category}</Typography>
            <Typography variant="body2" fontWeight={700}>{displayValue(mapping.expectedValue)}</Typography>
          </Box>
          <ArrowForwardIcon color="action" />
          <Box className="value-block">
            <Typography variant="caption" color="text.secondary">Migrated {targetCell ? cellLabel(targetCell) : ''}</Typography>
            <Typography variant="body2" fontWeight={700}>{displayValue(mapping.persistedValue)}</Typography>
          </Box>
          <Chip label={mapping.status ?? 'UNKNOWN'} color={mapping.status === 'MATCH' ? 'success' : 'warning'} size="small" />
        </Stack>
        {currentSourceLoaded && sourceCell && differsFromSnapshot(currentSourceValue, mapping.oldValue) && (
          <Alert severity="warning" variant="outlined" sx={{ mt: 1.2 }}>
            The current original workbook shows {displayValue(currentSourceValue)} at {cellLabel(sourceCell, true)};
            this migration used {displayValue(mapping.oldValue)}. Rebuild this output from the updated source file.
          </Alert>
        )}
        {imperialConversion(mapping) && (
          <Alert severity="info" variant="outlined" sx={{ mt: 1.2 }}>
            Unit conversion: {imperialConversion(mapping)}
          </Alert>
        )}
        {[83, 84].includes(Number(mapping.targetColumn)) && (
          <Paper variant="outlined" className="performance-rule">
            <Typography variant="overline" color="primary.main">RCA Error / Category rule</Typography>
            <Typography variant="body2">
              Main RCA Category is derived only from the exact approved pair for Main RCA Error. If any initial POD, POI or POS result is 0, both fields are required; an unknown or blank source error leaves the pair for review.
            </Typography>
          </Paper>
        )}
        <Typography variant="body2" color="text.secondary" mt={1}>{mapping.reason || 'No additional mapping note.'}</Typography>
      </CardContent>
    </Card>
  )
}
