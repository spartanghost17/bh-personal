export type Scalar = string | number | boolean | null
export type Dataset = 'non-laserscan' | 'emat'

export interface Job {
  job_id: string
  contract_id: string
  source_workbook?: string
  source_year?: string
  source_type?: string
  source_file?: string
  source_worksheets?: string
  source_rows?: number
  output_workbook?: string
  audit_workbook?: string
  status?: string
  failure_stage?: string
  failure_code?: string
  primary_cause?: string
  error?: string
  source_rows_rejected?: number
  output_rows?: number
  migration_route?: string
  review_count?: number
  elapsed_seconds?: number
  notebook_version?: string
  source_exists?: boolean
  output_exists?: boolean
  audit_exists?: boolean
}

export interface SummaryMetrics {
  totalJobs: number
  migrationJobs: number
  skippedJobs: number
  completedJobs: number
  convertedOutputs: number
  convertedSources: number
  technicalFailures: number
  sourceRows: number
  outputRows: number
  statusCounts: Record<string, number>
  failureCounts: Record<string, number>
}

export interface Summary extends SummaryMetrics {
  generatedAt: string
  registerPath: string
  registerAvailable: boolean
  checkpointOnly: boolean
  yearCounts: Record<string, number>
  yearSummaries: Record<string, SummaryMetrics>
  stagedReview: { year: string; rows: number; sourceFile: string } | null
}

export interface Mapping {
  sourceSheet?: string
  sourceRow?: number
  sourceColumn?: number
  sourceHeader?: string
  sourceDocument?: string
  sourcePdfPage?: number
  targetRow?: number
  targetColumn?: number
  targetHeader?: string
  category?: string
  oldValue?: Scalar
  expectedValue?: Scalar
  persistedValue?: Scalar
  status?: string
  treatment?: string
  sourceUnit?: string
  reason?: string
  sourceInputs?: string
}

export interface Issue {
  kind: 'validation' | 'review'
  issue_code?: string
  target_row?: number
  target_col?: number
  source_sheet?: string
  source_row?: number
  source_column?: number
  source_value?: Scalar
  target_header?: string
  expected?: Scalar
  actual?: Scalar
  reason?: string
  required_inputs?: Record<string, Scalar>
  performance_evidence?: PerformanceEvidence
}

export interface PerformanceEvidence {
  target_excel_row?: number
  target_col?: number
  field?: 'pod_i' | 'poi_i' | 'pos_i' | 'pod' | 'poi' | 'pos'
  value?: Scalar
  status?: string
  certainty?: number
  group?: string
  tech?: string
  depth?: number
  d_min?: number
  below_spec?: boolean
  is_fp?: boolean
  is_fn?: boolean
  spec_inputs?: Record<string, Scalar>
  inputs?: Record<string, Scalar>
  reason?: string
  initial_residual?: number
  reassessed_residual?: number
}

export interface JobDetail {
  job: Job
  sourceSheets: string[]
  targetSheets: string[]
  mappings: Mapping[]
  mappingLimitReached?: boolean
  rowLineage: Record<string, Scalar>[]
  issues: Issue[]
  columnMapping: Record<string, Scalar>[]
  performanceEvidence: PerformanceEvidence[]
  rowTraceAvailable?: boolean
  auditAvailable?: boolean
  sourceNotes?: string[]
  sourceColumnHeaders?: Record<number, string>
  performanceCertainty?: number
}

export type RowTrace = Pick<JobDetail, 'mappings' | 'performanceEvidence'>

export interface GridData {
  path: string
  sheet: string
  side: 'source' | 'target'
  rowStart: number
  rowEnd: number
  columnStart: number
  columnEnd: number
  maxRow: number
  maxColumn: number
  columns: { field: string; excelColumn: number }[]
  rows: Record<string, Scalar>[]
}

export interface CellRef {
  side: 'source' | 'target'
  sheet: string
  row: number
  column: number
}
