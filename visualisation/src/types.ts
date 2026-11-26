export type Scalar = string | number | boolean | null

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
  review_count?: number
  elapsed_seconds?: number
  notebook_version?: string
  source_exists?: boolean
  output_exists?: boolean
  audit_exists?: boolean
}

export interface Summary {
  generatedAt: string
  registerPath: string
  totalJobs: number
  migrationJobs: number
  skippedJobs: number
  completedJobs: number
  technicalFailures: number
  sourceRows: number
  outputRows: number
  statusCounts: Record<string, number>
  failureCounts: Record<string, number>
  yearCounts: Record<string, number>
}

export interface Mapping {
  sourceSheet?: string
  sourceRow?: number
  sourceColumn?: number
  sourceHeader?: string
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
  rowLineage: Record<string, Scalar>[]
  issues: Issue[]
  columnMapping: Record<string, Scalar>[]
  performanceEvidence: PerformanceEvidence[]
}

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
