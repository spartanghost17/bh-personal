import type { Dataset, GridData, Job, JobDetail, RowTrace, Summary } from './types'

async function request<T>(path: string, signal?: AbortSignal): Promise<T> {
  const response = await fetch(path, { signal })
  const payload = await response.json().catch(() => ({}))
  if (!response.ok) {
    throw new Error(payload.error ?? `Request failed (${response.status})`)
  }
  return payload as T
}

function datasetApi(dataset: Dataset) {
  const base = `/api/${dataset}`
  const jobPath = (jobId: string) => `${base}/jobs/${encodeURIComponent(jobId)}`
  return {
    bulkFindingsXlsxUrl: `${base}/exports/migration-findings.xlsx`,
    registerXlsxUrl: `${base}/exports/register.xlsx`,
    stagedReviewXlsxUrl: `${base}/exports/staged-review.xlsx`,
    jobAuditXlsxUrl: (jobId: string) => `${jobPath(jobId)}/audit.xlsx`,
    jobFindingsXlsxUrl: (jobId: string) => `${jobPath(jobId)}/findings.xlsx`,
    jobFindingsCsvUrl: (jobId: string) => `${jobPath(jobId)}/findings.csv`,
    summary: () => request<Summary>(`${base}/summary`),
    jobs: () => request<Job[]>(`${base}/jobs`),
    job: (jobId: string, signal?: AbortSignal) => request<JobDetail>(`${jobPath(jobId)}?findingsEvidence=1`, signal),
    trace: (jobId: string, row: number, signal?: AbortSignal) => request<RowTrace>(`${jobPath(jobId)}/trace?row=${row}`, signal),
    grid: (
      jobId: string,
      side: 'source' | 'target',
      sheet: string,
      rowStart: number,
      rowEnd: number,
      columnStart: number,
      columnEnd: number,
      signal?: AbortSignal,
    ) => {
      const query = new URLSearchParams({
        side,
        sheet,
        rowStart: String(rowStart),
        rowEnd: String(rowEnd),
        columnStart: String(columnStart),
        columnEnd: String(columnEnd),
      })
      return request<GridData>(`${jobPath(jobId)}/grid?${query}`, signal)
    },
  }
}

export const api = {
  'non-laserscan': datasetApi('non-laserscan'),
  emat: datasetApi('emat'),
}
