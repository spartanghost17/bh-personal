import type { GridData, Job, JobDetail, Summary } from './types'

async function request<T>(path: string): Promise<T> {
  const response = await fetch(path)
  const payload = await response.json().catch(() => ({}))
  if (!response.ok) {
    throw new Error(payload.error ?? `Request failed (${response.status})`)
  }
  return payload as T
}

export const api = {
  bulkFindingsXlsxUrl: '/api/exports/migration-findings.xlsx',
  jobFindingsXlsxUrl: (jobId: string) => `/api/jobs/${encodeURIComponent(jobId)}/findings.xlsx`,
  jobFindingsCsvUrl: (jobId: string) => `/api/jobs/${encodeURIComponent(jobId)}/findings.csv`,
  summary: () => request<Summary>('/api/summary'),
  jobs: () => request<Job[]>('/api/jobs'),
  job: (jobId: string) => request<JobDetail>(`/api/jobs/${encodeURIComponent(jobId)}`),
  grid: (
    jobId: string,
    side: 'source' | 'target',
    sheet: string,
    rowStart: number,
    rowEnd: number,
    columnStart: number,
    columnEnd: number,
  ) => {
    const query = new URLSearchParams({
      side,
      sheet,
      rowStart: String(rowStart),
      rowEnd: String(rowEnd),
      columnStart: String(columnStart),
      columnEnd: String(columnEnd),
    })
    return request<GridData>(`/api/jobs/${encodeURIComponent(jobId)}/grid?${query}`)
  },
}
