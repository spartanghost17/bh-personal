import { useMemo, useState } from 'react'
import {
  Alert,
  Box,
  Button,
  Card,
  CardContent,
  Chip,
  CircularProgress,
  InputAdornment,
  MenuItem,
  Stack,
  Tab,
  Table,
  TableBody,
  TableCell,
  TableContainer,
  TableHead,
  TableRow,
  Tabs,
  TextField,
  Tooltip,
  Typography,
} from '@mui/material'
import DownloadOutlinedIcon from '@mui/icons-material/DownloadOutlined'
import SearchIcon from '@mui/icons-material/Search'
import VisibilityOutlinedIcon from '@mui/icons-material/VisibilityOutlined'
import type { Dataset, Job } from '../types'
import { api } from '../api'

type Outcome = 'ALL' | 'No findings' | 'Review items' | 'Validation gaps' | 'Conversion error' | 'Skipped' | 'In progress'

function outcomeCategory(status?: string): Exclude<Outcome, 'ALL'> {
  if (status === 'PASSED') return 'No findings'
  if (status === 'PASSED_WITH_REVIEW') return 'Review items'
  if (status === 'FAILED_VALIDATION') return 'Validation gaps'
  if (status?.startsWith('FAILED')) return 'Conversion error'
  if (status?.startsWith('SKIPPED')) return 'Skipped'
  return 'In progress'
}

const outcomeColor = (outcome: Exclude<Outcome, 'ALL'>): 'success' | 'warning' | 'error' | 'info' | 'default' => {
  if (outcome === 'No findings') return 'success'
  if (outcome === 'Review items') return 'warning'
  if (outcome === 'Validation gaps') return 'error'
  if (outcome === 'Conversion error') return 'error'
  if (outcome === 'Skipped') return 'info'
  return 'default'
}

export default function FileRegister({ dataset, jobs, onInspect }: { dataset: Dataset; jobs: Job[]; onInspect: (job: Job) => void }) {
  const scopedApi = api[dataset]
  const isEmat = dataset === 'emat'
  const [outcome, setOutcome] = useState<Outcome>('ALL')
  const [search, setSearch] = useState('')
  const [cause, setCause] = useState('ALL')
  const causes = useMemo(() => [...new Set(jobs.map((job) => job.primary_cause ?? job.failure_code).filter((value): value is string => Boolean(value)))].sort(), [jobs])
  const [bulkDownloading, setBulkDownloading] = useState(false)
  const [downloadError, setDownloadError] = useState('')
  const counts = useMemo(() => jobs.reduce<Record<string, number>>((result, job) => {
    const category = outcomeCategory(job.status)
    result[category] = (result[category] ?? 0) + 1
    return result
  }, {}), [jobs])
  const filtered = useMemo(() => {
    const needle = search.trim().toLowerCase()
    return jobs.filter((job) => {
      if (outcome !== 'ALL' && outcomeCategory(job.status) !== outcome) return false
      if (cause !== 'ALL' && (job.primary_cause ?? job.failure_code) !== cause) return false
      return !needle || [job.source_file, job.source_workbook, job.contract_id, job.primary_cause, job.failure_code, job.source_year, job.source_type]
        .some((value) => String(value ?? '').toLowerCase().includes(needle))
    })
  }, [jobs, outcome, search, cause])

  const tabs: Outcome[] = ['ALL', 'No findings', 'Review items', 'Validation gaps', 'Conversion error', 'Skipped']
  const downloadBulkHandoff = async () => {
    setBulkDownloading(true)
    setDownloadError('')
    try {
      const response = await fetch(scopedApi.bulkFindingsXlsxUrl)
      if (!response.ok) throw new Error(`Export failed (${response.status})`)
      const blobUrl = URL.createObjectURL(await response.blob())
      const link = document.createElement('a')
      link.href = blobUrl
      link.download = 'DIGDB_migration_handoff.xlsx'
      document.body.appendChild(link)
      link.click()
      link.remove()
      URL.revokeObjectURL(blobUrl)
    } catch (error) {
      setDownloadError(error instanceof Error ? error.message : 'The handoff workbook could not be generated.')
    } finally {
      setBulkDownloading(false)
    }
  }

  return (
    <Stack spacing={1.5}>
      {isEmat ? (
        <Alert severity="info">Excel audits contain the full row-by-row evidence for each migrated workbook.</Alert>
      ) : (
        <Alert severity="info">
          <strong>Emma handoff:</strong> download the colour-coded bulk workbook, or use a row’s Excel button for one original file. CSV remains available for data processing but cannot contain formatting.
        </Alert>
      )}
      {downloadError && <Alert severity="error" onClose={() => setDownloadError('')}>{downloadError}</Alert>}
      <Card>
        <CardContent>
          <Stack direction={{ xs: 'column', lg: 'row' }} justifyContent="space-between" gap={1.5} mb={1.5}>
            <Box>
              <Typography variant="h6">File register</Typography>
              <Typography color="text.secondary" variant="body2">Validation gaps identify requirements still unresolved. Some source files are held for review before conversion.</Typography>
              <Typography color="text.secondary" variant="body2">
                {filtered.length} visible files · original filename retained for discussion and traceability
              </Typography>
            </Box>
            <Stack direction={{ xs: 'column', sm: 'row' }} gap={1}>
              <TextField
                size="small"
                placeholder="Filename, contract or cause"
                value={search}
                onChange={(event) => setSearch(event.target.value)}
                slotProps={{ input: { startAdornment: <InputAdornment position="start"><SearchIcon fontSize="small" /></InputAdornment> } }}
                sx={{ minWidth: 300 }}
              />
              <TextField select size="small" label="Primary cause" value={cause} onChange={(event) => setCause(event.target.value)} sx={{ minWidth: 220 }}>
                <MenuItem value="ALL">All causes</MenuItem>
                {causes.map((item) => <MenuItem key={item} value={item}>{item.replaceAll('_', ' ')}</MenuItem>)}
              </TextField>
              {isEmat ? (
                <Button variant="contained" href={scopedApi.registerXlsxUrl} download startIcon={<DownloadOutlinedIcon />}>
                  Download full register
                </Button>
              ) : <Button
                variant="contained"
                onClick={downloadBulkHandoff}
                disabled={bulkDownloading}
                startIcon={bulkDownloading ? <CircularProgress size={16} color="inherit" /> : <DownloadOutlinedIcon />}
              >
                {bulkDownloading ? 'Preparing handoff…' : 'Download full Emma handoff'}
              </Button>}
            </Stack>
          </Stack>

          <Tabs value={outcome} onChange={(_event, value: Outcome) => setOutcome(value)} variant="scrollable" allowScrollButtonsMobile className="file-outcome-tabs">
            {tabs.map((tab) => (
              <Tab
                key={tab}
                value={tab}
                label={tab === 'ALL' ? `All · ${jobs.length}` : `${tab} · ${counts[tab] ?? 0}`}
              />
            ))}
          </Tabs>

          <TableContainer className="file-register-table">
            <Table stickyHeader size="small">
              <TableHead>
                <TableRow>
                  <TableCell>Outcome</TableCell>
                  <TableCell>Original file</TableCell>
                  <TableCell>Year / type</TableCell>
                  <TableCell>Contract</TableCell>
                  <TableCell>Rows</TableCell>
                  <TableCell>Review items</TableCell>
                  <TableCell>Primary cause</TableCell>
                  <TableCell align="right">Actions</TableCell>
                </TableRow>
              </TableHead>
              <TableBody>
                {filtered.map((job) => {
                  const category = outcomeCategory(job.status)
                  return (
                    <TableRow key={job.job_id} hover>
                      <TableCell><Chip size="small" color={outcomeColor(category)} label={category} /></TableCell>
                      <TableCell sx={{ maxWidth: 420 }}>
                        <Tooltip title={job.source_workbook ?? ''} placement="top-start">
                          <Typography variant="body2" fontWeight={800} className="file-name-cell">{job.source_file ?? 'Unknown file'}</Typography>
                        </Tooltip>
                        <Typography variant="caption" color="text.secondary">{job.status?.replaceAll('_', ' ')}</Typography>
                      </TableCell>
                      <TableCell>
                        <Typography variant="body2">{job.source_year ?? '—'}</Typography>
                        <Typography variant="caption" color="text.secondary">{job.source_type ?? 'Unclassified'}</Typography>
                      </TableCell>
                      <TableCell>{job.contract_id ?? '—'}</TableCell>
                      <TableCell>{job.output_rows ?? '—'} / {job.source_rows ?? '—'}</TableCell>
                      <TableCell>{job.review_count ?? 0}</TableCell>
                      <TableCell>{(job.primary_cause ?? job.failure_code)?.replaceAll('_', ' ')
                        ?? (isEmat && category === 'Skipped' ? job.source_worksheets : null) ?? '—'}</TableCell>
                      <TableCell align="right">
                        <Stack direction="row" justifyContent="flex-end" gap={0.5}>
                          <Button size="small" startIcon={<VisibilityOutlinedIcon />} onClick={() => onInspect(job)} disabled={!job.audit_exists && !job.source_exists}>
                            Inspect
                          </Button>
                          <Tooltip title={job.audit_exists ? (isEmat ? 'Download the saved Excel audit workbook' : 'Download this file’s colour-coded row and column findings as Excel') : 'No audit findings file is available'}>
                            <span>
                              <Button
                                size="small"
                                component="a"
                                href={job.audit_exists ? (isEmat ? scopedApi.jobAuditXlsxUrl(job.job_id) : scopedApi.jobFindingsXlsxUrl(job.job_id)) : undefined}
                                download
                                disabled={!job.audit_exists}
                                startIcon={<DownloadOutlinedIcon />}
                              >
                                {isEmat ? 'Excel audit' : 'Excel'}
                              </Button>
                            </span>
                          </Tooltip>
                          {!isEmat && <Tooltip title={job.audit_exists ? 'Download this file’s row and column findings as CSV' : 'No audit findings file is available'}>
                            <span>
                              <Button
                                size="small"
                                component="a"
                                href={job.audit_exists ? scopedApi.jobFindingsCsvUrl(job.job_id) : undefined}
                                download
                                disabled={!job.audit_exists}
                                startIcon={<DownloadOutlinedIcon />}
                              >
                                CSV
                              </Button>
                            </span>
                          </Tooltip>}
                        </Stack>
                      </TableCell>
                    </TableRow>
                  )
                })}
                {filtered.length === 0 && (
                  <TableRow><TableCell colSpan={8}><Typography color="text.secondary" textAlign="center" py={4}>No files match this view.</Typography></TableCell></TableRow>
                )}
              </TableBody>
            </Table>
          </TableContainer>
        </CardContent>
      </Card>
    </Stack>
  )
}
