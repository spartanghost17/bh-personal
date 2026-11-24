import { useMemo, useState } from 'react'
import {
  Button,
  Card,
  CardContent,
  Chip,
  InputAdornment,
  MenuItem,
  Stack,
  Table,
  TableBody,
  TableCell,
  TableContainer,
  TableHead,
  TableRow,
  TextField,
  Typography,
} from '@mui/material'
import SearchIcon from '@mui/icons-material/Search'
import VisibilityOutlinedIcon from '@mui/icons-material/VisibilityOutlined'
import type { Job } from '../types'

const chipColor = (status?: string): 'success' | 'warning' | 'error' | 'default' => {
  if (status === 'PASSED') return 'success'
  if (status === 'PASSED_WITH_REVIEW') return 'warning'
  if (status?.startsWith('FAILED')) return 'error'
  return 'default'
}

export default function JobTable({ jobs, onInspect }: { jobs: Job[]; onInspect: (job: Job) => void }) {
  const [search, setSearch] = useState('')
  const [status, setStatus] = useState('ALL')
  const [cause, setCause] = useState('ALL')
  const causes = useMemo(() => [...new Set(jobs.map((job) => job.primary_cause ?? job.failure_code).filter((value): value is string => Boolean(value)))].sort(), [jobs])
  const statusOptions = useMemo(() => [...new Set(jobs.map((job) => job.status).filter(Boolean))].sort(), [jobs])
  const filtered = useMemo(() => {
    const needle = search.trim().toLowerCase()
    return jobs.filter((job) => {
      const matchesStatus = status === 'ALL' || job.status === status
      const matchesSearch = !needle || [job.contract_id, job.source_workbook, job.primary_cause, job.failure_code, job.error]
        .some((value) => String(value ?? '').toLowerCase().includes(needle))
      return matchesStatus && matchesSearch && (cause === 'ALL' || (job.primary_cause ?? job.failure_code) === cause)
    })
  }, [jobs, search, status, cause])

  return (
    <Card>
      <CardContent>
        <Stack direction={{ xs: 'column', md: 'row' }} justifyContent="space-between" gap={1.5} mb={1.5}>
          <div>
            <Typography variant="h6">Contract register</Typography>
            <Typography color="text.secondary" variant="body2">{filtered.length} of {jobs.length} contracts</Typography>
          </div>
          <Stack direction={{ xs: 'column', sm: 'row' }} gap={1}>
            <TextField
              size="small"
              placeholder="Contract, file or cause"
              value={search}
              onChange={(event) => setSearch(event.target.value)}
              slotProps={{ input: { startAdornment: <InputAdornment position="start"><SearchIcon fontSize="small" /></InputAdornment> } }}
              sx={{ minWidth: 260 }}
            />
            <TextField select size="small" label="Status" value={status} onChange={(event) => setStatus(event.target.value)} sx={{ minWidth: 190 }}>
              <MenuItem value="ALL">All statuses</MenuItem>
              {statusOptions.map((option) => <MenuItem key={option} value={option}>{option?.replaceAll('_', ' ')}</MenuItem>)}
            </TextField>
            <TextField select size="small" label="Primary cause" value={cause} onChange={(event) => setCause(event.target.value)} sx={{ minWidth: 220 }}>
              <MenuItem value="ALL">All causes</MenuItem>
              {causes.map((item) => <MenuItem key={item} value={item}>{item.replaceAll('_', ' ')}</MenuItem>)}
            </TextField>
          </Stack>
        </Stack>
        <TableContainer sx={{ maxHeight: 520 }}>
          <Table stickyHeader size="small">
            <TableHead>
              <TableRow>
                <TableCell>Contract</TableCell>
                <TableCell>Status</TableCell>
                <TableCell>Rows</TableCell>
                <TableCell>Primary cause</TableCell>
                <TableCell>Review items</TableCell>
                <TableCell align="right">Evidence</TableCell>
              </TableRow>
            </TableHead>
            <TableBody>
              {filtered.map((job) => (
                <TableRow key={job.job_id} hover>
                  <TableCell>
                    <Typography variant="body2" fontWeight={700}>{job.contract_id}</Typography>
                    <Typography variant="caption" color="text.secondary" className="ellipsis-cell">
                      {job.source_workbook?.split(/[\\/]/).at(-1)}
                    </Typography>
                  </TableCell>
                  <TableCell><Chip size="small" color={chipColor(job.status)} label={job.status?.replaceAll('_', ' ') ?? 'RUNNING'} /></TableCell>
                  <TableCell>{job.output_rows ?? '—'} / {job.source_rows ?? '—'}</TableCell>
                  <TableCell>{(job.primary_cause ?? job.failure_code)?.replaceAll('_', ' ') ?? '—'}</TableCell>
                  <TableCell>{job.review_count ?? 0}</TableCell>
                  <TableCell align="right">
                    <Button size="small" startIcon={<VisibilityOutlinedIcon />} onClick={() => onInspect(job)} disabled={!job.audit_exists && !job.source_exists}>
                      Inspect
                    </Button>
                  </TableCell>
                </TableRow>
              ))}
            </TableBody>
          </Table>
        </TableContainer>
      </CardContent>
    </Card>
  )
}
