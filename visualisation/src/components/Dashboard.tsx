import {
  Alert,
  Box,
  Card,
  CardContent,
  Chip,
  Grid,
  Stack,
  Tab,
  Tabs,
  Typography,
} from '@mui/material'
import type { Job, Summary } from '../types'
import FileRegister from './FileRegister'

const STATUS_COLORS: Record<string, string> = {
  PASSED: '#35c890',
  PASSED_WITH_REVIEW: '#f2b84b',
  FAILED_VALIDATION: '#ff6b75',
  FAILED_TECHNICAL: '#ab73ff',
  FAILED_EXECUTION: '#ab73ff',
}

const statusLabel = (status: string): string => {
  if (status === 'PASSED') return 'No findings'
  if (status === 'PASSED_WITH_REVIEW') return 'Review items'
  if (status === 'FAILED_VALIDATION') return 'Validation gaps'
  if (status.startsWith('FAILED_')) return 'Conversion error'
  return status.replaceAll('_', ' ')
}

interface DashboardProps {
  view: 'overview' | 'files'
  onViewChange: (view: 'overview' | 'files') => void
  summary: Summary
  jobs: Job[]
  onInspect: (job: Job) => void
}

function MetricCard({ label, value, note }: { label: string; value: string | number; note: string }) {
  return (
    <Card className="metric-card">
      <CardContent>
        <Typography color="text.secondary" variant="overline">{label}</Typography>
        <Typography variant="h4" sx={{ my: 0.4 }}>{value}</Typography>
        <Typography color="text.secondary" variant="body2">{note}</Typography>
      </CardContent>
    </Card>
  )
}

export default function Dashboard({ summary, jobs, onInspect, view, onViewChange }: DashboardProps) {
  const statuses = Object.entries(summary.statusCounts).map(([name, value]) => ({ name, value }))
  const failures = Object.entries(summary.failureCounts)
    .filter(([name]) => name !== 'None')
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8)
    .map(([name, value]) => ({ name: name.replaceAll('_', ' '), value }))
  const statusTotal = statuses.reduce((total, status) => total + status.value, 0)
  let angle = 0
  const donutGradient = `conic-gradient(${statuses.map((status) => {
    const start = angle
    angle += statusTotal ? (status.value / statusTotal) * 360 : 0
    return `${STATUS_COLORS[status.name] ?? '#6d8ebd'} ${start}deg ${angle}deg`
  }).join(', ')})`
  const largestFailure = Math.max(1, ...failures.map((failure) => failure.value))
  const plannedJobs = summary.statusCounts.PLANNED ?? 0
  const clean = summary.statusCounts.PASSED ?? 0
  const convertedOutputs = clean + (summary.statusCounts.PASSED_WITH_REVIEW ?? 0) + (summary.statusCounts.FAILED_VALIDATION ?? 0)

  return (
    <Stack spacing={2.5}>
      <Box>
        <Typography variant="h4">Migration progress</Typography>
        <Typography color="text.secondary">
          A human-readable view of the latest master register and its audit evidence.
        </Typography>
      </Box>

      {plannedJobs > 0 && (
        <Alert severity="warning">
          <strong>Plan-only register:</strong> {plannedJobs} jobs were prepared but Excel migration and persisted validation did not run. No migrated workbooks or Emma review packages can be produced from this register. Run the notebook in <code>excel</code> mode.
        </Alert>
      )}

      <Tabs value={view} onChange={(_event, value: 'overview' | 'files') => onViewChange(value)} className="dashboard-tabs">
        <Tab value="overview" label="Progress overview" />
        <Tab value="files" label={`File register · ${jobs.length}`} />
      </Tabs>

      {view === 'overview' && <>
      <Grid container spacing={2}>
        <Grid size={{ xs: 12, sm: 6, lg: 3 }}>
          <MetricCard label="Converted outputs" value={convertedOutputs} note={`${summary.migrationJobs} eligible jobs | ${clean} with no findings`} />
        </Grid>
        <Grid size={{ xs: 12, sm: 6, lg: 3 }}>
          <MetricCard label="Rows migrated" value={summary.outputRows.toLocaleString()} note={`${summary.sourceRows.toLocaleString()} accepted source rows`} />
        </Grid>
        <Grid size={{ xs: 12, sm: 6, lg: 3 }}>
          <MetricCard label="Technical failures" value={summary.technicalFailures} note="Execution failures, not data-quality findings" />
        </Grid>
        <Grid size={{ xs: 12, sm: 6, lg: 3 }}>
          <MetricCard label="Register updated" value={new Date(summary.generatedAt).toLocaleTimeString()} note="Refreshes as the notebook checkpoints" />
        </Grid>
      </Grid>

      <Grid container spacing={2}>
        <Grid size={{ xs: 12, lg: 5 }}>
          <Card className="chart-card">
            <CardContent>
              <Stack direction="row" justifyContent="space-between" alignItems="center">
                <Box>
                  <Typography variant="h6">Output and validation status</Typography>
                  <Typography color="text.secondary" variant="body2">Review and validation findings still have converted workbooks. Technical failures are separate.</Typography>
                </Box>
                <Chip size="small" label={`${summary.completedJobs}/${summary.totalJobs}`} />
              </Stack>
              <Box className="donut-wrap">
                <Box className="donut-chart" sx={{ background: donutGradient }}>
                  <Box className="donut-centre" sx={{ backgroundColor: 'background.paper' }}>
                    <Typography variant="h4" fontWeight={800}>{summary.completedJobs}</Typography>
                    <Typography variant="caption" color="text.secondary">completed</Typography>
                  </Box>
                </Box>
              </Box>
              <Stack direction="row" flexWrap="wrap" gap={1}>
                {statuses.map((entry) => (
                  <Chip
                    key={entry.name}
                    size="small"
                    label={`${statusLabel(entry.name)} \u00b7 ${entry.value}`}
                    sx={{ borderLeft: `4px solid ${STATUS_COLORS[entry.name] ?? '#6d8ebd'}` }}
                  />
                ))}
              </Stack>
            </CardContent>
          </Card>
        </Grid>
        <Grid size={{ xs: 12, lg: 7 }}>
          <Card className="chart-card">
            <CardContent>
              <Typography variant="h6">Most common failure causes</Typography>
              <Typography color="text.secondary" variant="body2">Click a contract below to inspect the exact cells behind a cause.</Typography>
              <Box className="failure-bars">
                {failures.map((failure) => (
                  <Box className="failure-bar-row" key={failure.name}>
                    <Typography variant="caption" className="failure-label">{failure.name}</Typography>
                    <Box className="failure-track">
                      <Box className="failure-fill" sx={{ width: `${Math.max(3, (failure.value / largestFailure) * 100)}%` }} />
                    </Box>
                    <Typography variant="body2" fontWeight={800}>{failure.value}</Typography>
                  </Box>
                ))}
              </Box>
            </CardContent>
          </Card>
        </Grid>
      </Grid>

      </>}
      {view === 'files' && <FileRegister jobs={jobs} onInspect={onInspect} />}
    </Stack>
  )
}
