import { useState } from 'react'
import {
  Alert,
  Box,
  Button,
  Card,
  CardContent,
  Checkbox,
  Chip,
  FormControl,
  Grid,
  InputLabel,
  ListItemText,
  MenuItem,
  Select,
  Stack,
  Tab,
  Tabs,
  Typography,
} from '@mui/material'
import type { Dataset, Job, Summary, SummaryMetrics } from '../types'
import { api } from '../api'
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
  dataset: Dataset
  view: 'overview' | 'files'
  onViewChange: (view: 'overview' | 'files') => void
  summary: Summary
  jobs: Job[]
  onInspect: (job: Job) => void
}

const MIGRATION_YEARS = ['2021', '2022', '2023', '2024', '2025']
const EMPTY_YEAR: SummaryMetrics = {
  totalJobs: 0, migrationJobs: 0, skippedJobs: 0, completedJobs: 0, convertedOutputs: 0, convertedSources: 0,
  technicalFailures: 0, sourceRows: 0, outputRows: 0, statusCounts: {}, failureCounts: {},
}
const METRIC_TOTALS = [
  'totalJobs', 'migrationJobs', 'skippedJobs', 'completedJobs', 'convertedOutputs', 'convertedSources',
  'technicalFailures', 'sourceRows', 'outputRows',
] as const

function metricsForYears(summary: Summary, years: string[]): SummaryMetrics {
  if (years.length === 0) return summary
  const totals: SummaryMetrics = { ...EMPTY_YEAR, statusCounts: {}, failureCounts: {} }
  for (const year of years) {
    const annual = summary.yearSummaries?.[year]
    if (!annual) continue
    for (const key of METRIC_TOTALS) totals[key] += annual[key]
    for (const group of ['statusCounts', 'failureCounts'] as const) {
      for (const [name, count] of Object.entries(annual[group])) {
        totals[group][name] = (totals[group][name] ?? 0) + count
      }
    }
  }
  return totals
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

export default function Dashboard({ dataset, summary, jobs, onInspect, view, onViewChange }: DashboardProps) {
  const [years, setYears] = useState<string[]>([])
  const allYears = years.length === 0
  const yearLabelId = `${dataset}-source-years`
  const availableYears = [...new Set([...MIGRATION_YEARS, ...Object.keys(summary.yearCounts)])].sort()
  const yearJobs = allYears ? jobs : jobs.filter((job) => years.includes(job.source_year || 'Other'))
  const metrics = metricsForYears(summary, years)
  const staged = summary.stagedReview
  const showStaged = staged && (allYears || years.includes(staged.year))
  const statuses = Object.entries(metrics.statusCounts).map(([name, value]) => ({ name, value }))
  const failures = Object.entries(metrics.failureCounts)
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
  const plannedJobs = metrics.statusCounts.PLANNED ?? 0
  const clean = metrics.statusCounts.PASSED ?? 0

  return (
    <Stack spacing={2.5}>
      <Stack direction={{ xs: 'column', sm: 'row' }} alignItems={{ sm: 'center' }} justifyContent="space-between" gap={1.5}>
        <Typography variant="h4">Migration progress</Typography>
        <FormControl size="small" sx={{ minWidth: 185 }}>
          <InputLabel id={yearLabelId} shrink>Source years</InputLabel>
          <Select<string[]> multiple displayEmpty labelId={yearLabelId} label="Source years"
            value={years} renderValue={(selection) => selection.length ? selection.join(', ') : 'All years'}
            onChange={(event) => {
              const selection = typeof event.target.value === 'string' ? event.target.value.split(',') : event.target.value
              setYears(selection.includes('all') ? [] : [...selection].sort())
            }}>
            <MenuItem value="all"><Checkbox checked={allYears} tabIndex={-1} /><ListItemText primary="All years" /></MenuItem>
            {availableYears.map((option) => (
              <MenuItem key={option} value={option}>
                <Checkbox checked={years.includes(option)} tabIndex={-1} /><ListItemText primary={option} />
              </MenuItem>
            ))}
          </Select>
        </FormControl>
      </Stack>

      {summary.checkpointOnly && (
        <Alert severity="info">Showing the latest saved checkpoint for this run. Refresh after the notebook finishes to load the final register.</Alert>
      )}
      {plannedJobs > 0 && (
        <Alert severity="warning">
          <strong>Plan-only register:</strong> {plannedJobs} jobs were prepared but Excel migration and persisted validation did not run. No migrated workbooks or Emma review packages can be produced from this register. Run the notebook in <code>excel</code> mode.
        </Alert>
      )}

      <Tabs value={view} onChange={(_event, value: 'overview' | 'files') => onViewChange(value)} className="dashboard-tabs">
        <Tab value="overview" label="Progress overview" />
        <Tab value="files" label={`File register · ${yearJobs.length}`} />
      </Tabs>

      {showStaged && (
        <Alert severity="info" action={<Button size="small" component="a" download
          href={api[dataset].stagedReviewXlsxUrl}>Download review workbook</Button>}>
          <strong>2021 LaserScan review</strong>
          <Typography variant="body2">
            {staged.rows.toLocaleString()} candidate rows from {staged.sourceFile} are staged for mapping review.
            Open the Excel workbook to see the matched source rows and measurements.
          </Typography>
        </Alert>
      )}

      {view === 'overview' && yearJobs.length === 0 && (
        <Alert severity="info">
          {showStaged ? 'The selection contains a staged review workbook and no migrated outputs.'
            : allYears ? 'No migration records are available.' : `No migration records for ${years.join(', ')}.`}
        </Alert>
      )}
      {view === 'overview' && yearJobs.length > 0 && <>
      <Grid container columns={{ xs: 1, sm: 2, lg: 5 }} spacing={2}>
        <Grid size={1}>
          <MetricCard label="Original files converted" value={metrics.convertedSources.toLocaleString()} note="Distinct source workbooks with a saved output" />
        </Grid>
        <Grid size={1}>
          <MetricCard label="Converted outputs" value={metrics.convertedOutputs} note={`${metrics.migrationJobs} eligible jobs | ${clean} with no findings`} />
        </Grid>
        <Grid size={1}>
          <MetricCard label="Rows migrated" value={metrics.outputRows.toLocaleString()} note={`${metrics.sourceRows.toLocaleString()} accepted source rows`} />
        </Grid>
        <Grid size={1}>
          <MetricCard label="Technical failures" value={metrics.technicalFailures} note="Excel, extraction and audit failures" />
        </Grid>
        <Grid size={1}>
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
                <Chip size="small" label={`${metrics.completedJobs}/${metrics.totalJobs}`} />
              </Stack>
              <Box className="donut-wrap">
                <Box className="donut-chart" sx={{ background: donutGradient }}>
                  <Box className="donut-centre" sx={{ backgroundColor: 'background.paper' }}>
                    <Typography variant="h4" fontWeight={800}>{metrics.completedJobs}</Typography>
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
      {view === 'files' && <FileRegister key={years.join(',')} dataset={dataset} jobs={yearJobs} onInspect={onInspect} />}
    </Stack>
  )
}
