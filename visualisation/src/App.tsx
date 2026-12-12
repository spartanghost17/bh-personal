import { useEffect, useMemo, useState } from 'react'
import {
  Alert,
  AppBar,
  Box,
  Button,
  CircularProgress,
  Container,
  CssBaseline,
  IconButton,
  Stack,
  Tab,
  Tabs,
  ThemeProvider,
  Toolbar,
  Tooltip,
  Typography,
  createTheme,
} from '@mui/material'
import DarkModeOutlinedIcon from '@mui/icons-material/DarkModeOutlined'
import LightModeOutlinedIcon from '@mui/icons-material/LightModeOutlined'
import TroubleshootIcon from '@mui/icons-material/Troubleshoot'
import { api } from './api'
import Dashboard from './components/Dashboard'
import CompareView from './components/CompareView'
import type { Dataset, Job, Summary } from './types'

type Mode = 'light' | 'dark'
type DashboardView = 'overview' | 'files'
type DatasetData = { summary: Summary; jobs: Job[] }
const DATASETS = [
  { id: 'non-laserscan', label: 'Non-LaserScan' },
  { id: 'emat', label: 'EMAT (LaserScan)' },
] as const

function showInUrl(dataset: Dataset, jobId?: string) {
  const query = new URLSearchParams()
  if (dataset === 'emat') query.set('dataset', dataset)
  if (jobId) query.set('job', jobId)
  const search = query.toString()
  window.history.replaceState(null, '', window.location.pathname + (search ? `?${search}` : ''))
}

export default function App() {
  const [mode, setMode] = useState<Mode>(() => (localStorage.getItem('migration-review-mode') as Mode) || 'dark')
  const [dataset, setDataset] = useState<Dataset>(() =>
    new URLSearchParams(window.location.search).get('dataset') === 'emat' ? 'emat' : 'non-laserscan',
  )
  const [data, setData] = useState<Partial<Record<Dataset, DatasetData>>>({})
  const [selectedJobId, setSelectedJobId] = useState(() => new URLSearchParams(window.location.search).get('job') ?? undefined)
  const [dashboardViews, setDashboardViews] = useState<Record<Dataset, DashboardView>>({
    'non-laserscan': 'overview',
    emat: 'overview',
  })
  const [error, setError] = useState('')
  const [refresh, setRefresh] = useState(0)
  const activeData = data[dataset]
  const selectedJob = activeData?.jobs.find((job) => job.job_id === selectedJobId)

  const theme = useMemo(() => createTheme({
    palette: {
      mode,
      primary: { main: mode === 'dark' ? '#66b7ff' : '#0067a5' },
      background: mode === 'dark' ? { default: '#07111f', paper: '#0f1b2d' } : { default: '#f3f6fa', paper: '#ffffff' },
    },
    shape: { borderRadius: 10 },
    typography: { fontFamily: 'Inter, Segoe UI, system-ui, sans-serif' },
    components: {
      MuiCard: { styleOverrides: { root: { backgroundImage: 'none' } } },
      MuiPaper: { styleOverrides: { root: { backgroundImage: 'none' } } },
    },
  }), [mode])

  useEffect(() => {
    let cancelled = false
    const scopedApi = api[dataset]
    scopedApi.dashboard()
      .then((run) => {
        if (!cancelled) setData((previous) => ({ ...previous, [dataset]: run }))
      })
      .catch((reason: Error) => { if (!cancelled) setError(reason.message) })
    return () => { cancelled = true }
  }, [dataset, refresh])

  const toggleMode = () => {
    const next = mode === 'dark' ? 'light' : 'dark'
    localStorage.setItem('migration-review-mode', next)
    setMode(next)
  }

  const inspectJob = (job: Job) => {
    showInUrl(dataset, job.job_id)
    setSelectedJobId(job.job_id)
  }

  const showDashboard = () => {
    showInUrl(dataset)
    setSelectedJobId(undefined)
  }

  const selectDataset = (next: Dataset) => {
    if (next === dataset) return
    setDataset(next)
    setSelectedJobId(undefined)
    setError('')
    showInUrl(next)
  }

  return (
    <ThemeProvider theme={theme}>
      <CssBaseline />
      <AppBar position="sticky" elevation={0} color="transparent" className="app-bar">
        <Toolbar>
          <Stack direction="row" alignItems="center" gap={1.2} sx={{ flex: 1 }}>
            <Box className="brand-mark"><TroubleshootIcon /></Box>
            <Box>
              <Typography variant="subtitle1" fontWeight={800}>DIGDB Migration Review</Typography>
              <Typography variant="caption" color="text.secondary">Original → migrated → explanation</Typography>
            </Box>
          </Stack>
          <Tooltip title={`Switch to ${mode === 'dark' ? 'light' : 'dark'} mode`}>
            <IconButton onClick={toggleMode} aria-label="Toggle colour mode">
              {mode === 'dark' ? <LightModeOutlinedIcon /> : <DarkModeOutlinedIcon />}
            </IconButton>
          </Tooltip>
        </Toolbar>
      </AppBar>
      <Container maxWidth={false} sx={{ py: 2.5, px: { xs: 1.5, md: 3 } }}>
        <Tabs value={dataset} onChange={(_event, next: Dataset) => selectDataset(next)} aria-label="Migration dataset" sx={{ mb: 2 }}>
          {DATASETS.map(({ id, label }) => <Tab key={id} id={`dataset-${id}`} aria-controls={`panel-${id}`} value={id} label={label} />)}
        </Tabs>
        {error && <Alert severity="error" sx={{ mb: 2 }}>{error}. Start the API with <code>npm run api</code>.</Alert>}
        {DATASETS.map(({ id, label }) => {
          const run = data[id]
          const active = dataset === id
          return (
            <Box key={id} role="tabpanel" id={`panel-${id}`} aria-labelledby={`dataset-${id}`} hidden={!active}>
              {active && !run && !error && <Stack alignItems="center" py={12} gap={2}><CircularProgress /><Typography color="text.secondary">Reading the migration register…</Typography></Stack>}
              {run && !run.summary.registerAvailable && (
                <Alert severity="info" action={<Button size="small" onClick={() => {
                  setError('')
                  setRefresh((value) => value + 1)
                }}>Check again</Button>}>
                  <Typography variant="body2">Could not find a saved {label} Excel register.</Typography>
                  <Typography variant="body2">Expected <code>{run.summary.registerPath}</code></Typography>
                  <Typography variant="body2">
                    {id === 'emat' ? <>Check that the LaserScan notebook ran with <code>MODE = 'excel'</code> in this checkout.</>
                      : 'Check that the Non-LaserScan notebook ran in Excel mode in this checkout.'}
                  </Typography>
                </Alert>
              )}
              {run?.summary.registerAvailable && (
                <Box hidden={active && Boolean(selectedJob)}>
                  <Dashboard dataset={id} summary={run.summary} jobs={run.jobs} onInspect={inspectJob}
                    view={dashboardViews[id]} onViewChange={(view) => setDashboardViews((previous) => ({ ...previous, [id]: view }))} />
                </Box>
              )}
              {active && selectedJob && <CompareView key={`${dataset}-${selectedJob.job_id}`} dataset={dataset}
                job={selectedJob} onBack={showDashboard} darkMode={mode === 'dark'} />}
            </Box>
          )
        })}
      </Container>
    </ThemeProvider>
  )
}
