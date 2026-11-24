import { useEffect, useMemo, useState } from 'react'
import {
  Alert,
  AppBar,
  Box,
  CircularProgress,
  Container,
  CssBaseline,
  IconButton,
  Stack,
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
import type { Job, Summary } from './types'

type Mode = 'light' | 'dark'

export default function App() {
  const [mode, setMode] = useState<Mode>(() => (localStorage.getItem('migration-review-mode') as Mode) || 'dark')
  const [summary, setSummary] = useState<Summary>()
  const [jobs, setJobs] = useState<Job[]>([])
  const [selectedJob, setSelectedJob] = useState<Job>()
  const [dashboardView, setDashboardView] = useState<'overview' | 'files'>('overview')
  const [error, setError] = useState('')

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
    Promise.all([api.summary(), api.jobs()])
      .then(([nextSummary, nextJobs]) => {
        setSummary(nextSummary)
        setJobs(nextJobs)
        const requestedJob = new URLSearchParams(window.location.search).get('job')
        if (requestedJob) setSelectedJob(nextJobs.find((job) => job.job_id === requestedJob))
      })
      .catch((reason: Error) => setError(reason.message))
  }, [])

  const toggleMode = () => {
    const next = mode === 'dark' ? 'light' : 'dark'
    localStorage.setItem('migration-review-mode', next)
    setMode(next)
  }

  const inspectJob = (job: Job) => {
    window.history.replaceState(null, '', `?job=${encodeURIComponent(job.job_id)}`)
    setSelectedJob(job)
  }

  const showDashboard = () => {
    window.history.replaceState(null, '', window.location.pathname)
    setSelectedJob(undefined)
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
        {error && <Alert severity="error" sx={{ mb: 2 }}>{error}. Start the API with <code>npm run api</code>.</Alert>}
        {!summary && !error && <Stack alignItems="center" py={12} gap={2}><CircularProgress /><Typography color="text.secondary">Reading the migration register…</Typography></Stack>}
        {summary && <Box sx={{ display: selectedJob ? 'none' : undefined }}><Dashboard summary={summary} jobs={jobs} onInspect={inspectJob} view={dashboardView} onViewChange={setDashboardView} /></Box>}
        {selectedJob && <CompareView job={selectedJob} onBack={showDashboard} darkMode={mode === 'dark'} />}
      </Container>
    </ThemeProvider>
  )
}
