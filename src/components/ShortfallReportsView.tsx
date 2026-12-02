import React, { useState, useMemo, useEffect } from 'react';
import {
  Download,
  Loader2,
  Search,
  ArrowLeft,
  ArrowUpDown,
  RotateCcw,
  FolderOpen,
  ExternalLink,
  SlidersHorizontal,
  ChevronDown,
  ChevronUp,
  Save,
  ArrowRight,
} from 'lucide-react';
import {
  SavedProject,
  ReviewItem,
  SavedProjectSourceInfo,
  RollupPeriodMode,
  QuarterNumber,
  RollupJobRow,
  RollupJobPeriodCell,
} from '../types/eil.ts';
import {
  computeShortfallRollup,
  getAvailableRollupYears,
  QUARTER_META,
} from '../../server/shortfallRollup.ts';

interface ShortfallReportsViewProps {
  projects: SavedProject[];
  activeEvaluationMonth?: string;
  activeReviewItems?: Record<string, ReviewItem>;
  activeSelectedJobs?: string[];
  activeProjectName?: string | null;
  activeSourceInfo?: SavedProjectSourceInfo | null;
  defaultYear: number;
  defaultQuarter: QuarterNumber;
  onOpenProject: (projectId: string) => Promise<void>;
  onOpenSaveModal?: () => void;
  onExportExcel: (params: {
    mode: RollupPeriodMode;
    year: number;
    quarter: QuarterNumber;
    monthProjectOverrides: Record<string, string | null>;
    includeActiveWorkspace?: boolean;
    effectiveProjects?: SavedProject[];
  }) => Promise<string | null>;
  onBackToWorkflow: () => void;
  isExporting?: boolean;
}

type JobFilterMode = 'ALL' | 'ASSIGNED' | 'DEFICIT' | 'UNASSIGNED';
type JobSortField = 'jobNumber' | 'totalMh' | 'shortfall';

const LIVE_SNAPSHOT_ID = '__ACTIVE_LIVE__';

function fmt(val: number): string {
  const rounded = Math.round((Number(val) || 0) * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(2).replace(/0$/, '');
}

function formatSavedDate(iso?: string): string {
  if (!iso) return '—';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleDateString(undefined, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

function summarizeSources(proj: SavedProject | null): string {
  if (!proj) return '—';
  const names: string[] = [];
  const e1 = proj.sourceInfo?.excel1?.fileName || proj.workbooksState?.excel1?.fileName;
  const e2 = proj.sourceInfo?.excel2?.fileName || proj.workbooksState?.excel2?.fileName;
  if (e1) names.push(e1);
  if (e2) names.push(e2);
  return names.length > 0 ? names.join(' · ') : 'Review snapshot';
}

export const ShortfallReportsView: React.FC<ShortfallReportsViewProps> = ({
  projects,
  activeEvaluationMonth,
  activeReviewItems,
  activeSelectedJobs,
  activeProjectName,
  activeSourceInfo,
  defaultYear,
  defaultQuarter,
  onOpenProject,
  onOpenSaveModal,
  onExportExcel,
  onBackToWorkflow,
  isExporting = false,
}) => {
  // Build virtual live snapshot from active Step 3 workspace so current-month edits appear immediately
  const liveSnapshot = useMemo<SavedProject | null>(() => {
    if (!activeEvaluationMonth || !/^\d{4}-\d{2}$/.test(activeEvaluationMonth)) return null;
    const rawItems = activeReviewItems || {};
    const selectedSet =
      Array.isArray(activeSelectedJobs) && activeSelectedJobs.length > 0
        ? new Set(activeSelectedJobs.map((j) => (j || '').trim().toUpperCase()).filter(Boolean))
        : null;

    const filtered: Record<string, ReviewItem> = {};
    for (const [k, item] of Object.entries(rawItems) as Array<[string, ReviewItem]>) {
      if (!item || !item.jobNumber) continue;
      if (item.approvalStatus === 'BLOCKED' || item.approvalStatus === 'FLAGGED') continue;
      const norm = item.jobNumber.trim().toUpperCase();
      if (selectedSet && !selectedSet.has(norm)) continue;
      filtered[item.jobNumber.trim() || k] = item;
    }

    if (Object.keys(filtered).length === 0) return null;

    return {
      id: LIVE_SNAPSHOT_ID,
      name: activeProjectName ? `${activeProjectName} (Live)` : 'Current Workspace (Live)',
      evaluationMonth: activeEvaluationMonth,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      savedAt: '9999-12-31T23:59:59.999Z',
      snapshotType: 'STEP2_AND_STEP3',
      currentStep: 3,
      workbooksState: { excel1: null, excel2: null, excel3: null },
      mappingsState: { excel1: null, excel2: null, excel3: null },
      sourceInfo: activeSourceInfo || undefined,
      selectedJobs: Object.keys(filtered),
      calculations: {},
      reviewItems: filtered,
    };
  }, [activeEvaluationMonth, activeReviewItems, activeSelectedJobs, activeProjectName, activeSourceInfo]);

  const effectiveProjects = useMemo<SavedProject[]>(() => {
    return liveSnapshot ? [...projects, liveSnapshot] : projects;
  }, [projects, liveSnapshot]);

  const availableYears = useMemo(
    () => getAvailableRollupYears(effectiveProjects, defaultYear),
    [effectiveProjects, defaultYear]
  );

  const [mode, setMode] = useState<RollupPeriodMode>('QUARTERLY');
  const [year, setYear] = useState<number>(availableYears[0] || defaultYear);
  const [quarter, setQuarter] = useState<QuarterNumber>(defaultQuarter);
  const [monthOverrides, setMonthOverrides] = useState<Record<string, string | null>>({});

  // Collapsible Monthly Sources drawer (kept collapsed by default so Job-wise timeline is hero above the fold)
  const [showSourcesPanel, setShowSourcesPanel] = useState(false);

  // Job table filters, granularity & sorting
  const [yearlyGranularity, setYearlyGranularity] = useState<'QUARTERS' | 'MONTHS'>('QUARTERS');
  const [jobSearch, setJobSearch] = useState('');
  const [jobFilter, setJobFilter] = useState<JobFilterMode>('ALL');
  const [sortField, setSortField] = useState<JobSortField>('jobNumber');
  const [sortAsc, setSortAsc] = useState<boolean>(true);
  const [openingId, setOpeningId] = useState<string | null>(null);
  const [lastExportedFile, setLastExportedFile] = useState<string | null>(null);

  useEffect(() => {
    if (availableYears.length > 0 && !availableYears.includes(year)) {
      setYear(availableYears[0]);
    }
  }, [availableYears, year]);

  const rollup = useMemo(
    () =>
      computeShortfallRollup({
        mode,
        year,
        quarter,
        projects: effectiveProjects,
        monthProjectOverrides: monthOverrides,
      }),
    [mode, year, quarter, effectiveProjects, monthOverrides]
  );

  // Always compute full-year 4-quarter overview so Quarter View can display the Q1–Q4 → Annual progression strip
  const yearlyOverview = useMemo(
    () =>
      mode === 'YEARLY'
        ? rollup
        : computeShortfallRollup({
            mode: 'YEARLY',
            year,
            projects: effectiveProjects,
            monthProjectOverrides: monthOverrides,
          }),
    [mode, rollup, year, effectiveProjects, monthOverrides]
  );

  const activeOverrideCount = useMemo(() => {
    const slotKeys = new Set(rollup.monthSlots.map((s) => s.monthKey));
    return Object.keys(monthOverrides).filter((k) => slotKeys.has(k)).length;
  }, [rollup.monthSlots, monthOverrides]);

  const usesLiveWorkspace = useMemo(
    () => rollup.monthSlots.some((s) => s.selectedProjectId === LIVE_SNAPSHOT_ID),
    [rollup.monthSlots]
  );

  const handleMonthPickerChange = (monthKey: string, value: string) => {
    setMonthOverrides((prev) => {
      const next = { ...prev };
      if (value === '__AUTO__') {
        delete next[monthKey];
      } else if (value === '__EXCLUDE__') {
        next[monthKey] = null;
      } else {
        next[monthKey] = value;
      }
      return next;
    });
  };

  const resetPeriodOverrides = () => {
    const slotKeys: string[] = rollup.monthSlots.map((s) => s.monthKey);
    setMonthOverrides((prev) => {
      const next = { ...prev };
      for (const k of slotKeys) delete next[k];
      return next;
    });
  };

  const handleSort = (field: JobSortField) => {
    if (sortField === field) {
      setSortAsc((prev) => !prev);
    } else {
      setSortField(field);
      setSortAsc(field === 'jobNumber');
    }
  };

  const jobCounts = useMemo(() => {
    let assigned = 0;
    let deficit = 0;
    let unassigned = 0;
    let assignedJobsMh = 0;
    for (const r of rollup.jobRows) {
      if (r.periodShortfall === null) {
        unassigned++;
      } else {
        assigned++;
        if (r.periodShortfall < 0) deficit++;
        // Sum MH across months where this job had Assigned WH
        for (const cell of Object.values(r.byMonth) as RollupJobPeriodCell[]) {
          if (cell.hasData && cell.assignedWh !== null) {
            assignedJobsMh += cell.totalManhours;
          }
        }
      }
    }
    return {
      all: rollup.jobRows.length,
      assigned,
      deficit,
      unassigned,
      assignedJobsMh: Math.round(assignedJobsMh * 100) / 100,
    };
  }, [rollup.jobRows]);

  const filteredJobRows = useMemo(() => {
    const q = jobSearch.trim().toLowerCase();
    const list = rollup.jobRows.filter((row) => {
      if (jobFilter === 'ASSIGNED' && row.periodShortfall === null) return false;
      if (jobFilter === 'DEFICIT' && !(row.periodShortfall !== null && row.periodShortfall < 0)) return false;
      if (jobFilter === 'UNASSIGNED' && row.periodShortfall !== null) return false;
      if (q) {
        const mJob = row.jobNumber.toLowerCase().includes(q);
        const mFoi = (row.foiNumber || '').toLowerCase().includes(q);
        if (!mJob && !mFoi) return false;
      }
      return true;
    });

    return [...list].sort((a: RollupJobRow, b: RollupJobRow) => {
      let cmp = 0;
      if (sortField === 'jobNumber') {
        cmp = a.jobNumber.localeCompare(b.jobNumber);
      } else if (sortField === 'totalMh') {
        cmp = a.periodTotalManhours - b.periodTotalManhours;
      } else {
        const sfA = a.periodShortfall === null ? Number.POSITIVE_INFINITY : a.periodShortfall;
        const sfB = b.periodShortfall === null ? Number.POSITIVE_INFINITY : b.periodShortfall;
        cmp = sfA - sfB;
      }
      return sortAsc ? cmp : -cmp;
    });
  }, [rollup.jobRows, jobSearch, jobFilter, sortField, sortAsc]);

  const handleExport = async () => {
    const fileName = await onExportExcel({
      mode,
      year,
      quarter,
      monthProjectOverrides: monthOverrides,
      includeActiveWorkspace: Boolean(liveSnapshot),
      effectiveProjects,
    });
    if (fileName) setLastExportedFile(fileName);
  };

  const handleOpenSaved = async (id: string) => {
    if (id === LIVE_SNAPSHOT_ID) {
      onBackToWorkflow();
      return;
    }
    setOpeningId(id);
    try {
      await onOpenProject(id);
    } finally {
      setOpeningId(null);
    }
  };

  // Clean, unboxed tabular shortfall formatting (zero-pill discipline)
  const renderShortfallText = (val: number | null, emphasize = false) => {
    if (val === null) {
      return <span className="font-mono text-xs text-slate-300 tabular-nums">—</span>;
    }
    const weight = emphasize ? 'font-bold' : 'font-semibold';
    if (val < 0) {
      return (
        <span className={`font-mono text-xs ${weight} text-rose-700 tabular-nums`}>
          {fmt(val)}
        </span>
      );
    }
    if (val === 0) {
      return (
        <span className={`font-mono text-xs ${weight} text-emerald-700 tabular-nums`}>
          0
        </span>
      );
    }
    return (
      <span className={`font-mono text-xs ${weight} text-slate-900 tabular-nums`}>
        +{fmt(val)}
      </span>
    );
  };

  const getShortfallCellBg = (val: number | null, isTotalCol = false) => {
    if (val !== null && val < 0) return 'bg-rose-50/70';
    if (isTotalCol) return 'bg-blue-50/40';
    return '';
  };

  const stickyTfootTdClass =
    'sticky bottom-0 z-20 bg-slate-100 border-t border-slate-300 shadow-[0_-1px_0_0_#cbd5e1]';

  const canExport = rollup.grandTotals.monthsIncluded > 0 && !isExporting;
  const hasAnyData = effectiveProjects.length > 0;

  return (
    <div className="max-w-7xl mx-auto space-y-5">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="min-w-0">
          <h1 className="text-2xl font-bold text-slate-950 tracking-tight">
            Shortfall Timeline
          </h1>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1 tabular-nums">
            <span className="font-medium text-slate-800">{rollup.periodLabel}</span>
            <span aria-hidden="true">·</span>
            <span>
              {rollup.grandTotals.monthsIncluded} of {rollup.grandTotals.totalMonthsInPeriod} months populated
            </span>
            <span aria-hidden="true">·</span>
            <span>Shortfall = Assigned WH − Total MH</span>
            {lastExportedFile && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-emerald-700 font-medium">Downloaded {lastExportedFile}</span>
              </>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {usesLiveWorkspace && onOpenSaveModal && (
            <button
              type="button"
              onClick={onOpenSaveModal}
              className="h-9 px-3.5 text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <Save className="w-3.5 h-3.5" />
              <span>Save Current Month</span>
            </button>
          )}

          <button
            type="button"
            onClick={onBackToWorkflow}
            className="h-9 px-3.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
          >
            <ArrowLeft className="w-3.5 h-3.5 text-slate-500" />
            <span>Back to Workflow</span>
          </button>

          <button
            type="button"
            id="download-shortfall-report-btn"
            disabled={!canExport}
            onClick={handleExport}
            className={`h-9 px-4 text-xs font-semibold rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap shrink-0 ${
              canExport
                ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
                : 'bg-slate-200 text-slate-400 cursor-not-allowed'
            }`}
          >
            {isExporting ? (
              <>
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                <span>Generating Excel...</span>
              </>
            ) : (
              <>
                <Download className="w-3.5 h-3.5" />
                <span>Download {mode === 'QUARTERLY' ? `Q${quarter} ${year}` : `${year} Annual`} Excel</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* Single-Row Unified Control Bar */}
      <div className="bg-white border border-slate-200 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3">
          {/* Quarter / Annual View Switch */}
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg" role="tablist" aria-label="Shortfall timeline period">
            <button
              type="button"
              role="tab"
              aria-selected={mode === 'QUARTERLY'}
              onClick={() => setMode('QUARTERLY')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                mode === 'QUARTERLY'
                  ? 'bg-white text-slate-950 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Quarter (3 Months)
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={mode === 'YEARLY'}
              onClick={() => setMode('YEARLY')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                mode === 'YEARLY'
                  ? 'bg-white text-slate-950 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Annual (4 Quarters)
            </button>
          </div>

          {/* Calendar Year */}
          <div className="flex items-center gap-1.5">
            <label htmlFor="shortfall-year-select" className="text-xs font-medium text-slate-500">
              Year
            </label>
            <select
              id="shortfall-year-select"
              value={year}
              onChange={(e) => setYear(Number(e.target.value))}
              className="h-8 px-2.5 text-xs font-mono font-semibold text-slate-900 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600 cursor-pointer tabular-nums"
            >
              {availableYears.map((yr) => (
                <option key={yr} value={yr}>
                  {yr}
                </option>
              ))}
            </select>
          </div>

          {/* Fixed Calendar Quarter Picker */}
          {mode === 'QUARTERLY' && (
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {([1, 2, 3, 4] as QuarterNumber[]).map((q) => (
                <button
                  key={q}
                  type="button"
                  onClick={() => setQuarter(q)}
                  className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    quarter === q
                      ? 'bg-white text-blue-700 font-semibold shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {QUARTER_META[q].label}
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Right: Compact Monthly Sources Toggle */}
        <div className="flex items-center gap-2">
          {activeOverrideCount > 0 && (
            <button
              type="button"
              onClick={resetPeriodOverrides}
              className="h-8 px-2.5 text-xs font-medium text-blue-700 hover:bg-blue-50 rounded-lg flex items-center gap-1.5 transition-colors cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Reset</span>
            </button>
          )}
          {hasAnyData && (
            <button
              type="button"
              onClick={() => setShowSourcesPanel((prev) => !prev)}
              className={`h-8 px-3 text-xs font-medium rounded-lg border flex items-center gap-1.5 transition-colors cursor-pointer whitespace-nowrap tabular-nums ${
                showSourcesPanel
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              <span>
                Monthly Sources ({rollup.grandTotals.monthsIncluded}/{rollup.grandTotals.totalMonthsInPeriod})
              </span>
              {showSourcesPanel ? (
                <ChevronUp className="w-3.5 h-3.5 opacity-75" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5 opacity-75" />
              )}
            </button>
          )}
        </div>
      </div>

      {/* Empty State */}
      {!hasAnyData ? (
        <div className="bg-white border border-slate-200 rounded-xl py-16 px-6 text-center space-y-3">
          <FolderOpen className="w-8 h-8 text-slate-400 mx-auto" />
          <h2 className="text-base font-semibold text-slate-900">No Monthly Manhour Data Yet</h2>
          <p className="text-sm text-slate-600 max-w-md mx-auto">
            Calculate your jobs in Steps 1–3, enter Assigned WH for each job, and save each month. Your 3-month Quarter and 4-Quarter Annual shortfall tables populate here automatically.
          </p>
          <div className="pt-2">
            <button
              type="button"
              onClick={onBackToWorkflow}
              className="h-9 px-5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer"
            >
              Go to Monthly Workflow
            </button>
          </div>
        </div>
      ) : (
        <>
          {/* Collapsible Monthly Sources & Saved Project Picker */}
          {showSourcesPanel && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 border-b border-slate-200 flex items-center justify-between bg-slate-50/70">
                <div>
                  <h2 className="text-xs font-semibold text-slate-900">
                    Monthly Source Selection ({rollup.periodLabel})
                  </h2>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Auto-selects the latest save per month (or current live workspace). Switch versions, exclude a month, or click a project to reopen Step 2 &amp; Step 3.
                  </p>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-separate border-spacing-0">
                  <thead>
                    <tr className="bg-slate-50 text-[11px] font-semibold text-slate-600">
                      <th className="py-2 pl-4 pr-3 border-b border-slate-200 whitespace-nowrap">Month</th>
                      <th className="py-2 px-3 border-b border-slate-200 whitespace-nowrap">Selected Snapshot</th>
                      <th className="py-2 px-3 border-b border-slate-200 whitespace-nowrap">Source Files</th>
                      <th className="py-2 px-3 border-b border-slate-200 text-right whitespace-nowrap">Jobs</th>
                      <th className="py-2 px-3 border-b border-slate-200 text-right whitespace-nowrap">Total MH</th>
                      <th className="py-2 px-3 border-b border-slate-200 text-right whitespace-nowrap">Assigned WH</th>
                      <th className="py-2 pl-3 pr-4 border-b border-slate-200 text-right whitespace-nowrap">Shortfall</th>
                    </tr>
                  </thead>
                  <tbody className="text-xs">
                    {rollup.monthSlots.map((slot) => {
                      const proj = slot.selectedProject;
                      const isLive = proj?.id === LIVE_SNAPSHOT_ID;
                      const hasAnySaved = slot.availableProjects.length > 0;
                      const selectVal = slot.isExcluded
                        ? '__EXCLUDE__'
                        : slot.isAutoSelected
                        ? '__AUTO__'
                        : slot.selectedProjectId || '__AUTO__';

                      return (
                        <tr
                          key={slot.monthKey}
                          className={`h-10 ${proj ? 'bg-white' : 'bg-slate-50/50 text-slate-400'}`}
                        >
                          <td className="pl-4 pr-3 font-semibold text-slate-900 border-b border-slate-100 whitespace-nowrap tabular-nums">
                            {slot.shortLabel}
                          </td>
                          <td className="px-3 border-b border-slate-100 min-w-[240px]">
                            <div className="flex items-center gap-2">
                              {hasAnySaved ? (
                                <select
                                  aria-label={`Select project for ${slot.shortLabel}`}
                                  value={selectVal}
                                  onChange={(e) => handleMonthPickerChange(slot.monthKey, e.target.value)}
                                  className="h-7 px-2 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:border-blue-600 max-w-[230px] truncate cursor-pointer"
                                >
                                  <option value="__AUTO__">
                                    Auto: {slot.availableProjects[0].name}
                                  </option>
                                  {slot.availableProjects.map((p) => (
                                    <option key={p.id} value={p.id}>
                                      {p.id === LIVE_SNAPSHOT_ID
                                        ? p.name
                                        : `${p.name} (${formatSavedDate(p.savedAt || p.createdAt)})`}
                                    </option>
                                  ))}
                                  <option value="__EXCLUDE__">Leave {slot.monthName} blank</option>
                                </select>
                              ) : (
                                <span className="text-slate-400">Blank until month is saved</span>
                              )}
                              {proj && !isLive && (
                                <button
                                  type="button"
                                  disabled={openingId === proj.id}
                                  onClick={() => handleOpenSaved(proj.id)}
                                  className="inline-flex items-center gap-1 text-[11px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                                  title="Open saved Step 2 & Step 3 snapshot"
                                >
                                  <span>{openingId === proj.id ? 'Opening...' : 'Open'}</span>
                                  <ExternalLink className="w-3 h-3" />
                                </button>
                              )}
                            </div>
                          </td>
                          <td className="px-3 text-slate-500 border-b border-slate-100 max-w-[200px] truncate">
                            {proj ? summarizeSources(proj) : '—'}
                          </td>
                          <td className="px-3 text-right font-mono border-b border-slate-100 tabular-nums">
                            {proj ? slot.jobCount : '—'}
                          </td>
                          <td className="px-3 text-right font-mono font-semibold text-slate-900 border-b border-slate-100 tabular-nums">
                            {proj ? fmt(slot.totalManhours) : '—'}
                          </td>
                          <td className="px-3 text-right font-mono border-b border-slate-100 tabular-nums">
                            {proj && slot.assignedWh !== null ? fmt(slot.assignedWh) : '—'}
                          </td>
                          <td className="pl-3 pr-4 text-right border-b border-slate-100 tabular-nums">
                            {proj ? renderShortfallText(slot.shortfall) : <span className="text-slate-300">—</span>}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Clean Single-Elevation 4-Metric Summary Strip */}
          <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
            <div className="px-5 py-3.5">
              <div className="text-xs text-slate-500">Total Manhours</div>
              <div className="text-xl font-mono font-bold text-slate-950 mt-0.5 tabular-nums">
                {fmt(rollup.grandTotals.totalManhours)}{' '}
                <span className="text-xs font-normal text-slate-400">MH</span>
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                Exp {fmt(rollup.grandTotals.expediting)} · Insp {fmt(rollup.grandTotals.inspection)} · Oth {fmt(rollup.grandTotals.others)}
              </div>
            </div>

            <div className="px-5 py-3.5">
              <div className="text-xs text-slate-500">Assigned WH</div>
              <div className="text-xl font-mono font-bold text-slate-950 mt-0.5 tabular-nums">
                {rollup.grandTotals.assignedWh !== null ? (
                  <>
                    {fmt(rollup.grandTotals.assignedWh)}{' '}
                    <span className="text-xs font-normal text-slate-400">WH</span>
                  </>
                ) : (
                  <span className="text-slate-400">—</span>
                )}
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                {jobCounts.assigned} of {jobCounts.all} jobs assigned
              </div>
            </div>

            <div className="px-5 py-3.5">
              <div className="text-xs text-slate-500">
                {mode === 'QUARTERLY' ? `Q${quarter} Net Shortfall` : `${year} Annual Shortfall`}
              </div>
              <div
                className={`text-xl font-mono font-bold mt-0.5 tabular-nums ${
                  rollup.grandTotals.shortfall === null
                    ? 'text-slate-400'
                    : rollup.grandTotals.shortfall < 0
                    ? 'text-rose-700'
                    : rollup.grandTotals.shortfall === 0
                    ? 'text-emerald-700'
                    : 'text-slate-950'
                }`}
              >
                {rollup.grandTotals.shortfall !== null ? (
                  <>
                    {rollup.grandTotals.shortfall > 0 ? '+' : ''}
                    {fmt(rollup.grandTotals.shortfall)}{' '}
                    <span className="text-xs font-normal text-slate-400">WH</span>
                  </>
                ) : (
                  '—'
                )}
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                {rollup.grandTotals.shortfall === null
                  ? 'Enter Assigned WH in Step 3'
                  : jobCounts.unassigned > 0
                  ? `${fmt(rollup.grandTotals.assignedWh || 0)} − ${fmt(jobCounts.assignedJobsMh)} MH (${jobCounts.unassigned} unassigned)`
                  : rollup.grandTotals.shortfall < 0
                  ? 'Exceeded Assigned WH'
                  : rollup.grandTotals.shortfall === 0
                  ? 'On target (Assigned WH = Total)'
                  : 'Remaining within Assigned WH'}
              </div>
            </div>

            <div className="px-5 py-3.5">
              <div className="text-xs text-slate-500">Months Covered</div>
              <div className="text-xl font-mono font-bold text-slate-950 mt-0.5 tabular-nums">
                {rollup.grandTotals.monthsIncluded}
                <span className="text-xs font-normal text-slate-400">
                  /{rollup.grandTotals.totalMonthsInPeriod} months
                </span>
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                {jobCounts.all} job{jobCounts.all === 1 ? '' : 's'} · {jobCounts.deficit} over Assigned WH
              </div>
            </div>
          </div>

          {/* HERO TABLE: Job-Wise Shortfall Matrix (3 Months → Quarter OR 4 Quarters → Annual) */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-semibold text-slate-950">
                  {mode === 'QUARTERLY'
                    ? `Job-Wise Quarterly Shortfall — ${rollup.periodLabel}`
                    : `Job-Wise Annual Shortfall — Calendar Year ${year}`}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  {mode === 'QUARTERLY'
                    ? '3 months side-by-side per job, summed into the Quarter Total. Unsaved months stay blank until saved.'
                    : '4 calendar quarters (Q1–Q4) per job, summed into the Annual Total. Click any quarter header to view its 3 months.'}
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {mode === 'YEARLY' && (
                  <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-lg">
                    <button
                      type="button"
                      onClick={() => setYearlyGranularity('QUARTERS')}
                      className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                        yearlyGranularity === 'QUARTERS'
                          ? 'bg-white text-slate-950 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      4 Quarters (Q1–Q4)
                    </button>
                    <button
                      type="button"
                      onClick={() => setYearlyGranularity('MONTHS')}
                      className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                        yearlyGranularity === 'MONTHS'
                          ? 'bg-white text-slate-950 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      All 12 Months
                    </button>
                  </div>
                )}

                <div className="relative w-full sm:w-44">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={jobSearch}
                    onChange={(e) => setJobSearch(e.target.value)}
                    placeholder="Search job no..."
                    className="w-full h-8 pl-8 pr-2.5 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600"
                  />
                </div>

                <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-lg">
                  {(
                    [
                      { id: 'ALL', label: `All (${jobCounts.all})` },
                      { id: 'ASSIGNED', label: `Assigned (${jobCounts.assigned})` },
                      { id: 'DEFICIT', label: `Over WH (${jobCounts.deficit})` },
                      { id: 'UNASSIGNED', label: `Unassigned (${jobCounts.unassigned})` },
                    ] as const
                  ).map((tab) => (
                    <button
                      key={tab.id}
                      type="button"
                      onClick={() => setJobFilter(tab.id)}
                      className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                        jobFilter === tab.id
                          ? 'bg-white text-slate-950 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {tab.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>

            <div className="overflow-auto max-h-[560px]">
              {filteredJobRows.length === 0 ? (
                <div className="py-14 text-center text-sm text-slate-500">
                  {rollup.jobRows.length === 0
                    ? `No monthly data saved for ${rollup.periodLabel} yet.`
                    : 'No jobs match your search or filter.'}
                </div>
              ) : (
                <table className="w-full text-left border-separate border-spacing-0">
                  <thead>
                    {/* Row 1: Period Group Headers */}
                    <tr>
                      <th
                        rowSpan={2}
                        className="sticky top-0 left-0 z-30 bg-slate-50 border-b border-r border-slate-200 text-xs font-semibold text-slate-700 py-2.5 pl-4 pr-3 whitespace-nowrap align-bottom min-w-[116px]"
                      >
                        <button
                          type="button"
                          onClick={() => handleSort('jobNumber')}
                          className="inline-flex items-center gap-1 hover:text-slate-950 cursor-pointer"
                        >
                          <span>Job No</span>
                          <ArrowUpDown className="w-3 h-3 text-slate-400" />
                        </button>
                      </th>

                      {mode === 'QUARTERLY' || yearlyGranularity === 'MONTHS'
                        ? rollup.monthSlots.map((slot) => {
                            const isLive = slot.selectedProjectId === LIVE_SNAPSHOT_ID;
                            return (
                              <th
                                key={slot.monthKey}
                                colSpan={3}
                                className={`sticky top-0 z-20 border-b border-l border-slate-200 py-2 px-3 text-center whitespace-nowrap ${
                                  slot.selectedProject ? 'bg-slate-50 text-slate-900' : 'bg-slate-50/60 text-slate-400'
                                }`}
                              >
                                <div className="text-xs font-semibold leading-tight">{slot.shortLabel}</div>
                                <div className="text-[10px] font-normal text-slate-500 mt-0.5 truncate max-w-[180px] mx-auto">
                                  {slot.selectedProject
                                    ? isLive
                                      ? 'Live Workspace'
                                      : slot.selectedProject.name
                                    : slot.isExcluded
                                    ? 'Excluded'
                                    : 'Not saved yet'}
                                </div>
                              </th>
                            );
                          })
                        : ([1, 2, 3, 4] as QuarterNumber[]).map((q) => {
                            const qs = rollup.quarterSummaries.find((s) => s.quarter === q);
                            const covered = qs?.monthsCovered || 0;
                            return (
                              <th
                                key={q}
                                colSpan={3}
                                className={`sticky top-0 z-20 border-b border-l border-slate-200 py-2 px-3 text-center whitespace-nowrap ${
                                  covered > 0 ? 'bg-slate-50 text-slate-900' : 'bg-slate-50/60 text-slate-400'
                                }`}
                              >
                                <button
                                  type="button"
                                  onClick={() => {
                                    setQuarter(q);
                                    setMode('QUARTERLY');
                                  }}
                                  className="text-xs font-semibold hover:text-blue-700 transition-colors cursor-pointer"
                                  title={`Open ${QUARTER_META[q].label} 3-month view`}
                                >
                                  {QUARTER_META[q].label}
                                </button>
                                <div className="text-[10px] font-normal text-slate-500 mt-0.5 tabular-nums">
                                  {covered}/3 months
                                </div>
                              </th>
                            );
                          })}

                      <th
                        colSpan={3}
                        className="sticky top-0 z-20 bg-blue-50 text-blue-950 border-b border-l-2 border-blue-200 py-2 px-3 text-center whitespace-nowrap"
                      >
                        <div className="text-xs font-bold leading-tight">
                          {mode === 'QUARTERLY' ? `Q${quarter} ${year} Total` : `Annual ${year} Total`}
                        </div>
                        <div className="text-[10px] font-normal text-blue-700/80 mt-0.5 tabular-nums">
                          {mode === 'QUARTERLY' ? '3-Month Sum' : '4-Quarter Sum'}
                        </div>
                      </th>
                    </tr>

                    {/* Row 2: Metric Sub-Headers (Total MH | Assigned WH | Shortfall) */}
                    <tr>
                      {mode === 'QUARTERLY' || yearlyGranularity === 'MONTHS'
                        ? rollup.monthSlots.map((slot) => (
                            <React.Fragment key={`${slot.monthKey}-sub`}>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-l border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-medium text-slate-500 whitespace-nowrap">
                                Total MH
                              </th>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-medium text-slate-500 whitespace-nowrap">
                                Assigned WH
                              </th>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-semibold text-slate-700 whitespace-nowrap">
                                Shortfall
                              </th>
                            </React.Fragment>
                          ))
                        : ([1, 2, 3, 4] as QuarterNumber[]).map((q) => (
                            <React.Fragment key={`q-${q}-sub`}>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-l border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-medium text-slate-500 whitespace-nowrap">
                                Total MH
                              </th>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-medium text-slate-500 whitespace-nowrap">
                                Assigned WH
                              </th>
                              <th className="sticky top-[44px] z-20 bg-white border-b border-slate-200 py-1.5 px-2.5 text-right text-[11px] font-semibold text-slate-700 whitespace-nowrap">
                                Shortfall
                              </th>
                            </React.Fragment>
                          ))}

                      <th className="sticky top-[44px] z-20 bg-blue-50/70 text-blue-950 border-b border-l-2 border-blue-200 py-1.5 px-2.5 text-right text-[11px] font-semibold whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleSort('totalMh')}
                          className="inline-flex items-center gap-1 hover:text-blue-700 cursor-pointer"
                        >
                          <span>Total MH</span>
                          <ArrowUpDown className="w-3 h-3 text-blue-400" />
                        </button>
                      </th>
                      <th className="sticky top-[44px] z-20 bg-blue-50/70 text-blue-950 border-b border-blue-200 py-1.5 px-2.5 text-right text-[11px] font-semibold whitespace-nowrap">
                        Assigned WH
                      </th>
                      <th className="sticky top-[44px] z-20 bg-blue-50/70 text-blue-950 border-b border-blue-200 py-1.5 pl-2.5 pr-4 text-right text-[11px] font-bold whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleSort('shortfall')}
                          className="inline-flex items-center gap-1 hover:text-blue-700 cursor-pointer"
                        >
                          <span>Shortfall</span>
                          <ArrowUpDown className="w-3 h-3 text-blue-400" />
                        </button>
                      </th>
                    </tr>
                  </thead>

                  <tbody className="text-xs">
                    {filteredJobRows.map((row) => (
                      <tr key={row.jobNumber} className="h-10 bg-white hover:bg-slate-50/90 transition-colors">
                        <td className="sticky left-0 z-10 bg-white pl-4 pr-3 font-mono font-bold text-slate-950 border-b border-r border-slate-200 whitespace-nowrap tabular-nums">
                          {row.jobNumber}
                        </td>

                        {mode === 'QUARTERLY' || yearlyGranularity === 'MONTHS'
                          ? rollup.monthSlots.map((slot) => {
                              const cell = row.byMonth[slot.monthKey];
                              return (
                                <React.Fragment key={slot.monthKey}>
                                  <td className="px-2.5 text-right font-mono text-slate-700 border-b border-l border-slate-200/80 tabular-nums whitespace-nowrap">
                                    {cell?.hasData ? fmt(cell.totalManhours) : <span className="text-slate-300">—</span>}
                                  </td>
                                  <td className="px-2.5 text-right font-mono text-slate-800 border-b border-slate-100 tabular-nums whitespace-nowrap">
                                    {cell?.hasData && cell.assignedWh !== null ? (
                                      fmt(cell.assignedWh)
                                    ) : (
                                      <span className="text-slate-300">—</span>
                                    )}
                                  </td>
                                  <td
                                    className={`px-2.5 text-right border-b border-slate-100 tabular-nums whitespace-nowrap ${getShortfallCellBg(
                                      cell?.hasData ? cell.shortfall : null
                                    )}`}
                                  >
                                    {cell?.hasData ? (
                                      renderShortfallText(cell.shortfall)
                                    ) : (
                                      <span className="font-mono text-slate-300">—</span>
                                    )}
                                  </td>
                                </React.Fragment>
                              );
                            })
                          : ([1, 2, 3, 4] as QuarterNumber[]).map((q) => {
                              const qCell = row.byQuarter[q];
                              return (
                                <React.Fragment key={q}>
                                  <td className="px-2.5 text-right font-mono text-slate-700 border-b border-l border-slate-200/80 tabular-nums whitespace-nowrap">
                                    {qCell?.hasData ? fmt(qCell.totalManhours) : <span className="text-slate-300">—</span>}
                                  </td>
                                  <td className="px-2.5 text-right font-mono text-slate-800 border-b border-slate-100 tabular-nums whitespace-nowrap">
                                    {qCell?.hasData && qCell.assignedWh !== null ? (
                                      fmt(qCell.assignedWh)
                                    ) : (
                                      <span className="text-slate-300">—</span>
                                    )}
                                  </td>
                                  <td
                                    className={`px-2.5 text-right border-b border-slate-100 tabular-nums whitespace-nowrap ${getShortfallCellBg(
                                      qCell?.hasData ? qCell.shortfall : null
                                    )}`}
                                  >
                                    {qCell?.hasData ? (
                                      renderShortfallText(qCell.shortfall)
                                    ) : (
                                      <span className="font-mono text-slate-300">—</span>
                                    )}
                                  </td>
                                </React.Fragment>
                              );
                            })}

                        {/* Period Total Columns */}
                        <td className="px-2.5 text-right font-mono font-bold text-blue-800 bg-blue-50/35 border-b border-l-2 border-blue-200 tabular-nums whitespace-nowrap">
                          {fmt(row.periodTotalManhours)}
                        </td>
                        <td className="px-2.5 text-right font-mono font-semibold text-slate-900 bg-blue-50/35 border-b border-slate-100 tabular-nums whitespace-nowrap">
                          {row.periodAssignedWh !== null ? (
                            fmt(row.periodAssignedWh)
                          ) : (
                            <span className="text-slate-300 font-normal">—</span>
                          )}
                        </td>
                        <td
                          className={`pl-2.5 pr-4 text-right border-b border-slate-100 tabular-nums whitespace-nowrap ${getShortfallCellBg(
                            row.periodShortfall,
                            true
                          )}`}
                        >
                          {renderShortfallText(row.periodShortfall, true)}
                        </td>
                      </tr>
                    ))}
                  </tbody>

                  <tfoot>
                    <tr className="h-11 font-mono text-xs font-bold text-slate-950">
                      <td className={`${stickyTfootTdClass} left-0 z-30 border-r border-slate-300 pl-4 pr-3 font-sans whitespace-nowrap`}>
                        Total
                        {jobFilter !== 'ALL' || jobSearch.trim() ? (
                          <span className="ml-1 font-normal text-slate-500">({rollup.jobRows.length})</span>
                        ) : null}
                      </td>

                      {mode === 'QUARTERLY' || yearlyGranularity === 'MONTHS'
                        ? rollup.monthSlots.map((slot) => (
                            <React.Fragment key={`tot-${slot.monthKey}`}>
                              <td className={`${stickyTfootTdClass} border-l border-slate-300 px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {slot.selectedProject ? fmt(slot.totalManhours) : <span className="text-slate-400 font-normal">—</span>}
                              </td>
                              <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {slot.selectedProject && slot.assignedWh !== null ? (
                                  fmt(slot.assignedWh)
                                ) : (
                                  <span className="text-slate-400 font-normal">—</span>
                                )}
                              </td>
                              <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {slot.selectedProject ? renderShortfallText(slot.shortfall, true) : <span className="text-slate-400 font-normal">—</span>}
                              </td>
                            </React.Fragment>
                          ))
                        : rollup.quarterSummaries.map((qs) => (
                            <React.Fragment key={`tot-q-${qs.quarter}`}>
                              <td className={`${stickyTfootTdClass} border-l border-slate-300 px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {qs.monthsCovered > 0 ? fmt(qs.totalManhours) : <span className="text-slate-400 font-normal">—</span>}
                              </td>
                              <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {qs.monthsCovered > 0 && qs.assignedWh !== null ? (
                                  fmt(qs.assignedWh)
                                ) : (
                                  <span className="text-slate-400 font-normal">—</span>
                                )}
                              </td>
                              <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums whitespace-nowrap`}>
                                {qs.monthsCovered > 0 ? renderShortfallText(qs.shortfall, true) : <span className="text-slate-400 font-normal">—</span>}
                              </td>
                            </React.Fragment>
                          ))}

                      <td className={`${stickyTfootTdClass} border-l-2 border-blue-300 px-2.5 text-right text-blue-800 tabular-nums whitespace-nowrap`}>
                        {fmt(rollup.grandTotals.totalManhours)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums whitespace-nowrap`}>
                        {rollup.grandTotals.assignedWh !== null ? fmt(rollup.grandTotals.assignedWh) : '—'}
                      </td>
                      <td className={`${stickyTfootTdClass} pl-2.5 pr-4 text-right tabular-nums whitespace-nowrap`}>
                        {renderShortfallText(rollup.grandTotals.shortfall, true)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              )}
            </div>

            {/* Subtle Reconciliation Footer Note */}
            <div className="px-4 py-2 bg-slate-50/70 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
              <span>
                Shortfall = Assigned WH − Total MH. Negative values (red) indicate Total MH exceeded Assigned WH.
              </span>
              {jobCounts.unassigned > 0 && (
                <span className="tabular-nums">
                  {jobCounts.unassigned} unassigned job{jobCounts.unassigned === 1 ? '' : 's'} left blank in Shortfall totals
                </span>
              )}
            </div>
          </div>

          {/* Compact 4-Quarter → Annual Rollup Strip (visible in Quarter View so user sees Q1–Q4 → Annual at a glance) */}
          {mode === 'QUARTERLY' && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/60">
                <div className="flex items-center gap-2 text-xs">
                  <span className="font-semibold text-slate-900">
                    {year} Annual Rollup (Q1–Q4 → Year Total)
                  </span>
                  <span className="text-slate-400" aria-hidden="true">·</span>
                  <span className="text-slate-500">Click any quarter to inspect its 3 months</span>
                </div>
                <button
                  type="button"
                  onClick={() => setMode('YEARLY')}
                  className="inline-flex items-center gap-1 text-xs font-medium text-blue-700 hover:text-blue-900 cursor-pointer whitespace-nowrap"
                >
                  <span>Open Job-Wise Annual Table</span>
                  <ArrowRight className="w-3.5 h-3.5" />
                </button>
              </div>

              <div className="grid grid-cols-2 md:grid-cols-5 divide-y md:divide-y-0 md:divide-x divide-slate-200">
                {yearlyOverview.quarterSummaries.map((qs) => {
                  const isCurrentQ = qs.quarter === quarter;
                  return (
                    <button
                      key={qs.quarter}
                      type="button"
                      onClick={() => setQuarter(qs.quarter)}
                      className={`px-4 py-3 text-left transition-colors cursor-pointer ${
                        isCurrentQ ? 'bg-blue-50/60' : 'bg-white hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span
                          className={`text-xs font-semibold ${
                            isCurrentQ ? 'text-blue-700' : 'text-slate-900'
                          }`}
                        >
                          {qs.label}
                        </span>
                        <span className="text-[10px] text-slate-400 tabular-nums">
                          {qs.monthsCovered}/3
                        </span>
                      </div>
                      <div className="mt-2 space-y-0.5 text-[11px] font-mono tabular-nums">
                        <div className="flex justify-between text-slate-600">
                          <span className="font-sans text-slate-500">MH</span>
                          <span className="font-semibold text-slate-900">
                            {qs.monthsCovered > 0 ? fmt(qs.totalManhours) : '—'}
                          </span>
                        </div>
                        <div className="flex justify-between text-slate-600">
                          <span className="font-sans text-slate-500">Assigned</span>
                          <span>{qs.assignedWh !== null ? fmt(qs.assignedWh) : '—'}</span>
                        </div>
                        <div className="flex justify-between pt-0.5 border-t border-slate-100">
                          <span className="font-sans text-slate-500">Shortfall</span>
                          <span>{qs.monthsCovered > 0 ? renderShortfallText(qs.shortfall, true) : <span className="text-slate-300">—</span>}</span>
                        </div>
                      </div>
                    </button>
                  );
                })}

                {/* Annual Total Cell */}
                <button
                  type="button"
                  onClick={() => setMode('YEARLY')}
                  className="px-4 py-3 text-left bg-slate-50/80 hover:bg-blue-50/50 transition-colors cursor-pointer col-span-2 md:col-span-1"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-bold text-slate-950">Annual {year}</span>
                    <span className="text-[10px] text-slate-500 tabular-nums">
                      {yearlyOverview.grandTotals.monthsIncluded}/12
                    </span>
                  </div>
                  <div className="mt-2 space-y-0.5 text-[11px] font-mono tabular-nums">
                    <div className="flex justify-between">
                      <span className="font-sans text-slate-500">MH</span>
                      <span className="font-bold text-blue-800">
                        {yearlyOverview.grandTotals.monthsIncluded > 0
                          ? fmt(yearlyOverview.grandTotals.totalManhours)
                          : '—'}
                      </span>
                    </div>
                    <div className="flex justify-between">
                      <span className="font-sans text-slate-500">Assigned</span>
                      <span className="font-semibold text-slate-900">
                        {yearlyOverview.grandTotals.assignedWh !== null
                          ? fmt(yearlyOverview.grandTotals.assignedWh)
                          : '—'}
                      </span>
                    </div>
                    <div className="flex justify-between pt-0.5 border-t border-slate-200">
                      <span className="font-sans text-slate-600 font-medium">Shortfall</span>
                      <span>
                        {yearlyOverview.grandTotals.monthsIncluded > 0
                          ? renderShortfallText(yearlyOverview.grandTotals.shortfall, true)
                          : <span className="text-slate-300">—</span>}
                      </span>
                    </div>
                  </div>
                </button>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
};
